"""Opt-in, read-only HTTPS service for PharmaDesk catalogs on a private IPv4 LAN.

Pair on a trusted network using the IP shown on the publisher. The first
connection establishes trust. Every subsequent request checks the saved
certificate fingerprint before sending the read token on that same socket.
"""
from datetime import datetime, timedelta, timezone
import hashlib
import http.client
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import ipaddress
import json
import os
from pathlib import Path
import re
import secrets
import socket
import ssl
import threading
import time

PORT = 5188
MAX_BYTES = 8 * 1024 * 1024
ROW_BATCH = 256
_NETWORKS = tuple(map(ipaddress.IPv4Network, ("10.0.0.0/8", "172.16.0.0/12", "192.168.0.0/16", "127.0.0.0/8")))
_TOKEN = re.compile(r"[a-zA-Z0-9_-]{32,128}")
_TIMEOUT = 6


def _local(host):
    if not isinstance(host, str):
        return False
    try:
        address = ipaddress.IPv4Address(host)
    except ValueError:
        return False
    return any(address in network for network in _NETWORKS)


def addresses():
    """Show local adapter IPs without contacting an Internet service."""
    try:
        adapters = socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET, socket.SOCK_STREAM)
    except OSError:
        return []
    return sorted({addr[0] for *_, addr in adapters if _local(addr[0]) and not addr[0].startswith("127.")})


def _server_context(config_dir):
    path = Path(config_dir) / "CatalogServer.pem"
    if not path.exists():
        from cryptography import x509
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.asymmetric import ec
        from common import atomic_write_text

        key = ec.generate_private_key(ec.SECP256R1())
        name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "PharmaDesk Catalog")])
        now = datetime.now(timezone.utc)
        cert = (x509.CertificateBuilder().issuer_name(name).subject_name(name)
                .serial_number(x509.random_serial_number()).public_key(key.public_key())
                .not_valid_before(now - timedelta(days=1)).not_valid_after(now + timedelta(days=3650))
                .sign(key, hashes.SHA256()))
        pem = serialization.Encoding.PEM
        # One atomic file, created by mkstemp in the publisher's per-user data directory.
        data = cert.public_bytes(pem) + key.private_bytes(
            pem, serialization.PrivateFormat.PKCS8, serialization.NoEncryption())
        atomic_write_text(path, data.decode("ascii"))
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    context.minimum_version = ssl.TLSVersion.TLSv1_2
    context.load_cert_chain(path, password=b"")
    return context


class _Handler(BaseHTTPRequestHandler):
    # Never emit request lines or headers, even for invalid requests.
    def log_message(self, *args):
        pass

    def _reply(self, status, body=b"", etag=None):
        self.send_response_only(status)
        self.send_header("Connection", "close")
        self.send_header("Cache-Control", "no-store")
        if etag:
            self.send_header("ETag", etag)
        if status != 304:
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        if body:
            self.wfile.write(body)

    def do_POST(self):
        if self.path == "/v1/catalog/rows":
            return self._catalog(rows=True)
        if self.path != "/v1/pair":
            return self._reply(404)
        if self.headers.get_all("Content-Length") != ["8"] or "Transfer-Encoding" in self.headers:
            return self._reply(400)
        owner = self.server.owner
        if not owner.accept_code(self.rfile.read(8)):
            return self._reply(403)
        self._reply(200, json.dumps({"token": owner.read_token}).encode("ascii"))

    def do_GET(self):
        if self.path != "/v1/catalog":
            return self._reply(404)
        return self._catalog(rows=False)

    def _catalog(self, rows):
        if rows:
            # Consume the bounded POST body before closing even on 403 or 412.
            # Otherwise the unread bytes can cause the TLS response to be lost.
            lengths = self.headers.get_all("Content-Length") or []
            if ("Transfer-Encoding" in self.headers or len(lengths) != 1 or
                    not re.fullmatch(r"[0-9]{1,6}", lengths[0]) or int(lengths[0]) > 512 * 1024):
                return self._reply(400)
            request_body = self.rfile.read(int(lengths[0]))
        owner = self.server.owner
        auth = self.headers.get("Authorization", "")
        if not auth.isascii() or not secrets.compare_digest(auth, "Bearer " + owner.read_token):
            return self._reply(403)
        result = owner.snapshot()
        if not result or owner.listener is not self.server:
            return self._reply(503)
        digest, body = result[:2]
        if not re.fullmatch(r"[0-9a-f]{1,128}", digest) or not 0 < len(body) <= MAX_BYTES:
            return self._reply(503)
        etag = f'"{digest}"'
        if rows:
            # A read-only lookup. Select only the requested columns from the
            # same immutable publication as the index, never from a live file.
            if self.headers.get("If-Match") != etag or len(result) != 3:
                return self._reply(412)
            try:
                codes = json.loads(request_body)
            except (ValueError, RecursionError):
                return self._reply(400)
            index = result[2]
            if (not isinstance(codes, list) or not 1 <= len(codes) <= ROW_BATCH or
                    any(not isinstance(c, str) or c not in index for c in codes) or len(set(codes)) != len(codes)):
                return self._reply(400)
            batch = json.dumps({c: index[c] for c in codes}, ensure_ascii=False, separators=(",", ":")).encode()
            if len(batch) > MAX_BYTES:
                return self._reply(413)
            return self._reply(200, batch, etag)
        if self.headers.get("If-None-Match") == etag:
            return self._reply(304, etag=etag)
        self._reply(200, body, etag)


class _Listener(ThreadingHTTPServer):
    # Windows' SO_REUSEADDR can otherwise let two instances share the port.
    allow_reuse_address = os.name != "nt"

    # Do TLS in a worker rather than blocking the listener on one slow client.
    def verify_request(self, request, client_address):
        return (_local(client_address[0]) and _local(request.getsockname()[0])
                and self.slots.acquire(blocking=False))

    def finish_request(self, request, client_address):
        try:
            request.settimeout(_TIMEOUT)
            with self.context.wrap_socket(request, server_side=True) as channel:
                super().finish_request(channel, client_address)
        except OSError:
            pass  # Timeout, failed handshake or disconnected receiver.
        finally:
            self.slots.release()


class Server:
    def __init__(self, config_dir, read_token, snapshot, port=PORT):
        if not isinstance(read_token, str) or not _TOKEN.fullmatch(read_token):
            raise ValueError("Khóa đọc danh mục không hợp lệ.")
        self.config_dir = config_dir
        self.read_token = read_token
        self.snapshot = snapshot
        self.port = port
        self.listener = None
        self._lock = threading.Lock()
        self._code = None

    def start(self):
        if self.listener is not None:
            return
        context = _server_context(self.config_dir)
        host = "0.0.0.0" if self.port == PORT else "127.0.0.1"
        listener = _Listener((host, self.port), _Handler)
        listener.context = context
        listener.owner = self
        listener.slots = threading.BoundedSemaphore(16)
        self.port = listener.server_port
        self.listener = listener
        threading.Thread(target=listener.serve_forever, args=(0.1,),
                         name="PharmaDesk-CatalogLAN", daemon=True).start()

    def stop(self):
        listener = self.listener
        if listener is not None:
            with self._lock:
                self._code = None
                self.listener = None
            listener.shutdown()
            listener.server_close()

    def issue_code(self):
        with self._lock:
            if self.listener is None:
                raise ValueError("Hãy bật máy chủ trước khi tạo mã ghép.")
            code = f"{secrets.randbelow(100_000_000):08d}"
            self._code = code.encode("ascii")
            self._deadline = time.monotonic() + 600
            self._attempts = 5
            return code

    def accept_code(self, code):
        with self._lock:
            if self._code is None or time.monotonic() >= self._deadline:
                self._code = None
                return False
            self._attempts -= 1
            accepted = secrets.compare_digest(self._code, code)
            if accepted or not self._attempts:
                self._code = None
            return accepted


def _exchange(host, port, *, code=None, peer=None, etag="", codes=None):
    if not _local(host):
        raise ValueError("Hãy nhập địa chỉ IPv4 nội bộ hiển thị trên máy chủ.")
    pairing = code is not None
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    context.minimum_version = ssl.TLSVersion.TLSv1_2
    # A local, self-signed certificate is identified by its exact SHA-256 pin.
    context.check_hostname = False
    context.verify_mode = ssl.CERT_NONE
    connection = http.client.HTTPSConnection(host, port, timeout=_TIMEOUT, context=context)
    connection.auto_open = False  # Never reconnect automatically after checking the pin.
    try:
        connection.connect()
        pin = hashlib.sha256(connection.sock.getpeercert(binary_form=True)).hexdigest()
        if pairing:
            connection.request("POST", "/v1/pair", body=code.encode("ascii"))
        else:
            if not secrets.compare_digest(pin, peer["fingerprint"]):
                raise ValueError("Chứng chỉ máy chủ đã thay đổi. Kiểm tra IP máy chủ rồi ghép lại.")
            headers = {"Authorization": "Bearer " + peer["token"]}
            if codes is not None:
                headers["If-Match"] = f'"{etag}"'
                headers["Content-Type"] = "application/json"
                body = json.dumps(codes, ensure_ascii=False).encode()
                connection.request("POST", "/v1/catalog/rows", body=body, headers=headers)
            else:
                if etag:
                    headers["If-None-Match"] = f'"{etag}"'
                connection.request("GET", "/v1/catalog", headers=headers)
        response = connection.getresponse()
        if not pairing and codes is None and etag and response.status == 304:
            return pin, None
        if response.status == 403:
            if pairing:
                raise ValueError("Mã ghép không đúng, đã dùng hoặc hết hạn. Hãy tạo mã mới trên máy chủ.")
            raise ValueError("Máy chủ không còn chấp nhận kết nối. Hãy ghép lại.")
        if codes is not None and (response.status == 412 or
                                  response.status == 200 and response.getheader("ETag") != f'"{etag}"'):
            raise ValueError("Danh mục máy chủ vừa thay đổi. Bấm Đồng bộ ngay hoặc chờ lần kiểm tra tiếp theo.")
        if response.status == 503:
            raise http.client.HTTPException()
        limit = 1024 if pairing else MAX_BYTES
        if (response.status != 200 or response.length is None or not 0 < response.length <= limit
                or response.getheader("Content-Type") != "application/json"):
            raise ValueError("Phản hồi của máy chủ danh mục không hợp lệ.")
        return pin, response.read()
    except (OSError, http.client.HTTPException) as exc:
        raise OSError("Chưa kết nối được máy chủ danh mục. Hãy kiểm tra IP và mạng nội bộ.") from exc
    finally:
        connection.close()


def pair(host, code, port=PORT):
    if not isinstance(code, str) or not re.fullmatch(r"[0-9]{8}", code):
        raise ValueError("Mã ghép cần đủ 8 chữ số.")
    pin, raw = _exchange(host, port, code=code)
    try:
        token = json.loads(raw)["token"]
        if not _TOKEN.fullmatch(token):
            raise ValueError
    except (ValueError, TypeError, KeyError) as exc:
        raise ValueError("Thông tin ghép máy không hợp lệ.") from exc
    return {"host": host, "fingerprint": pin, "token": token}


def pull(peer, etag="", port=PORT, *, codes=None):
    if (not isinstance(peer, dict) or not isinstance(peer.get("fingerprint"), str)
            or not re.fullmatch(r"[0-9a-f]{64}", peer["fingerprint"])
            or not isinstance(peer.get("token"), str) or not _TOKEN.fullmatch(peer["token"])
            or not isinstance(etag, str) or not re.fullmatch(r"[0-9a-f]{0,128}", etag)):
        raise ValueError("Thông tin kết nối không hợp lệ. Hãy ghép lại máy chủ.")
    if codes is not None and (not etag or not isinstance(codes, list) or not 1 <= len(codes) <= ROW_BATCH):
        raise ValueError("Danh sách mã thuốc cần tải không hợp lệ.")
    return _exchange(peer.get("host"), port, peer=peer, etag=etag, codes=codes)[1]
