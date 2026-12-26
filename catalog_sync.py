"""One-way sharing of display settings. The LAN service never receives a workbook."""
import hashlib
import json
import logging
import secrets
import threading
import time
from pathlib import Path

from common import atomic_write_json

INTERVAL = 30
MAX_BYTES = 8 * 1024 * 1024
log = logging.getLogger(__name__)


def _digest(data):
    return hashlib.sha256(data).hexdigest()


def _identity(item):
    # Require an exact match. A reused drug code must not relabel a different dose.
    fields = [item[key] for key in ("source_name", "strength", "unit")]
    return _digest(json.dumps(fields, ensure_ascii=False).encode())


def build_snapshot(path):
    from catalog_store import export_catalog
    revision, catalog = export_catalog(path)
    settings, skipped = [], []
    for code, item in catalog.items():
        if item["ambiguous"] or len(code) > 255 or len(item["group"]) > 255 or (
                item["override"] and not 1 <= len(item["name"]) <= 255):
            skipped.append(code)
            continue
        if not item["group_set"] and not item["override"]:
            continue
        entry = {"code": code, "identity": _identity(item)}
        if item["group_set"]:
            entry["group"] = item["group"]
        # A default name can be much longer than the limit for an edited name.
        # No override on the host means keep the receiving workbook's own name.
        if item["override"]:
            entry.update(name=item["name"], name_runs=item["name_runs"])
        settings.append(entry)
    payload = json.dumps({"schema": 1, "settings": settings, "skipped": skipped},
                         ensure_ascii=False, separators=(",", ":")).encode()
    if len(payload) > MAX_BYTES:
        raise ValueError("Danh mục vượt quá giới hạn đồng bộ 8 MB.")
    return revision, payload, skipped


def plan_changes(path, payload):
    from catalog_store import export_catalog, _validated_edits
    if len(payload) > MAX_BYTES:
        raise ValueError("Gói danh mục quá lớn.")
    doc = json.loads(payload)
    if (not isinstance(doc, dict) or doc.get("schema") != 1
            or not isinstance(doc.get("settings"), list) or not isinstance(doc.get("skipped"), list)
            or any(not isinstance(code, str) for code in doc["skipped"])):
        raise ValueError("Gói danh mục không đúng phiên bản.")
    skipped = list(doc["skipped"])
    seen = set(skipped)
    revision, catalog = export_catalog(path)
    edits = []
    for entry in doc["settings"]:
        if not isinstance(entry, dict) or set(entry) not in (
                {"code", "identity", "group"}, {"code", "identity", "name", "name_runs"},
                {"code", "identity", "group", "name", "name_runs"}):
            raise ValueError("Thiếu thông tin nhận diện thuốc.")
        code = entry["code"]
        if not isinstance(code, str) or code in seen or not 1 <= len(code) <= 255:
            raise ValueError("Mã thuốc trùng hoặc không hợp lệ.")
        seen.add(code)
        item = catalog.get(code)
        if not item or item["ambiguous"] or entry["identity"] != _identity(item):
            skipped.append(code)
            continue
        edit = {"code": code}
        if "group" in entry and entry["group"] != item["group"]:
            edit["group"] = entry["group"]
        if "name" in entry and (entry["name"] != item["name"] or
                                entry["name_runs"] != list(map(list, item["name_runs"]))):
            edit.update(name=entry["name"], name_runs=entry["name_runs"])
        if len(edit) > 1:
            edits.append(edit)
    _validated_edits(edits)
    return revision, edits, skipped


class CatalogSync:
    """One worker per desktop app. Network requests never hold a report lock."""

    def __init__(self, template, config_dir, apply):
        self.template = Path(template)
        self.folder = Path(config_dir)
        self.config = self.folder / "connection.json"
        self.apply = apply
        self._mutex = threading.Lock()
        self._event = threading.Event()
        self._worker = None
        self._server = None
        self._snapshot = None
        self._settings = {"role": "off"}
        self._revision = self._etag = ""
        self._status = dict(msg="Danh mục đang lưu riêng trên máy này.", tone="ok", applied=0,
                            skipped=[], skipped_count=0, addresses=[], last_success="")

    @property
    def role(self):
        return self._settings["role"]

    def status(self):
        settings = self._settings
        return dict(self._status, ok=True, role=settings["role"], host=settings.get("host", ""))

    def _note(self, msg, tone="waiting", **fields):
        self._status = dict(self._status, msg=msg, tone=tone, **fields)

    def _success(self, msg, skipped=None, **fields):
        if skipped is not None:
            fields.update(skipped=skipped[:25], skipped_count=len(skipped))
        self._note(msg, "ok", last_success=time.strftime("%H:%M %d/%m/%Y"), **fields)

    def start(self):
        """Restore only an explicit opt-in. A damaged local file must not enable publishing."""
        if self.config.is_file():
            try:
                settings = json.loads(self.config.read_bytes())
                role = settings["role"]
                required = {"off": (), "publish": ("token",),
                            "receive": ("host", "token", "fingerprint")}[role]
                if not all(isinstance(settings[k], str) and settings[k] for k in required):
                    raise ValueError
                self._settings = settings
            except (KeyError, TypeError, ValueError, OSError):
                self._note("Chưa đọc được cài đặt đồng bộ. Hãy thiết lập lại.", "error")
        if self.role != "off":
            self._note("Đang kết nối lại…")
        self._worker = threading.Thread(target=self._run, name="PharmaDesk-Catalog", daemon=True)
        self._worker.start()
        self.wake()

    def _serve(self, token):
        from catalog_lan import Server
        server = Server(self.folder, token, lambda: self._snapshot)
        try:
            server.start()
        except OSError as exc:
            raise ValueError("Chưa mở được máy chủ. Kiểm tra cổng 5188 và quyền dùng mạng riêng.") from exc
        return server

    def configure(self, role, host="", code=""):
        if role not in ("off", "publish", "receive"):
            raise ValueError("Hãy chọn cách đồng bộ.")
        with self._mutex:
            if role == "publish" and self.role == role:
                self.wake()
                return self.status()
            settings = {"role": role}
            new_server = None
            if role == "receive":
                from catalog_lan import pair
                if not isinstance(host, str) or not isinstance(code, str):
                    raise ValueError("Hãy nhập IP và mã ghép.")
                settings.update(pair(host.strip(), code.strip()))
            elif role == "publish":
                settings["token"] = secrets.token_urlsafe(32)
                new_server = self._serve(settings["token"])
            try:
                atomic_write_json(self.config, settings)
            except OSError:
                if new_server:
                    new_server.stop()
                raise
            if self._server:
                self._server.stop()
            self._server = new_server
            self._settings = settings
            self._snapshot = None
            self._revision = self._etag = ""
            self._note("Đang chuẩn bị đồng bộ…" if role != "off" else "Đã tắt đồng bộ. Dữ liệu trên máy được giữ nguyên.",
                       "waiting" if role != "off" else "ok", addresses=[], skipped=[], skipped_count=0, last_success="")
            self.wake()
            return self.status()

    def issue_code(self):
        with self._mutex:
            if self.role != "publish" or not self._server:
                raise ValueError("Hãy bật máy chủ và chờ kết nối sẵn sàng.")
            return self._server.issue_code()

    def wake(self):
        self._event.set()

    def _run(self):
        while True:
            self._event.wait(INTERVAL if self.role != "off" else None)
            self._event.clear()
            self.tick()

    def tick(self):
        with self._mutex:
            if self.role == "off":
                return
            try:
                if self.role == "publish":
                    self._publish()
                else:
                    self._receive()
            except PermissionError:
                self._note("Chưa ghi hoặc đọc được mẫu. Hãy đóng Mau tong.xlsx trong Excel. Máy sẽ tự thử lại.", "error")
            except FileNotFoundError:
                self._note("Không tìm thấy tệp cần thiết. Kiểm tra Mau tong.xlsx và thư mục cấu hình.", "error")
            except OSError:
                self._note("Chưa kết nối được. Đang dùng danh mục trên máy và sẽ tự thử lại.", "waiting")
            except ValueError as exc:
                self._note(str(exc), "error")
            except Exception as exc:
                log.warning("Catalog sync failed (%s)", type(exc).__name__)
                self._note("Chưa đồng bộ được. Đã giữ danh mục hiện tại và sẽ thử lại.", "error")

    def _publish(self):
        from catalog_lan import addresses
        if not self._server:
            self._server = self._serve(self._settings["token"])
        ips = addresses()
        if not self._snapshot or _digest(self.template.read_bytes()) != self._revision:
            revision, data, skipped = build_snapshot(self.template)
            self._snapshot = (_digest(data), data)
            self._revision = revision
        else:
            skipped = None
        self._success("Máy chủ đang chia sẻ danh mục." if ips else "Chưa tìm thấy địa chỉ IP trong mạng nội bộ.",
                      skipped, addresses=ips)

    def _receive(self):
        from catalog_lan import pull
        # A repaired workbook or newly added local code should be rechecked even
        # when nothing has changed on the publisher.
        same = self._revision and _digest(self.template.read_bytes()) == self._revision
        data = pull(self._settings, self._etag if same else "")
        if data is None:
            self._success("Danh mục đã cập nhật.")
            return
        revision, edits, skipped = plan_changes(self.template, data)
        count = 0
        if edits:
            result = self.apply(self.template, revision, edits)
            if result is None:
                self._note("Đang chờ hoàn tất thao tác trên phiếu. Máy sẽ tự đồng bộ sau.")
                return
            revision, count = result["revision"], result["count"]
        self._revision, self._etag = revision, _digest(data)
        self._success(f"Đã cập nhật {count} mã thuốc." if count else "Đã kiểm tra danh mục.",
                      skipped, applied=self._status["applied"] + count)
