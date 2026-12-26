"""Use ephemeral loopback HTTPS endpoints and disposable catalogs only."""
import hashlib
import os
from pathlib import Path
import secrets
import tempfile
import unittest
from unittest.mock import patch

import catalog_lan as lan


class CatalogLanTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.root = Path(work.name)
        self.token = secrets.token_urlsafe(32)
        self.data = '{"name":"Tên thuốc thử"}'.encode()
        self.server = self.start_server(self.root)
        self.port = self.server.port

    def snapshot(self):
        return hashlib.sha256(self.data).hexdigest(), self.data

    def start_server(self, root):
        server = lan.Server(root, self.token, self.snapshot, port=0)
        server.start()
        self.addCleanup(server.stop)
        self.assertEqual(server.listener.server_address[0], "127.0.0.1")
        return server

    def pair(self, code=None):
        return lan.pair("127.0.0.1", code or self.server.issue_code(), self.port)

    def test_tls_read_only_pairing_conditional_fetch_and_restart(self):
        with patch.object(lan.secrets, "randbelow", return_value=71):
            code = self.server.issue_code()
        self.assertEqual(code, "00000071")
        peer = self.pair(code)
        self.assertEqual(set(peer), {"host", "token", "fingerprint"})
        self.assertEqual(peer["token"], self.token)
        with self.assertRaisesRegex(ValueError, "Mã ghép"):
            self.pair(code)
        self.assertEqual(lan.pull(peer, port=self.port), self.data)
        etag = self.snapshot()[0]
        self.assertIsNone(lan.pull(peer, etag, self.port))
        self.data = b'{"group":"A"}'
        self.assertEqual(lan.pull(peer, etag, self.port), self.data)
        self.server.stop()
        with self.assertRaisesRegex(ValueError, "bật máy chủ"):
            self.server.issue_code()
        restarted = self.start_server(self.root)
        self.assertEqual(lan.pull(peer, port=restarted.port), self.data)
        if os.name != "nt":
            self.assertEqual((self.root / "CatalogServer.pem").stat().st_mode & 0o077, 0)

    def test_row_details_require_pairing_and_same_snapshot(self):
        peer = self.pair()
        digest, data = self.snapshot()
        rows = {"001": {"source_name": "Tên gốc", "strength": "5 mg", "unit": "Viên"},
                "002": {"source_name": "Khác", "strength": "", "unit": "Chai"}}
        from json import loads
        with patch.object(self.server, "snapshot", return_value=(digest, data, rows)) as snapshot:
            with self.assertRaises(ValueError):
                lan.pull(dict(peer, token=secrets.token_hex(32)), digest, self.port, codes=["001"])
            snapshot.assert_not_called()
            self.assertEqual(loads(lan.pull(peer, digest, self.port, codes=["001"])), {"001": rows["001"]})
            with self.assertRaisesRegex(ValueError, "thay đổi"):
                lan.pull(peer, "a" * 64, self.port, codes=["001"])
            for codes in ([], ["001", "001"], ["missing"], ["001"] * (lan.ROW_BATCH + 1)):
                with self.subTest(codes=codes), self.assertRaises(ValueError):
                    lan.pull(peer, digest, self.port, codes=codes)

    def test_certificate_change_rejected_before_any_http_request(self):
        peer = self.pair()
        other = self.start_server(self.root / "other-machine")
        with patch.object(lan.http.client.HTTPSConnection, "request") as request:
            with self.assertRaisesRegex(ValueError, "Chứng chỉ"):
                lan.pull(peer, port=other.port)
            request.assert_not_called()

    def test_unauthorized_and_unavailable_catalog(self):
        peer = self.pair()
        wrong = dict(peer, token=secrets.token_hex(32))
        with patch.object(self.server, "snapshot", return_value=None) as snapshot:
            with self.assertRaisesRegex(ValueError, "ghép lại") as exc:
                lan.pull(wrong, port=self.port)
            self.assertNotIn(wrong["token"], str(exc.exception))
            snapshot.assert_not_called()
            with self.assertRaises(OSError):
                lan.pull(peer, port=self.port)
        self.data = b"x" * (lan.MAX_BYTES + 1)
        with self.assertRaises(OSError):
            lan.pull(peer, port=self.port)

    def test_codes_expire_are_replaced_and_have_limited_attempts(self):
        with patch.object(lan, "time") as clock:
            clock.monotonic.return_value = 21
            expired = self.server.issue_code()
            clock.monotonic.return_value = 621
            with self.assertRaisesRegex(ValueError, "Mã ghép"):
                self.pair(expired)
        with patch.object(lan.secrets, "randbelow", side_effect=[1, 2]):
            previous = self.server.issue_code()
            active = self.server.issue_code()
        self.assertFalse(self.server.accept_code(previous.encode()))
        for _ in range(4):
            self.assertFalse(self.server.accept_code(b"invalid!"))
        self.assertFalse(self.server.accept_code(active.encode()))

    def test_only_private_ipv4_and_valid_inputs_before_connect(self):
        peer = self.pair()
        with patch.object(lan.http.client.HTTPSConnection, "connect") as connect:
            for host in ("0.0.0.0", "8.8.8.8", "169.254.1.2", "224.0.0.1", "::1",
                         "localhost", "10.0.0.1:5188", "192.168.1.2/path", "172.32.0.1"):
                with self.subTest(host=host), self.assertRaises(ValueError):
                    lan.pull(dict(peer, host=host))
            with self.assertRaises(ValueError):
                self.pair("123")
            with self.assertRaises(ValueError):
                lan.pull(peer, etag="invalid\r\n")
            with self.assertRaises(ValueError):
                lan.pull(dict(peer, fingerprint=""))
            connect.assert_not_called()
        hosts = ["8.8.8.8", "127.0.0.1", "10.10.1.5", "172.21.0.1", "192.168.1.4", "10.10.1.5"]
        with patch.object(lan.socket, "getaddrinfo", return_value=[(0, 0, 0, "", (ip, 0)) for ip in hosts]):
            self.assertEqual(lan.addresses(), ["10.10.1.5", "172.21.0.1", "192.168.1.4"])


if __name__ == "__main__":
    unittest.main()
