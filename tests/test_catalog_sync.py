"""Desktop catalog synchronization using isolated workbooks and an in-memory LAN."""
import hashlib
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import DEFAULT, Mock, patch

from openpyxl import Workbook, load_workbook

from catalog_store import apply_catalog_edits, export_catalog, update_catalog_drug
import catalog_sync


HOST = "192.168.1.20"
ROWS = [("001", "Gốc A", "10 mg", "Viên"), ("002", "Gốc B", "1 g", "Lọ")]
RUNS = [["Tên ", False], ["mới", True]]


class CatalogSyncTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.lan = SimpleNamespace(Server=self.server, addresses=lambda: [HOST],
                                   pair=Mock(side_effect=self.pair), pull=Mock(side_effect=self.pull))
        modules = patch.dict(sys.modules, {"catalog_lan": self.lan})
        modules.start()
        self.addCleanup(modules.stop)

    def server(self, folder, token, snapshot):
        self.listener = SimpleNamespace(start=Mock(), stop=Mock(), issue_code=lambda: "01234567",
                                        token=token, snapshot=snapshot)
        return self.listener

    def pair(self, host, code):
        self.assertEqual((host, code), (HOST, self.listener.issue_code()))
        return dict(host=host, token=self.listener.token, fingerprint="a" * 64)

    def pull(self, settings, etag):
        if settings["token"] != self.listener.token:
            raise ValueError("Đã ngắt kết nối.")
        digest, data = self.listener.snapshot()
        return None if etag == digest else data

    def machine(self, label, rows=ROWS):
        root = self.root / label
        root.mkdir()
        path = root / "Mau tong.xlsx"
        self.write_template(path, rows)
        return catalog_sync.CatalogSync(path, root / "config", apply_catalog_edits)

    def write_template(self, path, rows):
        book = Workbook()
        book.active["A1"] = "Phiếu riêng"
        sheet = book.create_sheet("Sheet2")
        for i, (code, source_name, strength, unit) in enumerate(rows, 2):
            for col, value in [(2, code), (3, source_name), (6, strength), (9, unit),
                               (15, "Chung"), (16, "Ghi chú riêng")]:
                sheet.cell(i, col, value)
        book.save(path)
        book.close()

    def publish(self, rows=ROWS):
        host = self.machine("publisher", rows)
        host.configure("publish")
        host.tick()
        self.assertEqual(host.status()["addresses"], [HOST])
        return host

    def receive(self, host, label="receiver", rows=ROWS):
        client = self.machine(label, rows)
        client.configure("receive", HOST, host.issue_code())
        return client

    def edit(self, machine, code="001", name="Tên mới", group="Nhóm mới", runs=RUNS):
        revision, _ = export_catalog(machine.template)
        update_catalog_drug(machine.template, revision, code, name, group, runs)

    def test_publish_only_settings_to_two_receivers_and_reuse_etag(self):
        host = self.publish()
        first, second = self.receive(host, "one"), self.receive(host, "two")
        self.edit(first, "002", "Tên trên máy 1", "Chung", None)
        self.edit(host)
        self.edit(host, "002", "Gốc B 1 g", "Nhóm B", None)
        original = host.template.read_bytes()
        host.tick()
        digest, data = self.listener.snapshot()
        self.assertEqual(digest, hashlib.sha256(data).hexdigest())
        doc = json.loads(data)
        self.assertEqual(set(doc), {"schema", "settings", "skipped"})
        settings = {entry["code"]: entry for entry in doc["settings"]}
        self.assertEqual(set(settings["001"]), {"code", "identity", "name", "name_runs", "group"})
        self.assertEqual(settings["001"]["name_runs"], RUNS)
        self.assertEqual(set(settings["002"]), {"code", "identity", "group"})
        for private in ("Phiếu riêng", "Ghi chú riêng", "Gốc A", "10 mg", "Viên", self.listener.token):
            self.assertNotIn(private, data.decode())
        for client, expected_name in [(first, "Tên trên máy 1"), (second, "Gốc B 1 g")]:
            before = client.template.read_bytes()
            client.apply = Mock(wraps=apply_catalog_edits)
            client.tick()
            self.assertEqual(client.status()["applied"], 2)
            self.assertNotIn(self.listener.token, json.dumps(client.status()))
            revision, items = export_catalog(client.template)
            self.assertEqual(items["001"]["name_runs"], tuple(map(tuple, RUNS)))
            self.assertEqual(items["001"]["group"], "Nhóm mới")
            self.assertEqual(items["002"]["group"], "Nhóm B")
            self.assertEqual(items["002"]["name"], expected_name)
            for _ in range(2):
                client.tick()
                self.assertEqual(self.lan.pull.call_args.args[1], digest)
            client.apply.assert_called_once()
            self.assertEqual(export_catalog(client.template)[0], revision)
            self.assertEqual(client.template.with_suffix(".xlsx.bak").read_bytes(), before)
        self.assertEqual(host.template.read_bytes(), original)

    def test_missing_mismatched_and_ambiguous_codes_require_local_reconciliation(self):
        extra = [(str(i), "Test", "20 mg", "Viên") for i in range(3, 9)]
        host = self.publish(ROWS + extra + [("7", "Test", "30 mg", "Viên")])
        local = [("4", "Autre", "20 mg", "Viên"), ("5", "Test", "10 mg", "Viên"),
                 ("6", "Test", "20 mg", "Lọ"), *extra[4:], ("8", "Test", "30 mg", "Viên")]
        client = self.receive(host, rows=ROWS + local)
        for code in ["001", *[row[0] for row in extra]]:
            self.edit(host, code)
        host.tick()
        self.assertEqual(host.status()["skipped"], ["7"])
        client.tick()
        self.assertEqual(set(client.status()["skipped"]), {row[0] for row in extra})
        _, items = export_catalog(client.template)
        self.assertNotIn("3", items)
        self.assertEqual({code for code in items if items[code]["override"]}, {"001"})
        # The local template changed, so the host must be queried without a stale ETag.
        self.write_template(client.template, ROWS + extra)
        client.tick()
        self.assertEqual(self.lan.pull.call_args.args[1], "")
        self.assertEqual(client.status()["skipped"], ["7"])
        self.assertEqual(export_catalog(client.template)[1]["3"]["name"], "Tên mới")

    def test_unassigned_group_preserves_local_group_even_with_a_name_override(self):
        host = self.publish()
        client = self.receive(host)
        self.edit(host)
        book = load_workbook(host.template, rich_text=True)
        try:
            book["Sheet2"]["O2"].value = book["Sheet2"]["O3"].value = None
            book.save(host.template)
        finally:
            book.close()
        host.tick()
        entries = json.loads(self.listener.snapshot()[1])["settings"]
        self.assertEqual([row["code"] for row in entries], ["001"])
        self.assertNotIn("group", entries[0])
        client.tick()
        _, items = export_catalog(client.template)
        self.assertEqual(items["001"]["name_runs"], tuple(map(tuple, RUNS)))
        self.assertEqual([items[code]["group"] for code in ("001", "002")], ["Chung", "Chung"])
        self.edit(host, group="Khác")
        host.tick()
        client.tick()
        self.assertEqual(export_catalog(client.template)[1]["001"]["group"], "Khác")

    def test_retry_offline_busy_and_locked_workbook_without_acknowledging_new_revision(self):
        host = self.publish()
        client = self.receive(host)
        client.tick()
        previous = self.listener.snapshot()[0]
        before = client.template.read_bytes()
        self.edit(host)
        host.tick()
        client.apply = Mock(wraps=apply_catalog_edits, side_effect=[None, PermissionError(), DEFAULT])
        with patch.object(self.lan, "pull", side_effect=OSError("offline")):
            client.tick()
            self.assertEqual(client.status()["tone"], "waiting")
            client.apply.assert_not_called()
        for expected in ("waiting", "error"):
            client.tick()
            self.assertEqual(client.status()["tone"], expected)
            self.assertEqual(self.lan.pull.call_args.args[1], previous)
            self.assertEqual(client.template.read_bytes(), before)
            self.assertFalse(client.template.with_suffix(".xlsx.bak").exists())
        client.tick()
        self.assertEqual(client.status()["applied"], 1)
        self.assertEqual(client.template.with_suffix(".xlsx.bak").read_bytes(), before)

    def test_malformed_batch_never_applies_a_valid_prefix(self):
        host = self.publish()
        client = self.receive(host)
        self.edit(host)
        host.tick()
        _, data = self.listener.snapshot()
        before = client.template.read_bytes()
        doc = json.loads(data)
        first, second = doc["settings"]
        malformed = [b"{", b"[]", json.dumps(dict(doc, schema=2)).encode()]
        for invalid in [first, {"code": "002"}, dict(second, group=""),
                        dict(second, name="x", name_runs=[["y", True]])]:
            malformed.append(json.dumps(dict(doc, settings=[first, invalid])).encode())
        for packet in malformed:
            with self.subTest(packet=packet), patch.object(self.lan, "pull", return_value=packet):
                client.tick()
                self.assertEqual(client.status()["tone"], "error")
                self.assertEqual(client.template.read_bytes(), before)
                self.assertFalse(client.template.with_suffix(".xlsx.bak").exists())
        client.tick()
        self.assertEqual(client.status()["applied"], 1)

    def test_restart_recovers_pairing_and_disabled_or_broken_settings_stay_off(self):
        def restored(machine):
            sync = catalog_sync.CatalogSync(machine.template, machine.folder, apply_catalog_edits)
            with patch("catalog_sync.threading.Thread"):
                sync.start()  # Load persisted settings without a worker or a network connection.
            sync.tick()
            return sync

        host = self.publish()
        client = self.receive(host)
        self.edit(host)
        host = restored(host)
        client = restored(client)
        self.assertEqual(client.status()["applied"], 1)
        self.lan.pair.assert_called_once()
        client.configure("off")
        before = client.template.read_bytes()
        self.edit(host, "001", "Đổi tiếp", "Khác", None)
        host.tick()
        self.assertEqual(restored(client).role, "off")
        self.assertEqual(client.template.read_bytes(), before)
        host.configure("off")
        self.listener.stop.assert_called_once()
        host.config.write_text('{"role":"publish"}', encoding="utf-8")
        damaged = restored(host)
        self.assertEqual(damaged.role, "off")
        self.assertEqual(damaged.status()["tone"], "error")
