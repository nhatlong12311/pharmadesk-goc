"""Desktop catalog synchronization using isolated workbooks and an in-memory LAN."""
from datetime import datetime, timedelta
import hashlib
import json
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import DEFAULT, Mock, patch

from openpyxl import Workbook, load_workbook

from catalog_store import add_catalog_drug, apply_catalog_edits, export_catalog, save_catalog, update_catalog_drug
import catalog_sync


HOST = "192.168.1.20"
ROWS = [("001", "Gốc A", "10 mg", "Viên"), ("002", "Gốc B", "1 g", "Lọ")]
RUNS = [["Tên ", False], ["mới", True]]


class CatalogSyncTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.lan = SimpleNamespace(ROW_BATCH=2, Server=self.server, addresses=lambda: [HOST],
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

    def pull(self, settings, etag, *, codes=None):
        if settings["token"] != self.listener.token:
            raise ValueError("Đã ngắt kết nối.")
        digest, data, rows = self.listener.snapshot()
        if codes is not None:
            self.assertEqual(etag, digest)
            self.assertLessEqual(len(codes), self.lan.ROW_BATCH)
            return json.dumps({code: rows[code] for code in codes}).encode()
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

    def sync_now(self, machine):
        machine.wake(manual=True)
        machine.tick()

    def edit(self, machine, code="001", name="Tên mới", group="Nhóm mới", runs=RUNS):
        revision, _ = export_catalog(machine.template)
        update_catalog_drug(machine.template, revision, code, name, group, runs)

    def restart(self, machine, *, version=""):
        sync = catalog_sync.CatalogSync(machine.template, machine.folder, apply_catalog_edits, version=version)
        with patch("catalog_sync.threading.Thread"):
            sync.start()  # Restore settings without running the background worker.
        return sync

    @patch("catalog_sync._local_now")
    def test_legacy_upgrade_pulls_once_and_keeps_remaining_daily_checks(self, now):
        host = self.publish()
        day = datetime(2026, 1, 5)
        for hour, remaining in [(7, [8, 15]), (10, [15]), (16, [])]:
            with self.subTest(hour=hour):
                # At 10 the morning check already ran. At 16 both checks were missed.
                now.return_value = day.replace(hour=8 if hour == 10 else 6)
                client = self.receive(host, label=str(hour))
                client.tick()
                previous = json.loads(client.config.read_bytes())
                self.assertNotIn("last_version", previous)
                self.lan.pull.reset_mock()
                self.edit(host, group=f"Nhóm {hour}")
                host.tick()
                for check in [hour, *remaining]:
                    now.return_value = day.replace(hour=check)
                    client = self.restart(client, version="4.4.1")
                    client.tick()
                    self.lan.pull.assert_called_once()
                    self.assertEqual(export_catalog(client.template)[1]["001"]["group"], f"Nhóm {hour}")
                    self.lan.pull.reset_mock()
                    client.tick()
                    self.restart(client, version="4.4.1").tick()
                    self.lan.pull.assert_not_called()
                settings = json.loads(client.config.read_bytes())
                self.assertEqual(settings, dict(previous, last_version="4.4.1", last_check="2026-01-05T15"))
        self.assertEqual(self.lan.pair.call_count, 3)

    @patch("catalog_sync._local_now")
    def test_pairing_counts_as_initial_sync_and_only_higher_versions_trigger_another(self, now):
        now.return_value = datetime(2026, 1, 5, 7)
        host = self.publish()
        client = self.restart(self.machine("receiver"), version="4.4.9")
        client.configure("receive", HOST, host.issue_code())
        client.tick()
        client.tick()
        self.restart(client, version="4.4.9").tick()
        self.lan.pull.assert_called_once()
        self.lan.pull.reset_mock()
        # A failed upgrade check consumes this version but not the 08:00 slot.
        with patch.object(self.lan, "pull", side_effect=OSError("offline")) as offline:
            client = self.restart(client, version="4.4.10")
            client.tick()
            self.assertEqual(client.status()["tone"], "waiting")
            offline.assert_called_once()
        for version in ("4.4.10", "4.4.9", "4.4.10"):
            client = self.restart(client, version=version)
            client.tick()
        self.lan.pull.assert_not_called()
        now.return_value = datetime(2026, 1, 5, 8)
        client.tick()
        self.lan.pull.assert_called_once()
        self.lan.pair.assert_called_once()

    @patch("catalog_sync._local_now")
    def test_only_two_automatic_checks_per_day_including_restarts(self, now):
        host = self.publish()
        client = self.receive(host)
        day = datetime(2026, 12, 31)
        now.return_value = day
        client.tick()  # Pairing
        self.lan.pull.assert_called_once()
        self.lan.pull.reset_mock()
        client = self.restart(client)
        checks = []
        # Simulate two days of normal worker timeouts plus repeated wakeups
        # from finishing a review or restarting during a scheduled minute.
        for minute in range(2 * 24 * 60):
            now.return_value = day + timedelta(minutes=minute)
            client.tick()
            if self.lan.pull.called:
                self.lan.pull.assert_called_once()
                checks.append(now.return_value)
                self.lan.pull.reset_mock()
                client = self.restart(client)
            now.return_value += timedelta(seconds=30)
            client.wake()
            client.tick()
            self.lan.pull.assert_not_called()
        self.assertEqual(checks, [day + timedelta(hours=h) for h in (8, 15, 32, 39)])
        self.lan.pair.assert_called_once()

    @patch("catalog_sync._local_now")
    def test_late_start_catches_up_each_missed_slot_once(self, now):
        host = self.publish()
        client = self.receive(host)
        now.return_value = datetime(2026, 1, 5, 7, 59)
        client.tick()
        self.lan.pull.reset_mock()
        for hour, slot in [(9, 8), (16, 15)]:
            self.edit(host, group=f"Nhóm {slot}")
            host.tick()
            now.return_value = datetime(2026, 1, 5, hour, 23)
            client = self.restart(client)
            client.tick()
            self.lan.pull.assert_called_once()
            self.assertEqual(export_catalog(client.template)[1]["001"]["group"], f"Nhóm {slot}")
            self.lan.pull.reset_mock()
            now.return_value += timedelta(hours=1)
            client = self.restart(client)
            client.tick()
            self.lan.pull.assert_not_called()

    @patch("catalog_sync._local_now")
    def test_catch_up_only_latest_slot_today_after_sleep_or_late_start(self, now):
        host = self.publish()
        client = self.receive(host)
        now.return_value = datetime(2026, 1, 5, 7, 59)
        client.tick()
        self.lan.pull.reset_mock()
        now.return_value = datetime(2026, 1, 6, 7, 59)
        client = self.restart(client)
        client.tick()  # No catch-up from yesterday.
        self.lan.pull.assert_not_called()
        for day in (6, 7):
            now.return_value = datetime(2026, 1, day, 16, 30)
            if day == 7:
                client = self.restart(client)
            client.tick()  # First day the PC wakes, second day PharmaDesk starts late.
            client.tick()
            client = self.restart(client)
            client.tick()
            self.lan.pull.assert_called_once()
            self.assertEqual(json.loads(client.config.read_bytes())["last_check"], f"2026-01-{day:02d}T15")
            self.lan.pull.reset_mock()

    @patch("catalog_sync._local_now")
    def test_failed_check_waits_for_next_slot_unless_requested(self, now):
        host = self.publish()
        client = self.receive(host)
        now.return_value = datetime(2026, 1, 5, 7, 59)
        client.tick()
        self.lan.pull.reset_mock()
        self.edit(host)
        host.tick()
        now.return_value = datetime(2026, 1, 5, 8, 0, 59)
        with patch.object(self.lan, "pull", side_effect=OSError("offline")) as offline:
            client.tick()
            self.assertEqual(client.status()["tone"], "waiting")
            client = self.restart(client)
            client.tick()
            offline.assert_called_once()
        for hour, minute in [(8, 1), (14, 59)]:
            now.return_value = datetime(2026, 1, 5, hour, minute)
            client = self.restart(client)
            client.tick()
            self.lan.pull.assert_not_called()
        self.sync_now(client)
        self.assertEqual(client.status()["applied"], 1)
        client.tick()
        self.lan.pull.assert_called_once()
        now.return_value = datetime(2026, 1, 5, 15)
        client.tick()
        self.assertEqual(self.lan.pull.call_count, 2)

    @patch("catalog_sync._local_now")
    def test_busy_or_locked_template_retries_only_local_write(self, now):
        host = self.publish()
        client = self.receive(host)
        now.return_value = datetime(2026, 1, 5, 7, 59)
        client.tick()
        self.lan.pull.reset_mock()
        self.edit(host)
        host.tick()
        client.apply = Mock(wraps=apply_catalog_edits, side_effect=[None, PermissionError(), DEFAULT])
        for minute, tone in [(0, "waiting"), (1, "error"), (2, "ok")]:
            now.return_value = datetime(2026, 1, 5, 8, minute)
            client.wake()
            client.tick()
            self.assertEqual(client.status()["tone"], tone)
            self.lan.pull.assert_called_once()
        self.assertEqual(client.status()["applied"], 1)
        self.assertEqual(export_catalog(client.template)[1]["001"]["group"], "Nhóm mới")
        client.tick()
        self.assertEqual(client.apply.call_count, 3)

    @patch("catalog_sync._local_now")
    def test_discard_deferred_edits_after_local_change_or_disconnect(self, now):
        now.return_value = datetime(2026, 1, 5, 15)
        host = self.publish()
        self.edit(host)
        host.tick()
        for label in ("local", "disconnect"):
            client = self.receive(host, label)
            self.lan.pull.reset_mock()
            with patch.object(client, "apply", return_value=None):
                client.tick()  # Pairing coincides with the afternoon check.
            if label == "local":
                self.edit(client, group="Đã sửa tại máy")
            else:
                client.configure("off")
            before = client.template.read_bytes()
            client.tick()
            client.tick()
            self.lan.pull.assert_called_once()
            self.assertIsNone(client._pending)
            self.assertEqual(client.template.read_bytes(), before)
            self.assertEqual(client.status()["applied"], 0)

    def test_publish_only_settings_to_two_receivers_and_reuse_etag(self):
        host = self.publish()
        first, second = self.receive(host, "one"), self.receive(host, "two")
        self.edit(first, "002", "Tên trên máy 1", "Chung", None)
        self.edit(host)
        self.edit(host, "002", "Gốc B 1 g", "Nhóm B", None)
        original = host.template.read_bytes()
        host.tick()
        digest, data, _ = self.listener.snapshot()
        self.assertEqual(digest, hashlib.sha256(data).hexdigest())
        doc = json.loads(data)
        self.assertEqual(set(doc), {"schema", "settings", "skipped", "unassigned"})
        settings = {entry["code"]: entry for entry in doc["settings"]}
        self.assertEqual(set(settings["001"]), {"code", "identity", "name", "name_runs", "group"})
        self.assertEqual(settings["001"]["name_runs"], RUNS)
        self.assertEqual(settings["002"]["name"], "Gốc B 1 g")
        for private in ("Phiếu riêng", "Ghi chú riêng", "Gốc A", "10 mg", "Viên", self.listener.token):
            self.assertNotIn(private, data.decode())
        for client in (first, second):
            before = client.template.read_bytes()
            client.apply = Mock(wraps=apply_catalog_edits)
            self.sync_now(client)
            self.assertEqual(client.status()["applied"], 2)
            self.assertNotIn(self.listener.token, json.dumps(client.status()))
            revision, items = export_catalog(client.template)
            self.assertEqual(items["001"]["name_runs"], tuple(map(tuple, RUNS)))
            self.assertEqual(items["001"]["group"], "Nhóm mới")
            self.assertEqual(items["002"]["group"], "Nhóm B")
            self.assertEqual(items["002"]["name"], "Gốc B 1 g")
            for _ in range(2):
                self.sync_now(client)
                self.assertEqual(self.lan.pull.call_args.args[1], digest)
            client.apply.assert_called_once()
            self.assertEqual(export_catalog(client.template)[0], revision)
            self.assertEqual(client.template.with_suffix(".xlsx.bak").read_bytes(), before)
        self.assertEqual(host.template.read_bytes(), original)

    def test_add_missing_and_sync_every_code_despite_different_or_duplicate_sources(self):
        extra = [(str(i), "Test", "20 mg", "Viên") for i in range(3, 9)]
        host = self.publish(ROWS + extra + [("7", "Test", "30 mg", "Viên")])
        local = [("4", "Autre", "20 mg", "Viên"), ("5", "Test", "10 mg", "Viên"),
                 ("6", "Test", "20 mg", "Lọ"), *extra[4:], ("8", "Test", "30 mg", "Viên")]
        client = self.receive(host, rows=ROWS + local)
        for code in ["001", *[row[0] for row in extra]]:
            self.edit(host, code)
        host.tick()
        self.assertEqual(host.status()["skipped"], [])
        self.sync_now(client)
        self.assertEqual(client.status()["skipped_count"], 0)
        self.assertEqual(client.status()["applied"], 7)
        _, items = export_catalog(client.template)
        self.assertEqual(items["3"]["strength"], "20 mg")
        for code, *_ in extra:
            self.assertEqual(items[code]["name_runs"], tuple(map(tuple, RUNS)))
            self.assertEqual(items[code]["group"], "Nhóm mới")
        self.assertEqual(items["4"]["source_name"], "Autre")
        self.assertEqual(items["5"]["strength"], "10 mg")
        self.assertEqual(items["6"]["unit"], "Lọ")
        self.assertFalse(items["8"]["names_differ"])
        # The local template changed, so the host must be queried without a stale ETag.
        self.write_template(client.template, ROWS + extra)
        self.sync_now(client)
        self.assertEqual(self.lan.pull.call_args.args[1], "")
        self.assertEqual(client.status()["skipped"], [])
        self.assertEqual(export_catalog(client.template)[1]["3"]["name"], "Tên mới")

    def test_unassigned_group_resets_to_publisher_default_with_or_without_a_name_override(self):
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
        self.assertEqual([row["group"] for row in entries], ["Khác", "Khác"])
        self.sync_now(client)
        _, items = export_catalog(client.template)
        self.assertEqual(items["001"]["name_runs"], tuple(map(tuple, RUNS)))
        self.assertEqual([items[code]["group"] for code in ("001", "002")], ["Khác", "Khác"])
        self.edit(host, group="Khác")
        host.tick()
        self.sync_now(client)
        self.assertEqual(export_catalog(client.template)[1]["001"]["group"], "Khác")

    def test_sync_generated_names_long_excel_values_and_codes_without_a_source(self):
        long_name = "Tên dài " + "X" * 300
        extra = [("003", long_name, "2 mg", "Viên"), ("004", "", "", ""),
                 ("005", "", "", ""), ("006", "Tên máy chủ", "10 mg", "Chai"), ("007", "", "", "")]
        host = self.publish(ROWS + extra)
        self.edit(host, "004")
        host.tick()
        client = self.receive(host, rows=ROWS + [("006", "Tên máy nhận", "20 mg", "Lọ"),
                                                 ("007", "Tên tại chỗ", "", "")])
        self.edit(client, "007", "Giữ tên này", "Nhóm cũ", None)
        self.sync_now(client)
        self.assertEqual(client.status()["applied"], 5)
        self.assertEqual(client.status()["skipped_count"], 0)
        revision, items = export_catalog(client.template)
        self.assertEqual(items["003"]["name"], long_name + " 2 mg")
        self.assertEqual(items["004"]["name_runs"], tuple(map(tuple, RUNS)))
        self.assertEqual(items["005"]["group"], "Chung")
        self.assertEqual(items["006"]["name"], "Tên máy chủ 10 mg")
        self.assertEqual(items["006"]["strength"], "20 mg")
        self.assertEqual(items["007"]["name"], "Giữ tên này")
        self.assertEqual(items["007"]["group"], "Chung")
        # Even a full refresh after restart must not rewrite matching records.
        self.sync_now(self.restart(client))
        self.assertEqual(export_catalog(client.template)[0], revision)

    def test_long_unicode_codes_fit_in_row_requests(self):
        codes = ["Đ" * 32760 + str(i) for i in range(12)]
        batches = list(catalog_sync._code_batches(codes, 256))
        self.assertEqual([code for batch in batches for code in batch], codes)
        for batch in batches:
            self.assertLessEqual(len(json.dumps(batch, ensure_ascii=False).encode()), 512 * 1024)

    def test_retry_offline_busy_and_locked_workbook_without_acknowledging_new_revision(self):
        host = self.publish()
        client = self.receive(host)
        self.sync_now(client)
        previous = self.listener.snapshot()[0]
        before = client.template.read_bytes()
        self.edit(host)
        host.tick()
        client.apply = Mock(wraps=apply_catalog_edits, side_effect=[None, PermissionError(), DEFAULT])
        with patch.object(self.lan, "pull", side_effect=OSError("offline")):
            self.sync_now(client)
            self.assertEqual(client.status()["tone"], "waiting")
            client.apply.assert_not_called()
        for expected in ("waiting", "error"):
            self.sync_now(client)
            self.assertEqual(client.status()["tone"], expected)
            self.assertEqual(self.lan.pull.call_args.args[1], previous)
            self.assertEqual(client.template.read_bytes(), before)
            self.assertFalse(client.template.with_suffix(".xlsx.bak").exists())
        self.sync_now(client)
        self.assertEqual(client.status()["applied"], 1)
        self.assertEqual(client.template.with_suffix(".xlsx.bak").read_bytes(), before)

    def test_malformed_batch_never_applies_a_valid_prefix(self):
        host = self.publish()
        client = self.receive(host)
        self.edit(host)
        host.tick()
        _, data, _ = self.listener.snapshot()
        before = client.template.read_bytes()
        doc = json.loads(data)
        first, second = doc["settings"]
        malformed = [b"{", b"[]", json.dumps(dict(doc, schema=2)).encode()]
        for invalid in [first, {"code": "002"}, dict(second, group=""),
                        dict(second, name="x", name_runs=[["y", True]])]:
            malformed.append(json.dumps(dict(doc, settings=[first, invalid])).encode())
        for packet in malformed:
            with self.subTest(packet=packet), patch.object(self.lan, "pull", return_value=packet):
                self.sync_now(client)
                self.assertEqual(client.status()["tone"], "error")
                self.assertEqual(client.template.read_bytes(), before)
                self.assertFalse(client.template.with_suffix(".xlsx.bak").exists())
        self.sync_now(client)
        self.assertEqual(client.status()["applied"], 1)

    def test_add_from_master_and_review_then_catch_up_without_deleting_local_codes(self):
        host = self.publish()
        clients = [self.receive(host, str(i), ROWS + [("LOCAL", "Riêng", "", "Viên")]) for i in range(2)]
        for client in clients:
            self.sync_now(client)
        add_catalog_drug(host.template, export_catalog(host.template)[0], "0007", "Tên gốc", "10 mg",
                         "Chai", "Dung dịch", "Tùy chỉnh")
        self.edit(host, code="0007")
        # The existing slip-review path adds raw names and no separate strength.
        save_catalog(host.template, export_catalog(host.template)[0],
                     [("008", "Tên từ phiếu", "Khoa", "Ống"), ("009", "Chưa chia nhóm", "", "")])
        host.tick()
        with patch.object(self.lan, "pull", side_effect=OSError("offline")):
            self.sync_now(clients[1])
        self.assertNotIn("0007", export_catalog(clients[1].template)[1])
        for client in clients:
            before = client.template.read_bytes()
            self.lan.pull.reset_mock()
            self.sync_now(client)
            self.assertEqual([c.kwargs["codes"] for c in self.lan.pull.call_args_list if c.kwargs],
                             [["0007", "008"], ["009"]])
            self.assertEqual(client.status()["applied"], 3)
            self.assertEqual(client.template.with_suffix(".xlsx.bak").read_bytes(), before)
            revision, items = export_catalog(client.template)
            self.assertEqual(items["0007"]["name_runs"], tuple(map(tuple, RUNS)))
            self.assertEqual([items["0007"][k] for k in ("source_name", "strength", "unit", "group")],
                             ["Tên gốc", "10 mg", "Chai", "Nhóm mới"])
            self.assertEqual(items["008"]["unit"], "Ống")
            self.assertEqual(items["009"]["group"], "Khác")
            self.assertIn("LOCAL", items)
            self.sync_now(client)
            self.assertEqual(revision, export_catalog(client.template)[0])
        self.edit(host, code="0007", group="Nhóm sau")
        host.tick()
        for client in clients:
            self.sync_now(client)
            self.assertEqual(export_catalog(client.template)[1]["0007"]["group"], "Nhóm sau")
        self.write_template(host.template, ROWS)
        host.tick()
        for client in clients:
            self.sync_now(client)
            self.assertIn("0007", export_catalog(client.template)[1])

    def test_details_incomplete_changed_or_wrong_identity_never_commit_mixed_batch(self):
        host = self.publish(ROWS + [("03", "Thuốc 3", "", "Viên")])
        self.edit(host)
        host.tick()
        client = self.receive(host)
        before = client.template.read_bytes()
        data = host._snapshot[1]
        for bad in [b"{}", b"[]", ValueError("changed"), OSError("offline"),
                    json.dumps({"03": dict(source_name="Other", strength="", unit="Viên")}).encode()]:
            with self.subTest(bad=bad), patch.object(self.lan, "pull", side_effect=[data, bad]):
                self.sync_now(client)
                self.assertIn(client.status()["tone"], ("waiting", "error"))
                self.assertEqual(client.template.read_bytes(), before)
                self.assertFalse(client.template.with_suffix(".xlsx.bak").exists())
        self.sync_now(client)
        self.assertEqual(client.status()["applied"], 2)
        self.assertEqual(client.template.with_suffix(".xlsx.bak").read_bytes(), before)

    def test_old_publisher_works_but_cannot_supply_unknown_codes(self):
        host = self.publish(ROWS + [("NEW", "New", "8 mg", "Vial")])
        self.edit(host)
        host.tick()
        client = self.receive(host)
        data = json.loads(host._snapshot[1])
        del data["unassigned"]
        with patch.object(self.lan, "pull", return_value=json.dumps(data).encode()) as get:
            self.sync_now(client)
            get.assert_called_once()
        self.assertEqual(client.status()["skipped"], ["NEW"])
        self.assertEqual(export_catalog(client.template)[1]["001"]["name"], "Tên mới")
        self.sync_now(client)
        self.assertIn("NEW", export_catalog(client.template)[1])

    def test_restart_recovers_pairing_and_disabled_or_broken_settings_stay_off(self):
        def restored(machine):
            sync = self.restart(machine)
            self.sync_now(sync)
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
