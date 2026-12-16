"""Disposable output workbooks only. Never traverse the application's real files."""
from datetime import date, timedelta
from pathlib import Path
import os
import shutil
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

import merge_outputs as outputs


class DailyReports(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.folder = self.root / outputs.DIRECTORY
        clock = patch.object(outputs, "today", return_value=date(2028, 2, 29))
        self.today = clock.start()
        self.addCleanup(clock.stop)

    def publish(self, ward="Nội", save=Workbook.save):
        return outputs.publish(self.root, "khoa" if ward else "boi", [ward], Workbook(), save)

    def test_per_ward_sequence_survives_gaps_restart_and_resets_each_day(self):
        first = self.publish()
        second = self.publish()
        first.unlink()
        third = self.publish()
        self.assertEqual(third.name, "Phiếu lĩnh khoa Nội - 29-02-2028 (3).xlsx")
        self.assertEqual(outputs.latest(self.root), {"khoa": third})
        self.assertEqual(self.publish("Ngoại").name, "Phiếu lĩnh khoa Ngoại - 29-02-2028.xlsx")
        self.assertEqual(self.publish(None).name, "Bồi hoàn tủ trực - 29-02-2028.xlsx")
        self.assertEqual(outputs.expiry(second), date(2028, 3, 1))
        self.today.return_value += timedelta(days=1)
        self.assertEqual(outputs.latest(self.root), {})
        new = self.publish()
        self.assertEqual(new.name, "Phiếu lĩnh khoa Nội - 01-03-2028.xlsx")
        self.assertFalse(outputs.cleanup(self.root))
        self.assertEqual(list(self.folder.iterdir()), [new])

    def test_ward_is_one_excel_safe_component(self):
        path = self.publish(' ..\\Khoa:/ Nội *[Tổng hợp]?\n<>"|  ')
        self.assertEqual(path.parent, self.folder)
        self.assertEqual(path.name, "Phiếu lĩnh khoa Khoa Nội Tổng hợp - 29-02-2028.xlsx")
        self.assertLess(len(self.publish("Hô hấp " * 100).name), 125)

    def test_concurrent_destination_is_never_replaced_and_failure_leaves_no_partial(self):
        conflict = self.folder / "Phiếu lĩnh khoa Nội - 29-02-2028.xlsx"

        def concurrent_save(workbook, temp):
            if not conflict.exists():
                conflict.write_bytes(b"other workbook")
            workbook.save(temp)

        new = self.publish(save=concurrent_save)
        self.assertEqual(conflict.read_bytes(), b"other workbook")
        self.assertEqual(new.stem, conflict.stem + " (2)")
        self.assertEqual(list(outputs.managed_reports(self.root)), [new])

        def failed_save(workbook, temp):
            Path(temp).write_bytes(b"partial")
            raise OSError("disk full")

        with self.assertRaisesRegex(OSError, "disk full"):
            self.publish(save=failed_save)
        self.assertCountEqual(self.folder.iterdir(), [new, conflict])
        self.assertEqual(outputs.latest(self.root), {"khoa": new})

    def test_cleanup_requires_directory_name_and_workbook_marker(self):
        original = self.publish()
        copy = self.root / original.name
        shutil.copyfile(original, copy)
        replaced = self.publish("Tim mạch")
        Workbook().save(replaced)
        renamed = self.folder / "Phiếu lĩnh khoa Nhi - 28-02-2028.xlsx"
        shutil.copyfile(original, renamed)
        other = self.folder / "Bồi hoàn tủ trực - 01-01-2020.xlsx"
        other.write_bytes(b"not an Excel file")
        unrelated = [copy, replaced, renamed, other]
        for name in ("Mau tong.xlsx", "Tong_hop_phieu_linh_khoa.xlsx", "Phieu.rpt", "Tinh_toan.xlsx"):
            path = self.folder / name
            shutil.copyfile(original, path)
            unrelated.append(path)
        self.assertTrue(outputs.is_report_copy(copy))
        self.assertFalse(outputs.is_report_copy(replaced))
        self.assertEqual(list(outputs.managed_reports(self.root)), [original])
        self.assertFalse(outputs.cleanup(self.root))
        self.assertTrue(original.exists())
        self.today.return_value += timedelta(days=2)
        self.assertFalse(outputs.cleanup(self.root))
        self.assertFalse(original.exists())
        self.assertTrue(all(path.is_file() for path in unrelated))

    def test_download_suffixes_are_ignored_on_input_but_never_cleaned_as_originals(self):
        for counter in (1, 2):
            path = self.publish()
            copy = path.with_name(f"{path.stem} (1).xlsx")
            shutil.copyfile(path, copy)
            self.assertTrue(outputs.is_report_copy(copy))
        self.assertEqual(len(list(outputs.managed_reports(self.root))), 2)
        self.today.return_value += timedelta(days=1)
        self.assertFalse(outputs.cleanup(self.root))
        self.assertEqual(len(list(self.folder.iterdir())), 2)

    def test_midnight_during_save_uses_the_new_day(self):
        def save_at_midnight(workbook, temp):
            workbook.save(temp)
            self.today.return_value = date(2028, 3, 1)

        path = self.publish(save=save_at_midnight)
        self.assertEqual(path.name, "Phiếu lĩnh khoa Nội - 01-03-2028.xlsx")
        self.assertEqual(list(self.folder.iterdir()), [path])
        self.assertEqual(outputs.latest(self.root), {"khoa": path})

    def test_locked_report_retries_independently_of_other_cleanups(self):
        locked, other = self.publish(), self.publish(None)
        self.today.return_value += timedelta(days=1)
        unlink = Path.unlink

        def block(path, *args, **kwargs):
            if path == locked:
                raise PermissionError("open in Excel")
            return unlink(path, *args, **kwargs)

        with patch.object(Path, "unlink", block):
            self.assertTrue(outputs.cleanup(self.root))
            self.assertTrue(locked.exists())
            self.assertFalse(other.exists())
            self.assertEqual(outputs.latest(self.root), {})
        self.assertFalse(outputs.cleanup(self.root))
        self.assertFalse(locked.exists())

    def test_link_to_another_folder_is_never_used(self):
        target = self.publish()
        outside = self.root / "elsewhere"
        self.folder.rename(outside)
        try:
            self.folder.symlink_to(outside, target_is_directory=True)
        except OSError as exc:
            self.skipTest(str(exc))
        self.today.return_value += timedelta(days=1)
        self.assertTrue(outputs.cleanup(self.root))
        self.assertTrue((outside / target.name).exists())
        with self.assertRaises(ValueError):
            self.publish()

    def test_file_links_and_future_reports_are_not_deleted(self):
        future = self.publish()
        outside = self.root / future.name
        shutil.copyfile(future, outside)
        self.today.return_value -= timedelta(days=1)
        self.assertFalse(outputs.cleanup(self.root))
        self.assertTrue(future.is_file())
        self.assertEqual(outputs.latest(self.root), {})
        future.unlink()
        try:
            os.symlink(outside, future)
        except OSError as exc:
            self.skipTest(str(exc))
        self.today.return_value += timedelta(days=2)
        self.assertFalse(outputs.cleanup(self.root))
        self.assertTrue(future.is_symlink())
        self.assertTrue(outside.is_file())
