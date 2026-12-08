"""Search-index regressions using disposable catalogs, without timing thresholds."""
import hashlib
import io
import os
from pathlib import Path
import tempfile
import unittest
from zipfile import ZIP_STORED, ZipFile

from openpyxl import Workbook

from catalog_store import CatalogConflictError, search_catalog, update_catalog_drug


class CatalogSearchTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="pharmadesk_catalog_search_")
        self.addCleanup(temporary.cleanup)
        self.path = Path(temporary.name) / "catalog.xlsx"

    def write_catalog(self, rows):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Sheet2"
        for column, title in ((2, "Mã"), (3, "Tên"), (9, "Đơn vị"), (15, "Nhóm")):
            sheet.cell(1, column, title)
        for number, (code, name, group) in enumerate(rows, 2):
            for column, value in ((2, code), (3, name), (9, "Viên"), (15, group)):
                sheet.cell(number, column, value)
        workbook.save(self.path)
        workbook.close()

    def test_search_preserves_ranking_accents_and_duplicate_selection(self):
        self.write_catalog([
            ("AA01", "Thuốc đầu", "1.1"),
            ("áA01", "Thuốc có dấu", "1.1"),
            ("aa01", "Thuốc chữ thường", "1.1"),
            ("AA01X", "Thuốc tiền tố", "1.1"),
            ("XAA01", "Thuốc chứa mã", "1.1"),
            ("000123", "Dung dịch AA01", "1.1"),
            ("NS001", "Tên cũ không còn dùng", "Nhóm cũ"),
            ("NS001", "Nước muối sinh lý", "Nhóm mới"),
        ])
        for query in ("aa01", "  AA01  "):
            with self.subTest(query=query):
                result = search_catalog(self.path, query)
                self.assertEqual([item["code"] for item in result["items"]],
                                 ["AA01", "aa01", "áA01", "AA01X", "000123", "XAA01"])
                self.assertEqual(result["matched"], 6)
                self.assertEqual(result["total"], 7)
        duplicate = search_catalog(self.path, "NUOC MUOI")
        self.assertEqual(len(duplicate["items"]), 1)
        self.assertEqual(duplicate["items"][0]["code"], "NS001")
        self.assertEqual(duplicate["items"][0]["name"], "Nước muối sinh lý")
        self.assertEqual(duplicate["items"][0]["group"], "Nhóm mới")
        self.assertEqual(search_catalog(self.path, "ten cu")["matched"], 0)
        self.assertEqual(search_catalog(self.path, "000123")["items"][0]["code"], "000123")
        self.assertEqual(search_catalog(self.path, "thuoc co dau")["items"][0]["code"], "áA01")

    def test_limit_counts_and_returned_items_do_not_mutate_cached_search(self):
        self.write_catalog([(f"{number:06}", f"Thuốc {number}", "Nhóm thử")
                            for number in range(65)])
        expected = search_catalog(self.path)
        self.assertEqual(expected["matched"], 65)
        self.assertEqual(expected["total"], 65)
        self.assertEqual(expected["limit"], 50)
        self.assertEqual([item["code"] for item in expected["items"]],
                         [f"{number:06}" for number in range(50)])
        for query in (" ", "!!!", "THUỐC"):
            with self.subTest(query=query):
                self.assertEqual(search_catalog(self.path, query), expected)
        returned = search_catalog(self.path)
        returned["items"][0]["name"] = "Không được lưu vào danh mục"
        returned["items"].clear()
        returned["groups"].append("Nhóm không được lưu")
        self.assertEqual(search_catalog(self.path), expected)
        self.assertEqual(search_catalog(self.path, "khong duoc luu")["matched"], 0)

    def rewrite_stored_name(self, before, after):
        """Keep ZIP entry lengths equal so size/mtime cannot identify this edit."""
        output = io.BytesIO()
        with ZipFile(io.BytesIO(self.path.read_bytes())) as source, ZipFile(output, "w") as target:
            for entry in source.infolist():
                content = source.read(entry)
                if entry.filename == "xl/worksheets/sheet1.xml":
                    self.assertIn(before, content)
                    content = content.replace(before, after)
                entry.compress_type = ZIP_STORED
                target.writestr(entry, content)
        self.path.write_bytes(output.getvalue())

    def test_external_edit_with_same_size_and_timestamp_refreshes_search_and_revision(self):
        self.write_catalog([("000123", "Alpha 10mg", "1.1")])
        self.rewrite_stored_name(b"Alpha", b"Alpha")
        original = search_catalog(self.path, "Alpha")
        original_stat = self.path.stat()
        self.rewrite_stored_name(b"Alpha", b"Bravo")
        os.utime(self.path, ns=(original_stat.st_atime_ns, original_stat.st_mtime_ns))
        self.assertEqual(self.path.stat().st_size, original_stat.st_size)
        self.assertEqual(self.path.stat().st_mtime_ns, original_stat.st_mtime_ns)
        changed_bytes = self.path.read_bytes()
        updated = search_catalog(self.path, "Bravo")
        self.assertEqual(updated["matched"], 1)
        self.assertEqual(updated["items"][0]["name"], "Bravo 10mg")
        self.assertEqual(updated["revision"], hashlib.sha256(changed_bytes).hexdigest())
        self.assertNotEqual(updated["revision"], original["revision"])
        self.assertEqual(search_catalog(self.path, "Alpha")["matched"], 0)
        with self.assertRaises(CatalogConflictError):
            update_catalog_drug(self.path, original["revision"], "000123", "Ghi đè cũ", "1.1")
        self.assertEqual(self.path.read_bytes(), changed_bytes)
        self.assertFalse(self.path.with_suffix(".xlsx.bak").exists())


if __name__ == "__main__":
    unittest.main()
