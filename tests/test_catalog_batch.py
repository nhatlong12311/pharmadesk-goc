"""Exercise catalog sync with synthetic workbooks, including ambiguous codes."""
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

import catalog_store as store


class CatalogBatchTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "Mau tong.xlsx"
        self.backup = self.path.with_suffix(".xlsx.bak")
        book = Workbook()
        book.active.title = "In"
        book.active["A1"] = "=1+1"
        sheet = book.create_sheet("Sheet2")
        for i, label in [(2, "Mã"), (3, "Tên gốc"), (6, "Hàm lượng"), (9, "ĐVT"),
                         (15, "Nhóm"), (16, "Ghi chú")]:
            sheet.cell(1, i, label)
        for row, code in enumerate(["001", "001", "002", "003", "004", "004"] +
                                   [str(i) for i in range(100, 160)], 2):
            sheet.cell(row, 2, code)
            sheet.cell(row, 3, "Thuốc " + code)
            sheet.cell(row, 6, "10 mg" if row != 7 else "20 mg")
            sheet.cell(row, 9, "Viên")
            if code != "003":
                sheet.cell(row, 15, "Gốc")
            sheet.cell(row, 16, "Ghi chú riêng")
        book.save(self.path)
        book.close()
        self.original = self.path.read_bytes()
        self.revision, self.items = store.export_catalog(self.path)

    def test_export_all_codes_copies_and_flags_stay_out_of_search(self):
        self.assertEqual(len(self.items), 64)
        self.assertFalse(self.items["001"]["ambiguous"])
        self.assertFalse(self.items["001"]["override"])
        self.assertTrue(self.items["004"]["ambiguous"])
        self.assertEqual(self.items["004"]["strength"], "20 mg")
        self.items["001"]["name"] = "Sửa ngoài"
        self.assertNotEqual(store.export_catalog(self.path)[1]["001"]["name"], "Sửa ngoài")
        found = store.search_catalog(self.path)["items"]
        self.assertEqual(len(found), 50)
        self.assertNotIn("ambiguous", found[0])
        self.assertNotIn("override", found[0])

    def test_single_atomic_batch_preserves_identity_styles_and_unselected_fields(self):
        runs = [["Tên ", False], ["đã chọn", True]]
        edits = [
            dict(code="001", name="Tên đã chọn", name_runs=runs, group="Loại A"),
            dict(code="002", group="Loại B"),
            dict(code="003", name="=Tên nguyên văn"),
            dict(code="159", group="Gốc"),
        ]
        with patch.object(store, "_edit_workbook", wraps=store._edit_workbook) as write:
            saved = store.apply_catalog_edits(self.path, self.revision, edits)
            write.assert_called_once()
        revision, items = store.export_catalog(self.path)
        self.assertNotEqual(revision, self.revision)
        self.assertEqual(saved, dict(revision=revision, changed=True, count=3))
        self.assertTrue(items["001"]["override"])
        self.assertFalse(items["002"]["override"])
        self.assertEqual(items["003"]["name"], "=Tên nguyên văn")
        with ZipFile(io.BytesIO(self.original)) as before, ZipFile(self.path) as after:
            self.assertEqual(before.namelist(), after.namelist())
            self.assertEqual([key for key in before.namelist() if before.read(key) != after.read(key)],
                             ["xl/worksheets/sheet2.xml"])
        book = load_workbook(self.path, rich_text=True)
        try:
            sheet = book["Sheet2"]
            self.assertEqual(store.catalog_name_column(sheet), 17)
            for row in (2, 3):
                self.assertEqual([sheet.cell(row, i).value for i in (2, 3, 6, 9, 15, 16)],
                                 ["001", "Thuốc 001", "10 mg", "Viên", "Loại A", "Ghi chú riêng"])
                self.assertEqual(store.display_name_runs(sheet.cell(row, 17).value), tuple(map(tuple, runs)))
            self.assertIsNone(sheet["Q4"].value)
            self.assertEqual(sheet["O4"].value, "Loại B")
            self.assertIsNone(sheet["O5"].value)
            self.assertEqual(sheet["Q5"].data_type, "s")
        finally:
            book.close()
        self.assertEqual(store.apply_catalog_edits(self.path, revision, edits),
                         dict(revision=revision, changed=False, count=0))
        self.assertEqual(self.backup.read_bytes(), self.original)

    def test_format_only_and_group_only_round_trip(self):
        name = self.items["002"]["name"]
        runs = [[name, True]]
        change = store.apply_catalog_edits(self.path, self.revision, [dict(code="002", name=name, name_runs=runs)])
        self.assertTrue(change["changed"])
        store.apply_catalog_edits(self.path, change["revision"], [dict(code="002", group="Mới")])
        _, items = store.export_catalog(self.path)
        self.assertEqual(items["002"]["name_runs"], ((name, True),))
        self.assertEqual(items["002"]["group"], "Mới")

    def test_invalid_or_ambiguous_entry_rejects_entire_batch(self):
        first = dict(code="002", group="Đổi nhóm")
        for invalid in [first, dict(code="003"), dict(code="003", group=""), dict(code="003", name="x" * 256),
                        dict(code="003", name="A", name_runs=[["B", True]]), dict(code="003", name_runs=[]),
                        dict(code="003", group="Test", source_name="Đổi tên gốc")]:
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                store.apply_catalog_edits(self.path, self.revision, [first, invalid])
        for code in ("004", "missing"):
            with self.subTest(code=code), self.assertRaises(store.CatalogConflictError):
                store.apply_catalog_edits(self.path, self.revision, [first, dict(code=code, group="X")])
        self.assertEqual(self.path.read_bytes(), self.original)
        self.assertFalse(self.backup.exists())

    def test_stale_or_concurrently_replaced_workbook_is_never_overwritten(self):
        edits = [dict(code="001", group="Mới")]
        with self.assertRaises(store.CatalogConflictError):
            store.apply_catalog_edits(self.path, "old", edits)
        write = store._edit_workbook

        def replace_during_write(*args):
            write(*args)
            self.path.write_bytes(b"independent replacement")

        with patch.object(store, "_edit_workbook", replace_during_write), self.assertRaises(store.CatalogConflictError):
            store.apply_catalog_edits(self.path, self.revision, edits)
        self.assertEqual(self.path.read_bytes(), b"independent replacement")
        self.assertFalse(self.backup.exists())
