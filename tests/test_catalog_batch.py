"""Exercise catalog sync with synthetic workbooks, including ambiguous codes."""
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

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
        self.assertFalse(self.items["001"]["names_differ"])
        self.assertFalse(self.items["001"]["groups_differ"])
        self.assertTrue(self.items["004"]["ambiguous"])
        self.assertTrue(self.items["004"]["names_differ"])
        self.assertEqual(self.items["004"]["strength"], "20 mg")
        self.items["001"]["name"] = "Sửa ngoài"
        self.assertNotEqual(store.export_catalog(self.path)[1]["001"]["name"], "Sửa ngoài")
        found = store.search_catalog(self.path)["items"]
        self.assertEqual(len(found), 50)
        self.assertNotIn("ambiguous", found[0])
        self.assertNotIn("override", found[0])
        self.assertNotIn("names_differ", found[0])
        self.assertNotIn("groups_differ", found[0])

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

    def test_sync_reconciles_all_rows_even_when_last_matches(self):
        book = load_workbook(self.path)
        sheet = book["Sheet2"]
        # 001 differs only by bold. 004 has different identities and one blank group.
        sheet["C2"].font = Font(bold=True)
        sheet["C6"], sheet["I6"], sheet["O7"] = "Tên riêng", "Ống", None
        book.save(self.path)
        book.close()
        revision, items = store.export_catalog(self.path)
        self.assertTrue(items["001"]["names_differ"])
        self.assertTrue(items["004"]["groups_differ"])
        self.assertEqual(items["004"]["group"], "Khác")
        edits = [dict(code=code, name=items[code]["name"], group=items[code]["group"],
                      name_runs=[list(run) for run in items[code]["name_runs"]])
                 for code in ("001", "004")]
        edits.append(dict(code="003", group="Khác"))
        result = store.apply_catalog_edits(self.path, revision, edits)
        self.assertEqual(result["count"], 2)
        new_revision, updated = store.export_catalog(self.path)
        self.assertTrue(updated["004"]["ambiguous"])
        book = load_workbook(self.path, rich_text=True)
        try:
            sheet = book["Sheet2"]
            for row, code in [(2, "001"), (3, "001"), (6, "004"), (7, "004")]:
                self.assertEqual(store.display_name_runs(sheet.cell(row, 17).value), items[code]["name_runs"])
                self.assertFalse(updated[code]["names_differ"])
                self.assertFalse(updated[code]["groups_differ"])
            self.assertTrue(sheet["C2"].font.bold)
            self.assertIsNone(sheet["O5"].value)
            self.assertEqual([sheet.cell(6, col).value for col in (3, 6, 9, 15, 16)],
                             ["Tên riêng", "10 mg", "Ống", "Khác", "Ghi chú riêng"])
            self.assertEqual([sheet.cell(7, col).value for col in (3, 6, 9, 15)],
                             ["Thuốc 004", "20 mg", "Viên", "Khác"])
        finally:
            book.close()
        self.assertEqual(store.apply_catalog_edits(self.path, new_revision, edits),
                         dict(count=0, changed=False, revision=new_revision))

    def test_invalid_or_missing_entry_rejects_entire_batch(self):
        first = dict(code="002", group="Đổi nhóm")
        for invalid in [first, dict(code="003"), dict(code="003", group=""), dict(code="003", name="x" * 32768),
                        dict(code="003", group="x" * 32768),
                        dict(code="003", name="A", name_runs=[["B", True]]), dict(code="003", name_runs=[]),
                        dict(code="003", group="Test", source_name="Đổi tên gốc")]:
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                store.apply_catalog_edits(self.path, self.revision, [first, invalid])
        with self.assertRaises(store.CatalogConflictError):
            store.apply_catalog_edits(self.path, self.revision, [first, dict(code="missing", group="X")])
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

    def test_mixed_insert_and_edit_expand_filters_and_preserve_rich_names(self):
        book = load_workbook(self.path)
        sheet = book["Sheet2"]
        sheet.auto_filter.ref = "B1:P67"
        sheet["C4"].font = Font(bold=True)
        book.save(self.path)
        book.close()
        before = self.path.read_bytes()
        revision, items = store.export_catalog(self.path)
        self.assertEqual(items["002"]["source_runs"], (("Thuốc 002", True),))
        source = {"source_name": "Thuốc mẫu", "strength": "10 mg", "unit": "Viên",
                  "source_runs": [["Thuốc ", False], ["mẫu", True]], "strength_runs": [["10 mg", True]]}
        new = dict(code="000018", new=source, name="Tên mới", name_runs=[["Tên ", True], ["mới", False]],
                   group="Nhóm mới")
        edits = [dict(code="001", group="Nhóm cũ"), new,
                 dict(code="000019", new=dict(source_name="=Thuốc thử", strength="", unit=""))]
        with patch.object(store, "_edit_workbook", wraps=store._edit_workbook) as writer:
            result = store.apply_catalog_edits(self.path, revision, edits)
            writer.assert_called_once()
        self.assertEqual(self.backup.read_bytes(), before)
        next_revision, updated = store.export_catalog(self.path)
        self.assertEqual(result, dict(revision=next_revision, count=3, changed=True))
        self.assertEqual(len(updated), len(items) + 2)
        self.assertEqual(updated["001"]["group"], "Nhóm cũ")
        self.assertEqual(updated["000018"]["name_runs"], (("Tên ", True), ("mới", False)))
        self.assertEqual(updated["000018"]["source_runs"], (("Thuốc ", False), ("mẫu", True)))
        self.assertEqual(updated["000018"]["strength_runs"], (("10 mg", True),))
        self.assertFalse(updated["000019"]["group_set"])
        self.assertFalse(updated["000019"]["override"])
        book = load_workbook(self.path, rich_text=True)
        try:
            sheet = book["Sheet2"]
            self.assertEqual(sheet.auto_filter.ref, "B1:P69")
            self.assertTrue(sheet["C4"].font.b)
            self.assertEqual([str(sheet.cell(68, col).value) for col in (2, 3, 6, 9, 15, 17)],
                             ["000018", "Thuốc mẫu", "10 mg", "Viên", "Nhóm mới", "Tên mới"])
            self.assertEqual(sheet["C69"].data_type, "s")
            self.assertEqual(sheet["C69"].value, "=Thuốc thử")
            self.assertEqual(book["In"]["A1"].value, "=1+1")
        finally:
            book.close()
        with ZipFile(io.BytesIO(before)) as old, ZipFile(self.path) as after:
            self.assertEqual([key for key in old.namelist() if old.read(key) != after.read(key)],
                             ["xl/worksheets/sheet2.xml", "xl/workbook.xml"])
            self.assertIn(b"$B$1:$P$69", after.read("xl/workbook.xml"))
            self.assertIn(b'dimension ref="B1:Q69"', after.read("xl/worksheets/sheet2.xml"))
        unchanged = self.path.read_bytes()
        with self.assertRaises(store.CatalogConflictError):
            store.apply_catalog_edits(self.path, next_revision, [new])
        self.assertEqual(self.path.read_bytes(), unchanged)
        self.assertEqual(self.backup.read_bytes(), before)

    def test_insert_source_limits_invalid_values_and_duplicate_codes(self):
        first = dict(code="001", group="Không được ghi")
        drug = dict(source_name="Thuốc mới", strength="2 mg", unit="Chai")
        for change in (None, {}, dict(drug, source_name=None), dict(drug, strength=3), dict(drug, unit=None),
                       dict(drug, quantity=5), dict(drug, source_runs=[["Khác", True]]),
                       dict(drug, source_name="x" * 32768), dict(drug, strength="\x00"),
                       dict(drug, strength_runs=[["2 mg", 1]])):
            with self.subTest(change=change), self.assertRaises(ValueError):
                store.apply_catalog_edits(self.path, self.revision, [first, dict(code="012", new=change)])
        for code in ("", "000 ", "a" * 32768, "\x01"):
            with self.assertRaises(ValueError):
                store.apply_catalog_edits(self.path, self.revision, [first, dict(code=code, new=drug)])
        entry = dict(code="0005", new=drug)
        with self.assertRaises(ValueError):
            store.apply_catalog_edits(self.path, self.revision, [entry, entry])
        with self.assertRaises(store.CatalogConflictError):
            store.apply_catalog_edits(self.path, self.revision, [entry, dict(code="001", new=drug)])
        self.assertFalse(self.backup.exists())
        self.assertEqual(self.path.read_bytes(), self.original)
        long_name = "X" * 32767
        store.apply_catalog_edits(self.path, self.revision, [dict(code="0005", new=dict(drug, source_name=long_name))])
        self.assertEqual(store.export_catalog(self.path)[1]["0005"]["source_name"], long_name)

    def test_sync_accepts_excel_cell_limits_and_blank_source_without_relaxing_editor(self):
        for code, source, group, name in [("0008", "", "Nhóm", "Mới"), ("a" * 256, "A", "Nhóm", ""),
                                          ("0008", "A", "X" * 256, ""), ("0008", "A", "Nhóm", "X" * 256)]:
            with self.assertRaises(ValueError):
                store.add_catalog_drug(self.path, self.revision, code, source, "", "", group, name)
        code, name, group = ("A" * 32767, "B" * 32767, "C" * 32767)
        edit = dict(code=code, name=name, group=group, new=dict(source_name="", strength="", unit=""))
        store.apply_catalog_edits(self.path, self.revision, [edit])
        item = store.export_catalog(self.path)[1][code]
        self.assertEqual((item["name"], item["group"], item["source_name"]), (name, group, ""))

    def test_local_add_defaults_and_duplicate_conflict(self):
        result = store.add_catalog_drug(self.path, self.revision, "0008", "Thuốc A", "10 mg", "Viên", "Mới")
        self.assertTrue(result["changed"])
        self.assertEqual(result["item"]["name"], "Thuốc A 10 mg")
        self.assertEqual(self.backup.read_bytes(), self.original)
        next_revision = result["revision"]
        with self.assertRaisesRegex(store.CatalogConflictError, "đã có"):
            store.add_catalog_drug(self.path, next_revision, "0008", "B", "", "Lọ", "Khác")
        with self.assertRaises(store.CatalogConflictError):
            store.add_catalog_drug(self.path, self.revision, "0009", "B", "", "Lọ", "Khác")
        result = store.add_catalog_drug(self.path, next_revision, "0009", "B", "", "Lọ", "Khác", "Tên khác")
        self.assertEqual(result["item"]["name"], "Tên khác")
        self.assertEqual(result["item"]["source_name"], "B")
        self.assertNotIn("0009", store.export_catalog(self.backup)[1])
