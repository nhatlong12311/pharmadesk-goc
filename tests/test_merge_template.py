"""Verify the cached template against Excel data, not clock thresholds."""
import io
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.reader.workbook import WorkbookParser

import Gop_va_sort_AZ as merge
from merge_template import ReportTemplate, read_template


class TemplateTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.source = self.root / "Excel_xuat"
        self.source.mkdir()
        self.path = self.root / "Mau tong.xlsx"
        self.output = self.root / "out.xlsx"
        merge._prepare_template.cache_clear()
        self.addCleanup(merge._prepare_template.cache_clear)

    def template(self, linked=False):
        book = Workbook()
        sheet = book.active
        sheet.title = "Sheet2"
        sheet.append(["", "Mã", "Tên"])
        sheet["B2"] = "AA01"
        sheet["C2"] = CellRichText(["Sample ", TextBlock(InlineFont(b=True), "ALPHA")])
        sheet["I2"], sheet["O2"] = "Viên", "Nhóm A"
        if linked:
            sheet["C2"].hyperlink = "https://example.org/drug"
        book.create_sheet("In").append(["Nhóm", "Mã", "Tên"])
        book.create_sheet("Pivot")
        book.create_sheet("Dulieu")
        groups = book.create_sheet("Phan nhom")
        groups["A1"], groups["A2"] = "Nhóm", "=Sheet2!O2"
        groups.auto_filter.ref = "A1:A2"
        book.save(self.path)

    def run_merge(self, ward, qty):
        book = Workbook()
        book.active.append(["Kho nhận: " + ward])
        book.active.append(["STT", "Mã", "Tên thuốc", "ĐVT", "Đơn giá", "Thành tiền"])
        book.active.append([1, "AA01", "Source", "Viên", qty, 12])
        book.save(self.source / "source.xlsx")
        _, rows = merge.write_merge_report({"root": self.root, "output": self.output}, lambda _: None)
        return rows[0]

    def test_new_batch_reuses_only_the_template_and_preserves_static_sheets(self):
        self.template()
        with patch.object(merge, "read_template", wraps=read_template) as full_read:
            first = self.run_merge("Nội", 9)
            first["name"].append(" changed")
            second = self.run_merge("Ngoại", 2)
            full_read.assert_called_once()
        self.assertEqual(str(second["name"]), "Sample ALPHA")
        self.assertEqual(second["qty"], 2)
        book = load_workbook(self.output, rich_text=True)
        try:
            self.assertIn("NGOẠI", book["In"]["A1"].value)
            self.assertNotIn("NỘI", book["In"]["A1"].value)
            self.assertEqual(book["In"]["D5"].value, 2)
            self.assertEqual(book["Pivot"]["E4"].value, 2)
            self.assertEqual(book["Dulieu"].max_row, 2)
            self.assertEqual(book["Phan nhom"]["A2"].value, "=Sheet2!O2")
            self.assertEqual(book["Phan nhom"].auto_filter.ref, "A1:A2")
            for cell in (book["Sheet2"]["C2"], book["In"]["C5"]):
                self.assertTrue(any(isinstance(run, TextBlock) and run.font.b and str(run) == "ALPHA"
                                    for run in cell.value))
        finally:
            book.close()

    def test_preload_is_optional_and_uses_the_current_template(self):
        # An unavailable template during conversion must not poison the cache.
        worker = merge.preload_merge_template(self.root)
        worker.join(timeout=10)
        self.assertFalse(worker.is_alive())
        self.assertEqual(merge._prepare_template.cache_info().currsize, 0)
        self.template()
        with patch.object(merge, "read_template", wraps=read_template) as full_read:
            worker = merge.preload_merge_template(self.root)
            worker.join(timeout=10)
            self.assertFalse(worker.is_alive())
            self.assertEqual(self.run_merge("Nội", 3)["qty"], 3)
            full_read.assert_called_once()

    def test_edit_with_same_size_and_timestamp_rebuilds_catalog_and_sheet(self):
        self.template()
        original = self.path.read_bytes()

        def replace_name(name):
            with ZipFile(io.BytesIO(original)) as source, ZipFile(self.path, "w") as target:
                for path in source.namelist():
                    target.writestr(path, source.read(path).replace(b"ALPHA", name))
            os.utime(self.path, (1700000000, 1700000000))
            return self.path.stat().st_size, self.path.stat().st_mtime_ns

        old_stat = replace_name(b"ALPHA")
        self.assertEqual(str(self.run_merge("Nội", 3)["name"]), "Sample ALPHA")
        self.assertEqual(replace_name(b"BRAVO"), old_stat)
        self.assertEqual(str(self.run_merge("Nội", 4)["name"]), "Sample BRAVO")
        book = load_workbook(self.output)
        try:
            self.assertEqual(book["Sheet2"]["C2"].value, "Sample BRAVO")
        finally:
            book.close()

    def test_sheet_relationships_survive_and_failed_save_does_not_publish(self):
        self.template(linked=True)
        self.run_merge("Nội", 1)
        book = load_workbook(self.output)
        try:
            self.assertEqual(book["Sheet2"]["C2"].hyperlink.target, "https://example.org/drug")
        finally:
            book.close()
        previous = self.output.read_bytes()
        with patch.object(ReportTemplate, "save", side_effect=OSError("disk full")):
            with self.assertRaises(OSError):
                self.run_merge("Nội", 2)
        self.assertEqual(self.output.read_bytes(), previous)
        self.assertFalse(list(self.root.glob("pharmadesk-merge-*")))
        self.assertEqual(self.run_merge("Nội", 3)["qty"], 3)

    def test_shipped_pivot_is_parsed_once_and_round_trips(self):
        data = (Path(__file__).resolve().parents[1] / "Mau tong.xlsx").read_bytes()
        original = WorkbookParser.pivot_caches.fget
        calls = []

        def counted(parser):
            calls.append(1)
            return original(parser)

        with patch.object(WorkbookParser, "pivot_caches", property(counted)):
            wb = read_template(data)
        self.assertEqual(len(calls), 1)
        layout = ReportTemplate(wb)
        report = layout.open()
        layout.save(report, self.output)
        output = load_workbook(self.output, rich_text=True)
        try:
            self.assertEqual(wb.sheetnames, output.sheetnames)
            self.assertEqual(output["Pivot"]._pivots[0].cache.records.count,
                             wb["Pivot"]._pivots[0].cache.records.count)
            for name in ("Sheet2", "Phan nhom"):
                before, after = wb[name], output[name]
                self.assertEqual(before.merged_cells, after.merged_cells)
                self.assertEqual(before.max_row, after.max_row)
                self.assertEqual(before.max_column, after.max_column)
                for coord, cell in before._cells.items():
                    restored = after.cell(*coord)
                    self.assertEqual(str(cell.value), str(restored.value), coord)
                    self.assertEqual(cell._style, restored._style, coord)
        finally:
            output.close()


if __name__ == "__main__":
    unittest.main()
