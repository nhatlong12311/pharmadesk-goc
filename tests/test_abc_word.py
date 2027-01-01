"""ABC/VEN financial periods and reviewed Word paragraphs, with disposable files."""
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook

import abcven as abc


ROOT = Path(__file__).resolve().parents[1]


class WordReportTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.data = Path(temp.name)
        config = patch.dict(abc.CFG)
        config.start()
        self.addCleanup(config.stop)
        abc.init(ROOT, self.data)
        self.row = dict(ma="M01", ten="Meronem", hc="Meropenem", hl="1000 mg", ven="N",
                        dvt="Lọ", qc="Hộp 1", tt=80000, sl=0, gia=0, hang="A", nhom="I")

    def stats(self, *sheets):
        path = self.data / "stats.xlsx"
        book = Workbook()
        for i, (name, header, amounts) in enumerate(sheets):
            sheet = book.create_sheet() if i else book.active
            sheet.title = name
            sheet.append(header)
            sheet.append(["Kinh phí thuốc nội trú", *amounts])
        book.save(path)
        book.close()
        return path

    def test_expenses_match_each_period_across_sheets(self):
        path = self.stats(("Cũ", ["Năm 2026", "Tháng 1", "Tháng 2"], [11, 22]),
                          ("Mới", ["Năm 2026", "Tháng 3"], [33]),
                          ("2025", ["Kỳ", "Tháng 3"], [99]))
        result = abc.parse_stats(path, 3, 2026)
        self.assertEqual(result["cur"], {"noitru": 33})
        self.assertEqual(result["prev"], {"noitru": 22})
        self.assertEqual((result["cur_sheet"], result["prev_sheet"]), ("Mới", "Cũ"))
        self.assertEqual(abc.parse_stats(path, 3, 2024)["cur"], {})
        self.assertEqual(abc.parse_stats(path, 4, 2026)["cur"], {})

    def test_january_only_uses_december_from_previous_year(self):
        sheet = ("Bảng", ["Năm 2026", "Tháng 1", "Tháng 12"], [100, 900])
        self.assertEqual(abc.parse_stats(self.stats(sheet), 1)["prev"], {})
        path = self.stats(sheet, ("2025", ["Kỳ", "Tháng 12"], [80]))
        self.assertEqual(abc.parse_stats(path, 1, 2026)["prev"], {"noitru": 80})
        path = self.stats(("Hai kỳ", ["Kỳ", "Tháng 12/2025", "Tháng 1 năm 2026"], [50, 70]))
        result = abc.parse_stats(path, 1, 2026)
        self.assertEqual((result["prev"]["noitru"], result["cur"]["noitru"]), (50, 70))
        undated = self.stats(("Kỳ", ["Chỉ tiêu", "Tháng 12", "Tháng 1"], [99, 102]))
        self.assertEqual(abc.parse_stats(undated, 1, 2026)["prev"], {})

    def report(self, rows, watch, edits=None):
        analysis = abc.analyze(rows)
        text = abc.build_text(3, 2026, analysis, None, {}, {}, watch, rows, None)
        abc.apply_comments(text, edits)
        out = self.data / "report.docx"
        abc.make_report(out, 3, 2026, analysis, None, text, ROOT / "ABC_VEN/Mau_bao_cao_ABC_VEN.docx")
        doc = Document(out)
        return doc, "\n".join(p.text for p in doc.paragraphs), text

    def test_largest_ven_group_n_and_missing_quantities(self):
        other = dict(self.row, ma="X", ten="X", hc="X", ven="E", tt=20000, hang="B", nhom="II")
        doc, text, _ = self.report([self.row, other], abc.load_watch())
        self.assertEqual(doc.tables[1].rows[3].cells[4].text, "80,00%")
        lines = [line for line in text.splitlines() if line.startswith("- Nhóm thuốc N")]
        self.assertEqual(len(lines), 2)
        self.assertTrue(all("80,00%" in line for line in lines))
        self.assertNotIn("so với tháng 9", text)
        self.assertIn("80.000 đồng, chưa đủ dữ liệu", text)
        self.assertNotIn("không sử dụng", text)
        self.assertEqual([c.text for c in doc.tables[4].rows[1].cells[4:]], ["Chưa có", "Chưa có", "80.000"])

    def test_legacy_recommendation_suppressed_and_missing_quantity_not_summed(self):
        spec = dict(abc.DEFAULT_WATCH[1], brand=["Meronem"], recommend="Loại giá thấp {ds}")
        rows = [self.row, dict(self.row, sl=1, gia=100000, tt=100000),
                dict(self.row, ma="B", ten="Thuốc thử", sl=1, gia=200000, tt=200000)]
        _, text, data = self.report(rows, [spec])
        self.assertIn("180.000 đồng, chưa đủ dữ liệu", text)
        self.assertIn("380.000 đồng", text)
        self.assertNotIn("giá thấp", text)
        self.assertNotIn("generic", text)
        self.assertEqual(data["recommendation"], "")

    def test_prior_quantity_unknown_and_prior_average_zero_are_distinct(self):
        cur = [dict(self.row, sl=1.5, gia=60000, tt=90000)]
        prev = [self.row]
        text = abc.build_text(1, 2026, abc.analyze(cur), abc.analyze(prev),
                              {"bn_tay": 2, "ngoai_tay": 600}, {"bq_tay": 0},
                              [abc.DEFAULT_WATCH[1]], cur, prev)
        self.assertIn("tăng 300 đồng so với tháng 12/2025", text["item1"])
        line, = text["watch"][0]["lines"]
        self.assertIn("1,5 lọ", line)
        self.assertIn("chưa có số lượng tháng 12/2025", line)
        self.assertNotIn("tăng", line)

    def test_change_of_substance_and_empty_watch_list_survive_restart(self):
        saved = self.data / "hoat_chat_theo_doi.json"
        legacy = [dict(abc.DEFAULT_WATCH[1], sub="Hoạt chất Meropenem", brand=["Meronem"],
                       recommend="Loại giá thấp {ds}"), abc.DEFAULT_WATCH[-1]]
        saved.write_text(json.dumps(legacy), encoding="utf8")
        watch = [dict(row, kw=["Paracetamol"]) for row in legacy]
        preview = abc.clean_watch(watch)
        self.assertNotIn("Paracetamol", saved.read_text(encoding="utf8"))
        self.assertEqual(abc.save_watch(watch), preview)
        self.assertEqual(abc.load_watch(), preview)
        for spec in preview:
            self.assertFalse({"sub", "recommend", "brand", "hl"} & spec.keys())
        _, text, _ = self.report([dict(self.row, ten="Ví dụ", hc="Paracetamol", hl="500 mg")], preview)
        self.assertIn("Ví dụ", text)
        self.assertNotIn("Meropenem", text)
        self.assertNotIn("Ticagrelor", text)
        abc.save_watch([])
        self.assertEqual(abc.load_watch(), [])

    def test_approved_text_replaces_every_preview_field_and_stays_literal(self):
        watch = abc.load_watch()[:2]
        _, _, original = self.report([self.row], watch)
        edits = {e["key"]: "Đã duyệt <b>" + e["key"] + "</b>" for e in abc.editable_comments(original)}
        self.assertTrue({"ven_top", "ven_n", "watch.0.text", "watch.1.lines.0",
                         "watch.1.sum", "recommendation"} <= edits.keys())
        doc, text, reviewed = self.report([self.row], watch, edits)
        for value in edits.values():
            self.assertEqual(text.count(value), 1, value)
        self.assertEqual(doc.tables[1].rows[3].cells[3].text, "80.000")
        self.assertEqual({e["key"]: e["text"] for e in abc.editable_comments(reviewed)}, edits)
        for invalid in ({"total": "x"}, {"watch.1.lines.999": "x"}, {"item1": []}, {"item3": "x\x00"}):
            with self.assertRaises(ValueError):
                abc.apply_comments(reviewed, invalid)
