"""Reconcile actual XLSX/DOCX output, Flask snapshots and reports across periods."""
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from docx import Document
from flask import Flask
from openpyxl import Workbook, load_workbook

import abcven as abc


def drug(tt=100, sl=1, **changes):
    return dict(dict(ten="Thuốc A", ma="001", hc="Hoạt chất X", hl="5 mg", qc="Hộp 10",
                     dvt="Viên", sl=sl, tt=tt, gia=tt/sl if sl else 0, hang="A", ven="V", nhom="I"), **changes)


class Reporting(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.data = Path(temp.name)
        self.addCleanup(abc.CFG.update, abc.CFG.copy())
        abc.init(Path(__file__).resolve().parents[1], self.data)
        server = Flask(__name__)
        server.register_blueprint(abc.make_blueprint())
        self.client = server.test_client()

    def monthly(self, month, *rows, year=2026):
        name = abc.export_month_xlsx(list(rows), month, year)
        return (self.data / "Bao_cao" / name).read_bytes()

    def post(self, action, cur, prev=None, fields=None, **options):
        data = dict(cur=(BytesIO(cur), "data.xlsx"),
                    opts=json.dumps(dict(dict(month=5, year=2026, watch=[]), **options)))
        if prev:
            data["prev"] = (BytesIO(prev), "previous.xlsx")
        return self.client.post("/api/abc/" + action, data=dict(data, **(fields or {})))

    def test_small_catalogue_and_each_boundary(self):
        for costs in ([50, 50], [55, 45], [10, 10, 10], [60, 30, 10]):
            for a, b in [(78, 95), (95, 99)]:
                rows = [drug(cost) for cost in costs]
                abc.classify(rows, False, a, b)
                self.assertEqual(rows[0]["hang"], "A")
                self.assertIn("B", [r["hang"] for r in rows])
                summary = abc.report_summary(abc.analyze(rows))
                self.assertEqual(sum(v["v"] for v in summary["cells"].values()), sum(costs))
        xlsx = self.monthly(5, drug(50), drug(50, ma="002", ten="Thuốc B"))
        for action in ("preview", "export-month", "compare-month", "generate"):
            result = self.post(action, xlsx, self.monthly(4, drug()))
            self.assertTrue(result.json["ok"], result.json.get("msg"))

    def test_cells_drilldown_matrix_and_literal_text_in_excel(self):
        rows = [drug(i+1, ma=str(i), ten="=1+1", hang=h, ven=v, nhom=abc.nhom_of(h, v))
                for i, (h, v) in enumerate((h, v) for h in "ABC" for v in "VEN")]
        summary = abc.report_summary(abc.analyze(rows))
        self.assertEqual([summary["mat"][k]["n"] for k in ("I", "II", "III")], [5, 3, 1])
        self.assertEqual(sum(x["n"] for x in summary["cells"].values()), 9)
        self.assertAlmostEqual(sum(x["pv"] for x in summary["cells"].values()), 100)
        wb = load_workbook(BytesIO(self.monthly(5, *rows)))
        self.addCleanup(wb.close)
        self.assertEqual(wb["Ma_tran_ABC_VEN"]["E11"].value, 45)
        self.assertEqual(wb["Du_lieu_ABC_VEN"]["M4"].value, "AN")
        self.assertEqual(wb["Phan_tich_AN_AV"].max_row, 3)
        self.assertEqual(wb["Phan_tich_AN_AV"]["C2"].data_type, "s")

    def test_change_components_and_uncertain_pairs(self):
        old = [drug(100, 10), drug(40, 2, ten="Y", qc=""), drug(300, 3, ten="Z")]
        cur = [drug(180, 12, ven="E", hl="5mg"), drug(40, 2, ten="Y"), drug(500, 1, ten="W")]
        s = abc.compare_month_rows(cur, old)
        self.assertEqual((s["new_drugs"], s["stopped_drugs"], s["ven_changes"]), (1, 1, 1))
        self.assertEqual(s["uncertain_pairs"], 2)
        self.assertEqual((s["qty_effect"], s["price_effect"], s["other_effect"]), (20, 60, 200))
        self.assertEqual(s["delta"], s["qty_effect"] + s["price_effect"] + s["other_effect"])
        missing = abc.compare_month_rows([drug(300, 0)], [drug(250, 2)])
        self.assertEqual(missing["other_effect"], 50)
        self.assertIsNone(missing["details"][0]["price_effect"])
        for a,b in [(cur,old), (old,cur)]:
            r = abc.compare_month_rows(a, b)
            self.assertEqual((r["new_drugs"], r["stopped_drugs"]), (1,1))

    def test_reject_wrong_year_or_month_and_require_undated_confirmation(self):
        may, feb = self.monthly(5, drug()), self.monthly(2, drug(999))
        abc.save_period(4, 2026, rows=[drug(123)])
        for action in ("compare-month", "preview", "generate", "export-month"):
            self.assertEqual(self.post(action, feb, confirm_prev_period=True).status_code, 400)
        for action in ("compare-month", "preview", "generate"):
            self.assertEqual(self.post(action, may, feb, confirm_prev_period=True).status_code, 400)
        self.assertEqual(abc.load_period(4, 2026)["rows"][0]["tt"], 123)
        self.assertIsNone(abc.load_period(5, 2026))
        jan, dec = self.monthly(1, drug()), self.monthly(12, drug(20))
        self.assertEqual(self.post("compare-month", jan, dec, month=1).status_code, 400)
        self.assertTrue(self.post("compare-month", jan, self.monthly(12, drug(20), year=2025), month=1).json["ok"])
        book, f = Workbook(), BytesIO()
        book.active.append(["Tên thuốc", "VEN", "Thành tiền"])
        book.active.append(["X", "V", 300])
        book.save(f)
        book.close()
        self.assertEqual(self.post("compare-month", may, f.getvalue()).status_code, 400)
        self.assertTrue(self.post("compare-month", may, f.getvalue(), confirm_prev_period=True).json["ok"])

    def test_history_reference_is_reproducible_and_does_not_overwrite_previous_month(self):
        abc.save_period(4, 2026, rows=[drug(125)], stats={"noitru": 123000})
        m, p = self.monthly(5, drug(500)), self.monthly(4, drug(200))
        result = self.post("generate", m, p, stats={"noitru":500000}, pstats={"noitru":10000})
        self.assertTrue(result.json["history"]["has_reference"])
        self.assertEqual(abc.load_period(4, 2026)["rows"][0]["tt"], 125)
        self.assertEqual(abc.load_period(4, 2026)["stats"]["noitru"], 123000)
        history = self.client.get("/api/abc/history?month=5&year=2026").json
        self.assertEqual(history["prev_stats"]["noitru"], 10000)
        for selected, delta in [(False, 300), (True, 375)]:
            compare = self.post("compare-month", m, use_history=selected).json
            self.assertEqual(compare["summary"]["delta"], delta)
            wb = load_workbook(self.data / "Bao_cao" / compare["name"])
            self.assertEqual(wb["Tong_hop_so_sanh"]["B6"].value, delta)
            wb.close()
        abc.save_period(3, 2026, rows=[drug(100)])
        for suffix, total in [("quarter=2",625), ("month=5",500), ("",725)]:
            r = self.client.get("/api/abc/archive?year=2026&" + suffix).json
            self.assertEqual(r["total"], total)
            self.assertEqual(r["summary"]["cells"]["AV"]["v"], total)
        self.assertEqual(self.client.get("/api/abc/archive?year=2026&quarter=5").status_code, 400)

    def test_preview_is_read_only_and_bound_to_data(self):
        cur = self.monthly(5, drug(170))
        view = self.post("preview", cur).json
        self.assertIsNone(abc.load_period(5, 2026))
        self.assertFalse((self.data / "hoat_chat_theo_doi.json").exists())
        edits = {"ven_top":"Đã rà theo bảng khoa Dược.", "recommendation":"Đề nghị rà soát số liệu tháng 5."}
        for altered in [dict(a=79), dict(stats={"noitru":500})]:
            response = self.post("generate", cur, edits=edits, preview_id=view["preview_id"], **altered)
            self.assertEqual(response.status_code, 400)
        self.assertEqual(self.post("generate", cur, edits=edits).status_code, 400)
        doc = self.post("generate", cur, edits=edits, preview_id=view["preview_id"]).json
        self.assertTrue(doc["ok"])
        view2 = self.post("preview", cur).json
        self.assertNotEqual(view2["automatic_comments"], view2["comments"])
        self.assertTrue(self.post("generate", cur, edits={}, preview_id=view2["preview_id"]).json["ok"])
        paras = [p.text for p in Document(self.data / "Bao_cao" / doc["name"]).paragraphs]
        for val in edits.values():
            self.assertTrue(any(val in line for line in paras))

    def test_rollback_when_cannot_write_history(self):
        cur = self.monthly(5, drug(130))
        report = self.post("generate", cur).json
        path = self.data / "Bao_cao" / report["name"]
        old = path.read_bytes()
        with patch.object(abc, "atomic_write_json", side_effect=PermissionError("locked")):
            r = self.post("generate", self.monthly(5,drug(500)))
            self.assertFalse(r.json["ok"])
            self.assertEqual(path.read_bytes(), old)
            self.assertEqual(abc.load_period(5,2026)["rows"][0]["tt"], 130)

    def test_reimport_preserves_provisional_ven_and_flags_altered_workbook(self):
        cur = self.monthly(5, drug(100, ven="E", provisional=40))
        r = self.client.post("/api/abc/inspect", data={"file": (BytesIO(cur), "a.xlsx")}).json
        self.assertEqual(r["temporary_ven_total"], 40)
        fields = {"review_id": r["review_id"]}
        self.assertEqual(self.post("export-month", cur).status_code, 400)
        self.assertTrue(self.post("export-month", cur, fields=fields).json["ok"])
        wb = load_workbook(BytesIO(cur))
        wb.active["J2"] = 1000
        changed = BytesIO()
        wb.save(changed)
        wb.close()
        self.assertEqual(self.post("export-month", changed.getvalue(), fields=fields).status_code, 400)
        check = self.client.post("/api/abc/inspect", data={"file": (BytesIO(changed.getvalue()), "a.xlsx")}).json
        self.assertTrue(any("Tong_hop" in x["status"] for x in check["reviews"]))

    def test_watch_exact_strength_and_display_packaging(self):
        rows = [drug(50, ten="Test10", hc="Ticagrelor", hl=hl) for hl in ("90 µg","90g","90.5mg","90 mg","90 mg/5ml")]
        spec = next(w for w in abc.load_watch() if w["id"] == "ticagrelor")
        items, cost, _ = abc.watch_lines(rows, None, spec, 5, 4)
        self.assertEqual(cost,50)
        self.assertEqual(items[0]["name"],"Test10 90 mg (Hộp 10)")
