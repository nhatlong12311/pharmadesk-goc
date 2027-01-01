"""Exercise ABC/VEN import and source reconciliation with standalone, synthetic workbooks."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

import abcven


def drug(code="ABC1", strength="5 mg", ven="V", active="Hoạt chất X"):
    row = [None] * 27
    row[1:3], row[4:6] = [code, "Thuốc X"], [active, strength]
    row[8], row[10], row[26] = "Viên", "Hộp 10", ven
    return row


def issue(code="ABC1", price=100, unit="Viên", quantity=1, name="Thuốc X"):
    return [None, code, name, unit, quantity, None, price]


class ABCInputs(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def workbook(self, filename, rows, period=None):
        path = self.root / (filename + ".xlsx")
        wb = Workbook()
        for row in rows:
            wb.active.append(row)
        if period:
            wb.create_sheet("Tong_hop").append(["BÁO CÁO ABC/VEN", period])
        wb.save(path)
        wb.close()
        return path

    def four(self, records, catalog, other=(), inpatient=()):
        paths = [self.workbook(k, rows) for k, rows in zip(
            ("khu", "bhyt", "noi", "dm"), (records, other, inpatient, catalog))]
        return abcven.prepare_four_files(*paths)

    def test_codes_headers_costs_and_weighted_average(self):
        inpatient = [None] * 17
        inpatient[1], inpatient[2] = "ABC1", "Thuốc X"
        inpatient[9], inpatient[15], inpatient[16] = 2, 10, 1000
        header = [None, "Mã dược", "Tên thuốc", "ĐVT", "Số lượng", None, "Đơn giá"]
        codes = ["ABC1", "001234", "AB3", 0]
        rows, info = self.four([header, issue(), issue("001234", 400), issue("AB3", 900)],
                               [drug(c) for c in codes], [issue(0, 200)], [inpatient])
        self.assertEqual(info["reviews"], [])
        self.assertEqual(info["raw_rows"], 5)
        self.assertEqual(info["total"], 2400)
        self.assertEqual([s["total"] for s in info["sources"].values()], [1400, 200, 800])
        self.assertEqual((rows[0]["ma"], rows[0]["sl"], rows[0]["gia"]), ("ABC1", 12, 200))

    def test_wrong_columns_adjustments_and_unknown_amounts_are_not_silent(self):
        _, info = self.four([issue(), issue(quantity=-1), issue(price=None)], [drug()],
                            inpatient=[issue(price=900)])
        stats = info["sources"]
        self.assertEqual(stats["Ngoại trú khu C"],
                         dict(rows=1, total=100, invalid=2, unknown=1, excluded=-100))
        self.assertEqual(stats["Nội trú"]["invalid"], 1)
        self.assertEqual(stats["Nội trú"]["unknown"], 1)
        self.assertEqual([(r["row"], r["amount"]) for r in info["reviews"]], [(2, -100), (3, None), (1, None)])
        self.assertIn("review_id", info)
        self.assertTrue(any("BHYT" in msg for msg in info["warnings"]))

    def test_incompatible_units_ingredients_and_strengths_do_not_merge(self):
        catalog = [drug("A", "5 µg"), drug("B", "5 g"), drug("C", "5 g", active="Hoạt chất khác")]
        rows, info = self.four([issue("A"), issue("B"), issue("C"), issue("B", unit="Hộp")], catalog)
        self.assertEqual([(r["ma"], r["dvt"], r["sl"]) for r in rows],
                         [("A", "Viên", 1), ("B", "Viên", 1), ("C", "Viên", 1), ("B", "Hộp", 1)])
        self.assertEqual(info["reviews"][0]["amount"], 100)
        self.assertIn("Khác đơn vị", info["reviews"][0]["status"])
        self.assertIn("review_id", info)
        self.assertEqual(abcven.unit_identity("5 µg"), abcven.unit_identity("5 mcg"))
        self.assertNotEqual(abcven.unit_identity("5 mg/ml"), abcven.unit_identity("5 mg + ml"))

    def test_unmatched_names_retain_full_dose_and_unnamed_rows_keep_cost(self):
        labels = ["Thuốc Y (20 mg)", "Thuốc Y (30 mg)"]
        rows, info = self.four([issue("BAD1", name=t) for t in labels] +
                               [issue("BAD2", 900, name=None)], [drug()])
        self.assertEqual([r["ten"] for r in rows[:2]], labels)
        self.assertEqual([r["ten"] for r in info["reviews"][:2]], labels)
        self.assertIn("BAD2", rows[2]["ten"])
        self.assertEqual(info["total"], 1100)
        self.assertEqual(info["temporary_ven_total"], 1100)

    def test_matching_code_cannot_erase_a_different_reported_strength(self):
        rows, info = self.four([issue(), issue("abc1", 200, name="Thuốc X (20 mg)")], [drug()])
        self.assertEqual([(r["ten"], r["ven"]) for r in rows], [("Thuốc X", "V"), ("Thuốc X (20 mg)", "E")])
        self.assertEqual(info["reviews"][0]["ma"], "abc1")
        self.assertEqual(info["temporary_ven_total"], 200)
        self.assertIn("review_id", info)
        with self.assertRaisesRegex(ValueError, "danh mục"):
            self.four([issue()], [issue()])

    def test_unknown_ven_requires_a_new_review_when_cost_changes(self):
        catalog = [drug("A", ven="N/A"), drug("B", ven=""), drug("C", ven="n")]
        rows, info = self.four([issue("A"), issue("B", 200), issue("C", 900)], catalog)
        self.assertEqual([(r["ven"], r["tt"]) for r in rows], [("E", 300), ("N", 900)])
        self.assertEqual(info["temporary_ven_total"], 300)
        self.assertIn("N/A", info["reviews"][0]["note"])
        _, again = self.four([issue("A"), issue("B", 201), issue("C", 900)], catalog)
        self.assertNotEqual(info["review_id"], again["review_id"])

    def test_monthly_import_infers_only_blank_cost_and_reads_period(self):
        path = self.workbook("monthly", [
            ["STT", "Tên thuốc", "VEN", "Đơn giá", "Số lượng", "Thành tiền"],
            [1, "Điều chỉnh", "V", 100, 10, -1000], [2, "Không tính", "E", 100, 12, 0],
            [3, "Chưa rõ VEN", "N/A", 80, 2, None], [4, "Dữ liệu thiếu", "V", None, None, 1000],
            ["Tổng cộng", None, None, None, None, 160],
        ], period="Tháng 01/2026")
        rows, info = abcven.read_drug_file(path, "Sheet")
        self.assertEqual(info["period"], {"month": 1, "year": 2026})
        self.assertEqual([(r["ven"], r["tt"]) for r in rows], [("E", 160), ("V", 1000)])
        self.assertEqual(info["sources"]["Sheet"],
                         dict(rows=2, total=1160, invalid=2, excluded=-1000, unknown=0))
        self.assertEqual(info["temporary_ven_total"], 160)
        self.assertIn("review_id", info)
        self.assertEqual([r["amount"] for r in info["reviews"]], [-1000, 0, 160])
