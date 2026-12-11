"""Behavior and bounded-work tests. No wall-clock thresholds or patient data."""
import datetime
import hashlib
import json
import math
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

import abcven
import adr
import catalog_store
import slip_source
import tdm
import ttt


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name).resolve()

    def test_inventory_matches_relative_names_and_metadata_without_following_links(self):
        source = self.root / "source"
        nested = source / "Khoa một"
        nested.mkdir(parents=True)
        for name in ("a.RPT", "a.xls", "Mau tong.xlsx", "~$tmp.xlsx", "notes.txt"):
            (source / name).write_bytes(b"test")
        (nested / "a.RPT").write_bytes(b"nested")
        external = self.root / "external"
        external.mkdir()
        (external / "skip.rpt").touch()
        try:
            (source / "link").symlink_to(external, target_is_directory=True)
            (source / "linked.rpt").symlink_to(external / "skip.rpt")
        except OSError:
            pass  # Creating symlinks may require a Windows privilege.
        rows, signature = slip_source.scan(source, self.root / "app", self.root / "config")
        expected = [(name, (source / name).stat().st_size, (source / name).stat().st_mtime_ns)
                    for name in ("Khoa một/a.RPT", "a.RPT", "a.xls")]
        self.assertEqual(rows, expected)
        self.assertEqual(signature, hashlib.sha256(json.dumps([str(source), expected]).encode()).hexdigest())

    def test_prescriptions_use_late_date_evidence_and_skip_invalid_rows_before_mapping(self):
        book = Workbook(write_only=True)
        sheet = book.create_sheet("tuongtacthuoc")
        sheet.append(["Mã y tế", "ngaychidinh", "Mã dược", "Tên khoa"])
        sheet.append(["P1", "01/04/2026", "A", "Nội"])
        sheet.append(["P2", "invalid", "X", "Nội"])
        sheet.append(["P3", "01/04/2026", "B", "Ngoại"])
        sheet.append([None, "27/04/2026", "X", None])
        path = self.root / "input.xlsx"
        book.save(path)
        with (patch.object(ttt, "sheet_rows", wraps=ttt.sheet_rows) as stream,
              patch.object(ttt, "load_drug_codes", return_value={"a": {"active"}, "b": {"u", "v"}})):
            rows, info = ttt.read_prescriptions(path)
        stream.assert_called_once()
        self.assertEqual([item["day"] for item in rows], [datetime.date(2026, 4, 1)] * 2)
        self.assertEqual([item["ma"] for item in rows], ["active", ""])
        self.assertEqual(info["code_mapping"], {"assigned": 1, "unknown": 0, "blank": 0, "ambiguous": 1})
        self.assertTrue(any("Bỏ qua 1 dòng" in warning for warning in info["warnings"]))

    def test_interaction_pairs_preserve_aliases_order_and_first_match(self):
        first = {"a": "Domperidone", "b": "Itraconazol"}
        later = {"a": "Itraconazole", "b": "Domperidon", "co_che": "later"}
        index = ttt._index_kb([first, later, {"a": "", "b": "X"}])
        self.assertEqual(len(index), 1)
        self.assertIs(index[ttt._pair_key("itraconazole", "domperidon")], first)

    def test_grouping_preserves_first_code_totals_and_warning_order(self):
        catalog = {code: dict(ma=code, ten="Sample", hl="20 mg", qc="Hộp", hc="A", dvt="Viên", ven=ven)
                   for code, ven in (("TEST1", "V"), ("TEST2", "N"), ("TEST3", "V"))}

        def source(path):
            if path == "first":
                yield [None, "TEST1", "", "", 2, None, 3]
                yield [None, "TEST2", "", "", 1, None, 5]
            if path == "second":
                yield [None, "TEST3", "", "", 2, None, 7]
                yield [None, "TEST3", "", "", 1, None, 0]

        with (patch.object(abcven, "_load_catalog", return_value=(catalog, [])),
              patch.object(abcven, "_largest_sheet_rows", source)):
            rows, info = abcven.prepare_four_files("first", "second", "third", "dm")
        self.assertEqual([(r["ma"], r["sl"], r["tt"], r["gia"]) for r in rows],
                         [("TEST1", 4, 20, 5), ("TEST2", 1, 5, 5)])
        self.assertEqual((info["raw_rows"], info["total"]), (3, 25))
        self.assertEqual([r["status"] for r in info["reviews"]],
                         ["Đơn giá không hợp lệ", "VEN không thống nhất"])

    def test_sparse_catalog_ignores_formatting_and_respects_other_columns(self):
        path = self.root / "catalog.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.title = "Sheet2"
        sheet["B8"], sheet["C8"], sheet["O8"] = "ZZ1", "Original", "Group"
        sheet["B2"], sheet["C2"], sheet["O2"] = "ZZ1", "Earlier", "Group"
        sheet["T3"] = "Keep this column"
        sheet["XFD100"].number_format = "0.000"
        book.save(path)
        with patch.object(type(sheet), "iter_rows", side_effect=AssertionError("dense scan")):
            result = catalog_store.search_catalog(path)
        self.assertEqual(result["items"][0]["name"], "Original")
        catalog_store.update_catalog_drug(path, result["revision"], "ZZ1", "Updated", "Group")
        result = catalog_store.search_catalog(path)
        self.assertEqual(result["items"][0]["name"], "Updated")
        self.assertEqual(catalog_store._catalog_snapshot(path.read_bytes())["name_column"], 21)

    def test_concentration_preserves_both_sides_of_a_bolus_and_infusion_boundary(self):
        doses = [(0, 100, 2), (1, 50, 0.5)]
        k, volume, half = 0.1, 20, 6
        points = tdm.curve(doses, k, volume, half, 3, dt=1)
        scale = 100 / (k * volume * 2)
        before = scale * (1 - math.exp(-k))
        peak = scale * (1 - math.exp(-2 * k)) + 50 / volume * math.exp(-k)
        self.assertEqual(points, [[0, 0], [1, round(before, 4)], [1, round(before + 50 / volume, 4)],
                                  [2, round(peak, 4)], [3, round(peak * math.exp(-k), 4)]])
        self.assertEqual(tdm._amg_curve(doses, k, volume, 3, dt=1)[1], [1, round(before, 4)])

    def test_long_adr_field_is_wrapped_once_and_reports_truncation(self):
        text = "W" * 1000
        with patch.object(adr, "_wrap", wraps=adr._wrap) as wrap:
            size, lines, cut = adr._fit(text, [0, 0, 34, 16], "Courier", 10, 5, True)
        self.assertEqual((size, lines, cut), (5, ["W" * 10] * 2, True))
        wrap.assert_called_once()

    def test_adr_failure_leaves_no_partial_pair_or_changed_defaults(self):
        defaults = self.root / "adr_defaults.json"
        defaults.write_text("{}", encoding="utf-8")

        def pdf(_, path):
            path.write_bytes(b"pdf")
            return []

        def word(_, path):
            path.write_bytes(b"docx")

        with (patch.dict(adr.CFG, data=self.root), patch.object(adr, "fill_pdf", pdf),
              patch.object(adr, "make_docx", word),
              patch.object(adr, "atomic_write_json", side_effect=OSError("disk full"))):
            with self.assertRaises(OSError):
                adr.generate({"mo_ta": "Mock"})
        self.assertEqual(list((self.root / "Bao_cao").iterdir()), [])
        self.assertEqual(defaults.read_text(encoding="utf-8"), "{}")


if __name__ == "__main__":
    unittest.main()
