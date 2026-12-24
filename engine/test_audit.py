"""Regression checks use the public workbook only, with in-memory mutations."""
import unittest
import math
from unittest.mock import patch

from openpyxl import load_workbook

from audit import BOOK, cutoff_tests, duplicate_test, journal_test, sample
from inputs import read_inputs


class AuditChecks(unittest.TestCase):
    def test_reject_invalid_inputs(self):
        for sheet, cell, value, message in [
            ("General Ledger", "G4", 1, "Unbalanced"),
            ("Sales Records", "D4", None, "Missing"),
            ("Purchase Records", "J4", 999, "Register mismatch"),
            ("Financial Statements", "B23", 1, "Ledger mismatch"),
            ("Audit Planning", "B11", .02, "Stale materiality"),
        ]:
            with self.subTest(sheet=sheet, cell=cell):
                workbook = load_workbook(BOOK, data_only=True)
                workbook[sheet][cell] = value
                with patch("inputs.load_workbook", return_value=workbook):
                    with self.assertRaisesRegex(ValueError, message):
                        read_inputs(BOOK)

    def test_selection_and_overlap(self):
        cfg, journals, sales, purchases, _ = read_inputs(BOOK)
        flags = list(journal_test(cfg, journals))
        self.assertEqual(len(flags), len({x[3] for x in flags}))
        cases = list(cutoff_tests(cfg, sales, purchases))
        draw = list(sample(cfg, sales, cases))
        self.assertEqual(draw, list(sample(cfg, sales[::-1], cases)))
        self.assertEqual(len(draw), len({x[2] for x in draw}))
        targeted = {x[2] for x in draw if x[1] == "Targeted"}
        self.assertTrue(all(t["Invoice"] in targeted for t in sales
                            if t["Journal ID"] and t["Net sales"] >= cfg.high))
        remaining = sum(bool(t["Journal ID"]) for t in sales) - len(targeted)
        self.assertEqual(len(draw) - len(targeted), min(remaining, max(
            cfg.size, math.ceil(cfg.probability * remaining))))

    def test_duplicate_group(self):
        cfg, _, _, purchases, _ = read_inputs(BOOK)
        original = purchases[0]
        copies = [dict(original, Voucher=str(i)) for i in range(3)]
        copies[1]["Invoice no."] = original["Invoice no."].replace("-", " ")
        copies.append(dict(original, Supplier="Another supplier", Voucher="4"))
        self.assertEqual(len(list(duplicate_test(cfg, copies))), 2)


if __name__ == "__main__":
    unittest.main()
