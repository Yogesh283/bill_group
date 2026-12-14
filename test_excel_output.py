"""Excel layout tests for combo output."""

import tempfile
import threading
import unittest
from pathlib import Path

from openpyxl import load_workbook

from AutoCombo import build_output, parse_sizes, parse_targets
from test_autocombos import save_rows


class WorkbookLayoutTests(unittest.TestCase):
    def test_combo_number_amount_border_and_sheets(self):
        rows = [
            ("ABC", 101, 6000),
            ("ABC", 102, 7000),
            ("ABC", 103, 8000),
            ("ABC", 104, 4000),
            ("ABC", 105, 5000),
            ("ABC", 106, 6000),
            ("ABC", 107, 7000),
            ("ABC", 108, 2000),
            ("ABC", 109, 1000),
            ("ABC", 110, 1500),
            ("ABC", 111, 2000),
            ("ABC", 112, 500),
            ("ABC", 113, "bad"),
        ]
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "Shop.xlsx"
            save_rows(source, rows)
            before = source.read_bytes()
            sizes = parse_sizes("4,5,6")
            targets = parse_targets("25000,20000,15000,10000,5000")
            destination, result = build_output(source, sizes, targets, 12, False, threading.Event(), None)
            self.assertEqual(destination.name, "Shop_Auto_Combos.xlsx")
            self.assertEqual(source.read_bytes(), before)
            self.assertTrue(result.all_bills_used)
            book = load_workbook(destination)
            self.assertEqual(book.sheetnames, ["Bill Combos", "Remaining Bills", "Summary"])
            sheet = book["Bill Combos"]
            self.assertEqual([cell.value for cell in sheet[1]], [
                "Company Name / Original Information",
                "Bill Number",
                "Bill Amount",
                "Combo Number",
                "Combo Amount",
            ])
            self.assertEqual(sheet.freeze_panes, "A2")
            amounts = []
            row = 2
            for combo in result.combos:
                self.assertEqual(sheet.cell(row, 4).value, combo.number)
                self.assertIsNone(sheet.cell(row, 5).value)
                for offset in range(1, len(combo.bills) - 1):
                    self.assertIsNone(sheet.cell(row + offset, 4).value)
                    self.assertIsNone(sheet.cell(row + offset, 5).value)
                last = row + len(combo.bills) - 1
                self.assertIsNone(sheet.cell(last, 4).value)
                self.assertEqual(sheet.cell(last, 5).value, float(combo.target_amount))
                self.assertTrue(sheet.cell(last, 5).font.bold)
                self.assertEqual(sheet.cell(last, 1).border.bottom.style, "medium")
                amounts.append(sheet.cell(last, 5).value)
                row = last + 1
            self.assertEqual(amounts, sorted(amounts, reverse=True))
            summary = book["Summary"]
            labels = [summary.cell(row, 1).value for row in range(5, 20)]
            self.assertIn("Total input bills", labels)
            self.assertIn("Bill utilization percentage", labels)
            self.assertIn("Remaining bill amount", labels)
            text = " ".join(str(summary.cell(r, c).value) for r in range(1, summary.max_row + 1) for c in range(1, 6))
            self.assertIn("Amount is not numeric", text)
            remaining = book["Remaining Bills"]
            self.assertEqual(remaining.cell(remaining.max_row, 1).value, "Total Remaining Amount")
            book.close()


if __name__ == "__main__":
    unittest.main()
