"""Algorithm tests for exact bill combos."""

import tempfile
import threading
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

from AutoCombo import (
    make_combos,
    next_output_path,
    parse_sizes,
    parse_targets,
    read_workbook,
    validate_solution,
)


def save_rows(path: Path, rows, header=True):
    book = Workbook()
    sheet = book.active
    if header:
        sheet.append(["Company Name", "Bill Number", "Bill Amount"])
    for row in rows:
        sheet.append(list(row))
    book.save(path)
    book.close()


class ParseTests(unittest.TestCase):
    def test_sizes_and_targets(self):
        self.assertEqual(parse_sizes("4,5,6"), [4, 5, 6])
        self.assertEqual(parse_sizes("5"), [5])
        self.assertEqual(parse_sizes("4 5"), [4, 5])
        self.assertEqual(parse_sizes("6,7"), [6, 7])
        self.assertEqual(parse_sizes("4,4,5"), [4, 5])
        self.assertEqual(parse_targets("25000, 20000,15000"), [2500000, 2000000, 1500000])
        self.assertEqual(parse_targets("1,00,000.50"), [10000050])
        with self.assertRaises(ValueError):
            parse_sizes("1,4")
        with self.assertRaises(ValueError):
            parse_sizes("21")
        with self.assertRaises(ValueError):
            parse_targets("-5")

    def test_output_name_does_not_overwrite_without_permission(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "Bills.xlsx"
            source.write_bytes(b"placeholder")
            primary = Path(folder) / "Bills_Auto_Combos.xlsx"
            primary.write_bytes(b"keep")
            numbered = next_output_path(source, overwrite=False)
            self.assertEqual(numbered.name, "Bills_Auto_Combos_2.xlsx")
            self.assertEqual(next_output_path(source, overwrite=True), primary)


class ComboTests(unittest.TestCase):
    def test_example_groups_use_every_bill_and_sort(self):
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
        ]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "example.xlsx"
            save_rows(path, rows)
            original = path.read_bytes()
            data = read_workbook(path)
            self.assertTrue(data.had_header)
            self.assertEqual(len(data.bills), 12)
            sizes = parse_sizes("4")
            targets = parse_targets("25000,20000,5000")
            result = make_combos(data, sizes, targets, 10, threading.Event())
            self.assertEqual(validate_solution(data, result, sizes, set(targets)), [])
            self.assertEqual(len(result.remaining), 0)
            self.assertEqual([combo.target_paise for combo in result.combos], [2500000, 2000000, 500000])
            self.assertTrue(result.all_bills_used)
            self.assertEqual(path.read_bytes(), original)

    def test_uses_only_the_bill_count_the_user_entered(self):
        rows = [("Co", index + 1, 5000) for index in range(23)]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "equal.xlsx"
            save_rows(path, rows, header=False)
            data = read_workbook(path)
            self.assertFalse(data.had_header)
            sizes = parse_sizes("5")
            targets = parse_targets("25000,20000")
            result = make_combos(data, sizes, targets, 15, threading.Event())
            self.assertEqual(validate_solution(data, result, sizes, set(targets)), [])
            self.assertTrue(result.combos)
            self.assertTrue(all(len(combo.bills) == 5 for combo in result.combos))
            self.assertEqual(len(result.remaining), 3)
            sizes = parse_sizes("4")
            result = make_combos(data, sizes, targets, 15, threading.Event())
            self.assertTrue(all(len(combo.bills) == 4 for combo in result.combos))
            self.assertEqual(len(result.remaining), 3)

    def test_invalid_duplicate_and_amount_identity(self):
        rows = [
            ("A", "B1", 10000),
            ("A", "B1", 10000),
            ("A", "B2", "abc"),
            ("A", "B3", -20),
            ("A", "B4", 0),
            ("A", "B5", 5000),
        ]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "mixed.xlsx"
            save_rows(path, rows)
            data = read_workbook(path)
            self.assertEqual(sum(1 for bill in data.bills if bill.duplicate), 2)
            self.assertEqual(len(data.invalid), 3)
            sizes = parse_sizes("2,3")
            targets = parse_targets("25000,20000")
            result = make_combos(data, sizes, targets, 8, threading.Event())
            self.assertEqual(validate_solution(data, result, sizes, set(targets)), [])
            self.assertEqual(sum(bill.paise for bill in data.bills), sum(combo.target_paise for combo in result.combos) + sum(bill.paise for bill in result.remaining))
            reasons = {item.reason for item in data.invalid}
            self.assertIn("Amount is not numeric", reasons)
            self.assertIn("Negative amount", reasons)
            self.assertIn("Zero amount", reasons)

    def test_two_and_six_bill_combos(self):
        rows = [("C", index, 1000) for index in range(1, 13)]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "sizes.xlsx"
            save_rows(path, rows, header=False)
            data = read_workbook(path)
            for sizes_text, targets_text, count, each in (("2", "2000", 6, 2), ("6", "6000", 2, 6)):
                sizes = parse_sizes(sizes_text)
                targets = parse_targets(targets_text)
                result = make_combos(data, sizes, targets, 8, threading.Event())
                self.assertEqual(validate_solution(data, result, sizes, set(targets)), [])
                self.assertEqual(len(result.combos), count)
                self.assertTrue(all(len(combo.bills) == each for combo in result.combos))
                self.assertEqual(len(result.remaining), 0)

    def test_many_exact_groups(self):
        rows = [("Vendor", 1000 + index, Decimal("6250.00")) for index in range(80)]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "many.xlsx"
            save_rows(path, rows)
            data = read_workbook(path)
            sizes = parse_sizes("4,5,6")
            targets = parse_targets("25000")
            result = make_combos(data, sizes, targets, 20, threading.Event())
            self.assertEqual(validate_solution(data, result, sizes, set(targets)), [])
            self.assertEqual(len(result.remaining), 0)
            self.assertEqual(len(result.combos), 20)
            self.assertTrue(all(len(combo.bills) == 4 for combo in result.combos))


if __name__ == "__main__":
    unittest.main()
