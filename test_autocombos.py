"""Algorithm tests for exact bill combos."""

import tempfile
import threading
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

from AutoCombo import (
    account_all_group_rows,
    group_bills,
    group_stats,
    make_combos,
    next_output_path,
    parse_group_inputs,
    parse_sizes,
    parse_targets,
    read_workbook,
    validate_solution,
    write_group_report,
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


def save_kno_export(path: Path, rows):
    book = Workbook()
    sheet = book.active
    sheet.append(["Group", "KNO", "Amount", "Description"])
    sheet.append([None, None, None, None])
    sheet.append(["Left Out Records:", None, None, None])
    sheet.append(["KNO", "Amount", "Description", None])
    for row in rows:
        sheet.append(list(row))
    book.save(path)
    book.close()


USER_MATCHING_FILE = Path(r"C:\Users\yogib\Downloads\bill_amount_matching (3).xlsx")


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
        with self.assertRaises(ValueError):
            parse_group_inputs("", "", "20000")
        with self.assertRaises(ValueError):
            parse_group_inputs("", "5", "")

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


class GroupingTests(unittest.TestCase):
    def test_exact_five_bill_groups_keep_every_row(self):
        rows = [("Alpha", 1000 + index, 4000) for index in range(10)]
        rows.append(("Beta", 9001, "bad"))
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "groups.xlsx"
            save_rows(path, rows)
            original = path.read_bytes()
            data = read_workbook(path)
            bill_count, size, target = parse_group_inputs("", "5", "20,000")
            run = group_bills(data, bill_count, size, target, 10, threading.Event())
            stats = group_stats(run)
            self.assertEqual(stats["total"], 11)
            self.assertEqual(stats["processed"], 10)
            self.assertEqual(stats["groups"], 2)
            self.assertEqual(stats["grouped"], 10)
            self.assertEqual(stats["remaining"], 1)
            self.assertEqual(stats["grouped"] + stats["remaining"], stats["total"])
            self.assertTrue(all(len(combo.bills) == 5 for combo in run.combos))
            self.assertTrue(all(sum(bill.paise for bill in combo.bills) == target for combo in run.combos))
            self.assertEqual(run.invalid[0].reason, "Amount is not numeric")
            self.assertTrue(run.optimality_proven)
            self.assertEqual(account_all_group_rows(run), [])
            report = Path(folder) / "report.xlsx"
            write_group_report(report, path.name, run)
            self.assertEqual(path.read_bytes(), original)
            saved = load_workbook(report, data_only=True)
            self.assertEqual(saved["Groups"].max_row, 11)
            self.assertEqual(saved["Remaining Bills"].max_row, 2)
            saved.close()

    def test_bill_count_and_single_size_are_enforced(self):
        rows = [("Co", index + 1, 4000) for index in range(12)]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "limit.xlsx"
            save_rows(path, rows, header=False)
            data = read_workbook(path)
            run = group_bills(data, 5, 5, 2000000, 10, threading.Event())
            stats = group_stats(run)
            self.assertEqual(stats["groups"], 1)
            self.assertEqual(stats["grouped"], 5)
            self.assertEqual(len(run.remaining), 7)
            self.assertTrue(all(run.reasons[bill.row] == "Outside the total bill count" for bill in run.remaining))
            with self.assertRaises(ValueError):
                parse_group_inputs("10", "4,5", "20000")
            with self.assertRaises(ValueError):
                group_bills(data, 50, 5, 2000000, 5, threading.Event())

    def test_no_valid_combination_leaves_all_bills_remaining(self):
        rows = [("Vendor", index + 1, 5000) for index in range(6)]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "none.xlsx"
            save_rows(path, rows, header=False)
            data = read_workbook(path)
            run = group_bills(data, None, 5, 2000000, 10, threading.Event())
            self.assertEqual(len(run.combos), 0)
            self.assertEqual(len(run.remaining), 6)
            self.assertTrue(run.optimality_proven)
            self.assertEqual(account_all_group_rows(run), [])

    def test_maximum_group_count_with_many_equal_bills(self):
        rows = [("Vendor", index + 1, 4000) for index in range(15)]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "many_groups.xlsx"
            save_rows(path, rows, header=False)
            data = read_workbook(path)
            run = group_bills(data, None, 5, 2000000, 20, threading.Event())
            stats = group_stats(run)
            self.assertEqual(stats["groups"], 3)
            self.assertEqual(stats["grouped"], 15)
            self.assertEqual(stats["remaining"], 0)
            self.assertTrue(run.optimality_proven)
            self.assertEqual(account_all_group_rows(run), [])

    def test_kno_export_layout_finds_manual_combo_amounts(self):
        manual_amounts = {7942, 7941, 2789, 713, 615}
        filler = [(f"32{i:010d}", 9000 + i, "JDVVNL", None) for i in range(20)]
        rows = [(f"32042502545{i}", amount, "JDVVNL", None) for i, amount in enumerate(manual_amounts)]
        rows.extend(filler)
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "kno_export.xlsx"
            save_kno_export(path, rows)
            original = path.read_bytes()
            data = read_workbook(path)
            self.assertEqual(len(data.invalid), 0)
            self.assertEqual(len(data.bills), len(rows))
            for amount in manual_amounts:
                self.assertEqual(sum(1 for bill in data.bills if bill.paise == amount * 100), 1)
            run = group_bills(data, None, 5, 2_000_000, 15, threading.Event())
            self.assertGreaterEqual(len(run.combos), 1)
            manual_found = any(
                {bill.paise for bill in combo.bills} == {amount * 100 for amount in manual_amounts}
                for combo in run.combos
            )
            self.assertTrue(manual_found)
            self.assertEqual(path.read_bytes(), original)
            self.assertEqual(account_all_group_rows(run), [])

    def test_user_matching_workbook_regression(self):
        if not USER_MATCHING_FILE.exists():
            self.skipTest("bill_amount_matching (3).xlsx is not on this machine")
        original = USER_MATCHING_FILE.read_bytes()
        data = read_workbook(USER_MATCHING_FILE)
        self.assertEqual(len(data.bills), 250)
        self.assertEqual(len(data.invalid), 0)
        manual = {794200, 794100, 278900, 71300, 61500}
        self.assertTrue(all(any(bill.paise == paise for bill in data.bills) for paise in manual))
        run = group_bills(data, None, 5, 2_000_000, 40, threading.Event())
        self.assertGreaterEqual(len(run.combos), 1)
        self.assertTrue(
            any(sum(bill.paise for bill in combo.bills) == 2_000_000 and len(combo.bills) == 5 for combo in run.combos)
        )
        self.assertEqual(USER_MATCHING_FILE.read_bytes(), original)
        self.assertEqual(account_all_group_rows(run), [])


class StreamlitMatchingTests(unittest.TestCase):
    def test_repeated_groups_are_stable(self):
        import pandas as pd

        from matching_engine import _REPEAT_GROUP_CACHE, match_repeated_groups, parse_money

        frame = pd.DataFrame(
            {
                "KNO": [f"K{i}" for i in range(20)],
                "Amount": [5000] * 20,
            }
        )
        amount, paise, _ = parse_money(25000)
        _REPEAT_GROUP_CACHE.clear()
        group_counts: list[int] = []
        for _ in range(5):
            result = match_repeated_groups(
                frame,
                "KNO",
                "Amount",
                5,
                amount,
                paise,
                time_limit_seconds=90,
            )
            group_counts.append(len(result.groups))
        self.assertEqual(group_counts, [4] * 5)

    def test_user_workbook_streamlit_engine_stable(self):
        if not USER_MATCHING_FILE.exists():
            self.skipTest("bill_amount_matching (3).xlsx is not on this machine")
        import pandas as pd

        from matching_engine import _REPEAT_GROUP_CACHE, filter_matchable_rows, match_repeated_groups, parse_money
        from app import load_excel

        _REPEAT_GROUP_CACHE.clear()
        table = load_excel(USER_MATCHING_FILE.read_bytes(), USER_MATCHING_FILE.name)
        amount_column = "Amount" if "Amount" in table.columns else str(table.columns[1])
        match_table, *_ = filter_matchable_rows(table, amount_column)
        bill_column = "KNO" if "KNO" in match_table.columns else None
        amount, paise, _ = parse_money(25000)
        counts: list[int] = []
        for _ in range(3):
            result = match_repeated_groups(
                match_table,
                bill_column,
                amount_column,
                5,
                amount,
                paise,
                time_limit_seconds=120,
            )
            counts.append(len(result.groups))
        self.assertEqual(len(set(counts)), 1)
        self.assertGreaterEqual(counts[0], 1)


if __name__ == "__main__":
    unittest.main()
