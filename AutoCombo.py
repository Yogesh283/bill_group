"""AUTOMATIC MULTI BILL COMBO MAKER.

Offline Windows desktop app. Bill amounts are matched in integer paise.
A combo is kept only when its sum equals a chosen target exactly.
"""

from __future__ import annotations

import json
import os
import queue
import random
import re
import sys
import threading
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import tkinter as tk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


APP_TITLE = "AUTOMATIC MULTI BILL COMBO MAKER"
DEFAULT_SIZES = "4"
DEFAULT_TARGETS = "25000,20000,15000,10000,5000"
DEFAULT_SECONDS = 40
MIN_SIZE = 2
MAX_SIZE = 20
OUTPUT_SUFFIX = "_Auto_Combos"


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def settings_path() -> Path:
    return app_dir() / "settings.json"


@dataclass
class Bill:
    row: int
    company: str
    number: str
    paise: int
    amount: Decimal
    duplicate: bool = False


@dataclass
class InvalidRow:
    row: int
    company: str
    number: str
    raw: str
    reason: str


@dataclass
class Combo:
    bills: list[Bill]
    target_paise: int
    number: int = 0

    @property
    def target_amount(self) -> Decimal:
        return paise_to_rupees(self.target_paise)


@dataclass
class WorkbookData:
    bills: list[Bill]
    invalid: list[InvalidRow]
    sheet_name: str
    had_header: bool


@dataclass
class SearchResult:
    combos: list[Combo]
    remaining: list[Bill]
    invalid: list[InvalidRow]
    had_header: bool
    sheet_name: str
    note: str
    all_bills_used: bool
    cancelled: bool = False


@dataclass
class RunState:
    deadline: float
    cancel: threading.Event
    progress: callable = None
    started: float = field(default_factory=time.perf_counter)
    limit: float = 1.0
    last_progress: float = 0.0

    def expired(self) -> bool:
        return self.cancel.is_set() or time.perf_counter() >= self.deadline

    def time_left(self) -> float:
        return self.deadline - time.perf_counter()

    def report(self, message: str) -> None:
        if self.progress is None:
            return
        now = time.perf_counter()
        if now - self.last_progress < 0.15 and "Saved" not in message:
            return
        self.last_progress = now
        used = now - self.started
        fraction = 0.0 if self.limit <= 0 else min(0.97, used / self.limit)
        self.progress(fraction, message)


def paise_to_rupees(paise: int) -> Decimal:
    return (Decimal(paise) / Decimal(100)).quantize(Decimal("0.01"))


def safe_text(value: str) -> str:
    if value and value[0] in "=+-@":
        return "'" + value
    return value


def cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_amount(value):
    """Return (paise, Decimal rupees, error)."""
    if isinstance(value, bool) or value is None:
        return None, None, "Amount is blank" if value is None else "Amount is not numeric"
    if isinstance(value, int):
        dec = Decimal(value)
    elif isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return None, None, "Invalid amount"
        dec = Decimal(str(value))
    else:
        text = str(value).strip()
        if not text or text.lower() in {"nan", "none", "null"}:
            return None, None, "Amount is blank"
        negative = text.startswith("(") and text.endswith(")")
        if negative:
            text = text[1:-1].strip()
        for token in ("₹", "rs.", "rs", "inr", "\u00a0", " "):
            text = text.replace(token, "")
        text = text.replace(",", "")
        if negative and not text.startswith("-"):
            text = "-" + text
        try:
            dec = Decimal(text)
        except InvalidOperation:
            return None, None, "Amount is not numeric"
    if not dec.is_finite():
        return None, None, "Invalid amount"
    rounded = dec.quantize(Decimal("0.01"))
    if abs(dec - rounded) > Decimal("0.000001"):
        return None, None, "Amount has more than 2 decimal places"
    if rounded < 0:
        return None, None, "Negative amount"
    if rounded == 0:
        return None, None, "Zero amount"
    paise = int((rounded * 100).to_integral_value())
    if paise > 10**15:
        return None, None, "Amount is too large"
    return paise, rounded, None


def parse_sizes(text: str) -> list[int]:
    if text is None or not str(text).strip():
        raise ValueError("Enter how many bills you want in each combo.")
    sizes = []
    seen = set()
    for part in re.split(r"[,;\s]+", str(text).strip()):
        piece = part.strip()
        if not piece:
            continue
        if not piece.isdigit():
            raise ValueError(f"Bill count '{piece}' is not a whole number.")
        size = int(piece)
        if size < MIN_SIZE or size > MAX_SIZE:
            raise ValueError(f"Bill count must be from {MIN_SIZE} to {MAX_SIZE}. '{size}' is not allowed.")
        if size not in seen:
            seen.add(size)
            sizes.append(size)
    if not sizes:
        raise ValueError("Enter a bill count from 2 to 20, such as 4.")
    return sizes


def parse_targets(text: str) -> list[int]:
    if text is None or not str(text).strip():
        raise ValueError("Enter at least one target combo amount.")
    pattern = re.compile(
        r"-?\d{1,3}(?:,\d{2})*,\d{3}(?:\.\d+)?|-?\d{1,3}(?:,\d{3})+(?:\.\d+)?|-?\d+(?:\.\d+)?"
    )
    tokens = pattern.findall(str(text).replace(";", " "))
    if not tokens:
        raise ValueError("Enter at least one target combo amount.")
    targets = []
    seen = set()
    for piece in tokens:
        paise, _amount, error = parse_amount(piece)
        if error or paise is None:
            raise ValueError(f"Target amount '{piece}' is not a valid rupee amount.")
        if paise not in seen:
            seen.add(paise)
            targets.append(paise)
    return targets


def load_settings() -> dict:
    defaults = {
        "bills_per_combo": DEFAULT_SIZES,
        "target_amounts": DEFAULT_TARGETS,
        "time_limit_seconds": DEFAULT_SECONDS,
    }
    path = settings_path()
    if not path.exists():
        return defaults
    try:
        loaded = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return defaults
    if not isinstance(loaded, dict):
        return defaults
    defaults.update({key: loaded[key] for key in defaults if key in loaded})
    return defaults


def save_settings(sizes_text: str, targets_text: str, seconds: int) -> None:
    payload = {
        "bills_per_combo": sizes_text.strip(),
        "target_amounts": targets_text.strip(),
        "time_limit_seconds": int(seconds),
    }
    settings_path().write_text(json.dumps(payload, indent=2), encoding="utf-8")


def _header_amount(value) -> bool:
    if value is None or isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        return False
    text = str(value).strip()
    if not text or not any(ch.isalpha() for ch in text):
        return False
    paise, _amount, error = parse_amount(text)
    return error is not None or paise is None


def read_workbook(path: Path) -> WorkbookData:
    try:
        book = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise ValueError(f"Could not read the Excel file: {exc}") from exc
    try:
        sheet = book.active
        sheet_name = sheet.title
        rows = list(sheet.iter_rows(values_only=True))
    finally:
        book.close()
    if not rows:
        raise ValueError("The Excel file has no rows.")

    start = 0
    had_header = False
    for index, row in enumerate(rows):
        values = list(row[:3]) if row else []
        while len(values) < 3:
            values.append(None)
        if all(cell is None or str(cell).strip() == "" for cell in values):
            continue
        if _header_amount(values[2]):
            had_header = True
            start = index + 1
        else:
            start = index
        break
    else:
        raise ValueError("The Excel file has no bill rows.")

    bills = []
    invalid = []
    for offset, row in enumerate(rows[start:], start=start + 1):
        values = list(row[:3]) if row else [None, None, None]
        while len(values) < 3:
            values.append(None)
        company = cell_text(values[0])
        number = cell_text(values[1])
        if company == "" and number == "" and (values[2] is None or str(values[2]).strip() == ""):
            continue
        paise, amount, error = parse_amount(values[2])
        if error or paise is None or amount is None:
            invalid.append(InvalidRow(offset, company, number, cell_text(values[2]), error or "Invalid amount"))
            continue
        bills.append(Bill(offset, company, number, paise, amount))

    counts = Counter(bill.number for bill in bills if bill.number)
    duplicated = {number for number, count in counts.items() if count > 1}
    for bill in bills:
        if bill.number in duplicated:
            bill.duplicate = True
    return WorkbookData(bills, invalid, sheet_name, had_header)


def _find_pair(bills: list[Bill], target: int):
    seen = {}
    for bill in bills:
        need = target - bill.paise
        other = seen.get(need)
        if other is not None and other.row != bill.row:
            return [other, bill]
        seen.setdefault(bill.paise, bill)
    return None


def _find_triple(bills: list[Bill], target: int, state: RunState):
    order = sorted(bills, key=lambda bill: bill.paise)
    for index, first in enumerate(order):
        if index % 25 == 0 and state.expired():
            return None, False
        if first.paise >= target:
            break
        seen = {}
        for second in order[index + 1 :]:
            need = target - first.paise - second.paise
            if need < 0:
                break
            third = seen.get(need)
            if third is not None:
                return [first, second, third], True
            seen.setdefault(second.paise, second)
    return None, True


def _dfs_sorted(bills: list[Bill], target: int, size: int, descending: bool, budget: int, state: RunState):
    items = sorted(bills, key=lambda bill: bill.paise, reverse=descending)
    count = len(items)
    if count < size:
        return None, True
    prefix = [0]
    for bill in items:
        prefix.append(prefix[-1] + bill.paise)
    found = []
    path = []
    nodes = 0
    stopped = False

    def rec(start: int, left: int, need: int) -> None:
        nonlocal nodes, stopped
        if found or stopped:
            return
        nodes += 1
        if nodes % 3000 == 0 and state.expired():
            stopped = True
            return
        if nodes > budget:
            stopped = True
            return
        if left == 0:
            if need == 0:
                found.append(path.copy())
            return
        if need <= 0 or count - start < left:
            return
        if descending:
            max_sum = prefix[start + left] - prefix[start]
            min_sum = prefix[count] - prefix[count - left]
            if need > max_sum or need < min_sum:
                return
        else:
            min_sum = prefix[start + left] - prefix[start]
            max_sum = prefix[count] - prefix[count - left]
            if need < min_sum or need > max_sum:
                return
        last = count - left + 1
        for index in range(start, last):
            amount = items[index].paise
            if descending:
                if amount > need:
                    continue
                if index + left <= count and prefix[index + left] - prefix[index] < need:
                    return
            else:
                if amount > need:
                    break
                if prefix[index + left] - prefix[index] > need:
                    return
            path.append(items[index])
            rec(index + 1, left - 1, need - amount)
            path.pop()
            if found or stopped:
                return

    rec(0, size, target)
    if found:
        return found[0], False
    return None, not stopped


def _dfs_shuffled(bills: list[Bill], target: int, size: int, rng: random.Random, budget: int, state: RunState):
    items = [bill for bill in bills if bill.paise < target]
    if len(items) < size:
        return None
    rng.shuffle(items)
    found = []
    path = []
    nodes = 0
    stopped = False

    def rec(start: int, left: int, need: int) -> None:
        nonlocal nodes, stopped
        if found or stopped:
            return
        nodes += 1
        if nodes % 2000 == 0 and state.expired():
            stopped = True
            return
        if nodes > budget:
            stopped = True
            return
        if left == 0:
            if need == 0:
                found.append(path.copy())
            return
        if need <= 0 or len(items) - start < left:
            return
        width = len(items) - start
        step = 1 if width <= 40 else max(1, width // 24)
        for index in range(start, len(items) - left + 1, step):
            amount = items[index].paise
            if amount >= need and left > 1:
                continue
            if amount > need:
                continue
            path.append(items[index])
            rec(index + 1, left - 1, need - amount)
            path.pop()
            if found or stopped:
                return

    rec(0, size, target)
    return found[0] if found else None


def search_one(bills: list[Bill], target: int, size: int, state: RunState, rng: random.Random):
    if len(bills) < size:
        return None, True
    if size == 2:
        return _find_pair(bills, target), True
    if size == 3:
        return _find_triple(bills, target, state)
    budget = max(80000, 400000 // max(1, size - 2))
    found, finished = _dfs_sorted(bills, target, size, True, budget, state)
    if found is not None or finished or state.expired():
        return found, finished
    found, finished = _dfs_sorted(bills, target, size, False, budget, state)
    if found is not None or finished or state.expired():
        return found, finished
    for _ in range(4):
        if state.expired():
            return None, False
        found = _dfs_shuffled(bills, target, size, rng, min(100000, budget), state)
        if found is not None:
            return found, False
    return None, False


def greedy_pack(bills: list[Bill], sizes: list[int], targets: list[int], state: RunState, rng: random.Random):
    pool = list(bills)
    combos = []
    dead = set()
    size_order = list(sizes)
    target_order = sorted(targets, reverse=True)
    limit = len(pool)
    while pool and len(combos) < limit and not state.expired():
        found = None
        found_target = None
        for target in target_order:
            for size in size_order:
                if (target, size) in dead or len(pool) < size:
                    continue
                combo, exhaustive = search_one(pool, target, size, state, rng)
                if combo and sum(bill.paise for bill in combo) == target and len(combo) == size:
                    found = combo
                    found_target = target
                    break
                if exhaustive:
                    dead.add((target, size))
            if found:
                break
        if not found:
            break
        rows = {bill.row for bill in found}
        pool = [bill for bill in pool if bill.row not in rows]
        combos.append(Combo([bill for bill in found], found_target))
        state.report(f"Found {len(combos)} combos, {sum(len(item.bills) for item in combos)} bills used")
    return combos, pool


def _pack_score(combos: list[Combo]) -> tuple:
    bills_used = sum(len(combo.bills) for combo in combos)
    amount_used = sum(combo.target_paise for combo in combos)
    return bills_used, amount_used, -len(combos)


def absorb_remainder(combos: list[Combo], remaining: list[Bill], sizes: list[int], targets: list[int], state: RunState, rng: random.Random):
    if not remaining or not combos or len(remaining) >= min(sizes) or state.expired():
        return combos, remaining
    rounds = 0
    while remaining and rounds < 25 and not state.expired():
        rounds += 1
        improved = False
        ordered = sorted(combos, key=lambda combo: (len(combo.bills), combo.target_paise), reverse=True)
        groups = [[combo] for combo in ordered[:40]]
        if len(ordered) >= 2:
            groups.extend([ordered[index], ordered[index + 1]] for index in range(min(12, len(ordered) - 1)))
        for group in groups:
            if state.expired():
                break
            freed_rows = {bill.row for combo in group for bill in combo.bills}
            pool = list(remaining) + [bill for combo in group for bill in combo.bills]
            best_local = None
            if state.expired():
                break
            packed, left = greedy_pack(pool, sizes, targets, state, rng)
            score = _pack_score(packed)
            if best_local is None or score > best_local[0]:
                best_local = (score, packed, left)
            if best_local is None:
                continue
            old_bills = sum(len(combo.bills) for combo in group)
            new_bills = best_local[0][0]
            if new_bills > old_bills:
                combos = [combo for combo in combos if combo not in group] + best_local[1]
                remaining = best_local[2]
                improved = True
                state.report(f"Rearranged groups. Bills used: {sum(len(item.bills) for item in combos)}")
                break
        if not improved:
            break
    return combos, remaining


def make_combos(data: WorkbookData, sizes: list[int], targets: list[int], time_limit: float, cancel: threading.Event | None = None, progress=None) -> SearchResult:
    cancel = cancel or threading.Event()
    started = time.perf_counter()
    state = RunState(started + max(1.0, float(time_limit)), cancel, progress, started, max(1.0, float(time_limit)))
    rng = random.Random()
    best_combos: list[Combo] = []
    best_left = list(data.bills)
    state.report(f"Each combo will use {', '.join(str(size) for size in sizes)} bills, in that order")
    combos, left = greedy_pack(data.bills, sizes, targets, state, rng)
    if state.time_left() > 0.15:
        combos, left = absorb_remainder(combos, left, sizes, targets, state, rng)
    best_combos, best_left = combos, left
    if best_left and not state.expired():
        state.report("Searching again with the same bill count")
        for seed in range(3):
            if state.expired() or not best_left:
                break
            rng.seed(1000 + seed)
            local = RunState(min(state.deadline, time.perf_counter() + max(2.0, state.time_left() / 3)), cancel, progress, started, state.limit)
            shuffled = list(data.bills)
            rng.shuffle(shuffled)
            combos, left = greedy_pack(shuffled, sizes, targets, local, rng)
            if local.time_left() > 0.1:
                combos, left = absorb_remainder(combos, left, sizes, targets, local, rng)
            if _pack_score(combos) > _pack_score(best_combos):
                best_combos, best_left = combos, left

    best_combos.sort(key=lambda combo: (-combo.target_paise, min(bill.row for bill in combo.bills)))
    for number, combo in enumerate(best_combos, start=1):
        combo.bills.sort(key=lambda bill: bill.row)
        combo.number = number
    all_used = len(best_left) == 0 and len(data.bills) > 0
    if cancel.is_set():
        note = "Cancelled."
    elif all_used:
        note = "All valid bills were used in exact combos."
    else:
        note = "Best result found within the time limit. Global optimality is not proven."
    return SearchResult(best_combos, best_left, data.invalid, data.had_header, data.sheet_name, note, all_used, cancel.is_set())


def validate_solution(data: WorkbookData, result: SearchResult, sizes: list[int], targets: set[int]) -> list[str]:
    errors = []
    used_rows = []
    used_amount = 0
    for combo in result.combos:
        count = len(combo.bills)
        total = sum(bill.paise for bill in combo.bills)
        if count not in sizes:
            errors.append(f"Combo {combo.number} has {count} bills, which is not allowed.")
        if total != combo.target_paise or combo.target_paise not in targets:
            errors.append(f"Combo {combo.number} does not exactly match its target.")
        used_rows.extend(bill.row for bill in combo.bills)
        used_amount += total
    if len(used_rows) != len(set(used_rows)):
        errors.append("A bill row was used more than once.")
    remaining_rows = [bill.row for bill in result.remaining]
    if len(remaining_rows) != len(set(remaining_rows)):
        errors.append("A remaining bill was listed more than once.")
    if set(used_rows) & set(remaining_rows):
        errors.append("A bill is both matched and remaining.")
    expected = {bill.row for bill in data.bills}
    if set(used_rows) | set(remaining_rows) != expected:
        errors.append("Some original bills are missing from the result.")
    invalid_rows = {row.row for row in data.invalid}
    if invalid_rows & expected:
        errors.append("An invalid row was also treated as a valid bill.")
    valid_amount = sum(bill.paise for bill in data.bills)
    remain_amount = sum(bill.paise for bill in result.remaining)
    if used_amount + remain_amount != valid_amount:
        errors.append("Utilized amount plus remaining amount does not equal the input amount.")
    by_row = {bill.row: bill for bill in data.bills}
    for combo in result.combos:
        for bill in combo.bills:
            original = by_row[bill.row]
            if bill.paise != original.paise or bill.amount != original.amount or bill.number != original.number:
                errors.append(f"Row {bill.row} was changed.")
    for index, combo in enumerate(result.combos):
        if index > 0 and combo.target_paise > result.combos[index - 1].target_paise:
            errors.append("Combos are not sorted from the largest target to the smallest.")
        if combo.number != index + 1:
            errors.append("Combo numbers are not sequential after sorting.")
    return errors


def next_output_path(source: Path, overwrite: bool) -> Path:
    folder = source.parent
    primary = folder / f"{source.stem}{OUTPUT_SUFFIX}.xlsx"
    if overwrite or not primary.exists():
        return primary
    number = 2
    while True:
        candidate = folder / f"{source.stem}{OUTPUT_SUFFIX}_{number}.xlsx"
        if not candidate.exists():
            return candidate
        number += 1


def _style_header(cell) -> None:
    cell.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _apply_widths(sheet, widths: dict) -> None:
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width


def write_workbook(path: Path, source_name: str, data: WorkbookData, result: SearchResult) -> None:
    book = Workbook()
    combos = book.active
    combos.title = "Bill Combos"
    remaining = book.create_sheet("Remaining Bills")
    summary = book.create_sheet("Summary")
    _write_combos(combos, result)
    _write_remaining(remaining, result)
    _write_summary(summary, source_name, data, result)
    book.properties.title = APP_TITLE
    book.properties.creator = APP_TITLE
    temporary = path.with_name(path.name + ".tmp")
    try:
        book.save(temporary)
        os.replace(temporary, path)
    finally:
        if temporary.exists():
            temporary.unlink(missing_ok=True)
        book.close()


def _write_combos(sheet, result: SearchResult) -> None:
    headers = ["Company Name / Original Information", "Bill Number", "Bill Amount", "Combo Number", "Combo Amount"]
    sheet.append(headers)
    for cell in sheet[1]:
        _style_header(cell)
    sheet.row_dimensions[1].height = 22
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = "A1:E1"
    sheet.sheet_properties.tabColor = "1F4E79"
    duplicate_fill = PatternFill("solid", fgColor="FFF2CC")
    alt_fill = PatternFill("solid", fgColor="F7F9FC")
    bottom = Side(style="medium", color="1F4E79")
    amount_font = Font(name="Calibri", bold=True, color="1F4E79", size=12)
    normal = Font(name="Calibri", size=11)
    for combo in result.combos:
        start = sheet.max_row + 1
        for index, bill in enumerate(combo.bills):
            first = index == 0
            last = index == len(combo.bills) - 1
            sheet.append(
                [
                    safe_text(bill.company),
                    safe_text(bill.number),
                    float(bill.amount),
                    combo.number if first else None,
                    float(combo.target_amount) if last else None,
                ]
            )
            row = sheet.max_row
            for cell in sheet[row]:
                cell.font = normal
                if combo.number % 2 == 0:
                    cell.fill = alt_fill
            sheet.cell(row, 3).number_format = "#,##0.00"
            sheet.cell(row, 3).alignment = Alignment(horizontal="right")
            if bill.duplicate:
                sheet.cell(row, 2).fill = duplicate_fill
            if last:
                amount_cell = sheet.cell(row, 5)
                amount_cell.font = amount_font
                amount_cell.number_format = '"₹"#,##0.00'
                amount_cell.alignment = Alignment(horizontal="right")
                for column in range(1, 6):
                    cell = sheet.cell(row, column)
                    cell.border = Border(
                        left=cell.border.left,
                        right=cell.border.right,
                        top=cell.border.top,
                        bottom=bottom,
                    )
        sheet.row_dimensions[start].height = 18
    if sheet.max_row == 1:
        sheet["A2"] = "No exact combo was found."
        sheet["A2"].font = Font(name="Calibri", italic=True, color="666666")
    else:
        sheet.auto_filter.ref = f"A1:E{sheet.max_row}"
    _apply_widths(sheet, {"A": 42, "B": 22, "C": 16, "D": 16, "E": 18})
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.sheet_view.showGridLines = False
    sheet.oddHeader.left.text = APP_TITLE
    sheet.print_title_rows = "1:1"


def _write_remaining(sheet, result: SearchResult) -> None:
    headers = ["Company Name / Original Information", "Bill Number", "Bill Amount"]
    sheet.append(headers)
    for cell in sheet[1]:
        _style_header(cell)
    sheet.freeze_panes = "A2"
    sheet.sheet_properties.tabColor = "C65911"
    normal = Font(name="Calibri", size=11)
    duplicate_fill = PatternFill("solid", fgColor="FFF2CC")
    for bill in sorted(result.remaining, key=lambda item: item.row):
        sheet.append([safe_text(bill.company), safe_text(bill.number), float(bill.amount)])
        row = sheet.max_row
        for cell in sheet[row]:
            cell.font = normal
        sheet.cell(row, 3).number_format = "#,##0.00"
        if bill.duplicate:
            sheet.cell(row, 2).fill = duplicate_fill
    last_data = sheet.max_row
    total = sum(bill.paise for bill in result.remaining)
    sheet.append([])
    sheet.append(["Total Remaining Amount", "", float(paise_to_rupees(total)) if result.remaining else 0])
    total_row = sheet.max_row
    sheet.cell(total_row, 1).font = Font(name="Calibri", bold=True, size=11)
    sheet.cell(total_row, 3).font = Font(name="Calibri", bold=True, size=12, color="C65911")
    sheet.cell(total_row, 3).number_format = '"₹"#,##0.00'
    if last_data >= 1:
        sheet.auto_filter.ref = f"A1:C{max(1, last_data)}"
    _apply_widths(sheet, {"A": 42, "B": 22, "C": 24})
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = "1:1"


def _write_summary(sheet, source_name: str, data: WorkbookData, result: SearchResult) -> None:
    sheet.sheet_properties.tabColor = "548235"
    sheet.sheet_view.showGridLines = False
    sheet.merge_cells("A1:B1")
    sheet["A1"] = APP_TITLE
    sheet["A1"].font = Font(name="Calibri", bold=True, color="1F4E79", size=16)
    sheet.merge_cells("A2:B2")
    sheet["A2"] = "Exact combinations in integer paise. Original bills are not changed."
    sheet["A2"].font = Font(name="Calibri", italic=True, color="666666", size=10)
    used_bills = sum(len(combo.bills) for combo in result.combos)
    used_amount = sum(combo.target_paise for combo in result.combos)
    valid_amount = sum(bill.paise for bill in data.bills)
    remain_amount = sum(bill.paise for bill in result.remaining)
    valid_count = len(data.bills)
    percent = (Decimal(used_bills) * Decimal(100) / Decimal(valid_count)).quantize(Decimal("0.01")) if valid_count else Decimal("0.00")
    duplicate_rows = sum(1 for bill in data.bills if bill.duplicate)
    metrics = [
        ("Source file", source_name),
        ("Worksheet read", data.sheet_name),
        ("Header row detected", "Yes" if data.had_header else "No"),
        ("Total input bills", len(data.bills) + len(data.invalid)),
        ("Valid bills", valid_count),
        ("Invalid bills", len(data.invalid)),
        ("Total input amount (valid bills)", float(paise_to_rupees(valid_amount))),
        ("Total combinations generated", len(result.combos)),
        ("Total bills utilized", used_bills),
        ("Total utilized amount", float(paise_to_rupees(used_amount))),
        ("Remaining bill count", len(result.remaining)),
        ("Remaining bill amount", float(paise_to_rupees(remain_amount))),
        ("Bill utilization percentage", float(percent)),
        ("Duplicate bill numbers flagged", duplicate_rows),
        ("Result note", result.note),
    ]
    header_row = 4
    for column, title in ((1, "Metric"), (2, "Value")):
        cell = sheet.cell(header_row, column, title)
        _style_header(cell)
    money_labels = {
        "Total input amount (valid bills)",
        "Total utilized amount",
        "Remaining bill amount",
    }
    for offset, (label, value) in enumerate(metrics, start=1):
        sheet.cell(header_row + offset, 1, label).font = Font(name="Calibri", bold=True, size=11)
        value_cell = sheet.cell(header_row + offset, 2, value)
        value_cell.font = Font(name="Calibri", size=11)
        value_cell.alignment = Alignment(wrap_text=True, vertical="center")
        if label in money_labels:
            value_cell.number_format = '"₹"#,##0.00'
        elif label == "Bill utilization percentage":
            value_cell.number_format = '0.00"%"'
    target_header = header_row + len(metrics) + 2
    sheet.cell(target_header, 1, "Target-wise result").font = Font(name="Calibri", bold=True, color="1F4E79", size=13)
    for column, title in enumerate(("Target Amount", "Combinations", "Bills Used", "Total Amount"), start=1):
        cell = sheet.cell(target_header + 1, column, title)
        _style_header(cell)
    grouped = defaultdict(list)
    for combo in result.combos:
        grouped[combo.target_paise].append(combo)
    row = target_header + 2
    for target in sorted(grouped, reverse=True):
        items = grouped[target]
        bills_used = sum(len(combo.bills) for combo in items)
        sheet.cell(row, 1, float(paise_to_rupees(target))).number_format = '"₹"#,##0.00'
        sheet.cell(row, 2, len(items))
        sheet.cell(row, 3, bills_used)
        sheet.cell(row, 4, float(paise_to_rupees(target * len(items)))).number_format = '"₹"#,##0.00'
        for column in range(1, 5):
            sheet.cell(row, column).font = Font(name="Calibri", size=11)
        row += 1
    if not grouped:
        sheet.cell(row, 1, "No combinations").font = Font(name="Calibri", italic=True, size=11)
        row += 1
    row += 1
    sheet.cell(row, 1, "Invalid records").font = Font(name="Calibri", bold=True, color="1F4E79", size=13)
    row += 1
    if not data.invalid:
        sheet.cell(row, 1, "None").font = Font(name="Calibri", size=11)
    else:
        for column, title in enumerate(("Excel Row", "Company", "Bill Number", "Raw Value", "Reason"), start=1):
            cell = sheet.cell(row, column, title)
            _style_header(cell)
        for item in data.invalid:
            row += 1
            values = [item.row, safe_text(item.company), safe_text(item.number), safe_text(item.raw), item.reason]
            for column, value in enumerate(values, start=1):
                cell = sheet.cell(row, column, value)
                cell.font = Font(name="Calibri", size=11)
    sheet.freeze_panes = "A5"
    sheet.row_dimensions[1].height = 24
    for column, width in {"A": 46, "B": 78, "C": 18, "D": 22, "E": 42}.items():
        sheet.column_dimensions[column].width = width
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.print_title_rows = "1:1"


def build_output(source: Path, sizes: list[int], targets: list[int], seconds: float, overwrite: bool, cancel: threading.Event, progress) -> tuple[Path, SearchResult]:
    before = source.read_bytes()
    data = read_workbook(source)
    if not data.bills and not data.invalid:
        raise ValueError("The Excel file has no bill rows.")
    result = make_combos(data, sizes, targets, seconds, cancel, progress)
    if cancel.is_set():
        result.cancelled = True
        return source, result
    errors = validate_solution(data, result, sizes, set(targets))
    if errors:
        raise ValueError("The result failed validation and was not saved.\n" + "\n".join(errors))
    destination = next_output_path(source, overwrite)
    if destination.resolve() == source.resolve():
        raise ValueError("Refusing to overwrite the original Excel file.")
    write_workbook(destination, source.name, data, result)
    if source.read_bytes() != before:
        raise ValueError("The original Excel file was modified. The new file was still saved separately.")
    return destination, result


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x560")
        self.minsize(680, 500)
        self.configure(bg="#F4F7FB")
        settings = load_settings()
        self.file_path = tk.StringVar(value="No file selected")
        self.selected: Path | None = None
        self.output_path: Path | None = None
        self.sizes_var = tk.StringVar(value=str(settings.get("bills_per_combo", DEFAULT_SIZES)))
        self.targets_var = tk.StringVar(value=str(settings.get("target_amounts", DEFAULT_TARGETS)))
        try:
            seconds = int(settings.get("time_limit_seconds", DEFAULT_SECONDS))
        except (TypeError, ValueError):
            seconds = DEFAULT_SECONDS
        self.seconds_var = tk.StringVar(value=str(seconds))
        self.status_var = tk.StringVar(value="Select an Excel file, then click MAKE COMBO.")
        self.worker: threading.Thread | None = None
        self.cancel_event = threading.Event()
        self.events: queue.Queue = queue.Queue()
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._close)

    def _build(self) -> None:
        header = tk.Frame(self, bg="#1F4E79")
        header.pack(fill="x")
        tk.Label(header, text=APP_TITLE, bg="#1F4E79", fg="white", font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=16, pady=(12, 0))
        tk.Label(
            header,
            text="Exact offline bill combinations. The original Excel file is never changed.",
            bg="#1F4E79",
            fg="#D6E3F0",
            font=("Segoe UI", 9),
        ).pack(anchor="w", padx=16, pady=(0, 12))

        body = tk.Frame(self, bg="#F4F7FB")
        body.pack(fill="both", expand=True, padx=16, pady=12)
        self._field(body, "Enter Bills Per Combo", self.sizes_var, "Type the bill count. 5 means every combo has exactly 5 bills. 4,5 means 4 bills first, then 5 only if 4 cannot match.")
        self._field(body, "Target Combo Amounts", self.targets_var, "Example: 25000,20000,15000,10000,5000. Amounts are in rupees.")
        self._field(body, "Time Limit (seconds)", self.seconds_var, "The best exact result found before this limit is saved. 1 to 600.")

        file_row = tk.Frame(body, bg="#F4F7FB")
        file_row.pack(fill="x", pady=(8, 4))
        ttk.Button(file_row, text="Select Excel File", command=self._choose_file).pack(side="left")
        tk.Label(file_row, textvariable=self.file_path, bg="#F4F7FB", fg="#333333", anchor="w", font=("Segoe UI", 9)).pack(side="left", padx=10)

        actions = tk.Frame(body, bg="#F4F7FB")
        actions.pack(fill="x", pady=8)
        self.make_button = tk.Button(
            actions,
            text="MAKE COMBO",
            command=self._start,
            bg="#1F4E79",
            fg="white",
            activebackground="#163A5F",
            activeforeground="white",
            relief="flat",
            padx=16,
            pady=6,
            font=("Segoe UI", 11, "bold"),
        )
        self.make_button.pack(side="left")
        self.cancel_button = ttk.Button(actions, text="Cancel", command=self._cancel, state="disabled")
        self.cancel_button.pack(side="left", padx=8)

        self.progress = ttk.Progressbar(body, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(8, 4))
        tk.Label(body, textvariable=self.status_var, bg="#F4F7FB", fg="#1A1A1A", justify="left", anchor="w", wraplength=700, font=("Segoe UI", 9)).pack(fill="x")

        outputs = tk.Frame(body, bg="#F4F7FB")
        outputs.pack(fill="x", pady=12)
        self.open_file_button = ttk.Button(outputs, text="Open Output Excel", command=self._open_file, state="disabled")
        self.open_file_button.pack(side="left")
        self.open_folder_button = ttk.Button(outputs, text="Open Output Folder", command=self._open_folder, state="disabled")
        self.open_folder_button.pack(side="left", padx=8)

    def _field(self, parent, label: str, variable: tk.StringVar, hint: str) -> None:
        frame = tk.Frame(parent, bg="#F4F7FB")
        frame.pack(fill="x", pady=4)
        tk.Label(frame, text=label, bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        ttk.Entry(frame, textvariable=variable).pack(fill="x", pady=2)
        tk.Label(frame, text=hint, bg="#F4F7FB", fg="#667085", font=("Segoe UI", 8)).pack(anchor="w")

    def _choose_file(self) -> None:
        chosen = filedialog.askopenfilename(title="Select bill Excel file", filetypes=[("Excel workbook", "*.xlsx")])
        if not chosen:
            return
        self.selected = Path(chosen)
        self.file_path.set(str(self.selected))

    def _remember(self) -> None:
        try:
            seconds = int(self.seconds_var.get().strip())
        except ValueError:
            seconds = DEFAULT_SECONDS
        save_settings(self.sizes_var.get(), self.targets_var.get(), seconds)

    def _start(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        if self.selected is None or not self.selected.exists():
            messagebox.showwarning(APP_TITLE, "Select an Excel .xlsx file first.")
            return
        try:
            sizes = parse_sizes(self.sizes_var.get())
            targets = parse_targets(self.targets_var.get())
            seconds = int(self.seconds_var.get().strip())
            if seconds < 1 or seconds > 600:
                raise ValueError("Time limit must be from 1 to 600 seconds.")
        except ValueError as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        self._remember()
        primary = self.selected.with_name(f"{self.selected.stem}{OUTPUT_SUFFIX}.xlsx")
        overwrite = False
        if primary.exists():
            answer = messagebox.askyesnocancel(
                APP_TITLE,
                f"{primary.name} already exists.\n\nYes: overwrite that file\nNo: save a new numbered file\nCancel: do not continue",
            )
            if answer is None:
                return
            overwrite = bool(answer)
        self.cancel_event = threading.Event()
        self.progress["value"] = 0
        self.status_var.set("Reading the Excel file...")
        self.make_button.configure(state="disabled")
        self.cancel_button.configure(state="normal")
        self.open_file_button.configure(state="disabled")
        self.open_folder_button.configure(state="disabled")

        def worker() -> None:
            try:
                destination, result = build_output(
                    self.selected,
                    sizes,
                    targets,
                    seconds,
                    overwrite,
                    self.cancel_event,
                    lambda fraction, message: self.events.put(("progress", fraction, message)),
                )
                if result.cancelled:
                    self.events.put(("cancelled", None))
                else:
                    used = sum(len(combo.bills) for combo in result.combos)
                    valid = used + len(result.remaining)
                    message = (
                        f"Saved {len(result.combos)} combos. Bills used: {used} of {valid}. "
                        f"{result.note} File: {destination.name}"
                    )
                    self.events.put(("done", str(destination), message))
            except Exception as exc:
                self.events.put(("error", str(exc)))

        self.worker = threading.Thread(target=worker, daemon=True)
        self.worker.start()
        self.after(100, self._poll)

    def _poll(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "progress":
                    _kind, fraction, message = event
                    self.progress["value"] = max(0, min(100, int(fraction * 100)))
                    self.status_var.set(message)
                elif kind == "done":
                    self.output_path = Path(event[1])
                    self.progress["value"] = 100
                    self.status_var.set(event[2])
                    self._idle()
                    self.open_file_button.configure(state="normal")
                    self.open_folder_button.configure(state="normal")
                    return
                elif kind == "cancelled":
                    self.progress["value"] = 0
                    self.status_var.set("Cancelled. No file was saved.")
                    self._idle()
                    return
                elif kind == "error":
                    self.progress["value"] = 0
                    self.status_var.set("The combo file was not saved.")
                    self._idle()
                    messagebox.showerror(APP_TITLE, event[1])
                    return
        except queue.Empty:
            pass
        if self.worker and self.worker.is_alive():
            self.after(100, self._poll)
        else:
            self._idle()

    def _idle(self) -> None:
        self.make_button.configure(state="normal")
        self.cancel_button.configure(state="disabled")

    def _cancel(self) -> None:
        self.cancel_event.set()
        self.status_var.set("Cancelling after the current search step...")

    def _open_file(self) -> None:
        if self.output_path and self.output_path.exists():
            os.startfile(self.output_path)

    def _open_folder(self) -> None:
        if self.output_path:
            os.startfile(self.output_path.parent)

    def _close(self) -> None:
        self._remember()
        if self.worker and self.worker.is_alive():
            self.cancel_event.set()
        self.destroy()


def main() -> None:
    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass
    App().mainloop()


if __name__ == "__main__":
    main()
