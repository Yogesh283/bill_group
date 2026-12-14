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
        "group_bill_count": "",
        "group_size": "5",
        "group_target": "20000",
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


def save_settings(sizes_text: str, targets_text: str, seconds: int, grouping: dict | None = None) -> None:
    grouping = grouping or {}
    payload = {
        "bills_per_combo": sizes_text.strip(),
        "target_amounts": targets_text.strip(),
        "time_limit_seconds": int(seconds),
        "group_bill_count": str(grouping.get("group_bill_count", "")).strip(),
        "group_size": str(grouping.get("group_size", "5")).strip() or "5",
        "group_target": str(grouping.get("group_target", "20000")).strip() or "20000",
    }
    settings_path().write_text(json.dumps(payload, indent=2), encoding="utf-8")


def _header_amount(value) -> bool:
    """True only for spreadsheet column titles, not invalid amount cells."""
    if value is None or isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        return False
    text = str(value).strip()
    if not text or not any(ch.isalpha() for ch in text):
        return False
    if any(character.isdigit() for character in text):
        return False
    lowered = text.lower()
    header_tokens = (
        "amount",
        "bill amount",
        "total amount",
        "company name",
        "company",
        "department",
        "description",
        "bill number",
        "bill no",
        "kno",
        "group",
    )
    if lowered in header_tokens or any(token == lowered for token in header_tokens):
        return True
    if "amount" in lowered and len(lowered) <= 24:
        return True
    return False


_LAYOUT_CLASSIC = {"company": 0, "number": 1, "amount": 2}
_LAYOUT_KNO = {"company": 2, "number": 0, "amount": 1}


def _pad_row(row, width: int = 4) -> list:
    values = list(row) if row else []
    while len(values) < width:
        values.append(None)
    return values


def _row_empty(values: list) -> bool:
    return all(cell is None or str(cell).strip() == "" for cell in values)


def _is_metadata_row(values: list) -> bool:
    label = cell_text(values[0]).strip().lower()
    if not label:
        return False
    markers = ("left out records", "left out bills", "remaining bills", "total remaining", "bill combos", "summary")
    return any(marker in label for marker in markers)


def _looks_like_bill_number(value) -> bool:
    text = cell_text(value)
    if not text:
        return False
    if text.replace(".", "").isdigit():
        return True
    if len(text) >= 4 and sum(character.isdigit() for character in text) >= len(text) - 1:
        return True
    return False


def _infer_layout(values: list) -> dict[str, int] | None:
    values = _pad_row(values)
    _, _, err_amount_c = parse_amount(values[2])
    _, _, err_amount_b = parse_amount(values[1])
    if err_amount_c is None:
        return dict(_LAYOUT_CLASSIC)
    if err_amount_b is None and _looks_like_bill_number(values[0]):
        return dict(_LAYOUT_KNO)
    return None


def _layout_from_header(values: list) -> dict[str, int] | None:
    labels = [cell_text(cell).strip().lower() for cell in _pad_row(values, 8)]
    if not any(labels):
        return None
    amount_i = number_i = company_i = None
    for index, label in enumerate(labels):
        if not label:
            continue
        if "amount" in label and "total" not in label and "remaining" not in label:
            amount_i = index if amount_i is None else amount_i
        if label in {"kno", "bill number", "bill no", "billno"} or "bill number" in label:
            number_i = index
        if any(word in label for word in ("company", "department", "description", "vendor")):
            company_i = index
    if amount_i is None:
        return None
    if number_i is None:
        for index, label in enumerate(labels):
            if index != amount_i and label and "amount" not in label and label not in {"group", "description"}:
                if label in {"kno", "bill number", "bill no"}:
                    number_i = index
                    break
        if number_i is None:
            for index in range(len(labels)):
                if index not in {amount_i, company_i}:
                    number_i = index
                    break
    if company_i is None:
        for index in range(len(labels)):
            if index not in {amount_i, number_i}:
                company_i = index
                break
    return {"company": company_i if company_i is not None else 0, "number": number_i if number_i is not None else 0, "amount": amount_i}


def _choose_layout(rows: list) -> dict[str, int]:
    votes = {_LAYOUT_CLASSIC["amount"]: 0, _LAYOUT_KNO["amount"]: 0}
    header_maps: list[dict[str, int]] = []
    for row in rows:
        values = _pad_row(row)
        if _row_empty(values) or _is_metadata_row(values):
            continue
        header_map = _layout_from_header(values)
        if header_map is not None and _header_amount(values[header_map["amount"]]):
            header_maps.append(header_map)
        inferred = _infer_layout(values)
        if inferred is None:
            continue
        if inferred["amount"] == _LAYOUT_CLASSIC["amount"]:
            votes[_LAYOUT_CLASSIC["amount"]] += 1
        else:
            votes[_LAYOUT_KNO["amount"]] += 1
    if votes[_LAYOUT_KNO["amount"]] > votes[_LAYOUT_CLASSIC["amount"]]:
        chosen = dict(_LAYOUT_KNO)
    elif votes[_LAYOUT_CLASSIC["amount"]] > 0:
        chosen = dict(_LAYOUT_CLASSIC)
    else:
        chosen = dict(_LAYOUT_CLASSIC)
    if header_maps:
        best_map = None
        best_score = -1
        for candidate in header_maps:
            score = sum(
                1
                for row in rows
                if not _row_empty(_pad_row(row))
                and not _is_metadata_row(_pad_row(row))
                and parse_amount(_pad_row(row)[candidate["amount"]])[2] is None
            )
            if score > best_score:
                best_score = score
                best_map = candidate
        if best_map and best_score > 0:
            chosen = best_map
    if votes[_LAYOUT_CLASSIC["amount"]] == 0 and votes[_LAYOUT_KNO["amount"]] == 0:
        raise ValueError("The Excel file has no bill rows with usable amounts.")
    return chosen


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

    indices = _choose_layout(rows)
    had_header = False
    bills = []
    invalid = []
    for offset, row in enumerate(rows, start=1):
        values = _pad_row(row, max(indices.values()) + 2)
        if _row_empty(values) or _is_metadata_row(values):
            continue
        if _header_amount(values[indices["amount"]]):
            had_header = True
            continue
        company = cell_text(values[indices["company"]])
        number = cell_text(values[indices["number"]])
        amount_cell = values[indices["amount"]]
        if company == "" and number == "" and (amount_cell is None or str(amount_cell).strip() == ""):
            continue
        number_label = number.strip().lower()
        if number_label in {"kno", "bill number", "bill amount"}:
            had_header = True
            continue
        paise, amount, error = parse_amount(amount_cell)
        if error or paise is None or amount is None:
            invalid.append(InvalidRow(offset, company, number, cell_text(amount_cell), error or "Invalid amount"))
            continue
        bills.append(Bill(offset, company, number, paise, amount))
    if not bills and not invalid:
        raise ValueError("The Excel file has no bill rows.")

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


GROUP_EXACT_MAX_BILLS = 28


@dataclass
class GroupRun:
    bills: list[Bill]
    invalid: list[InvalidRow]
    combos: list[Combo]
    remaining: list[Bill]
    reasons: dict[int, str]
    note: str
    processed: int
    cancelled: bool = False
    optimality_proven: bool = False


def parse_group_inputs(count_text: str, size_text: str, target_text: str) -> tuple[int | None, int, int]:
    raw_count = "" if count_text is None else str(count_text).strip()
    bill_count = None
    if raw_count:
        if not raw_count.isdigit() or int(raw_count) < 1:
            raise ValueError("Total bill count must be a whole number of at least 1.")
        bill_count = int(raw_count)
    sizes = parse_sizes(size_text)
    if len(sizes) != 1:
        raise ValueError("Enter one bills-per-group number, such as 5.")
    targets = parse_targets(target_text)
    if len(targets) != 1:
        raise ValueError("Enter one target group amount, such as 20000.")
    return bill_count, sizes[0], targets[0]


def resolve_bill_count(bill_count: int | None, available: int) -> int:
    if available < 1:
        raise ValueError("The Excel file has no valid bill amounts.")
    if bill_count is None:
        return available
    if bill_count > available:
        raise ValueError(f"This file has {available} valid bills. Enter a total bill count up to {available}.")
    return bill_count


def _all_combos_from(pool: list[Bill], k: int, need: int, state: RunState, budget: list[int]) -> list[list[Bill]]:
    if budget[0] <= 0 or state.expired() or k < 0 or need < 0:
        return []
    if k == 0:
        return [[]] if need == 0 else []
    if k > len(pool):
        return []
    if k == 1:
        found = []
        for bill in pool:
            if bill.paise == need:
                found.append([bill])
                budget[0] -= 1
                if budget[0] <= 0:
                    break
        return found
    if k == 2:
        found = []
        for index, left in enumerate(pool):
            for right in pool[index + 1 :]:
                if left.paise + right.paise == need:
                    found.append([left, right])
                    budget[0] -= 1
                    if budget[0] <= 0:
                        return found
        return found
    found = []
    for index, first in enumerate(pool):
        if first.paise > need:
            continue
        for tail in _all_combos_from(pool[index + 1 :], k - 1, need - first.paise, state, budget):
            found.append([first] + tail)
            budget[0] -= 1
            if budget[0] <= 0:
                return found
    return found


def _combo_with_anchor(available: list[Bill], size: int, target: int, state: RunState, rng: random.Random) -> list[Bill] | None:
    if not available or state.expired():
        return None
    anchor = available[0]
    if size == 1:
        return [anchor] if anchor.paise == target else None
    need = target - anchor.paise
    if need < 0:
        return None
    tail, _finished = search_one(available[1:], need, size - 1, state, rng)
    if tail and len(tail) == size - 1 and sum(bill.paise for bill in tail) == need:
        return [anchor] + tail
    return None


def _combo_choices_with_anchor(available: list[Bill], size: int, target: int, state: RunState, rng: random.Random, limit: int = 8) -> list[list[Bill]]:
    choices: list[list[Bill]] = []
    seen: set[tuple[int, ...]] = set()
    for attempt in range(limit):
        if state.expired():
            break
        rng.seed(17 + attempt * 91)
        group = _combo_with_anchor(available, size, target, state, rng)
        if not group:
            continue
        key = tuple(sorted(bill.row for bill in group))
        if key in seen:
            continue
        seen.add(key)
        choices.append(group)
    remaining = _all_combos_from(available[1:], size - 1, target - available[0].paise, state, [12])
    anchor = available[0]
    for tail in remaining:
        key = tuple(sorted(bill.row for bill in [anchor] + tail))
        if key in seen:
            continue
        seen.add(key)
        choices.append([anchor] + tail)
        if len(choices) >= limit:
            break
    return choices


def _finish_group_combos(raw_groups: list[list[Bill]], target_paise: int) -> list[Combo]:
    combos = []
    for index, bills in enumerate(raw_groups, start=1):
        ordered = sorted(bills, key=lambda bill: bill.row)
        combos.append(Combo(ordered, target_paise, number=index))
    combos.sort(key=lambda combo: min(bill.row for bill in combo.bills))
    for index, combo in enumerate(combos, start=1):
        combo.number = index
    return combos


def _max_groups_exact(pool: list[Bill], size: int, target: int, state: RunState) -> tuple[list[Combo], list[Bill], bool]:
    best_groups: list[list[Bill]] = []
    best_count = 0
    rng = random.Random()

    def upper_bound(available: list[Bill], chosen: int) -> int:
        return chosen + len(available) // size

    def recurse(available: list[Bill], chosen: list[list[Bill]]) -> None:
        nonlocal best_groups, best_count
        if state.expired():
            return
        if upper_bound(available, len(chosen)) < best_count:
            return
        if len(chosen) > best_count:
            best_count = len(chosen)
            best_groups = [list(group) for group in chosen]
        if len(available) < size:
            return
        recurse(available[1:], chosen)
        if state.expired():
            return
        for group in _combo_choices_with_anchor(available, size, target, state, rng):
            if state.expired():
                return
            used = {bill.row for bill in group}
            next_pool = [bill for bill in available if bill.row not in used]
            recurse(next_pool, chosen + [group])

    recurse(list(pool), [])
    used = {bill.row for group in best_groups for bill in group}
    remaining = [bill for bill in pool if bill.row not in used]
    return _finish_group_combos(best_groups, target), remaining, not state.expired()


def _search_grouping(pool: list[Bill], size: int, target: int, time_limit: float, cancel: threading.Event, progress) -> tuple[list[Combo], list[Bill], bool, bool, str]:
    started = time.perf_counter()
    limit = max(1.0, float(time_limit))
    state = RunState(started + limit, cancel, progress, started, limit)
    if len(pool) <= GROUP_EXACT_MAX_BILLS:
        state.report("Searching every valid group to maximize the group count")
        combos, remaining, proven = _max_groups_exact(pool, size, target, state)
        if cancel.is_set():
            return combos, remaining, False, True, "Cancelled."
        if proven:
            return combos, remaining, True, False, f"Maximum number of groups proven ({len(combos)})."
        return combos, remaining, False, False, "Best result found within the time limit. Maximum number of groups is not proven."

    state.report("Searching with the configured time limit")
    subset = WorkbookData(pool, [], "", False)
    result = make_combos(subset, [size], [target], time_limit, cancel, progress)
    combos, remaining = result.combos, result.remaining
    if result.cancelled:
        return combos, remaining, False, True, "Cancelled."
    if result.all_bills_used and pool:
        return combos, remaining, True, False, f"All selected bills were grouped ({len(combos)} groups). Maximum number of groups is proven."
    timed_out = time.perf_counter() >= state.deadline
    if timed_out or "time limit" in result.note.lower():
        return combos, remaining, False, False, "Best result found within the time limit. Maximum number of groups is not proven."
    rng = random.Random()
    extra, exhaustive = search_one(remaining, target, size, state, rng)
    if exhaustive and extra is None and remaining and len(remaining) >= size:
        return combos, remaining, False, False, (
            "No additional exact group exists in the remaining bills, but maximum number of groups is not proven."
        )
    return combos, remaining, False, False, "Best result found within the time limit. Maximum number of groups is not proven."


def account_all_group_rows(run: GroupRun) -> list[str]:
    errors = []
    grouped_rows = [bill.row for combo in run.combos for bill in combo.bills]
    remaining_rows = [bill.row for bill in run.remaining]
    invalid_rows = [row.row for row in run.invalid]
    if len(grouped_rows) != len(set(grouped_rows)):
        errors.append("A Bill ID appears in more than one group.")
    if set(grouped_rows) & set(remaining_rows):
        errors.append("A Bill ID is both grouped and remaining.")
    expected = {bill.row for bill in run.bills} | set(invalid_rows)
    if set(grouped_rows) | set(remaining_rows) | set(invalid_rows) != expected:
        errors.append("Some original Bill IDs are missing from the grouping result.")
    if len(grouped_rows) + len(remaining_rows) + len(invalid_rows) != len(run.bills) + len(run.invalid):
        errors.append("Grouped plus remaining plus invalid rows does not equal total bills received.")
    return errors


def group_stats(run: GroupRun) -> dict:
    grouped = sum(len(combo.bills) for combo in run.combos)
    total = len(run.bills) + len(run.invalid)
    remaining = len(run.remaining) + len(run.invalid)
    if grouped + remaining != total:
        raise ValueError("Grouped bills plus remaining bills do not equal the bills received.")
    used_rows = [bill.row for combo in run.combos for bill in combo.bills]
    if len(used_rows) != len(set(used_rows)):
        raise ValueError("A bill was used in more than one group.")
    remain_rows = {bill.row for bill in run.remaining}
    if remain_rows & set(used_rows):
        raise ValueError("A bill is both grouped and remaining.")
    if remain_rows | set(used_rows) != {bill.row for bill in run.bills}:
        raise ValueError("A bill is missing from groups and remaining bills.")
    used_amount = sum(combo.target_paise for combo in run.combos)
    remain_amount = sum(bill.paise for bill in run.remaining)
    if used_amount + remain_amount != sum(bill.paise for bill in run.bills):
        raise ValueError("Utilized amount plus remaining amount does not equal the input amount.")
    return {
        "total": total,
        "processed": run.processed,
        "groups": len(run.combos),
        "grouped": grouped,
        "remaining": remaining,
        "remaining_amount": remain_amount,
    }


def group_bills(data: WorkbookData, bill_count: int | None, size: int, target_paise: int, time_limit: float, cancel: threading.Event | None = None, progress=None) -> GroupRun:
    cancel = cancel or threading.Event()
    count = resolve_bill_count(bill_count, len(data.bills))
    eligible = list(data.bills[:count])
    held = list(data.bills[count:])
    combos, left, proven, cancelled, note = _search_grouping(eligible, size, target_paise, time_limit, cancel or threading.Event(), progress)
    subset = WorkbookData(eligible, [], data.sheet_name, data.had_header)
    if not cancelled:
        result = SearchResult(combos, left, [], data.had_header, data.sheet_name, note, len(left) == 0 and bool(eligible), cancelled)
        errors = validate_solution(subset, result, [size], {target_paise})
        if errors:
            raise ValueError("Grouping failed validation and was not shown.\n" + "\n".join(errors))
    reasons = {}
    for bill in left:
        if bill.paise > target_paise:
            reasons[bill.row] = "Amount is above the target group amount"
        else:
            reasons[bill.row] = f"No exact group of {size} bills equals the target amount"
    for bill in held:
        reasons[bill.row] = "Outside the total bill count"
    remaining = sorted(list(left) + held, key=lambda bill: bill.row)
    run = GroupRun(
        list(data.bills),
        list(data.invalid),
        combos,
        remaining,
        reasons,
        note,
        count,
        cancelled,
        proven,
    )
    if not run.cancelled:
        group_stats(run)
        accounting = account_all_group_rows(run)
        if accounting:
            raise ValueError("Grouping failed validation and was not shown.\n" + "\n".join(accounting))
    return run


def format_rupees(paise: int) -> str:
    amount = paise_to_rupees(paise)
    return f"₹{amount:,.2f}"


def next_named_path(source: Path, suffix: str, overwrite: bool) -> Path:
    primary = source.with_name(f"{source.stem}{suffix}.xlsx")
    if primary.resolve() == source.resolve():
        raise ValueError("Refusing to overwrite the original Excel file.")
    if overwrite or not primary.exists():
        return primary
    number = 2
    while True:
        candidate = source.with_name(f"{source.stem}{suffix}_{number}.xlsx")
        if candidate.resolve() == source.resolve():
            raise ValueError("Refusing to overwrite the original Excel file.")
        if not candidate.exists():
            return candidate
        number += 1


def _sheet_setup(sheet, headers: list[str], widths: dict) -> None:
    sheet.append(headers)
    for cell in sheet[1]:
        _style_header(cell)
    sheet.row_dimensions[1].height = 22
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    _apply_widths(sheet, widths)
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.horizontalCentered = True
    sheet.print_title_rows = "1:1"
    sheet.page_setup.horizontalCentered = True
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.oddHeader.left.text = "Bill Grouping Report"
    footer = "Exact groups only. Original bill file was not changed."
    sheet.oddFooter.left.text = footer


def _write_group_rows(sheet, run: GroupRun) -> None:
    for combo in run.combos:
        total = paise_to_rupees(combo.target_paise)
        for bill in combo.bills:
            sheet.append([combo.number, bill.row, safe_text(bill.number), safe_text(bill.company), bill.amount, total, "Exact"])
            for column in (5, 6):
                sheet.cell(sheet.max_row, column).number_format = "#,##0.00"


def _write_remaining_rows(sheet, run: GroupRun) -> None:
    for bill in run.remaining:
        sheet.append([bill.row, safe_text(bill.number), safe_text(bill.company), bill.amount, run.reasons.get(bill.row, "")])
        sheet.cell(sheet.max_row, 4).number_format = "#,##0.00"
    for row in run.invalid:
        sheet.append([row.row, safe_text(row.number), safe_text(row.company), row.raw, row.reason])


def write_groups_file(path: Path, source_name: str, run: GroupRun) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "Groups"
    _sheet_setup(sheet, ["Group Number", "Bill ID", "Bill Number", "Department / Company", "Bill Amount", "Group Total", "Group Status"], {"A": 16, "B": 12, "C": 18, "D": 28, "E": 16, "F": 16, "G": 14})
    _write_group_rows(sheet, run)
    summary = book.create_sheet("Summary")
    stats = group_stats(run)
    summary.append(["Source file", source_name])
    summary.append(["Total bills", stats["total"]])
    summary.append(["Bills processed", stats["processed"]])
    summary.append(["Total groups", stats["groups"]])
    summary.append(["Grouped bills", stats["grouped"]])
    summary.append(["Remaining bills", stats["remaining"]])
    summary.append(["Remaining amount", paise_to_rupees(stats["remaining_amount"])])
    summary["B7"].number_format = "#,##0.00"
    book.save(path)
    book.close()


def write_remaining_file(path: Path, run: GroupRun) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "Remaining Bills"
    _sheet_setup(sheet, ["Bill ID", "Bill Number", "Department / Company", "Bill Amount", "Reason Not Grouped"], {"A": 12, "B": 18, "C": 28, "D": 16, "E": 52})
    _write_remaining_rows(sheet, run)
    book.save(path)
    book.close()


def write_group_report(path: Path, source_name: str, run: GroupRun) -> None:
    book = Workbook()
    groups = book.active
    groups.title = "Groups"
    _sheet_setup(groups, ["Group Number", "Bill ID", "Bill Number", "Department / Company", "Bill Amount", "Group Total", "Group Status"], {"A": 16, "B": 12, "C": 18, "D": 28, "E": 16, "F": 16, "G": 14})
    _write_group_rows(groups, run)
    remaining = book.create_sheet("Remaining Bills")
    _sheet_setup(remaining, ["Bill ID", "Bill Number", "Department / Company", "Bill Amount", "Reason Not Grouped"], {"A": 12, "B": 18, "C": 28, "D": 16, "E": 52})
    _write_remaining_rows(remaining, run)
    summary = book.create_sheet("Summary")
    stats = group_stats(run)
    rows = [
        ("Source file", source_name),
        ("Total bills", stats["total"]),
        ("Bills processed", stats["processed"]),
        ("Total groups", stats["groups"]),
        ("Grouped bills", stats["grouped"]),
        ("Remaining bills", stats["remaining"]),
        ("Remaining amount", paise_to_rupees(stats["remaining_amount"])),
        ("Note", run.note),
    ]
    for label, value in rows:
        summary.append([label, value])
    summary["B7"].number_format = "#,##0.00"
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 72
    book.save(path)
    book.close()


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
        self.geometry("1080x780")
        self.minsize(920, 640)
        self.configure(bg="#F4F7FB")
        settings = load_settings()
        self.file_path = tk.StringVar(value="No file selected")
        self.selected: Path | None = None
        self.output_path: Path | None = None
        self.group_result: GroupRun | None = None
        self.sizes_var = tk.StringVar(value=str(settings.get("bills_per_combo", DEFAULT_SIZES)))
        self.targets_var = tk.StringVar(value=str(settings.get("target_amounts", DEFAULT_TARGETS)))
        self.bill_count_var = tk.StringVar(value=str(settings.get("group_bill_count", "")))
        self.group_size_var = tk.StringVar(value=str(settings.get("group_size", "5")))
        self.group_target_var = tk.StringVar(value=str(settings.get("group_target", "20000")))
        self.search_var = tk.StringVar()
        self.company_var = tk.StringVar(value="All")
        self.group_no_var = tk.StringVar(value="All")
        self.stat_total = tk.StringVar(value="0")
        self.stat_processed = tk.StringVar(value="0")
        self.stat_groups = tk.StringVar(value="0")
        self.stat_grouped = tk.StringVar(value="0")
        self.stat_remaining = tk.StringVar(value="0")
        self.stat_remain_amount = tk.StringVar(value="₹0.00")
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
            text="Exact offline bill grouping. The original Excel file is never changed.",
            bg="#1F4E79",
            fg="#D6E3F0",
            font=("Segoe UI", 9),
        ).pack(anchor="w", padx=16, pady=(0, 12))

        file_row = tk.Frame(self, bg="#F4F7FB")
        file_row.pack(fill="x", padx=16, pady=(10, 4))
        ttk.Button(file_row, text="Select Excel File", command=self._choose_file).pack(side="left")
        tk.Label(file_row, textvariable=self.file_path, bg="#F4F7FB", fg="#333333", anchor="w", font=("Segoe UI", 9)).pack(side="left", padx=10)

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        combo = tk.Frame(notebook, bg="#F4F7FB")
        group = tk.Frame(notebook, bg="#F4F7FB")
        notebook.add(group, text="Bill Grouping")
        notebook.add(combo, text="Combo Maker")
        self._build_grouping(group)
        self._build_combo(combo)
        notebook.select(group)

    def _build_combo(self, body: tk.Frame) -> None:
        body.configure(padx=8, pady=8)
        self._field(body, "Enter Bills Per Combo", self.sizes_var, "Type the bill count. 5 means every combo has exactly 5 bills. 4,5 means 4 bills first, then 5 only if 4 cannot match.")
        self._field(body, "Target Combo Amounts", self.targets_var, "Example: 25000,20000,15000,10000,5000. Amounts are in rupees.")
        self._field(body, "Time Limit (seconds)", self.seconds_var, "The best exact result found before this limit is saved. 1 to 600.")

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
        tk.Label(body, textvariable=self.status_var, bg="#F4F7FB", fg="#1A1A1A", justify="left", anchor="w", wraplength=980, font=("Segoe UI", 9)).pack(fill="x")

        outputs = tk.Frame(body, bg="#F4F7FB")
        outputs.pack(fill="x", pady=12)
        self.open_file_button = ttk.Button(outputs, text="Open Output Excel", command=self._open_file, state="disabled")
        self.open_file_button.pack(side="left")
        self.open_folder_button = ttk.Button(outputs, text="Open Output Folder", command=self._open_folder, state="disabled")
        self.open_folder_button.pack(side="left", padx=8)

    def _build_grouping(self, body: tk.Frame) -> None:
        inputs = tk.Frame(body, bg="#F4F7FB")
        inputs.pack(fill="x", padx=8, pady=(8, 4))
        self._inline(inputs, "Total Bill Count", self.bill_count_var, 12)
        self._inline(inputs, "Bills Per Group", self.group_size_var, 8)
        self._inline(inputs, "Target Group Amount", self.group_target_var, 14)
        self._inline(inputs, "Time Limit (seconds)", self.seconds_var, 8)
        tk.Label(
            body,
            text="Bills are read from the selected Excel file. 5 means every group has exactly 5 bills, and the group total must equal the target exactly.",
            bg="#F4F7FB",
            fg="#667085",
            anchor="w",
            font=("Segoe UI", 8),
        ).pack(fill="x", padx=8)

        actions = tk.Frame(body, bg="#F4F7FB")
        actions.pack(fill="x", padx=8, pady=6)
        self.generate_button = tk.Button(
            actions,
            text="Generate Groups",
            command=self._start_groups,
            bg="#1F4E79",
            fg="white",
            activebackground="#163A5F",
            activeforeground="white",
            relief="flat",
            padx=16,
            pady=6,
            font=("Segoe UI", 11, "bold"),
        )
        self.generate_button.pack(side="left")
        self.group_cancel_button = ttk.Button(actions, text="Cancel", command=self._cancel, state="disabled")
        self.group_cancel_button.pack(side="left", padx=8)
        self.group_progress = ttk.Progressbar(actions, mode="determinate", maximum=100)
        self.group_progress.pack(side="left", fill="x", expand=True, padx=(8, 0))

        self.group_status = tk.StringVar(value="Select an Excel file, then click Generate Groups.")
        tk.Label(body, textvariable=self.group_status, bg="#F4F7FB", fg="#1A1A1A", anchor="w", justify="left", wraplength=1000, font=("Segoe UI", 9)).pack(fill="x", padx=8)

        stats = tk.Frame(body, bg="#F4F7FB")
        stats.pack(fill="x", padx=8, pady=6)
        for label, variable in (
            ("Total Bills", self.stat_total),
            ("Bills Processed", self.stat_processed),
            ("Total Groups", self.stat_groups),
            ("Grouped Bills", self.stat_grouped),
            ("Remaining Bills", self.stat_remaining),
            ("Remaining Amount", self.stat_remain_amount),
        ):
            card = tk.Frame(stats, bg="white", highlightbackground="#D0D7E2", highlightthickness=1)
            card.pack(side="left", fill="x", expand=True, padx=3)
            tk.Label(card, text=label, bg="white", fg="#667085", font=("Segoe UI", 8)).pack(anchor="w", padx=8, pady=(4, 0))
            tk.Label(card, textvariable=variable, bg="white", fg="#1F4E79", font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=8, pady=(0, 4))

        filters = tk.Frame(body, bg="#F4F7FB")
        filters.pack(fill="x", padx=8, pady=4)
        tk.Label(filters, text="Bill Number", bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 8, "bold")).pack(side="left")
        search = ttk.Entry(filters, textvariable=self.search_var, width=18)
        search.pack(side="left", padx=(4, 10))
        search.bind("<KeyRelease>", lambda _event: self._show_groups())
        tk.Label(filters, text="Department / Company", bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 8, "bold")).pack(side="left")
        self.company_filter = ttk.Combobox(filters, textvariable=self.company_var, state="readonly", width=24, values=["All"])
        self.company_filter.pack(side="left", padx=(4, 10))
        self.company_filter.bind("<<ComboboxSelected>>", lambda _event: self._show_groups())
        tk.Label(filters, text="Group Number", bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 8, "bold")).pack(side="left")
        self.group_filter = ttk.Combobox(filters, textvariable=self.group_no_var, state="readonly", width=10, values=["All"])
        self.group_filter.pack(side="left", padx=(4, 10))
        self.group_filter.bind("<<ComboboxSelected>>", lambda _event: self._show_groups())

        tk.Label(body, text="Generated Groups", bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=8)
        group_columns = ("group", "bill_id", "number", "company", "amount", "total", "status")
        self.group_tree = self._tree(body, group_columns, ("Group Number", "Bill ID", "Bill Number", "Department / Company", "Bill Amount", "Group Total", "Group Status"), 7)
        tk.Label(body, text="Remaining Bills", bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=8, pady=(6, 0))
        remain_columns = ("bill_id", "number", "company", "amount", "reason")
        self.remain_tree = self._tree(body, remain_columns, ("Bill ID", "Bill Number", "Department / Company", "Bill Amount", "Reason Not Grouped"), 6)

        outputs = tk.Frame(body, bg="#F4F7FB")
        outputs.pack(fill="x", padx=8, pady=8)
        self.export_groups_button = ttk.Button(outputs, text="Export Groups", command=self._export_groups, state="disabled")
        self.export_groups_button.pack(side="left")
        self.export_remaining_button = ttk.Button(outputs, text="Export Remaining", command=self._export_remaining, state="disabled")
        self.export_remaining_button.pack(side="left", padx=8)
        self.print_button = ttk.Button(outputs, text="Print Group Report", command=self._print_report, state="disabled")
        self.print_button.pack(side="left")
        self.reset_button = ttk.Button(outputs, text="Reset", command=self._reset_groups, state="disabled")
        self.reset_button.pack(side="left", padx=8)

    def _inline(self, parent, label: str, variable: tk.StringVar, width: int) -> None:
        frame = tk.Frame(parent, bg="#F4F7FB")
        frame.pack(side="left", fill="x", expand=True, padx=(0, 8))
        tk.Label(frame, text=label, bg="#F4F7FB", fg="#1F4E79", font=("Segoe UI", 8, "bold")).pack(anchor="w")
        ttk.Entry(frame, textvariable=variable, width=width).pack(fill="x", pady=2)

    def _tree(self, parent, columns: tuple[str, ...], headings: tuple[str, ...], height: int) -> ttk.Treeview:
        frame = tk.Frame(parent, bg="#F4F7FB")
        frame.pack(fill="both", expand=True, padx=8, pady=2)
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=height)
        for column, heading in zip(columns, headings):
            tree.heading(column, text=heading)
            tree.column(column, width=120, anchor="w")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        return tree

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
        save_settings(
            self.sizes_var.get(),
            self.targets_var.get(),
            seconds,
            {
                "group_bill_count": self.bill_count_var.get(),
                "group_size": self.group_size_var.get(),
                "group_target": self.group_target_var.get(),
            },
        )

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
        self._busy(True)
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
                elif kind == "gprogress":
                    self.group_progress["value"] = max(0, min(100, int(event[1] * 100)))
                    self.group_status.set(event[2])
                elif kind == "gdone":
                    self.group_result = event[1]
                    self.group_progress["value"] = 100
                    self._apply_stats(event[1])
                    self._show_groups()
                    self._idle()
                    return
                elif kind == "gcancelled":
                    self.group_progress["value"] = 0
                    self.group_status.set("Cancelled. No groups were shown.")
                    self._idle()
                    return
                elif kind == "gerror":
                    self.group_progress["value"] = 0
                    self.group_status.set("Groups were not created.")
                    self._idle()
                    messagebox.showerror(APP_TITLE, event[1])
                    return
        except queue.Empty:
            pass
        if self.worker and self.worker.is_alive():
            self.after(100, self._poll)
        else:
            self._idle()

    def _busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        self.make_button.configure(state=state)
        self.generate_button.configure(state=state)
        self.cancel_button.configure(state="normal" if busy else "disabled")
        self.group_cancel_button.configure(state="normal" if busy else "disabled")

    def _idle(self) -> None:
        self._busy(False)

    def _start_groups(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        if self.selected is None or not self.selected.exists():
            messagebox.showwarning(APP_TITLE, "Select an Excel .xlsx file first.")
            return
        if self.group_result is not None:
            if not messagebox.askyesno(APP_TITLE, "Replace the groups on screen and generate again?"):
                return
        try:
            bill_count, size, target = parse_group_inputs(self.bill_count_var.get(), self.group_size_var.get(), self.group_target_var.get())
            seconds = int(self.seconds_var.get().strip())
            if seconds < 1 or seconds > 600:
                raise ValueError("Time limit must be from 1 to 600 seconds.")
        except ValueError as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        self._remember()
        source = self.selected
        self.cancel_event = threading.Event()
        self.group_progress["value"] = 0
        self.group_status.set("Reading bills from the Excel file...")
        self._busy(True)

        def worker() -> None:
            try:
                before = source.read_bytes()
                data = read_workbook(source)
                count = resolve_bill_count(bill_count, len(data.bills))
                run = group_bills(
                    data,
                    count,
                    size,
                    target,
                    seconds,
                    self.cancel_event,
                    lambda fraction, message: self.events.put(("gprogress", fraction, message)),
                )
                if source.read_bytes() != before:
                    raise ValueError("The original Excel file was modified.")
                if run.cancelled:
                    self.events.put(("gcancelled",))
                else:
                    self.events.put(("gdone", run))
            except Exception as exc:
                self.events.put(("gerror", str(exc)))

        self.worker = threading.Thread(target=worker, daemon=True)
        self.worker.start()
        self.after(100, self._poll)

    def _apply_stats(self, run: GroupRun) -> None:
        stats = group_stats(run)
        self.stat_total.set(str(stats["total"]))
        self.stat_processed.set(str(stats["processed"]))
        self.stat_groups.set(str(stats["groups"]))
        self.stat_grouped.set(str(stats["grouped"]))
        self.stat_remaining.set(str(stats["remaining"]))
        self.stat_remain_amount.set(format_rupees(stats["remaining_amount"]))
        proof = "Maximum groups proven." if run.optimality_proven else "Maximum groups not proven."
        self.group_status.set(
            f"{stats['groups']} exact groups. {stats['grouped']} bills grouped. "
            f"{stats['remaining']} remaining. {run.note} {proof}"
        )

    def _row_visible(self, number: str, company: str, group_number: str) -> bool:
        query = self.search_var.get().strip().lower()
        if query and query not in number.lower():
            return False
        chosen_company = self.company_var.get()
        if chosen_company not in ("", "All") and company != chosen_company:
            return False
        chosen_group = self.group_no_var.get()
        if chosen_group not in ("", "All") and group_number != chosen_group:
            return False
        return True

    def _show_groups(self) -> None:
        run = self.group_result
        for tree in (self.group_tree, self.remain_tree):
            tree.delete(*tree.get_children())
        if run is None:
            return
        companies = sorted({bill.company for bill in run.bills} | {row.company for row in run.invalid})
        self.company_filter.configure(values=["All"] + companies)
        self.group_filter.configure(values=["All"] + [str(combo.number) for combo in run.combos])
        for combo in run.combos:
            total = format_rupees(combo.target_paise)
            for bill in combo.bills:
                if not self._row_visible(bill.number, bill.company, str(combo.number)):
                    continue
                self.group_tree.insert("", "end", values=(combo.number, bill.row, bill.number, bill.company, format_rupees(bill.paise), total, "Exact"))
        for bill in run.remaining:
            if not self._row_visible(bill.number, bill.company, ""):
                continue
            self.remain_tree.insert("", "end", values=(bill.row, bill.number, bill.company, format_rupees(bill.paise), run.reasons.get(bill.row, "")))
        for row in run.invalid:
            if not self._row_visible(row.number, row.company, ""):
                continue
            self.remain_tree.insert("", "end", values=(row.row, row.number, row.company, row.raw, row.reason))
        state = "normal" if run.combos or run.remaining or run.invalid else "disabled"
        self.export_groups_button.configure(state="normal" if run.combos else "disabled")
        self.export_remaining_button.configure(state="normal" if run.remaining or run.invalid else "disabled")
        self.print_button.configure(state=state)
        self.reset_button.configure(state="normal")

    def _ask_output(self, suffix: str) -> Path | None:
        if self.selected is None:
            return None
        primary = self.selected.with_name(f"{self.selected.stem}{suffix}.xlsx")
        overwrite = False
        if primary.exists():
            answer = messagebox.askyesnocancel(
                APP_TITLE,
                f"{primary.name} already exists.\n\nYes: overwrite that file\nNo: save a new numbered file\nCancel: do not continue",
            )
            if answer is None:
                return None
            overwrite = bool(answer)
        destination = next_named_path(self.selected, suffix, overwrite)
        if destination.resolve() == self.selected.resolve():
            messagebox.showerror(APP_TITLE, "Refusing to overwrite the original Excel file.")
            return None
        return destination

    def _export_groups(self) -> None:
        if self.group_result is None or self.selected is None:
            return
        destination = self._ask_output("_Bill_Groups")
        if destination is None:
            return
        before = self.selected.read_bytes()
        write_groups_file(destination, self.selected.name, self.group_result)
        if self.selected.read_bytes() != before:
            messagebox.showerror(APP_TITLE, "The original Excel file was modified.")
            return
        self.output_path = destination
        self.group_status.set(f"Groups saved to {destination.name}")
        self.open_file_button.configure(state="normal")
        self.open_folder_button.configure(state="normal")

    def _export_remaining(self) -> None:
        if self.group_result is None or self.selected is None:
            return
        destination = self._ask_output("_Remaining_Bills")
        if destination is None:
            return
        before = self.selected.read_bytes()
        write_remaining_file(destination, self.group_result)
        if self.selected.read_bytes() != before:
            messagebox.showerror(APP_TITLE, "The original Excel file was modified.")
            return
        self.output_path = destination
        self.group_status.set(f"Remaining bills saved to {destination.name}")
        self.open_file_button.configure(state="normal")
        self.open_folder_button.configure(state="normal")

    def _print_report(self) -> None:
        if self.group_result is None or self.selected is None:
            return
        destination = self.selected.with_name(f"{self.selected.stem}_Group_Report.xlsx")
        overwrite = False
        if destination.exists():
            answer = messagebox.askyesnocancel(
                APP_TITLE,
                f"{destination.name} already exists.\n\nYes: overwrite that report\nNo: save a new numbered file\nCancel: do not print",
            )
            if answer is None:
                return
            overwrite = bool(answer)
            destination = next_named_path(self.selected, "_Group_Report", overwrite)
        if destination.resolve() == self.selected.resolve():
            messagebox.showerror(APP_TITLE, "Refusing to overwrite the original Excel file.")
            return
        before = self.selected.read_bytes()
        write_group_report(destination, self.selected.name, self.group_result)
        if self.selected.read_bytes() != before:
            messagebox.showerror(APP_TITLE, "The original Excel file was modified.")
            return
        self.output_path = destination
        self.group_status.set(f"Opened {destination.name}. Use Excel Print for the group report.")
        os.startfile(destination)

    def _reset_groups(self) -> None:
        if self.group_result is None:
            return
        if not messagebox.askyesno(APP_TITLE, "Clear the groups on screen? The Excel file will not be changed."):
            return
        self.group_result = None
        self.search_var.set("")
        self.company_var.set("All")
        self.group_no_var.set("All")
        self.company_filter.configure(values=["All"])
        self.group_filter.configure(values=["All"])
        for variable in (self.stat_total, self.stat_processed, self.stat_groups, self.stat_grouped, self.stat_remaining):
            variable.set("0")
        self.stat_remain_amount.set("₹0.00")
        self.group_tree.delete(*self.group_tree.get_children())
        self.remain_tree.delete(*self.remain_tree.get_children())
        self.group_progress["value"] = 0
        self.group_status.set("Cleared. Select Generate Groups to run again.")
        for button in (self.export_groups_button, self.export_remaining_button, self.print_button, self.reset_button):
            button.configure(state="disabled")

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
