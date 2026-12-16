"""Exact bill-amount matching with Google OR-Tools CP-SAT.

Amounts are converted to integer paise before solving. A value that is not
already exact at two decimal places is rejected and never rounded into a match.
The same bill row is never used twice, including across target groups.
"""

from __future__ import annotations

import os
import re
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from math import gcd
from typing import Callable

import pandas as pd
from ortools.sat.python import cp_model

TWO_PLACES = Decimal("0.01")
FLOAT_NOISE_LIMIT = Decimal("0.001")
MAX_PAISE = 10**15
ProgressCallback = Callable[[float, str], None]
_REPEAT_GROUP_CACHE: dict[tuple, "_UniformGroupPack"] = {}


def _configure_deterministic_solver(solver: cp_model.CpSolver, seconds: float) -> None:
    solver.parameters.max_time_in_seconds = max(0.08, seconds)
    solver.parameters.num_search_workers = 1
    solver.parameters.random_seed = 1
    solver.parameters.cp_model_probing_level = 1


def _solver_attempt_budget(total_seconds: float, max_groups: int) -> float:
    probes = max(5, max(1, max_groups).bit_length() + 4)
    return max(6.0, float(total_seconds) / probes)


def _repeat_group_cache_key(
    amounts_by_row: dict[int, Decimal],
    allowed_sizes: tuple[int, ...],
    paise: int,
) -> tuple:
    bills = tuple(sorted((index, int(_amount_to_paise(amount))) for index, amount in amounts_by_row.items()))
    return bills, allowed_sizes, int(paise)
_ONE_NUMBER = re.compile(
    r"[₹$€]?(?:Rs\.?|INR|USD|EUR)?\(?"
    r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d{1,3}(?:,\d{2})+,\d{3}|\d+)"
    r"(?:\.\d+)?\)?"
)


@dataclass(frozen=True)
class InvalidRow:
    row_index: int
    reason: str


@dataclass
class TargetGroup:
    group_id: int
    bill_count: int
    requested_amount: Decimal
    requested_paise: int
    matched: bool
    actual_amount: Decimal
    actual_paise: int
    row_indices: list[int]
    note: str


@dataclass
class MatchResult:
    """Outcome of one run. Row indices refer to `table`."""

    table: pd.DataFrame
    bill_column: str
    amount_column: str
    groups: list[TargetGroup]
    invalid_rows: list[InvalidRow]
    matched_row_indices: list[int]
    unmatched_row_indices: list[int]
    amounts_by_row: dict[int, Decimal]
    warnings: list[str]
    matching_status: str
    status_label: str
    solver_status: str
    timed_out: bool
    proven: bool
    solve_seconds: float
    time_limit_seconds: float
    solutions_seen: int
    duplicate_bill_count: int
    empty_bill_count: int
    total_matched_paise: int
    total_unmatched_paise: int

    @property
    def total_uploaded(self) -> int:
        return len(self.table)

    @property
    def total_matched_amount(self) -> Decimal:
        return paise_to_amount(self.total_matched_paise)

    @property
    def total_unmatched_amount(self) -> Decimal:
        return paise_to_amount(self.total_unmatched_paise)

    @property
    def actual_matched_amount(self) -> Decimal:
        return self.total_matched_amount


@dataclass
class _Bill:
    row_index: int
    paise: int
    amount: Decimal


@dataclass
class _AmountGroup:
    paise: int
    row_indices: list[int]


@dataclass
class _PreparedTarget:
    group_id: int
    bill_count: int
    amount: Decimal
    paise: int
    eligible_positions: list[int] = field(default_factory=list)
    eligible_sum: int = 0
    gcd_value: int = 1
    structural_note: str | None = None


@dataclass
class _SolveInfo:
    status_name: str
    timed_out: bool
    proven: bool
    wall_seconds: float
    solutions_seen: int
    assignment: dict[int, list[int]]


def paise_to_amount(paise: int) -> Decimal:
    return (Decimal(paise) / Decimal(100)).quantize(TWO_PLACES)


def format_amount(amount: Decimal) -> str:
    return f"{amount.quantize(TWO_PLACES):,.2f}"


def group_status(group: TargetGroup) -> str:
    """Separate a proved miss from a search that stopped early."""
    if group.matched:
        return "Matched"
    note = group.note.lower()
    if "time limit" in note or "does not prove" in note or "not reported as impossible" in note:
        return "Solver timeout"
    if "reuses bills" in note:
        return "No exact match without reuse"
    return "No exact match"


def parse_money(raw: object) -> tuple[Decimal | None, int | None, str | None]:
    """Return (amount, paise, error). Error is set when the cell cannot be used."""
    if raw is None:
        return None, None, "Empty amount"
    if isinstance(raw, str):
        return _parse_money_text(raw)
    try:
        if pd.isna(raw):
            return None, None, "Empty amount"
    except (TypeError, ValueError):
        pass
    if isinstance(raw, bool):
        return None, None, "Invalid amount"
    if hasattr(raw, "item") and not isinstance(raw, (str, bytes, Decimal)):
        try:
            return parse_money(raw.item())
        except Exception:
            return None, None, "Invalid amount"
    if isinstance(raw, int):
        return _finish_decimal(Decimal(raw))
    if isinstance(raw, float):
        if raw != raw or raw in (float("inf"), float("-inf")):
            return None, None, "Invalid amount"
        decoded = Decimal(str(raw))
        amount, paise, error = _finish_decimal(decoded)
        if error is None:
            return amount, paise, None
        nearest = decoded.quantize(TWO_PLACES)
        if float(nearest) == raw and abs(decoded - nearest) < FLOAT_NOISE_LIMIT:
            return _finish_decimal(nearest)
        return None, None, "Amount has more than 2 decimal places and was not rounded"
    if isinstance(raw, Decimal):
        return _finish_decimal(raw)
    return _parse_money_text(str(raw))


def parse_target_text(text: str) -> list[tuple[Decimal, int]]:
    """Parse targets. New lines, semicolons, or a comma plus a space separate them."""
    pieces = _target_pieces(text)
    if not pieces:
        raise ValueError("Enter at least one target amount.")
    targets: list[tuple[Decimal, int]] = []
    for piece in pieces:
        amount, paise, error = parse_money(piece)
        if error is not None or amount is None or paise is None:
            raise ValueError(f"Target amount '{piece}' is not usable: {error or 'Invalid amount'}.")
        if paise <= 0:
            raise ValueError(f"Target amount '{piece}' must be greater than zero.")
        targets.append((amount, paise))
    return targets


def filter_matchable_rows(table: pd.DataFrame, amount_column: str) -> tuple[pd.DataFrame, int, int]:
    """Keep rows whose amount parses. Returns (table, skipped_rows, invalid_amount_cells)."""
    if amount_column not in table.columns:
        raise ValueError(f"Amount column '{amount_column}' was not found in the file.")
    bills, invalid_rows = _classify_amounts(table[amount_column])
    keep_indices = sorted(bill.row_index for bill in bills if bill.paise > 0)
    skipped = len(table) - len(keep_indices)
    framed = table.iloc[keep_indices].reset_index(drop=True)
    return framed, skipped, len(invalid_rows)


def count_valid_bills(table: pd.DataFrame, amount_column: str) -> int:
    bills, _ = _classify_amounts(table[amount_column])
    return sum(1 for bill in bills if bill.paise > 0)


def _amount_groups_for_rows(amounts_by_row: dict[int, Decimal], row_indices: set[int]) -> list[_AmountGroup]:
    grouped: dict[int, list[int]] = defaultdict(list)
    for index in row_indices:
        paise = _amount_to_paise(amounts_by_row[index])
        grouped[paise].append(index)
    return [
        _AmountGroup(paise=paise, row_indices=sorted(indices))
        for paise, indices in sorted(grouped.items())
    ]


def _prepare_bill_pool(
    table: pd.DataFrame,
    bill_column: str | None,
    amount_column: str,
    progress: ProgressCallback | None,
) -> tuple[dict[int, Decimal], list[InvalidRow], list[str], int, int]:
    """Validate upload rows and return the bill pool keyed by row index."""
    warnings: list[str] = []
    if progress:
        progress(0.1, "Validating amounts")
    bills, invalid_rows = _classify_amounts(table[amount_column])
    if invalid_rows:
        warnings.append(
            f"{len(invalid_rows):,} rows have an empty or invalid amount. "
            "They are listed on the Invalid Records sheet and were not used."
        )
    zero_rows = [InvalidRow(bill.row_index, "Zero amount") for bill in bills if bill.paise == 0]
    if zero_rows:
        warnings.append(f"{len(zero_rows):,} bills have a zero amount. They were left unmatched.")
        invalid_rows = sorted(invalid_rows + zero_rows, key=lambda row: row.row_index)
    bills = [bill for bill in bills if bill.paise > 0]
    duplicate_count = 0
    empty_bill_count = 0
    if bill_column and bill_column in table.columns:
        series = table[bill_column]
        unique_ratio = series.nunique(dropna=False) / max(1, len(series))
        if unique_ratio >= 0.08:
            duplicate_count, empty_bill_count, duplicate_warning = _bill_number_warnings(series)
            if empty_bill_count:
                warnings.append(
                    f"{empty_bill_count:,} rows have an empty bill number. They can still be matched by amount."
                )
            if duplicate_warning:
                warnings.append(duplicate_warning)
    amounts_by_row = {bill.row_index: bill.amount for bill in bills}
    return amounts_by_row, invalid_rows, warnings, duplicate_count, empty_bill_count


def match_repeated_groups(
    df: pd.DataFrame,
    bill_column: str | None,
    amount_column: str,
    bill_count: int,
    amount: Decimal,
    paise: int,
    *,
    bill_counts: tuple[int, ...] | None = None,
    time_limit_seconds: float = 30.0,
    progress: ProgressCallback | None = None,
) -> MatchResult:
    """Build as many disjoint groups as possible; each group sums to `paise`.

    When `bill_counts` has one value, every group uses that many bills. When it has
    several (e.g. 6 and 7), each group may use any allowed size (optimization, not greedy
    itertools). Unmatched bills are left for export as remaining rows.
    """
    allowed_sizes = tuple(sorted({int(n) for n in (bill_counts or (bill_count,)) if int(n) > 0}))
    if not allowed_sizes:
        raise ValueError("Bill count must be at least 1.")
    bill_count = bill_count if bill_count in allowed_sizes else allowed_sizes[0]
    if time_limit_seconds <= 0:
        raise ValueError("Solver time limit must be greater than 0 seconds.")
    if paise <= 0:
        raise ValueError("Total amount must be greater than zero.")

    def report(fraction: float, message: str) -> None:
        if progress is not None:
            progress(fraction, message)

    report(0.05, "Checking the uploaded rows")
    table = df.reset_index(drop=True)
    _require_columns(table, bill_column, amount_column)
    if len(table) == 0:
        raise ValueError("The Excel file has no data rows.")

    amounts_by_row, invalid_rows, warnings, duplicate_count, empty_bill_count = _prepare_bill_pool(
        table, bill_column, amount_column, progress
    )
    size_text = (
        f"{allowed_sizes[0]} bills per group"
        if len(allowed_sizes) == 1
        else " or ".join(str(n) for n in allowed_sizes) + " bills per group"
    )
    warnings.insert(0, f"User target: {format_amount(amount)} — {size_text}")
    if len(table) > 20000:
        warnings.append(
            f"The file has {len(table):,} rows. Matching runs until no more groups fit or the time limit is reached."
        )

    started = time.perf_counter()
    amount_groups = _amount_groups_for_rows(amounts_by_row, set(amounts_by_row))
    min_size = allowed_sizes[0]
    prepared = _prepare_target(1, min_size, amount, paise, amount_groups)
    groups: list[TargetGroup] = []
    solutions_seen = 0
    timed_out = False
    last_solver_status = "OPTIMAL"
    assignment: dict[int, list[int]] = {}
    if prepared.structural_note is None:
        report(
            0.25,
            f"Maximizing groups ({size_text}) totaling {format_amount(amount)}",
        )
        cache_key = _repeat_group_cache_key(amounts_by_row, allowed_sizes, paise)
        cached = _REPEAT_GROUP_CACHE.get(cache_key)
        if cached is not None and cached.assignment:
            pack = cached
        else:
            pack = _max_variable_size_groups_joint(
                amount_groups,
                allowed_sizes,
                paise,
                float(time_limit_seconds),
                progress,
            )
            if pack.assignment:
                _REPEAT_GROUP_CACHE[cache_key] = pack
        assignment = pack.assignment
        solutions_seen = pack.solutions_seen
        timed_out = pack.timed_out
        last_solver_status = pack.status_name
    for group_id, row_indices in sorted(assignment.items()):
        actual_paise = sum(_amount_to_paise(amounts_by_row[index]) for index in row_indices)
        used_count = len(row_indices)
        groups.append(
            TargetGroup(
                group_id=group_id,
                bill_count=used_count,
                requested_amount=amount,
                requested_paise=paise,
                matched=True,
                actual_amount=paise_to_amount(actual_paise),
                actual_paise=actual_paise,
                row_indices=row_indices,
                note=f"User rule. {used_count} bills sum to {format_amount(amount)}.",
            )
        )

    solve_seconds = time.perf_counter() - started
    matched_row_indices = [index for group in groups for index in group.row_indices]
    invalid_set = {row.row_index for row in invalid_rows}
    unmatched_row_indices = sorted(
        index for index in range(len(table)) if index not in set(matched_row_indices) and index not in invalid_set
    )
    total_text = format_amount(amount)
    if groups:
        if timed_out:
            status_label = "Partial match"
            matching_status = (
                f"{len(groups)} groups were created before the time limit ({size_text}). "
                f"Each group totals {total_text}. "
                f"{len(unmatched_row_indices):,} bills remain unmatched."
            )
        else:
            status_label = "Groups created"
            matching_status = (
                f"{len(groups)} groups were created ({size_text}). Each totals {total_text}. "
                f"{len(unmatched_row_indices):,} bills could not be grouped and are listed separately."
            )
    elif timed_out:
        status_label = "Time limit reached"
        matching_status = (
            f"No group ({size_text}) totaling {total_text} was found before the time limit. "
            "This does not prove that no group exists."
        )
    else:
        status_label = "No exact match"
        matching_status = (
            f"No group ({size_text}) totaling {total_text} could be formed from these bills."
        )

    report(1.0, "Matching finished")
    return MatchResult(
        table=table,
        bill_column=bill_column,
        amount_column=amount_column,
        groups=groups,
        invalid_rows=invalid_rows,
        matched_row_indices=matched_row_indices,
        unmatched_row_indices=unmatched_row_indices,
        amounts_by_row=amounts_by_row,
        warnings=warnings,
        matching_status=matching_status,
        status_label=status_label,
        solver_status=last_solver_status,
        timed_out=timed_out,
        proven=not timed_out,
        solve_seconds=solve_seconds,
        time_limit_seconds=time_limit_seconds,
        solutions_seen=solutions_seen,
        duplicate_bill_count=duplicate_count,
        empty_bill_count=empty_bill_count,
        total_matched_paise=sum(_amount_to_paise(amounts_by_row[index]) for index in matched_row_indices),
        total_unmatched_paise=sum(_amount_to_paise(amounts_by_row[index]) for index in unmatched_row_indices),
    )


def match_cascading_groups(
    df: pd.DataFrame,
    bill_column: str | None,
    amount_column: str,
    bill_count: int,
    amount: Decimal,
    paise: int,
    *,
    time_limit_seconds: float = 30.0,
    progress: ProgressCallback | None = None,
) -> MatchResult:
    """First fill as many groups as possible for the user target, then auto-fill pending bills.

    Each auto round picks the same bill count and another exact total that yields the most
    additional groups. Stops when no total works or the time limit is reached.
    """
    if time_limit_seconds <= 0:
        raise ValueError("Solver time limit must be greater than 0 seconds.")
    if bill_count < 1:
        raise ValueError("Bill count must be at least 1.")
    if paise <= 0:
        raise ValueError("Total amount must be greater than zero.")

    def report(fraction: float, message: str) -> None:
        if progress is not None:
            progress(fraction, message)

    report(0.05, "Checking the uploaded rows")
    table = df.reset_index(drop=True)
    _require_columns(table, bill_column, amount_column)
    if len(table) == 0:
        raise ValueError("The Excel file has no data rows.")

    amounts_by_row, invalid_rows, warnings, duplicate_count, empty_bill_count = _prepare_bill_pool(
        table, bill_column, amount_column, progress
    )
    warnings.insert(0, f"User target: {format_amount(amount)} — {bill_count} bills per group")
    if len(amounts_by_row) < bill_count:
        label = amount_column or "the amount column"
        raise ValueError(
            f"At least {bill_count} valid bills are required to build one group. "
            f"Only {len(amounts_by_row)} rows in '{label}' have a usable amount. "
            "Choose the correct Amount column or check that amounts are numbers (not text labels)."
        )

    deadline = time.perf_counter() + float(time_limit_seconds)
    started = time.perf_counter()
    remaining: set[int] = set(amounts_by_row)
    all_groups: list[TargetGroup] = []
    solutions_seen = 0
    timed_out = False
    last_solver_status = "OPTIMAL"
    phase_notes: list[str] = []
    next_group_id = 1

    user_slice = min(10.0, max(4.0, (deadline - time.perf_counter()) * 0.22))
    report(0.12, f"Building groups of {bill_count} bills totaling {format_amount(amount)}")
    quick_user = _count_disjoint_groups(amounts_by_row, bill_count, paise, min(1.5, user_slice * 0.2))
    user_groups: list[TargetGroup] = []
    used_rows: set[int] = set()
    pack = _UniformGroupPack({}, 0, False, "INFEASIBLE")
    if quick_user > 0:
        user_groups, used_rows, pack = _extract_max_groups(
            amounts_by_row,
            remaining,
            bill_count,
            amount,
            paise,
            user_slice,
            next_group_id,
            note=f"User rule. {bill_count} bills sum to {format_amount(amount)}.",
        )
    else:
        prepared_user = _prepare_target(
            1,
            bill_count,
            amount,
            paise,
            _amount_groups_for_rows(amounts_by_row, remaining),
        )
        if prepared_user.structural_note is None:
            ok_one, _, _, _, _ = _try_k_uniform_groups(
                _amount_groups_for_rows(amounts_by_row, remaining),
                bill_count,
                paise,
                1,
                min(1.0, user_slice * 0.25),
            )
            if ok_one:
                user_groups, used_rows, pack = _extract_max_groups(
                    amounts_by_row,
                    remaining,
                    bill_count,
                    amount,
                    paise,
                    user_slice,
                    next_group_id,
                    note=f"User rule. {bill_count} bills sum to {format_amount(amount)}.",
                )
    solutions_seen += pack.solutions_seen
    if pack.assignment:
        last_solver_status = pack.status_name
    if user_groups:
        phase_notes.append(f"{len(user_groups)} group(s) @ {format_amount(amount)} (your rule)")
        all_groups.extend(user_groups)
        next_group_id += len(user_groups)
        remaining.difference_update(used_rows)

    auto_pass = 0
    smaller_summary: dict[str, int] = {}
    while len(remaining) >= bill_count and time.perf_counter() < deadline:
        auto_pass += 1
        report(0.32 + min(0.5, auto_pass * 0.03), "Pending bills: groups with smaller totals than your rule")
        amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
        candidates = _smaller_total_candidates(amount_groups, bill_count, paise)
        if not candidates:
            break
        pass_progress = False
        pool_subset = {index: amounts_by_row[index] for index in remaining}
        ranked: list[tuple[int, int]] = []
        rank_deadline = min(deadline, time.perf_counter() + 2.5)
        for candidate_paise in candidates[:25]:
            if time.perf_counter() >= rank_deadline:
                break
            amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
            prepared = _prepare_target(1, bill_count, paise_to_amount(candidate_paise), candidate_paise, amount_groups)
            if prepared.structural_note:
                continue
            score = _count_disjoint_groups(pool_subset, bill_count, candidate_paise, 0.06)
            if score > 0:
                ranked.append((score, candidate_paise))
        ranked.sort(reverse=True)
        shortlist = [p for _, p in ranked[:3]] or candidates[:3]
        for candidate_paise in shortlist:
            if len(remaining) < bill_count or time.perf_counter() >= deadline:
                break
            amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
            round_amount = paise_to_amount(candidate_paise)
            prepared = _prepare_target(1, bill_count, round_amount, candidate_paise, amount_groups)
            if prepared.structural_note:
                continue
            time_left = deadline - time.perf_counter()
            if time_left <= 0.2:
                timed_out = True
                break
            round_groups, used_rows, pack = _extract_max_groups(
                amounts_by_row,
                remaining,
                bill_count,
                round_amount,
                candidate_paise,
                min(8.0, max(0.5, time_left / max(1, len(shortlist)))),
                next_group_id,
                note=f"Smaller total. {bill_count} bills sum to {format_amount(round_amount)}.",
            )
            solutions_seen += pack.solutions_seen
            if pack.assignment:
                last_solver_status = pack.status_name
            if not round_groups:
                continue
            pass_progress = True
            all_groups.extend(round_groups)
            next_group_id += len(round_groups)
            remaining.difference_update(used_rows)
            key = format_amount(round_amount)
            smaller_summary[key] = smaller_summary.get(key, 0) + len(round_groups)
        if not pass_progress:
            break
    if smaller_summary:
        phase_notes.append(
            "Smaller totals: "
            + ", ".join(f"{count} @ {total}" for total, count in smaller_summary.items())
        )

    solve_seconds = time.perf_counter() - started
    matched_row_indices = [index for group in all_groups for index in group.row_indices]
    if len(matched_row_indices) != len(set(matched_row_indices)):
        raise RuntimeError("A bill was assigned to more than one group.")
    matched_set = set(matched_row_indices)
    invalid_set = {row.row_index for row in invalid_rows}
    unmatched_row_indices = sorted(
        index for index in range(len(table)) if index not in matched_set and index not in invalid_set
    )
    timed_out = time.perf_counter() >= deadline - 0.05 and len(remaining) >= bill_count
    if phase_notes:
        warnings.insert(0, "Phases: " + "; ".join(phase_notes))
    if not any("Smaller totals" in note for note in phase_notes) and len(unmatched_row_indices) >= bill_count:
        warnings.append(
            "No smaller-total groups fit the pending bills (totals must be below your target and exact). "
            "Try a longer time limit if the file is large."
        )
    if all_groups:
        if last_solver_status in {"INFEASIBLE", "UNKNOWN"}:
            last_solver_status = "FEASIBLE"
        status_label = "Groups created"
        matching_status = (
            f"{len(all_groups)} groups were created in {len(phase_notes)} phase(s). "
            f"{len(unmatched_row_indices):,} bills could not be grouped and are listed at the end."
        )
        if timed_out:
            status_label = "Partial match"
            matching_status = (
                f"{len(all_groups)} groups were created before the time limit. "
                f"{len(unmatched_row_indices):,} bills remain ungrouped. "
                "Increase the time limit and run again to search pending bills longer."
            )
    else:
        status_label = "No exact match"
        user_probe = _count_disjoint_groups(amounts_by_row, bill_count, paise, 1.0)
        if user_probe > 0:
            matching_status = (
                f"Groups at {format_amount(amount)} exist but were not finished in the time limit. "
                "Raise the time limit (60–90s) and run again."
            )
            last_solver_status = "FEASIBLE"
        else:
            matching_status = (
                f"No group of {bill_count} bills totaling {format_amount(amount)} could be formed from these bills."
            )

    report(1.0, "Matching finished")
    return MatchResult(
        table=table,
        bill_column=bill_column,
        amount_column=amount_column,
        groups=all_groups,
        invalid_rows=invalid_rows,
        matched_row_indices=matched_row_indices,
        unmatched_row_indices=unmatched_row_indices,
        amounts_by_row=amounts_by_row,
        warnings=warnings,
        matching_status=matching_status,
        status_label=status_label,
        solver_status=last_solver_status,
        timed_out=timed_out,
        proven=not timed_out,
        solve_seconds=solve_seconds,
        time_limit_seconds=time_limit_seconds,
        solutions_seen=solutions_seen,
        duplicate_bill_count=duplicate_count,
        empty_bill_count=empty_bill_count,
        total_matched_paise=sum(_amount_to_paise(amounts_by_row[index]) for index in matched_row_indices),
        total_unmatched_paise=sum(_amount_to_paise(amounts_by_row[index]) for index in unmatched_row_indices),
    )


def _groups_from_assignment(
    assignment: dict[int, list[int]],
    amounts_by_row: dict[int, Decimal],
    bill_count: int,
    amount: Decimal,
    paise: int,
    start_group_id: int,
    *,
    note: str,
) -> tuple[list[TargetGroup], set[int], int]:
    groups: list[TargetGroup] = []
    used: set[int] = set()
    for offset, (_, row_indices) in enumerate(sorted(assignment.items())):
        actual_paise = sum(_amount_to_paise(amounts_by_row[index]) for index in row_indices)
        groups.append(
            TargetGroup(
                group_id=start_group_id + offset,
                bill_count=bill_count,
                requested_amount=amount,
                requested_paise=paise,
                matched=True,
                actual_amount=paise_to_amount(actual_paise),
                actual_paise=actual_paise,
                row_indices=row_indices,
                note=note,
            )
        )
        used.update(row_indices)
    return groups, used, start_group_id + len(groups)


def _extract_max_groups(
    amounts_by_row: dict[int, Decimal],
    remaining: set[int],
    bill_count: int,
    amount: Decimal,
    paise: int,
    time_limit_seconds: float,
    start_group_id: int,
    *,
    note: str,
) -> tuple[list[TargetGroup], set[int], _UniformGroupPack]:
    amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
    prepared = _prepare_target(1, bill_count, amount, paise, amount_groups)
    if prepared.structural_note:
        return [], set(), _UniformGroupPack({}, 0, False, "INFEASIBLE")
    pack = _max_uniform_groups_joint(amount_groups, bill_count, paise, max(0.2, time_limit_seconds), None)
    if not pack.assignment:
        return [], set(), pack
    groups, used, _ = _groups_from_assignment(
        pack.assignment, amounts_by_row, bill_count, amount, paise, start_group_id, note=note
    )
    return groups, used, pack


def _best_total_for_pool(
    amounts_by_row: dict[int, Decimal],
    remaining: set[int],
    bill_count: int,
    time_limit_seconds: float,
) -> tuple[int, dict[int, list[int]], _UniformGroupPack]:
    amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
    deadline = time.perf_counter() + max(0.5, time_limit_seconds)
    candidates = list(
        dict.fromkeys(
            _anchor_uniform_totals(amount_groups, bill_count)
            + _candidate_uniform_totals(amount_groups, bill_count, limit=32)
        )
    )
    candidates.sort(reverse=True)
    best_paise = 0
    best_assignment: dict[int, list[int]] = {}
    best_pack = _UniformGroupPack({}, 0, False, "INFEASIBLE")
    best_count = 0
    pool_subset = {index: amounts_by_row[index] for index in remaining}

    screen_budget = max(0.2, (deadline - time.perf_counter()) * 0.28)
    screen_deadline = time.perf_counter() + screen_budget
    screen_each = max(0.04, min(0.12, screen_budget / max(8, len(candidates))))
    scored: list[tuple[int, int]] = []
    for paise in candidates:
        if time.perf_counter() >= screen_deadline:
            break
        prepared = _prepare_target(1, bill_count, paise_to_amount(paise), paise, amount_groups)
        if prepared.structural_note:
            continue
        count = _count_disjoint_groups(
            pool_subset,
            bill_count,
            paise,
            min(screen_each, max(0.03, screen_deadline - time.perf_counter())),
        )
        if count > 0:
            scored.append((count, paise))
    scored.sort(key=lambda item: (item[0], item[1]), reverse=True)
    finalists = [paise for _, paise in scored[:2]]
    if not finalists and candidates:
        finalists = [candidates[0]]

    for paise in finalists:
        if time.perf_counter() >= deadline:
            break
        prepared = _prepare_target(1, bill_count, paise_to_amount(paise), paise, amount_groups)
        if prepared.structural_note:
            continue
        slice_seconds = max(0.35, (deadline - time.perf_counter()) / max(1, len(finalists)))
        pack = _max_uniform_groups_joint(amount_groups, bill_count, paise, min(slice_seconds, 5.0), None)
        count = len(pack.assignment)
        if count > best_count or (count == best_count and paise > best_paise):
            best_count = count
            best_paise = paise
            best_assignment = pack.assignment
            best_pack = pack

    if best_count == 0 or best_paise == 0:
        return 0, {}, best_pack
    return best_paise, best_assignment, best_pack


def match_auto_uniform_groups(
    df: pd.DataFrame,
    bill_column: str | None,
    amount_column: str,
    bill_count: int,
    *,
    time_limit_seconds: float = 30.0,
    progress: ProgressCallback | None = None,
) -> MatchResult:
    """Pick a common group total automatically, then build as many equal groups as possible."""
    if bill_count < 1:
        raise ValueError("Bill count must be at least 1.")
    if time_limit_seconds <= 0:
        raise ValueError("Solver time limit must be greater than 0 seconds.")

    def report(fraction: float, message: str) -> None:
        if progress is not None:
            progress(fraction, message)

    report(0.05, "Checking the uploaded rows")
    table = df.reset_index(drop=True)
    _require_columns(table, bill_column, amount_column)
    if len(table) == 0:
        raise ValueError("The Excel file has no data rows.")

    amounts_by_row, invalid_rows, warnings, duplicate_count, empty_bill_count = _prepare_bill_pool(
        table, bill_column, amount_column, progress
    )
    if len(amounts_by_row) < bill_count:
        label = amount_column or "the amount column"
        raise ValueError(
            f"At least {bill_count} valid bills are required to build one group. "
            f"Only {len(amounts_by_row)} rows in '{label}' have a usable amount. "
            "Choose the correct Amount column or check that amounts are numbers (not text labels)."
        )

    amount_groups = _amount_groups_for_rows(amounts_by_row, set(amounts_by_row))
    deadline = time.perf_counter() + float(time_limit_seconds)
    discover_until = deadline - max(5.0, time_limit_seconds * 0.55)

    report(0.12, "Finding a uniform total that fits the most groups")
    candidates = _candidate_uniform_totals(amount_groups, bill_count)
    flexible = _solve_flexible_group(amount_groups, bill_count, max(0.3, discover_until - time.perf_counter()), progress)
    if flexible is not None:
        candidates = sorted(set(candidates) | {flexible[0]})

    quick_deadline = discover_until - min(6.0, time_limit_seconds * 0.2)
    per_candidate = 0.25
    if candidates and quick_deadline > time.perf_counter():
        per_candidate = min(
            0.6,
            max(0.15, (quick_deadline - time.perf_counter()) / max(1, min(len(candidates), 60))),
        )
    anchors = _anchor_uniform_totals(amount_groups, bill_count)
    if flexible is not None:
        anchors = list(dict.fromkeys([flexible[0], *anchors]))
    scored: list[tuple[int, int]] = []
    for index, paise in enumerate(candidates):
        if time.perf_counter() >= quick_deadline:
            break
        if paise in anchors:
            continue
        report(0.12 + 0.12 * (index + 1) / max(1, len(candidates)), "Testing possible group totals")
        count = _count_disjoint_groups(amounts_by_row, bill_count, paise, per_candidate)
        scored.append((count, paise))
    scored.sort(key=lambda item: item[0], reverse=True)
    finalists = list(dict.fromkeys(anchors + [paise for _, paise in scored[:4]]))[:8]
    best_paise: int | None = None
    best_groups = -1
    for paise in finalists:
        if time.perf_counter() >= discover_until:
            break
        slice_seconds = max(1.5, (discover_until - time.perf_counter()) / max(1, len(finalists)))
        trial = match_repeated_groups(
            table,
            bill_column,
            amount_column,
            bill_count,
            paise_to_amount(paise),
            paise,
            time_limit_seconds=min(slice_seconds, 6.0),
            progress=None,
        )
        if len(trial.groups) > best_groups:
            best_groups = len(trial.groups)
            best_paise = paise

    if best_paise is None and flexible is not None:
        best_paise = flexible[0]
        best_groups = 1

    if best_paise is None:
        raise ValueError(
            f"No group of {bill_count} bills could be formed from these rows. "
            "Check amounts or reduce the bill count."
        )

    chosen_amount = paise_to_amount(best_paise)
    auto_note = (
        f"Auto uniform total: {format_amount(chosen_amount)} "
        f"({bill_count} bills per group). Estimated capacity: up to {best_groups} groups."
    )

    time_left = max(0.5, deadline - time.perf_counter())
    result = match_repeated_groups(
        table,
        bill_column,
        amount_column,
        bill_count,
        chosen_amount,
        best_paise,
        time_limit_seconds=time_left,
        progress=progress,
    )
    result.warnings.insert(0, auto_note)
    return result


def _count_disjoint_groups(
    amounts_by_row: dict[int, Decimal],
    bill_count: int,
    paise: int,
    time_slice: float,
) -> int:
    remaining: set[int] = set(amounts_by_row)
    count = 0
    deadline = time.perf_counter() + max(0.05, time_slice)
    amount = paise_to_amount(paise)
    while len(remaining) >= bill_count and time.perf_counter() < deadline:
        amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
        prepared = _prepare_target(1, bill_count, amount, paise, amount_groups)
        if prepared.structural_note:
            break
        solved = _solve_single(amount_groups, prepared, max(0.05, deadline - time.perf_counter()), None)
        if not solved.assignment:
            break
        remaining.difference_update(solved.assignment[1])
        count += 1
    return count


def _dfs_exact_group(
    bills: list[tuple[int, int]], size: int, target_paise: int, budget: int, deadline: float
) -> list[int] | None:
    count = len(bills)
    if count < size:
        return None
    prefix = [0]
    for _index, amount in bills:
        prefix.append(prefix[-1] + amount)
    found: list[list[int]] = []
    path: list[tuple[int, int]] = []
    nodes = 0

    def rec(start: int, left: int, need: int) -> None:
        nonlocal nodes
        if found or time.perf_counter() >= deadline:
            return
        nodes += 1
        if nodes > budget:
            return
        if left == 0:
            if need == 0:
                found.append([item[0] for item in path])
            return
        if need <= 0 or count - start < left:
            return
        max_sum = prefix[start + left] - prefix[start]
        min_sum = prefix[count] - prefix[count - left]
        if need > max_sum or need < min_sum:
            return
        last = count - left + 1
        for index in range(start, last):
            row_index, amount = bills[index]
            if amount > need:
                continue
            path.append((row_index, amount))
            rec(index + 1, left - 1, need - amount)
            path.pop()
            if found:
                return

    rec(0, size, target_paise)
    return found[0] if found else None


def _fast_find_one_group(
    amounts_by_row: dict[int, Decimal],
    remaining: set[int],
    size: int,
    target_paise: int,
    deadline: float,
) -> list[int] | None:
    if size < 1 or len(remaining) < size or time.perf_counter() >= deadline:
        return None
    bills = [
        (index, _amount_to_paise(amounts_by_row[index]))
        for index in remaining
        if _amount_to_paise(amounts_by_row[index]) <= target_paise
    ]
    bills.sort(key=lambda item: item[1])
    if len(bills) < size:
        return None
    if size == 2:
        seen: dict[int, int] = {}
        for index, amount in bills:
            if time.perf_counter() >= deadline:
                return None
            need = target_paise - amount
            partner = seen.get(need)
            if partner is not None:
                return sorted([index, partner])
            seen[amount] = index
        return None
    if size == 3:
        return _dfs_exact_group(bills, 3, target_paise, 120_000, deadline)
    budget = max(200_000, 800_000 // max(1, size - 2))
    return _dfs_exact_group(bills, size, target_paise, budget, deadline)


def _max_repeated_groups_sequential(
    amounts_by_row: dict[int, Decimal],
    allowed_sizes: tuple[int, ...],
    amount: Decimal,
    paise: int,
    time_limit_seconds: float,
    progress: ProgressCallback | None,
) -> _UniformGroupPack:
    """Build as many disjoint exact-sum groups as possible, one group per solver pass."""
    allowed_sizes = tuple(sorted({int(n) for n in allowed_sizes if int(n) > 0}))
    if not allowed_sizes:
        return _UniformGroupPack({}, 0, False, "INFEASIBLE")
    min_size = allowed_sizes[0]
    started = time.perf_counter()
    deadline = started + max(0.2, time_limit_seconds)
    remaining: set[int] = set(amounts_by_row)
    assignment: dict[int, list[int]] = {}
    solutions_seen = 0
    timed_out = False
    group_id = 1

    def tick_progress(message: str) -> None:
        if progress is None:
            return
        used = time.perf_counter() - started
        ratio = min(1.0, used / max(0.01, time_limit_seconds))
        progress(0.25 + min(0.65, ratio * 0.65), message)

    while len(remaining) >= min_size and time.perf_counter() < deadline:
        tick_progress(
            f"Finding group {group_id} · {len(remaining):,} bills left · {len(assignment)} groups so far"
        )
        amount_groups = _amount_groups_for_rows(amounts_by_row, remaining)
        fast_rows: list[int] | None = None
        for size in allowed_sizes:
            prepared = _prepare_target(1, size, amount, paise, amount_groups)
            if prepared.structural_note:
                continue
            left = deadline - time.perf_counter()
            if left < 0.15:
                break
            fast_cap = min(left, max(0.75, min(3.0, left / 4.0)))
            fast_rows = _fast_find_one_group(
                amounts_by_row, remaining, size, paise, time.perf_counter() + fast_cap
            )
            if fast_rows is not None:
                break
        if fast_rows is not None:
            assignment[group_id] = sorted(fast_rows)
            remaining.difference_update(fast_rows)
            group_id += 1
            continue
        chosen: _SolveInfo | None = None
        for size in allowed_sizes:
            prepared = _prepare_target(1, size, amount, paise, amount_groups)
            if prepared.structural_note:
                continue
            left = deadline - time.perf_counter()
            if left < 0.25:
                break
            solved = _solve_single(amount_groups, prepared, max(0.5, min(4.0, left)), None)
            solutions_seen += solved.solutions_seen
            if solved.assignment:
                chosen = solved
                break
        if chosen is None or not chosen.assignment:
            break
        row_indices = chosen.assignment[1]
        assignment[group_id] = sorted(row_indices)
        remaining.difference_update(row_indices)
        group_id += 1

    timed_out = len(remaining) >= min_size and time.perf_counter() >= deadline - 0.05
    status_name = "OPTIMAL" if assignment and not timed_out else ("FEASIBLE" if assignment else "INFEASIBLE")
    return _UniformGroupPack(assignment, solutions_seen, timed_out, status_name)


def _smaller_total_candidates(
    amount_groups: list[_AmountGroup], bill_count: int, user_paise: int
) -> list[int]:
    candidates = list(
        dict.fromkeys(
            _anchor_uniform_totals(amount_groups, bill_count)
            + _candidate_uniform_totals(amount_groups, bill_count, limit=60)
        )
    )
    return sorted({value for value in candidates if 0 < value < user_paise}, reverse=True)


def _anchor_uniform_totals(amount_groups: list[_AmountGroup], bill_count: int, *, window: int = 50) -> list[int]:
    flat: list[int] = []
    for group in amount_groups:
        flat.extend([group.paise] * len(group.row_indices))
    flat.sort()
    if len(flat) < bill_count:
        return []
    anchors: list[int] = [sum(flat[:bill_count]), sum(flat[-bill_count:])]
    last = len(flat) - bill_count
    for start in range(0, min(last + 1, window)):
        anchors.append(sum(flat[start : start + bill_count]))
    return list(dict.fromkeys(anchors))


def _candidate_uniform_totals(amount_groups: list[_AmountGroup], bill_count: int, *, limit: int = 250) -> list[int]:
    flat: list[int] = []
    for group in amount_groups:
        flat.extend([group.paise] * len(group.row_indices))
    flat.sort()
    if len(flat) < bill_count:
        return []
    candidates: set[int] = {sum(flat[:bill_count]), sum(flat[-bill_count:])}
    step = max(1, (len(flat) - bill_count + 1) // max(1, limit - 2))
    for start in range(0, len(flat) - bill_count + 1, step):
        candidates.add(sum(flat[start : start + bill_count]))
        if len(candidates) >= limit:
            break

    counts: dict[int, set[int]] = {0: {0}}
    for group in amount_groups:
        updates: dict[int, set[int]] = {}
        take_limit = min(len(group.row_indices), bill_count)
        for used_count, sums in counts.items():
            room = bill_count - used_count
            if room <= 0:
                continue
            for total in sums:
                for taken in range(1, min(take_limit, room) + 1):
                    next_count = used_count + taken
                    next_sum = total + group.paise * taken
                    bucket = updates.setdefault(next_count, set())
                    bucket.add(next_sum)
                    if len(bucket) > limit:
                        break
        for next_count, sums in updates.items():
            bucket = counts.setdefault(next_count, set())
            for value in sums:
                bucket.add(value)
                if len(bucket) > limit:
                    break

    if bill_count in counts:
        for value in counts[bill_count]:
            candidates.add(value)
            if len(candidates) >= limit:
                break
    return sorted(candidates, reverse=True)


def _solve_flexible_group(
    amount_groups: list[_AmountGroup],
    bill_count: int,
    time_limit_seconds: float,
    progress: ProgressCallback | None,
) -> tuple[int, list[int]] | None:
    """Return (sum_paise, row_indices) using exactly `bill_count` bills and any exact total."""
    if sum(len(group.row_indices) for group in amount_groups) < bill_count:
        return None
    model = cp_model.CpModel()
    used_vars: dict[int, cp_model.IntVar] = {}
    for position, group in enumerate(amount_groups):
        used_vars[position] = model.NewIntVar(0, len(group.row_indices), f"flex_{position}")
    model.Add(sum(used_vars.values()) == bill_count)
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = time_limit_seconds
    solver.parameters.num_search_workers = max(1, min(8, os.cpu_count() or 1))
    status = solver.Solve(model)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return None
    row_indices: list[int] = []
    total_paise = 0
    for position, group in enumerate(amount_groups):
        need = solver.Value(used_vars[position])
        if need <= 0:
            continue
        row_indices.extend(group.row_indices[:need])
        total_paise += need * group.paise
    if len(row_indices) != bill_count:
        return None
    return total_paise, sorted(row_indices)


def match_bills(
    df: pd.DataFrame,
    bill_column: str | None,
    amount_column: str,
    targets: list[tuple[int, Decimal, int]],
    *,
    time_limit_seconds: float = 30.0,
    progress: ProgressCallback | None = None,
) -> MatchResult:
    """Find exact non-overlapping groups for every requested target."""
    if time_limit_seconds <= 0:
        raise ValueError("Solver time limit must be greater than 0 seconds.")
    if time_limit_seconds > 3600:
        raise ValueError("Solver time limit cannot exceed 3600 seconds.")
    if not targets:
        raise ValueError("Add at least one row with a bill count and a total.")

    def report(fraction: float, message: str) -> None:
        if progress is not None:
            progress(fraction, message)

    report(0.05, "Checking the uploaded rows")
    table = df.reset_index(drop=True)
    _require_columns(table, bill_column, amount_column)
    if len(table) == 0:
        raise ValueError("The Excel file has no data rows.")

    warnings: list[str] = []
    if len(table) > 20000:
        warnings.append(
            f"The file has {len(table):,} rows. Matching runs until the solver "
            "proves a result or reaches the time limit."
        )
    report(0.15, "Validating amounts and converting them to paise")
    bills, invalid_rows = _classify_amounts(table[amount_column])
    if invalid_rows:
        warnings.append(
            f"{len(invalid_rows):,} rows have an empty or invalid amount. "
            "They are listed on the Invalid Records sheet and were not used."
        )
    zero_rows = [InvalidRow(bill.row_index, "Zero amount") for bill in bills if bill.paise == 0]
    if zero_rows:
        warnings.append(f"{len(zero_rows):,} bills have a zero amount. They were left unmatched.")
        invalid_rows = sorted(invalid_rows + zero_rows, key=lambda row: row.row_index)
    bills = [bill for bill in bills if bill.paise > 0]
    duplicate_count = 0
    empty_bill_count = 0
    if bill_column and bill_column in table.columns:
        duplicate_count, empty_bill_count, duplicate_warning = _bill_number_warnings(table[bill_column])
        if empty_bill_count:
            warnings.append(
                f"{empty_bill_count:,} rows have an empty bill number. They can still be matched by amount."
            )
        if duplicate_warning:
            warnings.append(duplicate_warning)
    positive = bills

    amounts_by_row = {bill.row_index: bill.amount for bill in bills}
    grouped: dict[int, list[int]] = defaultdict(list)
    for bill in positive:
        grouped[bill.paise].append(bill.row_index)
    amount_groups = [
        _AmountGroup(paise=paise, row_indices=sorted(indices))
        for paise, indices in sorted(grouped.items())
    ]
    prepared = [
        _prepare_target(index + 1, bill_count, amount, paise, amount_groups)
        for index, (bill_count, amount, paise) in enumerate(targets)
    ]
    active = [item for item in prepared if item.structural_note is None]
    too_large = 0
    if prepared:
        largest = max(item.paise for item in prepared)
        too_large = sum(len(group.row_indices) for group in amount_groups if group.paise > largest)
    if too_large:
        warnings.append(
            f"{too_large:,} bills are larger than every target amount. They were left unmatched."
        )

    started = time.perf_counter()
    report(0.30, "Building the exact-match model")
    assignment: dict[int, list[int]] = {}
    solutions_seen = 0
    solve_seconds = 0.0
    if not positive or not active:
        solver_status, timed_out, proven = "PROVEN_IMPOSSIBLE", False, True
    elif (
        len(active) == 1
        and active[0].eligible_sum == active[0].paise
        and _eligible_rows(active[0], amount_groups) == active[0].bill_count
    ):
        only = active[0]
        assignment[only.group_id] = _rows_for_positions(amount_groups, only.eligible_positions)
        _assert_exact(assignment[only.group_id], amounts_by_row, only.paise)
        solver_status, timed_out, proven = "PROVEN_UNIQUE", False, True
    else:
        report(0.45, f"Solving with OR-Tools CP-SAT (limit {time_limit_seconds:.0f}s)")
        solved = _solve(amount_groups, active, time_limit_seconds, progress)
        assignment = solved.assignment
        solutions_seen = solved.solutions_seen
        solve_seconds = solved.wall_seconds
        solver_status, timed_out, proven = solved.status_name, solved.timed_out, solved.proven
        for group_id, row_indices in assignment.items():
            target = next(item for item in prepared if item.group_id == group_id)
            _assert_exact(row_indices, amounts_by_row, target.paise)
    if solve_seconds == 0.0:
        solve_seconds = time.perf_counter() - started

    report(0.90, "Checking unmatched targets")
    groups = _build_groups(
        prepared,
        assignment,
        amounts_by_row,
        amount_groups,
        timed_out=timed_out,
        proven=proven,
        time_limit_seconds=max(0.0, time_limit_seconds - (time.perf_counter() - started)),
        progress=progress,
    )
    matched_row_indices = [index for group in groups for index in group.row_indices]
    if len(set(matched_row_indices)) != len(matched_row_indices):
        raise RuntimeError("A bill was assigned twice. No results were returned.")
    invalid_set = {row.row_index for row in invalid_rows}
    matched_set = set(matched_row_indices)
    unmatched_row_indices = [
        index for index in range(len(table)) if index not in matched_set and index not in invalid_set
    ]
    status_label, matching_status = _overall_status(groups, timed_out, solver_status, time_limit_seconds)
    report(1.0, "Matching finished")
    return MatchResult(
        table=table,
        bill_column=bill_column,
        amount_column=amount_column,
        groups=groups,
        invalid_rows=invalid_rows,
        matched_row_indices=matched_row_indices,
        unmatched_row_indices=unmatched_row_indices,
        amounts_by_row=amounts_by_row,
        warnings=warnings,
        matching_status=matching_status,
        status_label=status_label,
        solver_status=solver_status,
        timed_out=timed_out,
        proven=proven,
        solve_seconds=solve_seconds,
        time_limit_seconds=time_limit_seconds,
        solutions_seen=solutions_seen,
        duplicate_bill_count=duplicate_count,
        empty_bill_count=empty_bill_count,
        total_matched_paise=sum(_amount_to_paise(amounts_by_row[index]) for index in matched_row_indices),
        total_unmatched_paise=sum(_amount_to_paise(amounts_by_row[index]) for index in unmatched_row_indices),
    )


def _target_pieces(text: str) -> list[str]:
    pieces: list[str] = []
    for line in text.replace(";", "\n").splitlines():
        for chunk in re.split(r",\s+", line.strip()):
            chunk = chunk.strip()
            if not chunk:
                continue
            compact = re.sub(r"\s+", "", chunk)
            if "," in compact and not _ONE_NUMBER.fullmatch(compact):
                pieces.extend(part.strip() for part in chunk.split(",") if part.strip())
            else:
                pieces.append(chunk)
    return pieces


def _parse_money_text(raw: str) -> tuple[Decimal | None, int | None, str | None]:
    text = raw.strip()
    if text == "" or text.lower() in {"nan", "none", "null"}:
        return None, None, "Empty amount"
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    for token in ("₹", "Rs.", "Rs", "INR", "USD", "$", "EUR", "€", "\u00a0", " "):
        text = text.replace(token, "")
    text = text.replace(",", "")
    if negative and not text.startswith("-"):
        text = "-" + text
    try:
        return _finish_decimal(Decimal(text))
    except InvalidOperation:
        return None, None, "Invalid amount"


def _finish_decimal(amount: Decimal) -> tuple[Decimal | None, int | None, str | None]:
    if not amount.is_finite():
        return None, None, "Invalid amount"
    if amount < 0:
        return None, None, "Negative amount"
    scaled = amount * 100
    if scaled != scaled.to_integral_value():
        return None, None, "Amount has more than 2 decimal places and was not rounded"
    paise = int(scaled.to_integral_value())
    if paise > MAX_PAISE:
        return None, None, "Amount is too large to match exactly"
    return paise_to_amount(paise), paise, None


def _amount_to_paise(amount: Decimal) -> int:
    return int((amount * 100).to_integral_value())


def _require_columns(table: pd.DataFrame, bill_column: str | None, amount_column: str) -> None:
    if amount_column not in table.columns:
        raise ValueError(f"Amount column '{amount_column}' was not found in the file.")
    if bill_column and bill_column not in table.columns:
        raise ValueError(f"Bill Number column '{bill_column}' was not found in the file.")


def _bill_key(value: object) -> str | None:
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    if text.lower() in {"", "nan", "none", "<na>"}:
        return None
    if text.endswith(".0") and text[:-2].lstrip("-").isdigit():
        text = text[:-2]
    return text


def _bill_number_warnings(series: pd.Series) -> tuple[int, int, str | None]:
    empty_count = 0
    counter: Counter[str] = Counter()
    for value in series.tolist():
        try:
            missing = bool(pd.isna(value))
        except (TypeError, ValueError):
            missing = False
        if missing or str(value).strip() == "":
            empty_count += 1
            continue
        counter[str(value).strip()] += 1
    duplicates = sorted(bill for bill, count in counter.items() if count > 1)
    if not duplicates:
        return 0, empty_count, None
    preview = ", ".join(duplicates[:10])
    extra = len(duplicates) - 10
    if extra > 0:
        preview = f"{preview}, and {extra} more"
    warning = (
        f"{len(duplicates):,} bill numbers are duplicated ({preview}). "
        "Each row is still a separate bill and can be matched on its own."
    )
    return len(duplicates), empty_count, warning


def _classify_amounts(series: pd.Series) -> tuple[list[_Bill], list[InvalidRow]]:
    bills: list[_Bill] = []
    invalid_rows: list[InvalidRow] = []
    for row_index, raw in enumerate(series.tolist()):
        amount, paise, error = parse_money(raw)
        if error is not None or amount is None or paise is None:
            invalid_rows.append(InvalidRow(row_index, error or "Invalid amount"))
        else:
            bills.append(_Bill(row_index, paise, amount))
    return bills, invalid_rows


def _eligible_rows(target: _PreparedTarget, amount_groups: list[_AmountGroup]) -> int:
    return sum(len(amount_groups[index].row_indices) for index in target.eligible_positions)


def _prepare_target(
    group_id: int, bill_count: int, amount: Decimal, paise: int, amount_groups: list[_AmountGroup]
) -> _PreparedTarget:
    prepared = _PreparedTarget(group_id=group_id, bill_count=bill_count, amount=amount, paise=paise)
    positions = [index for index, group in enumerate(amount_groups) if group.paise <= paise]
    prepared.eligible_positions = positions
    prepared.eligible_sum = sum(
        amount_groups[index].paise * len(amount_groups[index].row_indices) for index in positions
    )
    eligible_rows = sum(len(amount_groups[index].row_indices) for index in positions)
    if eligible_rows < bill_count:
        prepared.structural_note = (
            "No exact match found. There are not enough bills small enough to make a group of this size."
        )
        return prepared
    if not positions or prepared.eligible_sum < paise:
        prepared.structural_note = (
            "No exact match found. The target is larger than the total of every bill small enough to fit in it."
        )
        return prepared
    divisor = 0
    for index in positions:
        divisor = gcd(divisor, amount_groups[index].paise)
    prepared.gcd_value = divisor or 1
    if divisor and paise % divisor != 0:
        prepared.structural_note = (
            "No exact match found. Eligible bill amounts are all multiples of "
            f"{format_amount(paise_to_amount(divisor))}, and the target is not."
        )
    return prepared


def _rows_for_positions(amount_groups: list[_AmountGroup], positions: list[int]) -> list[int]:
    rows: list[int] = []
    for index in positions:
        rows.extend(amount_groups[index].row_indices)
    rows.sort()
    return rows


@dataclass
class _UniformGroupPack:
    assignment: dict[int, list[int]]
    solutions_seen: int
    timed_out: bool
    status_name: str


def _try_k_uniform_groups(
    amount_groups: list[_AmountGroup],
    bill_count: int,
    paise: int,
    group_count: int,
    time_limit_seconds: float,
) -> tuple[bool, dict[int, list[int]], int, str, bool]:
    if group_count <= 0:
        return True, {}, 0, "OPTIMAL", False
    eligible = [index for index, group in enumerate(amount_groups) if group.paise <= paise]
    if not eligible:
        return False, {}, 0, "INFEASIBLE", False
    divisor = 0
    for index in eligible:
        divisor = gcd(divisor, amount_groups[index].paise)
    divisor = divisor or 1
    if paise % divisor != 0:
        return False, {}, 0, "INFEASIBLE", False

    model = cp_model.CpModel()
    used_vars: dict[tuple[int, int], cp_model.IntVar] = {}
    for slot in range(group_count):
        terms: list[cp_model.IntVar] = []
        coeffs: list[int] = []
        for position in eligible:
            group = amount_groups[position]
            var = model.NewIntVar(0, len(group.row_indices), f"u_{group_count}_{position}_{slot}")
            used_vars[(position, slot)] = var
            terms.append(var)
            coeffs.append(group.paise // divisor)
        model.Add(sum(terms) == bill_count)
        model.Add(cp_model.LinearExpr.weighted_sum(terms, coeffs) == paise // divisor)

    for position, group in enumerate(amount_groups):
        vars_for_amount = [used_vars[(position, slot)] for slot in range(group_count) if (position, slot) in used_vars]
        if vars_for_amount:
            model.Add(sum(vars_for_amount) <= len(group.row_indices))

    solver = cp_model.CpSolver()
    _configure_deterministic_solver(solver, time_limit_seconds)
    status = solver.Solve(model)
    status_name = solver.StatusName(status)
    timed_out = status in (cp_model.UNKNOWN,)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return False, {}, 0, status_name, timed_out

    pools = {position: list(group.row_indices) for position, group in enumerate(amount_groups)}
    assignment: dict[int, list[int]] = {}
    for slot in range(group_count):
        chosen: list[int] = []
        total_paise = 0
        for position in eligible:
            need = solver.Value(used_vars[(position, slot)])
            if need <= 0:
                continue
            pool = pools[position]
            if need > len(pool):
                return False, {}, 0, "SOLVER_ERROR", False
            chosen.extend(pool[:need])
            del pool[:need]
            total_paise += need * amount_groups[position].paise
        if len(chosen) != bill_count or total_paise != paise:
            return False, {}, 0, "SOLVER_ERROR", False
        assignment[slot + 1] = sorted(chosen)
    return True, assignment, 1, status_name, timed_out


def _try_k_uniform_groups_stable(
    amount_groups: list[_AmountGroup],
    bill_count: int,
    paise: int,
    group_count: int,
    attempt_seconds: float,
) -> tuple[bool, dict[int, list[int]], int, str, bool]:
    ok, assignment, seen, solved_name, timed = _try_k_uniform_groups(
        amount_groups, bill_count, paise, group_count, attempt_seconds
    )
    if ok and assignment:
        return ok, assignment, seen, solved_name, False
    if not timed:
        return ok, assignment, seen, solved_name, timed
    retry = min(attempt_seconds * 2.5, 20.0)
    ok2, assignment2, seen2, solved_name2, timed2 = _try_k_uniform_groups(
        amount_groups, bill_count, paise, group_count, retry
    )
    return ok2, assignment2, seen + seen2, solved_name2, timed2


def _try_k_variable_size_groups_stable(
    amount_groups: list[_AmountGroup],
    allowed_sizes: tuple[int, ...],
    paise: int,
    group_count: int,
    attempt_seconds: float,
) -> tuple[bool, dict[int, list[int]], int, str, bool]:
    ok, assignment, seen, solved_name, timed = _try_k_variable_size_groups(
        amount_groups, allowed_sizes, paise, group_count, attempt_seconds
    )
    if ok and assignment:
        return ok, assignment, seen, solved_name, False
    if not timed:
        return ok, assignment, seen, solved_name, timed
    retry = min(attempt_seconds * 2.5, 20.0)
    ok2, assignment2, seen2, solved_name2, timed2 = _try_k_variable_size_groups(
        amount_groups, allowed_sizes, paise, group_count, retry
    )
    return ok2, assignment2, seen + seen2, solved_name2, timed2


def _max_uniform_groups_joint(
    amount_groups: list[_AmountGroup],
    bill_count: int,
    paise: int,
    time_limit_seconds: float,
    progress: ProgressCallback | None,
) -> _UniformGroupPack:
    max_groups = sum(len(group.row_indices) for group in amount_groups) // bill_count
    if max_groups <= 0:
        return _UniformGroupPack({}, 0, False, "INFEASIBLE")

    deadline = time.perf_counter() + time_limit_seconds
    attempt_seconds = _solver_attempt_budget(time_limit_seconds, max_groups)
    best_assignment: dict[int, list[int]] = {}
    best_k = 0
    solutions_seen = 0
    timed_out = False
    status_name = "INFEASIBLE"
    low, high = 0, max_groups

    while low <= high and time.perf_counter() < deadline:
        mid = (low + high) // 2
        if mid <= 0:
            low = 1
            continue
        if progress is not None:
            progress(0.35, f"Checking {mid} groups together")
        if time.perf_counter() >= deadline:
            timed_out = True
            break
        ok, assignment, seen, solved_name, timed = _try_k_uniform_groups_stable(
            amount_groups, bill_count, paise, mid, attempt_seconds
        )
        solutions_seen += seen
        if ok and assignment:
            best_k = mid
            best_assignment = assignment
            status_name = solved_name
            low = mid + 1
            continue
        if timed:
            timed_out = True
            break
        high = mid - 1

    probe_k = best_k + 1
    while probe_k <= max_groups and time.perf_counter() < deadline:
        if progress is not None:
            progress(0.55, f"Verifying {probe_k} groups")
        slice_seconds = max(attempt_seconds, deadline - time.perf_counter())
        ok, assignment, seen, solved_name, timed = _try_k_uniform_groups_stable(
            amount_groups, bill_count, paise, probe_k, slice_seconds
        )
        solutions_seen += seen
        if ok and assignment:
            best_k = probe_k
            best_assignment = assignment
            status_name = solved_name
            probe_k += 1
            continue
        if timed:
            timed_out = True
        break

    if best_k == 0 and time.perf_counter() < deadline:
        ok, assignment, seen, solved_name, timed = _try_k_uniform_groups_stable(
            amount_groups, bill_count, paise, 1, attempt_seconds
        )
        solutions_seen += seen
        if ok and assignment:
            best_assignment = assignment
            best_k = 1
            status_name = solved_name
        if timed:
            timed_out = True

    if best_k > 0 and time.perf_counter() < deadline:
        left = max(0.5, deadline - time.perf_counter())
        ok, assignment, seen, solved_name, timed = _try_k_uniform_groups_stable(
            amount_groups, bill_count, paise, best_k, left
        )
        solutions_seen += seen
        if ok and assignment:
            best_assignment = assignment
            status_name = solved_name
            timed_out = False
        elif timed:
            timed_out = True

    if time.perf_counter() >= deadline - 0.05 and probe_k <= max_groups:
        timed_out = True

    return _UniformGroupPack(best_assignment, solutions_seen, timed_out, status_name)


def _try_k_variable_size_groups(
    amount_groups: list[_AmountGroup],
    allowed_sizes: tuple[int, ...],
    paise: int,
    group_count: int,
    time_limit_seconds: float,
) -> tuple[bool, dict[int, list[int]], int, str, bool]:
    allowed_sizes = tuple(sorted(set(int(n) for n in allowed_sizes)))
    if len(allowed_sizes) == 1:
        return _try_k_uniform_groups(
            amount_groups, allowed_sizes[0], paise, group_count, time_limit_seconds
        )
    if group_count <= 0:
        return True, {}, 0, "OPTIMAL", False
    eligible = [index for index, group in enumerate(amount_groups) if group.paise <= paise]
    if not eligible:
        return False, {}, 0, "INFEASIBLE", False
    divisor = 0
    for index in eligible:
        divisor = gcd(divisor, amount_groups[index].paise)
    divisor = divisor or 1
    if paise % divisor != 0:
        return False, {}, 0, "INFEASIBLE", False

    size_domain = cp_model.Domain.FromValues(list(allowed_sizes))
    model = cp_model.CpModel()
    used_vars: dict[tuple[int, int], cp_model.IntVar] = {}
    for slot in range(group_count):
        size_var = model.NewIntVarFromDomain(size_domain, f"sz_{group_count}_{slot}")
        terms: list[cp_model.IntVar] = []
        coeffs: list[int] = []
        for position in eligible:
            group = amount_groups[position]
            var = model.NewIntVar(0, len(group.row_indices), f"u_{group_count}_{position}_{slot}")
            used_vars[(position, slot)] = var
            terms.append(var)
            coeffs.append(group.paise // divisor)
        model.Add(sum(terms) == size_var)
        model.Add(cp_model.LinearExpr.weighted_sum(terms, coeffs) == paise // divisor)

    for position, group in enumerate(amount_groups):
        vars_for_amount = [used_vars[(position, slot)] for slot in range(group_count) if (position, slot) in used_vars]
        if vars_for_amount:
            model.Add(sum(vars_for_amount) <= len(group.row_indices))

    solver = cp_model.CpSolver()
    _configure_deterministic_solver(solver, time_limit_seconds)
    status = solver.Solve(model)
    status_name = solver.StatusName(status)
    timed_out = status in (cp_model.UNKNOWN,)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return False, {}, 0, status_name, timed_out

    pools = {position: list(group.row_indices) for position, group in enumerate(amount_groups)}
    assignment: dict[int, list[int]] = {}
    for slot in range(group_count):
        chosen: list[int] = []
        total_paise = 0
        expected_size = 0
        for position in eligible:
            need = solver.Value(used_vars[(position, slot)])
            if need <= 0:
                continue
            pool = pools[position]
            if need > len(pool):
                return False, {}, 0, "SOLVER_ERROR", False
            chosen.extend(pool[:need])
            del pool[:need]
            total_paise += need * amount_groups[position].paise
            expected_size += need
        if expected_size not in allowed_sizes or total_paise != paise:
            return False, {}, 0, "SOLVER_ERROR", False
        assignment[slot + 1] = sorted(chosen)
    return True, assignment, 1, status_name, timed_out


def _max_variable_size_groups_joint(
    amount_groups: list[_AmountGroup],
    allowed_sizes: tuple[int, ...],
    paise: int,
    time_limit_seconds: float,
    progress: ProgressCallback | None,
) -> _UniformGroupPack:
    allowed_sizes = tuple(sorted(set(int(n) for n in allowed_sizes)))
    if len(allowed_sizes) == 1:
        return _max_uniform_groups_joint(
            amount_groups, allowed_sizes[0], paise, time_limit_seconds, progress
        )
    min_size = allowed_sizes[0]
    bill_pool: dict[int, Decimal] = {}
    for group in amount_groups:
        for index in group.row_indices:
            bill_pool[index] = paise_to_amount(group.paise)
    max_groups = sum(len(group.row_indices) for group in amount_groups) // min_size
    if max_groups <= 0:
        return _UniformGroupPack({}, 0, False, "INFEASIBLE")

    deadline = time.perf_counter() + time_limit_seconds
    attempt_seconds = _solver_attempt_budget(time_limit_seconds, max_groups)
    best_assignment: dict[int, list[int]] = {}
    best_k = 0
    solutions_seen = 0
    timed_out = False
    status_name = "INFEASIBLE"
    low, high = 0, max_groups

    while low <= high and time.perf_counter() < deadline:
        mid = (low + high) // 2
        if mid <= 0:
            low = 1
            continue
        if progress is not None:
            progress(0.35, f"Checking {mid} groups together")
        if time.perf_counter() >= deadline:
            timed_out = True
            break
        ok, assignment, seen, solved_name, timed = _try_k_variable_size_groups_stable(
            amount_groups, allowed_sizes, paise, mid, attempt_seconds
        )
        solutions_seen += seen
        if ok and assignment:
            best_k = mid
            best_assignment = assignment
            status_name = solved_name
            low = mid + 1
            continue
        if timed:
            timed_out = True
            break
        high = mid - 1

    probe_k = best_k + 1
    while probe_k <= max_groups and time.perf_counter() < deadline:
        if progress is not None:
            progress(0.55, f"Verifying {probe_k} groups")
        slice_seconds = max(attempt_seconds, deadline - time.perf_counter())
        ok, assignment, seen, solved_name, timed = _try_k_variable_size_groups_stable(
            amount_groups, allowed_sizes, paise, probe_k, slice_seconds
        )
        solutions_seen += seen
        if ok and assignment:
            best_k = probe_k
            best_assignment = assignment
            status_name = solved_name
            probe_k += 1
            continue
        if timed:
            timed_out = True
        break

    if best_k == 0 and time.perf_counter() < deadline:
        ok, assignment, seen, solved_name, timed = _try_k_variable_size_groups_stable(
            amount_groups, allowed_sizes, paise, 1, attempt_seconds
        )
        solutions_seen += seen
        if ok and assignment:
            best_assignment = assignment
            best_k = 1
            status_name = solved_name
        if timed:
            timed_out = True

    if best_k > 0 and time.perf_counter() < deadline:
        left = max(0.5, deadline - time.perf_counter())
        ok, assignment, seen, solved_name, timed = _try_k_variable_size_groups_stable(
            amount_groups, allowed_sizes, paise, best_k, left
        )
        solutions_seen += seen
        if ok and assignment:
            best_assignment = assignment
            status_name = solved_name
            timed_out = False
        elif timed:
            timed_out = True

    if time.perf_counter() >= deadline - 0.05 and probe_k <= max_groups:
        timed_out = True

    return _UniformGroupPack(best_assignment, solutions_seen, timed_out, status_name)


def _assert_exact(row_indices: list[int], amounts_by_row: dict[int, Decimal], target_paise: int) -> None:
    total = sum(_amount_to_paise(amounts_by_row[index]) for index in row_indices)
    if total != target_paise:
        raise RuntimeError(
            "The solver returned a group that does not equal the target amount. No matches were returned."
        )


class _SolutionObserver(cp_model.CpSolverSolutionCallback):
    """Keep the best feasible assignment seen during search."""

    def __init__(self, y_vars, used_vars, progress: ProgressCallback | None, target_count: int) -> None:
        super().__init__()
        self._y_vars = y_vars
        self._used_vars = used_vars
        self._progress = progress
        self._target_count = target_count
        self._feasibility_only = not y_vars
        self.solutions_seen = 0
        self.best_count = -1
        self.best_y: list[int] | None = None
        self.best_used: dict[tuple[int, int], int] | None = None
        self._last_report = 0.0

    def on_solution_callback(self) -> None:
        self.solutions_seen += 1
        if self._feasibility_only:
            count = 1
            ys: list[int] = []
        else:
            ys = [self.Value(var) for var in self._y_vars]
            count = int(sum(ys))
        if count < self.best_count or (count == self.best_count and self.best_used is not None):
            return
        self.best_count = count
        self.best_y = ys
        self.best_used = {} if count == 0 else {
            key: self.Value(var) for key, var in self._used_vars.items() if self.Value(var)
        }
        now = time.perf_counter()
        if self._progress is not None and now - self._last_report >= 0.4:
            self._last_report = now
            self._progress(0.6, f"Solving… {count} of {self._target_count} target groups found so far")


def _solve(amount_groups, active, time_limit_seconds: float, progress) -> _SolveInfo:
    if len(active) == 1:
        return _solve_single(amount_groups, active[0], time_limit_seconds, progress)
    return _solve_joint(amount_groups, active, time_limit_seconds, progress)


def _solve_single(amount_groups, target: _PreparedTarget, time_limit_seconds: float, progress) -> _SolveInfo:
    model = cp_model.CpModel()
    used_vars = {}
    terms = []
    coeffs = []
    divisor = target.gcd_value
    for position in target.eligible_positions:
        group = amount_groups[position]
        var = model.NewIntVar(0, len(group.row_indices), f"use_{position}")
        used_vars[(position, 0)] = var
        terms.append(var)
        coeffs.append(group.paise // divisor)
    model.Add(cp_model.LinearExpr.weighted_sum(terms, coeffs) == target.paise // divisor)
    model.Add(sum(used_vars.values()) == target.bill_count)
    return _run_solver(model, used_vars, [], [target], amount_groups, time_limit_seconds, progress, True, True)


def _solve_joint(amount_groups, active, time_limit_seconds: float, progress) -> _SolveInfo:
    """Maximize how many targets can be filled together, then the amount filled."""
    model = cp_model.CpModel()
    used_vars = {}
    y_vars = []
    objective_terms = []
    objective_coeffs = []
    secondary_cap = sum(target.paise for target in active) + 1
    for slot, target in enumerate(active):
        y_var = model.NewBoolVar(f"match_{target.group_id}")
        y_vars.append(y_var)
        objective_terms.append(y_var)
        objective_coeffs.append(secondary_cap + target.paise)
        terms = []
        coeffs = []
        divisor = target.gcd_value
        for position in target.eligible_positions:
            group = amount_groups[position]
            var = model.NewIntVar(0, len(group.row_indices), f"use_{position}_{target.group_id}")
            used_vars[(position, slot)] = var
            terms.append(var)
            coeffs.append(group.paise // divisor)
        model.Add(cp_model.LinearExpr.weighted_sum(terms, coeffs) == (target.paise // divisor) * y_var)
        model.Add(sum(terms) == target.bill_count * y_var)
    for position, group in enumerate(amount_groups):
        vars_for_amount = [
            used_vars[(position, slot)] for slot in range(len(active)) if (position, slot) in used_vars
        ]
        if len(vars_for_amount) > 1:
            model.Add(sum(vars_for_amount) <= len(group.row_indices))
    model.Maximize(cp_model.LinearExpr.weighted_sum(objective_terms, objective_coeffs))
    if y_vars:
        model.AddDecisionStrategy(y_vars, cp_model.CHOOSE_FIRST, cp_model.SELECT_MAX_VALUE)
    return _run_solver(model, used_vars, y_vars, active, amount_groups, time_limit_seconds, progress, False, False)


def _run_solver(model, used_vars, y_vars, y_targets, amount_groups, time_limit_seconds, progress, stop_at_first, require_positive):
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = time_limit_seconds
    solver.parameters.num_search_workers = max(1, min(8, os.cpu_count() or 1))
    solver.parameters.random_seed = 1
    solver.parameters.log_search_progress = False
    if stop_at_first:
        solver.parameters.stop_after_first_solution = True
    observer = _SolutionObserver(y_vars, used_vars, progress, len(y_targets))
    status = solver.Solve(model, observer)
    status_name = solver.StatusName(status)
    wall_seconds = solver.WallTime()
    if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        chosen_used = {key: solver.Value(var) for key, var in used_vars.items() if solver.Value(var)}
        chosen_y = [solver.Value(var) for var in y_vars] if y_vars else [1]
    elif observer.best_count > 0 and observer.best_used:
        chosen_used = observer.best_used
        chosen_y = observer.best_y if y_vars else [1]
        status_name = "FEASIBLE"
    else:
        chosen_used, chosen_y = {}, []
    assignment = _assignment_from_used(chosen_used, chosen_y, y_targets, amount_groups) if chosen_y else {}
    found_match = bool(assignment)
    all_matched = bool(y_targets) and all(group.group_id in assignment for group in y_targets)
    seen = observer.solutions_seen
    if status == cp_model.MODEL_INVALID:
        return _SolveInfo(status_name, False, False, wall_seconds, seen, {})
    if status == cp_model.INFEASIBLE and not require_positive:
        return _SolveInfo("SOLVER_ERROR", False, False, wall_seconds, seen, {})
    if status == cp_model.INFEASIBLE:
        return _SolveInfo("INFEASIBLE", False, True, wall_seconds, seen, {})
    if require_positive and found_match:
        return _SolveInfo(status_name, False, True, wall_seconds, seen, assignment)
    if status == cp_model.OPTIMAL or (all_matched and found_match):
        name = "OPTIMAL" if status == cp_model.OPTIMAL else status_name
        return _SolveInfo(name, False, True, wall_seconds, seen, assignment)
    if found_match:
        return _SolveInfo(status_name, True, False, wall_seconds, seen, assignment)
    if status == cp_model.OPTIMAL:
        return _SolveInfo("OPTIMAL", False, True, wall_seconds, seen, {})
    return _SolveInfo(status_name, True, False, wall_seconds, seen, {})


def _assignment_from_used(used, y_values, targets, amount_groups) -> dict[int, list[int]]:
    pools = {position: list(group.row_indices) for position, group in enumerate(amount_groups)}
    assignment: dict[int, list[int]] = {}
    for slot, target in enumerate(targets):
        selected = bool(y_values[slot]) if y_values else True
        chosen: list[int] = []
        total_paise = 0
        for position in target.eligible_positions:
            need = used.get((position, slot), 0)
            if need <= 0:
                continue
            pool = pools[position]
            if need > len(pool):
                raise RuntimeError("The solver reused a bill. No matches were returned.")
            total_paise += need * amount_groups[position].paise
            chosen.extend(pool[:need])
            del pool[:need]
        if selected and (total_paise != target.paise or len(chosen) != target.bill_count):
            raise RuntimeError(
                "The solver returned a group that does not equal the target amount. No matches were returned."
            )
        if not selected and total_paise != 0:
            raise RuntimeError("The solver assigned bills to an unmatched target.")
        if selected and chosen:
            chosen.sort()
            assignment[target.group_id] = chosen
    return assignment


def _build_groups(prepared, assignment, amounts_by_row, amount_groups, *, timed_out, proven, time_limit_seconds, progress):
    unexplained = [
        item
        for item in prepared
        if item.structural_note is None and item.group_id not in assignment and proven and not timed_out
    ]
    needs_individual = proven and not timed_out and any(item.group_id in assignment for item in prepared) and bool(unexplained)
    individual: dict[int, str] = {}
    if needs_individual:
        slice_seconds = max(0.2, time_limit_seconds / len(unexplained)) if time_limit_seconds else 0.2
        for item in unexplained:
            if progress is not None:
                progress(0.92, f"Checking whether target {item.group_id} is possible on its own")
            individual[item.group_id] = _subset_status(amount_groups, item, min(slice_seconds, 10.0))
    groups: list[TargetGroup] = []
    for item in prepared:
        rows = assignment.get(item.group_id, [])
        actual_paise = sum(_amount_to_paise(amounts_by_row[index]) for index in rows)
        matched = bool(rows)
        if item.structural_note:
            note = item.structural_note
        elif matched and timed_out:
            note = "Exact match found before the time limit. The solver did not prove that matching more targets is impossible."
        elif matched:
            note = f"Exact match. {item.bill_count} bills sum to the target."
        elif timed_out or not proven:
            note = "Not matched before the solver stopped. This does not prove that no combination of bills equals this target."
        elif item.group_id in individual and individual[item.group_id] == "yes":
            note = (
                "An exact combination exists, but it reuses bills needed by other targets. "
                "This assignment matches the largest number of targets that can be filled together."
            )
        elif item.group_id in individual and individual[item.group_id] == "timeout":
            note = "Not included in the best assignment found. A follow-up check reached its time limit, so this target is not reported as impossible."
        else:
            note = "No exact match found. The solver proved that no combination of bills sums to this target."
        groups.append(
            TargetGroup(
                group_id=item.group_id,
                bill_count=item.bill_count,
                requested_amount=item.amount,
                requested_paise=item.paise,
                matched=matched,
                actual_amount=paise_to_amount(actual_paise),
                actual_paise=actual_paise,
                row_indices=rows,
                note=note,
            )
        )
    return groups


def _subset_status(amount_groups, target: _PreparedTarget, time_limit_seconds: float) -> str:
    info = _solve_single(amount_groups, target, time_limit_seconds, None)
    if info.assignment:
        return "yes"
    if info.proven and not info.timed_out:
        return "no"
    return "timeout"


def _overall_status(groups, timed_out: bool, solver_status: str, time_limit_seconds: float) -> tuple[str, str]:
    requested = len(groups)
    matched = sum(1 for group in groups if group.matched)
    limit_text = f"{time_limit_seconds:g}"
    if solver_status in {"MODEL_INVALID", "SOLVER_ERROR"}:
        return "Solver error", "The solver rejected the matching model. No bills were assigned."
    if matched == requested and matched > 0:
        noun = "target amount" if requested == 1 else "target amounts"
        return (
            "All targets matched",
            f"All {requested} {noun} were matched exactly. "
            "Each matched total equals its target to the paise, and no bill was reused.",
        )
    if timed_out and matched == 0:
        return (
            "Time limit reached",
            f"The solver reached the time limit of {limit_text} seconds before finding an exact match. "
            "This does not prove that no match exists. Increase the time limit and run the match again.",
        )
    if timed_out and matched > 0:
        return (
            "Partial match",
            f"Matched {matched} of {requested} target amounts before the time limit of {limit_text} seconds. "
            "Those matched totals are exact. The solver did not finish proving whether more targets "
            "can be matched, so the unmatched targets are not reported as impossible.",
        )
    if matched == 0:
        if requested == 1:
            detail = "No exact match found. It was proved that no combination of bills sums to the target amount."
        else:
            detail = "No exact match found. It was proved that none of the target amounts can be formed from these bills."
        return "No exact match", detail
    return (
        "Partial match",
        f"Matched {matched} of {requested} target amounts. "
        "It was proved that no additional target can be matched without reusing a bill.",
    )
