"""Build the downloadable workbook. The uploaded file is never written to."""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from io import BytesIO
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from matching_engine import MatchResult, format_amount, group_status, parse_money

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="1F4E79", size=16)
SECTION_FONT = Font(name="Calibri", bold=True, color="1F4E79", size=13)
LABEL_FONT = Font(name="Calibri", bold=True, size=11)
BODY_FONT = Font(name="Calibri", size=11)
THIN = Border(
    left=Side(style="thin", color="D9E2F3"),
    right=Side(style="thin", color="D9E2F3"),
    top=Side(style="thin", color="D9E2F3"),
    bottom=Side(style="thin", color="D9E2F3"),
)
ZEBRA = PatternFill("solid", fgColor="F7F9FC")
STATUS_FILLS = {
    "All targets matched": PatternFill("solid", fgColor="C6EFCE"),
    "Partial match": PatternFill("solid", fgColor="DDEBF7"),
    "No exact match": PatternFill("solid", fgColor="FCE4D6"),
    "Time limit reached": PatternFill("solid", fgColor="FFF2CC"),
    "Solver error": PatternFill("solid", fgColor="F8CBAD"),
    "Groups created": PatternFill("solid", fgColor="C6EFCE"),
}
MONEY_FORMAT = "#,##0.00"
DATE_FORMAT = "DD-MMM-YYYY"
INTEGER_FORMAT = "#,##0"
GROUP_GAP_ROWS = 1


def matched_frame(result: MatchResult, customer_column: str | None = None, date_column: str | None = None) -> pd.DataFrame:
    columns, records = _matched_records(result, customer_column, date_column)
    return pd.DataFrame.from_records(records, columns=columns)


def unmatched_frame(result: MatchResult) -> pd.DataFrame:
    columns = [str(column) for column in result.table.columns]
    records = [_original_row(result, index, replace_amount=True) for index in result.unmatched_row_indices]
    return pd.DataFrame.from_records(records, columns=columns)


def invalid_frame(result: MatchResult) -> pd.DataFrame:
    columns = [str(column) for column in result.table.columns] + ["Invalid Reason"]
    records = []
    for invalid in result.invalid_rows:
        row = _original_row(result, invalid.row_index, replace_amount=False)
        row["Invalid Reason"] = invalid.reason
        records.append(row)
    return pd.DataFrame.from_records(records, columns=columns)


def build_workbook(
    result: MatchResult,
    *,
    customer_column: str | None = None,
    date_column: str | None = None,
    source_name: str = "",
) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    kno_column = _export_kno_column(result, customer_column=customer_column, date_column=date_column)
    _write_bill_groups_sheet(sheet, result, kno_column)
    workbook.properties.creator = "Excel Bill Amount Matching"
    workbook.properties.title = "Bill grouping results"
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _user_target_label(result: MatchResult, user_groups: list) -> str:
    if user_groups:
        return format_amount(user_groups[0].requested_amount)
    for warning in result.warnings:
        if warning.startswith("User target:"):
            return warning.removeprefix("User target:").strip()
    return "—"


def _user_groups(result: MatchResult) -> list:
    return [group for group in result.groups if group.note.startswith("User rule")]


def _groups_for_export(result: MatchResult) -> list:
    """All matched groups for the Excel download (not only notes starting with User rule)."""
    smaller = _smaller_groups(result)
    if not smaller:
        return sorted(result.groups, key=lambda group: group.group_id)
    primary = [group for group in result.groups if group not in smaller]
    if primary:
        return sorted(primary, key=lambda group: group.group_id)
    return sorted(result.groups, key=lambda group: group.group_id)


def _smaller_groups(result: MatchResult) -> list:
    return [group for group in result.groups if group.note.startswith("Smaller total")]


def _plain_amount_number(amount: float | Decimal) -> str:
    value = float(amount)
    if value == int(value):
        return str(int(value))
    return str(value)


def _user_target_amount(result: MatchResult, user_groups: list) -> Decimal | None:
    if user_groups:
        return user_groups[0].requested_amount
    for warning in result.warnings:
        if warning.startswith("User target:"):
            text = warning.removeprefix("User target:").strip()
            amount_part = text.split("—", 1)[0].strip()
            parsed = parse_money(amount_part)
            if parsed[0] is not None:
                return parsed[0]
    return None


def _append_rule_row(worksheet: Worksheet, bill_count: int, target_amount: Decimal | float) -> None:
    row = worksheet.max_row + 1
    text = f"Group size: {bill_count} and Target Amount: {_plain_amount_number(target_amount)}"
    worksheet.append([text, None, None, None])
    worksheet.cell(row, 1).font = BODY_FONT


def _smaller_group_buckets(smaller_groups: list) -> list[tuple[tuple[Decimal, int], list]]:
    buckets: dict[tuple[Decimal, int], list] = {}
    for group in smaller_groups:
        key = (group.requested_amount, group.bill_count)
        buckets.setdefault(key, []).append(group)
    return [
        (key, buckets[key])
        for key in sorted(buckets.keys(), key=lambda item: (-float(item[0]), -item[1]))
    ]


def _append_leftover_records(
    worksheet: Worksheet,
    result: MatchResult,
    kno_column: str | None,
    desc_column: str | None,
    indices: list[int],
) -> None:
    title_row = worksheet.max_row + 1
    worksheet.append(["Left Out Records:", None, None, None])
    worksheet.cell(title_row, 1).font = BODY_FONT
    header_row = worksheet.max_row + 1
    worksheet.append(["KNO", "Amount", "Description", None])
    for cell in worksheet[header_row]:
        if cell.value:
            cell.font = LABEL_FONT
    for index in indices:
        source = result.table.iloc[index]
        kno = (
            _kno_for_excel(_cell_value(source[kno_column]))
            if kno_column and kno_column in result.table.columns
            else str(index + 1)
        )
        amount = _amount_for_excel(float(result.amounts_by_row.get(index, source[result.amount_column])))
        description = (
            _cell_value(source[desc_column])
            if desc_column and desc_column in result.table.columns
            else ""
        )
        row_num = worksheet.max_row + 1
        worksheet.append([kno, amount, description, None])
        worksheet.cell(row_num, 1).number_format = "@"
        worksheet.cell(row_num, 2).number_format = INTEGER_FORMAT if isinstance(amount, int) else MONEY_FORMAT


def _write_bill_groups_sheet(worksheet: Worksheet, result: MatchResult, kno_column: str | None) -> None:
    worksheet.sheet_properties.tabColor = "548235"
    worksheet.sheet_view.showGridLines = True
    desc_column = _export_description_column(result)

    export_groups = _groups_for_export(result)
    smaller_groups = _smaller_groups(result)
    bill_count = export_groups[0].bill_count if export_groups else (smaller_groups[0].bill_count if smaller_groups else 0)
    user_target = _user_target_amount(result, _user_groups(result) or export_groups)

    worksheet.append(["Group", "KNO", "Amount", "Description"])
    for cell in worksheet[1]:
        cell.font = LABEL_FONT

    if bill_count and user_target is not None:
        _append_rule_row(worksheet, bill_count, user_target)

    if export_groups:
        _append_formatted_group_blocks(worksheet, result, kno_column, desc_column, export_groups)
        worksheet.append([None, None, None, None])

    if bill_count and user_target is not None:
        for size in range(bill_count - 1, 1, -1):
            _append_rule_row(worksheet, size, user_target)

    buckets = _smaller_group_buckets(smaller_groups)
    last_auto_target: Decimal | None = None
    for bucket_index, ((amount, size), bucket_groups) in enumerate(buckets):
        if bucket_index > 0:
            worksheet.append([None, None, None, None])
        _append_rule_row(worksheet, size, amount)
        last_auto_target = amount
        _append_formatted_group_blocks(worksheet, result, kno_column, desc_column, bucket_groups)

    matched_set = {index for group in result.groups for index in group.row_indices}
    leftover = [index for index in result.unmatched_row_indices if index not in matched_set]
    if leftover:
        worksheet.append([None, None, None, None])
        if last_auto_target is not None and bill_count:
            used_sizes = {
                bc
                for (amt, bc), groups in buckets
                if groups and float(amt) == float(last_auto_target)
            }
            for size in range(bill_count - 1, 1, -1):
                if size not in used_sizes:
                    _append_rule_row(worksheet, size, last_auto_target)
        _append_leftover_records(worksheet, result, kno_column, desc_column, leftover)

    worksheet.column_dimensions["A"].width = 22
    worksheet.column_dimensions["B"].width = 14
    worksheet.column_dimensions["C"].width = 12
    worksheet.column_dimensions["D"].width = 18


def _append_formatted_group_blocks(
    worksheet: Worksheet,
    result: MatchResult,
    kno_column: str | None,
    desc_column: str | None,
    groups: list,
) -> None:
    serial = 0
    for group_index, group in enumerate(groups):
        serial += 1
        header_row = worksheet.max_row + 1
        worksheet.append([f"Group {serial}", None, None, None])
        worksheet.cell(header_row, 1).font = SECTION_FONT
        ordered = sorted(group.row_indices)
        for bill_index, row_index in enumerate(ordered):
            label = f"Group {serial}" if bill_index == 0 else ""
            _append_bill_row_formatted(worksheet, result, kno_column, desc_column, row_index, group_cell=label)
        total = _amount_for_excel(float(group.actual_amount))
        sum_row = worksheet.max_row + 1
        worksheet.append([f"Group {serial} Total", None, total, None])
        worksheet.cell(sum_row, 1).font = BODY_FONT
        worksheet.cell(sum_row, 3).font = BODY_FONT
        worksheet.cell(sum_row, 3).number_format = INTEGER_FORMAT if isinstance(total, int) else MONEY_FORMAT
        if group_index < len(groups) - 1:
            for _ in range(GROUP_GAP_ROWS):
                worksheet.append([None, None, None, None])


def _append_bill_row_formatted(
    worksheet: Worksheet,
    result: MatchResult,
    kno_column: str | None,
    desc_column: str | None,
    index: int,
    *,
    group_cell: str | None,
) -> None:
    source = result.table.iloc[index]
    kno = (
        _kno_for_excel(_cell_value(source[kno_column]))
        if kno_column and kno_column in result.table.columns
        else str(index + 1)
    )
    amount = _amount_for_excel(float(result.amounts_by_row.get(index, source[result.amount_column])))
    description = (
        _cell_value(source[desc_column])
        if desc_column and desc_column in result.table.columns
        else ""
    )
    row_num = worksheet.max_row + 1
    worksheet.append([group_cell if group_cell is not None else None, kno, amount, description])
    worksheet.cell(row_num, 2).number_format = "@"
    worksheet.cell(row_num, 3).number_format = INTEGER_FORMAT if isinstance(amount, int) else MONEY_FORMAT


def _export_description_column(result: MatchResult) -> str | None:
    columns = [str(column) for column in result.table.columns]
    for column in columns:
        lowered = column.strip().lower()
        if lowered in {"description", "desc"}:
            return column
    for column in columns:
        if "description" in column.lower():
            return column
    return None


def _export_kno_column(
    result: MatchResult,
    *,
    customer_column: str | None,
    date_column: str | None,
) -> str | None:
    columns = [str(column) for column in result.table.columns]
    amount = str(result.amount_column)
    kno = getattr(result, "bill_column", None) or None
    if kno and str(kno) not in columns:
        kno = None
    if not kno:
        for column in columns:
            lowered = column.strip().lower()
            if lowered in {"kno", "k no", "k.no", "k number", "consumer no", "account no"} or "kno" in lowered:
                kno = column
                break
    if not kno:
        kno = _guess_kno_column(result, customer_column, date_column)
    return kno


def _guess_kno_column(
    result: MatchResult,
    customer_column: str | None,
    date_column: str | None,
) -> str | None:
    amount = str(result.amount_column)
    reserved = {amount, customer_column, date_column}
    best_column: str | None = None
    best_score = 0
    sample = result.table.head(400)
    for column in result.table.columns:
        name = str(column)
        if name in reserved:
            continue
        if "description" in name.lower() or name.lower() in {"desc", "group"}:
            continue
        score = 0
        for raw in sample[column].tolist():
            _, paise, error = parse_money(raw)
            if error is not None or paise is None:
                if isinstance(raw, (int, float)) or (isinstance(raw, str) and raw.strip().isdigit()):
                    score += 1
                continue
            if paise > 100_000_000:
                score += 2
            elif paise <= 50_000_000:
                score -= 1
        if score > best_score:
            best_score = score
            best_column = name
    return best_column


def _amount_for_excel(amount: float) -> int | float:
    if amount == int(amount):
        return int(amount)
    return amount


def _kno_for_excel(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value != value:
            return ""
        if float(value).is_integer():
            return str(int(value))
        return value
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].lstrip("-").isdigit():
        return text[:-2]
    return text


def _matched_records(result: MatchResult, customer_column: str | None, date_column: str | None):
    emitted = ["Group ID", "Original Bill Number", "Amount", "Target Amount"]
    if customer_column:
        emitted.insert(2, "Customer Name")
    if date_column:
        emitted.insert(3 if customer_column else 2, "Date")
    used_sources = {
        column
        for column in (result.bill_column, result.amount_column, customer_column, date_column)
        if column
    }
    taken = set(emitted)
    extras: list[tuple[str, str]] = []
    for column in result.table.columns:
        if column in used_sources:
            continue
        header = str(column)
        if header in taken:
            header = f"{header} (uploaded)"
        taken.add(header)
        extras.append((str(column), header))
    columns = emitted + [header for _, header in extras]
    records = []
    for group in result.groups:
        for index in group.row_indices:
            source = result.table.iloc[index]
            record = {
                "Group ID": group.group_id,
                "Original Bill Number": (
                    _cell_value(source[result.bill_column]) if result.bill_column else index + 1
                ),
                "Amount": float(result.amounts_by_row[index]),
                "Target Amount": float(group.requested_amount),
            }
            if customer_column:
                record["Customer Name"] = _cell_value(source[customer_column])
            if date_column:
                record["Date"] = _cell_value(source[date_column])
            for original, header in extras:
                record[header] = _cell_value(source[original])
            records.append(record)
    return columns, records


def _original_row(result: MatchResult, index: int, *, replace_amount: bool) -> dict[str, Any]:
    source = result.table.iloc[index]
    row = {}
    for column in result.table.columns:
        if replace_amount and column == result.amount_column:
            row[str(column)] = float(result.amounts_by_row[index])
        else:
            row[str(column)] = _cell_value(source[column])
    return row


def _write_table(worksheet: Worksheet, frame: pd.DataFrame, money_columns: set, date_columns: set, tab_color: str) -> None:
    headers = [str(column) for column in frame.columns] or ["No columns"]
    worksheet.append(headers)
    for record in frame.itertuples(index=False, name=None):
        worksheet.append(list(record))
    worksheet.row_dimensions[1].height = 22
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    money = {name for name in money_columns if name}
    dates = {name for name in date_columns if name}
    for column_index, header in enumerate(headers, start=1):
        number_format = MONEY_FORMAT if header in money else DATE_FORMAT if header in dates else None
        if header == "Group ID":
            number_format = INTEGER_FORMAT
        if number_format is None:
            continue
        for cell in worksheet.iter_cols(min_col=column_index, max_col=column_index, min_row=2, max_row=worksheet.max_row):
            for item in cell:
                if item.value is not None:
                    item.number_format = number_format
                    item.font = BODY_FONT
    if worksheet.max_row >= 2 and worksheet.max_column >= 1:
        last_column = get_column_letter(worksheet.max_column)
        worksheet.conditional_formatting.add(
            f"A2:{last_column}{worksheet.max_row}",
            FormulaRule(formula=["MOD(ROW(),2)=0"], fill=ZEBRA),
        )
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.sheet_properties.tabColor = tab_color
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToPage = True
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_view.showGridLines = False
    for column_index in range(1, worksheet.max_column + 1):
        letter = get_column_letter(column_index)
        width = len(str(worksheet.cell(1, column_index).value or "")) + 2
        for row_index in range(2, min(worksheet.max_row, 200) + 1):
            value = worksheet.cell(row_index, column_index).value
            if value is not None:
                width = max(width, min(len(str(value)) + 2, 42))
        worksheet.column_dimensions[letter].width = max(12, min(width, 42))


def _write_summary(worksheet, result: MatchResult, customer_column, date_column, source_name: str) -> None:
    worksheet.sheet_properties.tabColor = "1F4E79"
    worksheet.sheet_view.showGridLines = False
    worksheet.merge_cells("A1:B1")
    worksheet["A1"] = "Bill Amount Matching Summary"
    worksheet["A1"].font = TITLE_FONT
    worksheet.merge_cells("A2:B2")
    worksheet["A2"] = "Totals are calculated in integer paise. A matched group equals its target exactly."
    worksheet["A2"].font = Font(name="Calibri", italic=True, color="595959", size=10)
    metrics = [
        ("Total Uploaded Bills", result.total_uploaded, INTEGER_FORMAT),
        ("Total Matched Bills", len(result.matched_row_indices), INTEGER_FORMAT),
        ("Total Unmatched Bills", len(result.unmatched_row_indices), INTEGER_FORMAT),
        ("Total Matched Amount", float(result.total_matched_amount), MONEY_FORMAT),
        ("Total Unmatched Amount", float(result.total_unmatched_amount), MONEY_FORMAT),
        ("Target Amount", _target_amount_value(result), MONEY_FORMAT if len(result.groups) == 1 else None),
        ("Actual Matched Amount", float(result.actual_matched_amount), MONEY_FORMAT),
        ("Matching Status", result.matching_status, None),
        ("Total Invalid Bills", len(result.invalid_rows), INTEGER_FORMAT),
        ("Solver Status", result.solver_status, None),
        ("Solver Time (seconds)", round(result.solve_seconds, 3), "0.000"),
        ("Time Limit (seconds)", result.time_limit_seconds, "0"),
        ("Assignments Found During Search", result.solutions_seen, INTEGER_FORMAT),
        ("Duplicate Bill Numbers", result.duplicate_bill_count, INTEGER_FORMAT),
        ("Empty Bill Numbers", result.empty_bill_count, INTEGER_FORMAT),
        ("Source File", source_name or "Uploaded file", None),
        ("Bill Number Column", result.bill_column, None),
        ("Amount Column", result.amount_column, None),
        ("Customer Name Column", customer_column or "Not selected", None),
        ("Date Column", date_column or "Not selected", None),
        ("Notes", "\n".join(result.warnings) if result.warnings else "None", None),
    ]
    header_row = 4
    for column, title in ((1, "Metric"), (2, "Value")):
        cell = worksheet.cell(header_row, column, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for offset, (label, value, number_format) in enumerate(metrics, start=1):
        row = header_row + offset
        label_cell = worksheet.cell(row, 1, label)
        value_cell = worksheet.cell(row, 2, value)
        label_cell.font = LABEL_FONT
        value_cell.font = BODY_FONT
        label_cell.border = THIN
        value_cell.border = THIN
        value_cell.alignment = Alignment(vertical="center", wrap_text=True)
        if number_format and isinstance(value, (int, float)):
            value_cell.number_format = number_format
        if label == "Matching Status":
            value_cell.fill = STATUS_FILLS.get(result.status_label, PatternFill("solid", fgColor="FFFFFF"))
    target_header = header_row + len(metrics) + 2
    worksheet.merge_cells(start_row=target_header, start_column=1, end_row=target_header, end_column=7)
    worksheet.cell(target_header, 1, "Target results").font = SECTION_FONT
    for column_index, header in enumerate(
        ["Group ID", "Bills Required", "Target Amount", "Status", "Actual Matched Amount", "Bills Used", "Note"],
        start=1,
    ):
        cell = worksheet.cell(target_header + 1, column_index, header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for offset, group in enumerate(result.groups, start=2):
        row = target_header + offset
        values = [
            group.group_id,
            group.bill_count,
            float(group.requested_amount),
            group_status(group),
            float(group.actual_amount) if group.matched else None,
            len(group.row_indices),
            group.note,
        ]
        for column_index, value in enumerate(values, start=1):
            cell = worksheet.cell(row, column_index, value)
            cell.font = BODY_FONT
            cell.border = THIN
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        worksheet.cell(row, 3).number_format = MONEY_FORMAT
        worksheet.cell(row, 5).number_format = MONEY_FORMAT
        status_name = group_status(group)
        worksheet.cell(row, 4).fill = {
            "Matched": PatternFill("solid", fgColor="C6EFCE"),
            "Solver timeout": PatternFill("solid", fgColor="FFF2CC"),
        }.get(status_name, PatternFill("solid", fgColor="FCE4D6"))
    worksheet.freeze_panes = "A5"
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToPage = True
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.row_dimensions[1].height = 24
    for column, width in {"A": 16, "B": 18, "C": 22, "D": 28, "E": 26, "F": 14, "G": 72}.items():
        worksheet.column_dimensions[column].width = width


def _target_amount_value(result: MatchResult):
    if len(result.groups) == 1:
        return float(result.groups[0].requested_amount)
    return "; ".join(format_amount(group.requested_amount) for group in result.groups)


def _cell_value(value: Any) -> Any:
    if value is None or isinstance(value, str):
        return value
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return None
        return value
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, pd.Timestamp):
        if pd.isna(value):
            return None
        return value.to_pydatetime().replace(tzinfo=None)
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if value.tzinfo else value
    if isinstance(value, date):
        return value
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(value, "item"):
        try:
            return _cell_value(value.item())
        except Exception:
            return str(value)
    return str(value)