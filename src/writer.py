from __future__ import annotations

from copy import copy
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

import config
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src import styles
from src.enrich import EnrichedRow
from src.pivot import PivotReport
from src.splits import SplitRow


_OUTPUT_HEADERS = ("Row Labels", "Sum of HKD Equiv", "Sum of HKD Equiv (RM Split)")
_MANDATE_OUTPUT_HEADERS = ("Mandate", "RM", "Fee type", "Sum of HKD Equiv", "Sum of HKD Equiv (RM Split)")
_REVIEW_HEADERS = (
    "Source row",
    "Counter portfolio",
    "Currency",
    "Cashflow",
    "FX",
    "Computed HKD Equivalent",
    "Export HKD Equivalent",
    "Delta",
    "Unresolved",
)
_ISSUE_HEADERS = ("Severity", "Category", "Sheet", "Row/Cell", "Message", "Action required")
_CONTROL_HEADERS = ("Counter portfolio", "Contact", "RM", "Split %", "Status")
_CONTROL_PROBLEM_TITLE = "Problem Rows"
_CONTROL_PROBLEM_HEADERS = ("Source row", "Field", "Reason", "Corrected value", "Transaction date", "Trade Amount")
_CONTROL_PROBLEM_START_COL = 7
_SEVERITY_ORDER = {"fatal": 0, "reviewable": 1, "warning": 2, "info": 3}
_DEFAULT_MIN_COL_WIDTH = 10
_DEFAULT_MAX_COL_WIDTH = 40


@dataclass(frozen=True)
class ProblemRow:
    source_row: int
    field: str
    reason: str
    transaction_date: object
    trade_amount: object
    corrected_value: object = None


def _issue_value(issue: object, key: str) -> object:
    if isinstance(issue, Mapping):
        return issue.get(key)
    return getattr(issue, key)


def _issue_value_or_blank(issue: object, key: str) -> object:
    if isinstance(issue, Mapping):
        return issue.get(key, "")
    return getattr(issue, key, "")


def _normalize_text(value: object) -> str:
    return " ".join(str(value).replace("\xa0", " ").split())


def _memo_font() -> Font:
    return Font(color=styles.MEMO_FONT_COLOR, italic=True)


def _number_or_blank(value: float | None) -> float | None:
    return None if value is None else float(value)


def _sorted_issues(issues: Sequence[object]) -> list[object]:
    return sorted(
        issues,
        key=lambda issue: (
            _SEVERITY_ORDER.get(_normalize_text(_issue_value(issue, "severity")).casefold(), 99),
            _normalize_text(_issue_value(issue, "category")).casefold(),
            _normalize_text(_issue_value(issue, "location")).casefold(),
        ),
    )


def _write_headers(sheet, headers: Sequence[str], *, start_col: int = 1) -> None:
    for col, header in enumerate(headers, start=start_col):
        cell = sheet.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)


def _apply_autofit(sheet, max_col: int) -> None:
    min_width = getattr(config, "MIN_COL_WIDTH", _DEFAULT_MIN_COL_WIDTH)
    max_width = getattr(config, "MAX_COL_WIDTH", _DEFAULT_MAX_COL_WIDTH)
    for col in range(1, max_col + 1):
        width = 0
        for row in sheet.iter_rows(min_col=col, max_col=col):
            cell = row[0]
            if cell.value is None:
                continue
            width = max(width, len(str(cell.value)))
        sheet.column_dimensions[get_column_letter(col)].width = max(min_width, min(max_width, width + 2))


def _write_breakdown_block(
    sheet: Worksheet,
    sections: Sequence[object],
    *,
    grand_total_b: float,
    grand_total_c: float,
    start_col: int,
) -> int:
    _write_headers(sheet, _OUTPUT_HEADERS, start_col=start_col)
    row_index = 2
    col_a = start_col
    col_b = start_col + 1
    col_c = start_col + 2
    for section in sections:
        label = getattr(section, "label")
        total_b = getattr(section, "total_b")
        total_c = getattr(section, "total_c")
        is_joint = bool(getattr(section, "is_joint"))
        fee_rows = getattr(section, "fee_rows")
        sheet.cell(row=row_index, column=col_a, value=label).font = Font(bold=True)
        b_cell = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(total_b))
        c_cell = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(total_c))
        b_cell.font = Font(bold=True)
        c_cell.font = Font(bold=True)
        b_cell.number_format = styles.HKD_NUMBER_FORMAT
        c_cell.number_format = styles.HKD_NUMBER_FORMAT
        if is_joint:
            c_cell.font = _memo_font()

        row_index += 1
        for fee_row in fee_rows:
            fee_type = getattr(fee_row, "fee_type")
            value_b = getattr(fee_row, "value_b")
            value_c = getattr(fee_row, "value_c")
            memo = bool(getattr(fee_row, "memo"))
            sheet.cell(row=row_index, column=col_a, value=fee_type).alignment = Alignment(indent=1)
            value_b = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(value_b))
            value_c = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(value_c))
            value_b.number_format = styles.HKD_NUMBER_FORMAT
            value_c.number_format = styles.HKD_NUMBER_FORMAT
            if memo:
                value_c.font = _memo_font()
            row_index += 1

        for col in range(col_a, col_c + 1):
            cell = sheet.cell(row=row_index, column=col)
            cell.border = Border(bottom=Side(style="medium", color=styles.RM_SEPARATOR_BLUE))
        row_index += 1

    sheet.cell(row=row_index, column=col_a, value="Grand Total").font = Font(bold=True)
    b_total = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(grand_total_b))
    c_total = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(grand_total_c))
    b_total.font = Font(bold=True)
    c_total.font = Font(bold=True)
    b_total.number_format = styles.HKD_NUMBER_FORMAT
    c_total.number_format = styles.HKD_NUMBER_FORMAT
    top_border = Border(top=Side(style="double"))
    for col in range(col_a, col_c + 1):
        sheet.cell(row=row_index, column=col).border = top_border
    return row_index


def _write_mandate_block(
    sheet: Worksheet,
    sections: Sequence[object],
    *,
    grand_total_b: float,
    grand_total_c: float,
    start_col: int,
) -> int:
    _write_headers(sheet, _MANDATE_OUTPUT_HEADERS, start_col=start_col)
    row_index = 2
    col_mandate = start_col
    col_rm = start_col + 1
    col_fee = start_col + 2
    col_b = start_col + 3
    col_c = start_col + 4
    for section in sections:
        label = getattr(section, "label")
        total_b = getattr(section, "total_b")
        total_c = getattr(section, "total_c")
        rm_sections = getattr(section, "rm_sections")
        sheet.cell(row=row_index, column=col_mandate, value=label).font = Font(bold=True)
        b_cell = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(total_b))
        c_cell = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(total_c))
        b_cell.font = Font(bold=True)
        c_cell.font = Font(bold=True)
        b_cell.number_format = styles.HKD_NUMBER_FORMAT
        c_cell.number_format = styles.HKD_NUMBER_FORMAT
        row_index += 1

        for rm_section in rm_sections:
            rm_label = getattr(rm_section, "label")
            rm_total_b = getattr(rm_section, "total_b")
            rm_total_c = getattr(rm_section, "total_c")
            fee_rows = getattr(rm_section, "fee_rows")
            sheet.cell(row=row_index, column=col_rm, value=rm_label).font = Font(bold=True)
            sheet.cell(row=row_index, column=col_rm).alignment = Alignment(indent=1)
            b_cell = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(rm_total_b))
            c_cell = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(rm_total_c))
            b_cell.font = Font(bold=True)
            c_cell.font = Font(bold=True)
            b_cell.number_format = styles.HKD_NUMBER_FORMAT
            c_cell.number_format = styles.HKD_NUMBER_FORMAT
            row_index += 1

            for fee_row in fee_rows:
                fee_type = getattr(fee_row, "fee_type")
                value_b = getattr(fee_row, "value_b")
                value_c = getattr(fee_row, "value_c")
                sheet.cell(row=row_index, column=col_fee, value=fee_type).alignment = Alignment(indent=2)
                value_b_cell = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(value_b))
                value_c_cell = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(value_c))
                value_b_cell.number_format = styles.HKD_NUMBER_FORMAT
                value_c_cell.number_format = styles.HKD_NUMBER_FORMAT
                row_index += 1

            for col in range(col_mandate, col_c + 1):
                cell = sheet.cell(row=row_index, column=col)
                cell.border = Border(bottom=Side(style="medium", color=styles.RM_SEPARATOR_BLUE))
            row_index += 1

    sheet.cell(row=row_index, column=col_mandate, value="Grand Total").font = Font(bold=True)
    b_total = sheet.cell(row=row_index, column=col_b, value=_number_or_blank(grand_total_b))
    c_total = sheet.cell(row=row_index, column=col_c, value=_number_or_blank(grand_total_c))
    b_total.font = Font(bold=True)
    c_total.font = Font(bold=True)
    b_total.number_format = styles.HKD_NUMBER_FORMAT
    c_total.number_format = styles.HKD_NUMBER_FORMAT
    top_border = Border(top=Side(style="double"))
    for col in range(col_mandate, col_c + 1):
        sheet.cell(row=row_index, column=col).border = top_border
    return row_index


def _write_output_sheet(sheet, report: PivotReport) -> None:
    _write_breakdown_block(
        sheet,
        report.sections,
        grand_total_b=report.grand_total_b,
        grand_total_c=report.grand_total_c,
        start_col=1,
    )
    _write_mandate_block(
        sheet,
        report.mandate_sections,
        grand_total_b=report.mandate_grand_total_b,
        grand_total_c=report.mandate_grand_total_c,
        start_col=7,
    )
    if any(section.label == "UNASSIGNED" for section in report.sections):
        note_cell = sheet.cell(
            row=1,
            column=4,
            value="NOTE: UNASSIGNED rows are included; complete RM/Mandate mapping in Mapping.xlsx.",
        )
        note_cell.font = Font(bold=True)
    if abs(report.mandate_vs_rm_grand_total_delta) > 1e-6:
        warn_cell = sheet.cell(
            row=1,
            column=12,
            value="WARNING: Mandate split grand total does not reconcile with RM split grand total.",
        )
        warn_cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"

    _apply_autofit(sheet, 10)


def _write_enriched_sheet(sheet, rows: Sequence[EnrichedRow], source_headers: Sequence[str] | None) -> None:
    headers = list(source_headers) if source_headers is not None else list(rows[0].raw.keys()) if rows else []
    headers.extend(["FX", "HKD Equiv", "RM", "Mandate"])
    _write_headers(sheet, headers)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    for row_index, row in enumerate(rows, start=2):
        for col, header in enumerate(headers[:-4], start=1):
            sheet.cell(row=row_index, column=col, value=row.raw.get(header))

        fx_cell = sheet.cell(row=row_index, column=len(headers) - 3, value=_number_or_blank(row.fx))
        hkd_cell = sheet.cell(row=row_index, column=len(headers) - 2, value=_number_or_blank(row.hkd_equivalent))
        rm_cell = sheet.cell(row=row_index, column=len(headers) - 1, value=row.rm)
        mandate_cell = sheet.cell(row=row_index, column=len(headers), value=row.mandate)
        fx_cell.number_format = styles.FX_RATE_NUMBER_FORMAT
        hkd_cell.number_format = styles.HKD_NUMBER_FORMAT

    _apply_autofit(sheet, len(headers))


def _copy_sheet(target: Worksheet, source: Worksheet) -> None:
    for row in source.iter_rows(min_row=1, max_row=source.max_row, min_col=1, max_col=source.max_column):
        for source_cell in row:
            target_cell = target.cell(row=source_cell.row, column=source_cell.column, value=source_cell.value)
            if source_cell.has_style:
                target_cell._style = copy(source_cell._style)
            if source_cell.number_format:
                target_cell.number_format = source_cell.number_format
            if source_cell.font:
                target_cell.font = copy(source_cell.font)
            if source_cell.fill:
                target_cell.fill = copy(source_cell.fill)
            if source_cell.border:
                target_cell.border = copy(source_cell.border)
            if source_cell.alignment:
                target_cell.alignment = copy(source_cell.alignment)
            if source_cell.protection:
                target_cell.protection = copy(source_cell.protection)
            if source_cell.comment is not None:
                target_cell.comment = copy(source_cell.comment)
            if source_cell.hyperlink is not None:
                target_cell._hyperlink = copy(source_cell.hyperlink)
    for key, dimension in source.column_dimensions.items():
        target.column_dimensions[key].width = dimension.width
        target.column_dimensions[key].hidden = dimension.hidden
    for key, dimension in source.row_dimensions.items():
        target.row_dimensions[key].height = dimension.height
        target.row_dimensions[key].hidden = dimension.hidden
    target.freeze_panes = source.freeze_panes
    if source.auto_filter.ref:
        target.auto_filter.ref = source.auto_filter.ref


def _write_control_problem_rows(sheet: Worksheet, problem_rows: Sequence[ProblemRow] | None) -> int:
    rows = list(problem_rows or [])
    if not rows:
        return len(_CONTROL_HEADERS)

    title_cell = sheet.cell(row=1, column=_CONTROL_PROBLEM_START_COL, value=_CONTROL_PROBLEM_TITLE)
    title_cell.font = Font(bold=True)
    for col, header in enumerate(_CONTROL_PROBLEM_HEADERS, start=_CONTROL_PROBLEM_START_COL):
        cell = sheet.cell(row=2, column=col, value=header)
        cell.font = Font(bold=True)
    for row_index, problem in enumerate(rows, start=3):
        sheet.cell(row=row_index, column=_CONTROL_PROBLEM_START_COL, value=problem.source_row)
        sheet.cell(row=row_index, column=_CONTROL_PROBLEM_START_COL + 1, value=problem.field)
        sheet.cell(row=row_index, column=_CONTROL_PROBLEM_START_COL + 2, value=problem.reason)
        sheet.cell(row=row_index, column=_CONTROL_PROBLEM_START_COL + 3, value=problem.corrected_value)
        sheet.cell(row=row_index, column=_CONTROL_PROBLEM_START_COL + 4, value=problem.transaction_date)
        sheet.cell(row=row_index, column=_CONTROL_PROBLEM_START_COL + 5, value=problem.trade_amount)
    return _CONTROL_PROBLEM_START_COL + len(_CONTROL_PROBLEM_HEADERS) - 1


def _write_control_sheet(
    sheet: Worksheet,
    split_rows: Sequence[SplitRow] | None,
    problem_rows: Sequence[ProblemRow] | None = None,
) -> None:
    _write_headers(sheet, _CONTROL_HEADERS)
    sheet.freeze_panes = "A2"
    rows = [row for row in (split_rows or []) if row.status.casefold() == "active"]
    separator_border = Border(bottom=Side(style="medium", color=styles.RM_SEPARATOR_BLUE))
    for row_index, row in enumerate(rows, start=2):
        sheet.cell(row=row_index, column=1, value=row.counter_portfolio)
        sheet.cell(row=row_index, column=2, value=row.contact)
        sheet.cell(row=row_index, column=3, value=row.rm)
        split_cell = sheet.cell(row=row_index, column=4, value=float(row.split_pct))
        split_cell.number_format = "0.00"
        sheet.cell(row=row_index, column=5, value=row.status)
    for offset, row in enumerate(rows):
        row_index = offset + 2
        next_row = rows[offset + 1] if offset + 1 < len(rows) else None
        if next_row is None or next_row.counter_portfolio != row.counter_portfolio:
            for col in range(1, len(_CONTROL_HEADERS) + 1):
                sheet.cell(row=row_index, column=col).border = separator_border
    max_col = len(_CONTROL_HEADERS)
    max_col = max(max_col, _write_control_problem_rows(sheet, problem_rows))
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(_CONTROL_HEADERS))}1"
    _apply_autofit(sheet, max_col)


def build_output_workbook(
    report: PivotReport,
    enriched_rows: Sequence[EnrichedRow],
    *,
    split_rows: Sequence[SplitRow] | None = None,
    problem_rows: Sequence[ProblemRow] | None = None,
    source_headers: Sequence[str] | None = None,
    mapping_sheet: Worksheet | None = None,
) -> Workbook:
    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)

    enriched_sheet = workbook.create_sheet("Table Export (enriched)")
    sheet1 = workbook.create_sheet("Sheet1")
    control = workbook.create_sheet("Control")
    output_sheet = workbook.create_sheet("Output")

    _write_enriched_sheet(enriched_sheet, enriched_rows, source_headers)
    if mapping_sheet is not None:
        _copy_sheet(sheet1, mapping_sheet)
    _write_control_sheet(control, split_rows, problem_rows)
    _write_output_sheet(output_sheet, report)

    return workbook


def write_output_workbook(
    path: Path,
    report: PivotReport,
    enriched_rows: Sequence[EnrichedRow],
    *,
    split_rows: Sequence[SplitRow] | None = None,
    problem_rows: Sequence[ProblemRow] | None = None,
    source_headers: Sequence[str] | None = None,
    mapping_sheet: Worksheet | None = None,
) -> Path:
    workbook = build_output_workbook(
        report,
        enriched_rows,
        split_rows=split_rows,
        problem_rows=problem_rows,
        source_headers=source_headers,
        mapping_sheet=mapping_sheet,
    )
    workbook.save(path)
    workbook.close()
    return path


def rewrite_control_and_output_tabs(
    path: Path,
    report: PivotReport,
    split_rows: Sequence[SplitRow],
    *,
    problem_rows: Sequence[tuple[int, str, str]] | None = None,
) -> Path:
    workbook = load_workbook(path, data_only=False)
    if "Control" in workbook.sheetnames:
        workbook.remove(workbook["Control"])
    if "Output" in workbook.sheetnames:
        workbook.remove(workbook["Output"])
    control = workbook.create_sheet("Control")
    output = workbook.create_sheet("Output")
    _write_control_sheet(control, split_rows, problem_rows)
    _write_output_sheet(output, report)
    workbook.save(path)
    workbook.close()
    return path
