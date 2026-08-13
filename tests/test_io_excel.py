from openpyxl import Workbook

from src.io_excel import find_sheet, resolve_header_row


def test_find_sheet_is_case_and_whitespace_tolerant():
    workbook = Workbook()
    workbook.active.title = " Table  Export "
    sheet = find_sheet(workbook, "table export")
    assert sheet.title == " Table  Export "


def test_resolve_header_row_uses_anchor_rule_and_header_names():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Table Export"

    sheet["A1"] = "Transaction date"
    sheet["A6"] = "Transaction date"
    sheet["B6"] = "Counter portfolio"
    sheet["C6"] = "Trade Amount"
    sheet["D6"] = "Currency (price)"

    sheet["A7"] = "2026-03-01"
    sheet["B7"] = "AAA (EX)"
    sheet["C7"] = "100.0"
    sheet["D7"] = "USD"

    resolved = resolve_header_row(
        sheet,
        required=["Transaction date", "Counter portfolio", "Trade Amount", "Currency (price)"],
        optional=[],
        scan_rows=10,
        scan_cols=10,
    )
    assert resolved.row_index == 6
    assert resolved.columns["Transaction date"] == 0
    assert resolved.columns["Counter portfolio"] == 1
