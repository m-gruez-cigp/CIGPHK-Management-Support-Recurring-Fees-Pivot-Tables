from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook
import pytest

from src.app import _read_generation_context
from src.enrich import build_enriched_row
from src.mapping import load_mapping_snapshot
from src.pivot import build_pivot_report
from src.validate import check_workbook, validate_internal_consistency
from src.writer import build_output_workbook


def _save_workbook(path: Path, sheets: dict[str, dict[str, object]]) -> None:
    workbook = Workbook()
    first = True
    for sheet_name, cells in sheets.items():
        sheet = workbook.active if first else workbook.create_sheet()
        sheet.title = sheet_name
        first = False
        for ref, value in cells.items():
            sheet[ref] = value
    workbook.save(path)
    workbook.close()


def _make_input_dirs(tmp_path: Path) -> tuple[Path, Path, Path]:
    input_dir = tmp_path / "01_Input"
    reference_dir = tmp_path / "02_Reference"
    output_dir = tmp_path / "03_Output"
    input_dir.mkdir()
    reference_dir.mkdir()
    output_dir.mkdir()
    return input_dir, reference_dir, output_dir


def _make_mapping_workbook(
    path: Path,
    *,
    fx_rows: list[tuple[object, object]] | None = None,
    contact_rows: list[tuple[object, object]] | None = None,
    portfolio_rows: list[tuple[object, object]] | None = None,
    split_rows: list[tuple[object, object, object, object, object]] | None = None,
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"

    for row, (currency, rate) in enumerate([("USD", 7.8)] if fx_rows is None else fx_rows, start=5):
        sheet[f"B{row}"] = currency
        sheet[f"C{row}"] = rate

    for row, (contact, rm) in enumerate([("AAA", "Alain Martin")] if contact_rows is None else contact_rows, start=5):
        sheet[f"H{row}"] = contact
        sheet[f"I{row}"] = rm

    for row, (portfolio, mandate) in enumerate(
        [("AAA (EX)", "Execution Only")] if portfolio_rows is None else portfolio_rows,
        start=5,
    ):
        sheet[f"N{row}"] = portfolio
        sheet[f"O{row}"] = mandate

    if split_rows is not None:
        split_sheet = workbook.create_sheet("RM Splits")
        for ref, value in {"A1": "Counter portfolio", "B1": "Contact", "C1": "RM", "D1": "Split %", "E1": "Status"}.items():
            split_sheet[ref] = value
        for row, values in enumerate(split_rows, start=2):
            for col, value in zip(["A", "B", "C", "D", "E"], values):
                split_sheet[f"{col}{row}"] = value

    workbook.save(path)
    workbook.close()


def _make_legacy_fx_mapping_workbook(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "USD"
    sheet["B1"] = 7.8
    sheet["A2"] = "HKD"
    sheet["B2"] = 1.0
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["H5"] = "AAA"
    sheet["I5"] = "Alain Martin"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    workbook.save(path)
    workbook.close()


def _make_legacy_fx_and_portfolio_mapping_workbook(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "USD"
    sheet["B1"] = 7.8
    sheet["A2"] = "HKD"
    sheet["B2"] = 1.0
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["H5"] = "AAA"
    sheet["I5"] = "Alain Martin"
    sheet["N1"] = "AAA (EX)"
    sheet["O1"] = "Execution Only"
    workbook.save(path)
    workbook.close()


def _make_partial_counter_portfolio_mapping_workbook(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["B5"] = "USD"
    sheet["C5"] = 7.8
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["H5"] = "AAA"
    sheet["I5"] = "Alain Martin"
    sheet["N4"] = "Counter portfolio"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    workbook.save(path)
    workbook.close()


def _make_input_workbook(
    path: Path,
    *,
    rows: list[dict[str, object]],
    extra_sheets: list[str] | None = None,
    headers: list[str] | None = None,
    sheet_name: str = "Table Export",
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    default_headers = headers is None
    headers = headers or [
        "Created",
        "Last modified",
        "Portfolio ID",
        "Portfolio name",
        "Counter portfolio",
        "Transaction date",
        "Settlement date",
        "Transaction type",
        "Portfolio custody",
        "Amount",
        "Account",
        "Currency (price)",
        "Portfolio Currency",
        "Unit price",
        "Description",
        "ID",
        "Trade Amount",
        "Trade Amount (PF)",
        "Trade Amount (PF, ef.)",
        "Cashflow",
        "Cost 1 (ef.)",
        "Cost 2 (ef.)",
        "Booked trade amount",
        "Security code",
        "Tags",
        "Hidden",
        "No.",
    ]
    for index, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=index, value=header)
    for row_index, values in enumerate(rows, start=2):
        normalised = dict(values)
        if default_headers and "Cashflow" not in normalised and "Trade Amount" in normalised:
            normalised["Cashflow"] = normalised["Trade Amount"]
        for index, header in enumerate(headers, start=1):
            if header in normalised:
                sheet.cell(row=row_index, column=index, value=normalised[header])
    for name in extra_sheets or []:
        workbook.create_sheet(name)
    workbook.save(path)
    workbook.close()


def _assert_blocking(result, output_dir: Path) -> None:
    fatal = [issue for issue in result.issues if issue.severity == "Fatal"]
    assert fatal
    assert all(issue.action for issue in fatal)
    assert not list(output_dir.glob("*.xlsx"))


def test_build_enriched_row_resolves_fx_rm_and_mandate():
    row = {
        "Counter portfolio": "C&D (AD)",
        "Currency (price)": "USD",
        "Trade Amount": 100,
        "Trade Amount (PF)": 100,
    }
    mapping = {
        "fx_rates": {"usd": 7.8},
        "contact_to_rms": {"c&d": ["Alain Martin", "Benoit Roy"]},
        "portfolio_to_mandate": {"c&d (ad)": "Advisory"},
    }
    enriched = build_enriched_row(2, row, mapping, known_contacts={"c&d"})
    assert enriched.fx == 7.8
    assert enriched.rm == "Alain Martin & Benoit Roy"
    assert enriched.mandate == "Advisory"
    assert enriched.hkd_equivalent == 780.0


@pytest.mark.parametrize(
    ("tags", "expected"),
    [
        ("1 C HCA EX 710 26 CS,FeeCalculation-Manual,", "HCA (EX)"),
        ("FeeCalculation-Manual,P HCA AD 435 22 MA", "HCA (AD)"),
        ("FeeCalculation-Manual,L HCA EX 198 17 PA (EX Client)", "HCA (EX)"),
        ("G HCA AD 499 22 H", "HCA (AD)"),
    ],
)
def test_build_enriched_row_reconstructs_counter_portfolio_from_tags(tags: str, expected: str):
    row = {
        "Counter portfolio": None,
        "Tags": tags,
        "Currency (price)": "HKD",
        "Trade Amount": 10,
    }
    mapping = {
        "fx_rates": {"hkd": 1.0},
        "contact_to_rms": {"hca": ["Person A"]},
        "portfolio_to_mandate": {"hca (ex)": "Execution Only", "hca (ad)": "Advisory"},
    }

    enriched = build_enriched_row(2, row, mapping, known_contacts={"hca"})

    assert enriched.raw["Counter portfolio"] == expected
    assert enriched.parsed_counter_portfolio is not None
    assert enriched.mandate == mapping["portfolio_to_mandate"][expected.casefold()]


def test_build_enriched_row_falls_back_to_portfolio_name_and_negates_reversals():
    row = {
        "Counter portfolio": None,
        "Tags": "FeeCalculation-Manual",
        "Portfolio name": "1-J-HCA-AD-610-24-YH",
        "Description": "Reversal : monthly custody fee",
        "Currency (price)": "HKD",
        "Trade Amount": -10,
        "Transaction type": "Fee",
    }
    mapping = {
        "fx_rates": {"hkd": 1.0},
        "contact_to_rms": {"hca": ["Person A"]},
        "portfolio_to_mandate": {"hca (ad)": "Advisory"},
    }

    enriched = build_enriched_row(2, row, mapping, known_contacts={"hca"})
    report = build_pivot_report([enriched])

    assert enriched.raw["Counter portfolio"] == "HCA (AD)"
    assert enriched.mandate == "Advisory"
    assert enriched.hkd_equivalent == -10.0
    assert report.grand_total_b == pytest.approx(-10.0)
    assert report.grand_total_b == pytest.approx(report.grand_total_c)
    assert report.mandate_grand_total_b == pytest.approx(-10.0)
    assert report.mandate_grand_total_b == pytest.approx(report.mandate_grand_total_c)


def test_check_workbook_blocks_when_input_folder_empty(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_when_multiple_input_files_present(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    (input_dir / "a.xlsx").write_text("x", encoding="utf-8")
    (input_dir / "b.xlsm").write_text("x", encoding="utf-8")
    (input_dir / "~$a.xlsx").write_text("x", encoding="utf-8")
    (input_dir / "notes.txt").write_text("x", encoding="utf-8")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)
    assert any("a.xlsx, b.xlsm" in issue.message for issue in result.issues)


def test_check_workbook_ignores_lock_and_non_excel_files_for_input_count(tmp_path: Path):
    input_dir, reference_dir, _output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    (input_dir / "~$report.xlsx").write_text("x", encoding="utf-8")
    (input_dir / "README.txt").write_text("x", encoding="utf-8")
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    assert not any(issue.category == "Input discovery" and issue.severity == "Fatal" for issue in result.issues)


def test_check_workbook_blocks_when_reference_folder_has_multiple_workbooks(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")
    _make_mapping_workbook(reference_dir / "Mapping_backup.xlsm")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)
    assert any("Mapping.xlsx, Mapping_backup.xlsm" in issue.message for issue in result.issues)


def test_backup_workbook_outside_reference_folder_does_not_trigger_cardinality_fatal(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("HKD", 1.0)])
    backup_dir = tmp_path / "04_Backup"
    backup_dir.mkdir()
    _make_mapping_workbook(backup_dir / "Mapping_backup_20260811_000000.xlsx")

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert not any(issue.severity == "Fatal" and issue.category == "Mapping discovery" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_blocks_on_legacy_xls(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    (input_dir / "legacy.xls").write_text("x", encoding="utf-8")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_when_reference_folder_empty(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)
    assert any("No reference workbook found in 02_Reference/" in issue.message for issue in result.issues)


def test_check_workbook_blocks_when_sheet_missing(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(input_dir / "report.xlsx", rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05"}], sheet_name="Other")
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_when_run_report_sheet_present(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(input_dir / "report.xlsx", rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}], extra_sheets=["Run Report"])
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_on_missing_mandatory_header(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    headers = ["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Cashflow"]
    _make_input_workbook(input_dir / "report.xlsx", rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Cashflow": 10}], headers=headers)
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_on_duplicate_header(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    headers = ["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount", "Trade Amount", "Trade Amount (PF)"]
    _make_input_workbook(input_dir / "report.xlsx", rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}], headers=headers)
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_when_header_row_not_found(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Table Export"
    sheet["A1"] = "Counter portfolio"
    sheet["B1"] = "Transaction date"
    sheet["C1"] = "Transaction type"
    sheet["D1"] = "Currency (price)"
    sheet["E1"] = "Trade Amount"
    sheet["F1"] = "Trade Amount (PF)"
    workbook.save(input_dir / "report.xlsx")
    workbook.close()
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_when_currency_missing_from_fx_table(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "EUR", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("USD", 7.8)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "FX could not be resolved" in issue.message for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_blocks_when_fx_rate_blank(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("USD", None), ("HKD", 1.0)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "FX rate is blank" in issue.message for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_reports_blank_and_missing_fx_currencies_in_the_same_summary(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "EUR", "Trade Amount": 10, "Trade Amount (PF)": 10},
            {"Counter portfolio": "BBB", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "NZD", "Trade Amount": 10, "Trade Amount (PF)": 10},
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("USD", 7.8), ("NZD", None), ("HKD", 1.0)],
        contact_rows=[("AAA", "Alain Martin"), ("BBB", "Benoit Roy")],
        portfolio_rows=[("AAA (EX)", "Execution Only"), ("BBB (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "FX could not be resolved for currency EUR" in issue.message for issue in result.issues)
    assert any(issue.severity == "Reviewable" and "FX rate is blank for currency NZD" in issue.message for issue in result.issues)
    assert result.manual_input_summary is not None
    assert result.manual_input_summary.currencies_without_fx == ("EUR", "NZD")
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_reports_withdrawal_rows_as_info(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10},
            {"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Withdrawal", "Currency (price)": "HKD", "Trade Amount": 20, "Trade Amount (PF)": 20},
        ],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("HKD", 1.0)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert result.stats["withdrawal_rows_excluded"] == 1
    assert any(issue.severity == "Info" and "Excluded 1 Withdrawal row(s) from both pivots." in issue.message for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_does_not_warn_on_totals_row_when_withdrawals_are_excluded_from_pivots(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        headers=["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount", "HKD Equivalent", "Trade Amount (PF)"],
        rows=[
            {"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "HKD Equivalent": 10, "Trade Amount (PF)": 10},
            {"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Withdrawal", "Currency (price)": "HKD", "Trade Amount": 20, "HKD Equivalent": 20, "Trade Amount (PF)": 20},
            {"Counter portfolio": None, "Transaction date": None, "Transaction type": None, "Currency (price)": None, "Trade Amount": 30, "HKD Equivalent": 30, "Trade Amount (PF)": 30},
        ],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("HKD", 1.0)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert result.stats["withdrawal_rows_excluded"] == 1
    assert any(issue.severity == "Info" and "Excluded 1 Withdrawal row(s) from both pivots." in issue.message for issue in result.issues)
    assert not any(issue.category == "Totals" and issue.severity == "Warning" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_bootstraps_headerless_fx_table(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_legacy_fx_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(
        issue.severity == "Info" and "Legacy Mapping.xlsx table FX had no header row" in issue.message
        for issue in result.issues
    )

    backup_dir = tmp_path / "04_Backup"
    assert list(backup_dir.glob("Mapping_*.xlsx"))


def test_check_workbook_accepts_empty_but_headed_mapping_tables_and_appends_new_codes(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "NEW1 (AD)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
                "Cashflow": 10,
            }
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[],
        portfolio_rows=[],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert not any(
        issue.severity == "Fatal" and "no header row found and data could not be confidently bootstrapped" in issue.message
        for issue in result.issues
    )
    mapping = load_workbook(reference_dir / "Mapping.xlsx")
    try:
        sheet = mapping["Sheet1"]
        contact_rows = {
            (sheet.cell(row=row, column=8).value, sheet.cell(row=row, column=9).value)
            for row in range(5, sheet.max_row + 1)
            if sheet.cell(row=row, column=8).value is not None
        }
        portfolio_rows = {
            (sheet.cell(row=row, column=14).value, sheet.cell(row=row, column=15).value)
            for row in range(5, sheet.max_row + 1)
            if sheet.cell(row=row, column=14).value is not None
        }
        assert ("NEW1", None) in contact_rows
        assert ("NEW1 (AD)", "Advisory") in portfolio_rows
    finally:
        mapping.close()
    assert not list(output_dir.glob("*.xlsx"))

def test_check_workbook_bootstraps_multiple_legacy_mapping_tables(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_legacy_fx_and_portfolio_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert sum(
        1
        for issue in result.issues
        if issue.severity == "Info" and "Legacy Mapping.xlsx table" in issue.message
    ) == 2

    backup_dir = tmp_path / "04_Backup"
    assert len(list(backup_dir.glob("Mapping_*.xlsx"))) == 1

    mapping = load_workbook(reference_dir / "Mapping.xlsx")
    sheet = mapping["Sheet1"]
    assert sheet["A1"].value == "Currency"
    assert sheet["B1"].value == "HKD per 1 unit"
    assert sheet["A2"].value == "USD"
    assert sheet["B2"].value == 7.8
    assert sheet["A3"].value == "HKD"
    assert sheet["B3"].value == 1.0
    assert sheet["H4"].value == "Contact"
    assert sheet["I4"].value == "RM"
    assert sheet["H5"].value == "AAA"
    assert sheet["I5"].value == "Alain Martin"
    assert sheet["N1"].value == "Counter portfolio"
    assert sheet["O1"].value == "Mandate"
    assert sheet["N2"].value == "AAA (EX)"
    assert sheet["O2"].value == "Execution Only"
    mapping.close()


def test_check_workbook_does_not_crash_when_counter_portfolio_bootstrap_fails(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_partial_counter_portfolio_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    assert result.blocked
    assert any(
        issue.severity == "Fatal" and "Counter portfolio/Mandate table" in issue.message
        for issue in result.issues
    )


def test_check_workbook_marks_reviewable_when_contact_missing_from_mapping(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "ZZZ (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("HKD", 1.0)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "Contact ZZZ is not present in Mapping.xlsx" in issue.message for issue in result.issues)
    assert result.manual_input_summary is not None
    assert "ZZZ" in result.manual_input_summary.contacts_without_rm
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_marks_reviewable_when_contact_has_blank_rm(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("AAA", None), ("BBB", "Benoit Roy")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "has a blank RM value" in issue.message for issue in result.issues)
    assert result.manual_input_summary is not None
    assert "AAA" in result.manual_input_summary.contacts_without_rm
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_uses_base_contact_for_numbered_contact_without_adding_new_contact_row(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {"Counter portfolio": "SPI1 (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10},
            {"Counter portfolio": "SPI2 (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 11, "Trade Amount (PF)": 11},
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("SPI", "Person A")],
        portfolio_rows=[("SPI1 (EX)", "Execution Only"), ("SPI2 (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked

    mapping = load_workbook(reference_dir / "Mapping.xlsx")
    sheet = mapping["Sheet1"]
    contact_rows = {(sheet.cell(row=row, column=8).value, sheet.cell(row=row, column=9).value) for row in range(5, sheet.max_row + 1) if sheet.cell(row=row, column=8).value}
    assert ("SPI", "Person A") in contact_rows
    assert ("SPI1", "Person A") not in contact_rows
    assert ("SPI2", "Person A") not in contact_rows
    assert not list(output_dir.glob("*.xlsx"))
    mapping.close()


def test_check_workbook_marks_reviewable_numbered_contact_without_known_base(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "TD4 (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("SPI", "Person A")],
        portfolio_rows=[("TD4 (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any("Contact TD4 is not present in Mapping.xlsx" in issue.message for issue in result.issues)
    assert result.manual_input_summary is not None
    assert result.manual_input_summary.contacts_without_rm == ("TD4",)

    mapping = load_workbook(reference_dir / "Mapping.xlsx")
    sheet = mapping["Sheet1"]
    contact_rows = {(sheet.cell(row=row, column=8).value, sheet.cell(row=row, column=9).value) for row in range(5, sheet.max_row + 1) if sheet.cell(row=row, column=8).value}
    assert ("TD4", None) in contact_rows
    mapping.close()
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_uses_last_contact_rm_entry(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "SPI (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("SPI", "Person A"), ("SPI", "Person B")],
        portfolio_rows=[("SPI (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any("multiple RM entries found, using the last non-blank one" in issue.message for issue in result.issues)
    snapshot = load_mapping_snapshot(reference_dir / "Mapping.xlsx")
    assert snapshot.contact_to_rms["SPI"] == ["Person B"]


def test_check_workbook_last_non_blank_rm_wins_over_later_blank(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "SPI1 (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("SPI", "Person A"), ("SPI", None)],
        portfolio_rows=[("SPI1 (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert not any("has a blank RM value" in issue.message for issue in result.issues if issue.severity == "Fatal")
    snapshot = load_mapping_snapshot(reference_dir / "Mapping.xlsx")
    assert snapshot.contact_to_rms["SPI"] == ["Person A"]
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_marks_reviewable_when_portfolio_missing_with_no_mandate_inference(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10, "Tags": "FeeCalculation-Manual,N AAA ZZ 000 00 XX,"}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("HKD", 1.0)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert result.manual_input_summary is not None
    assert result.manual_input_summary.portfolios_without_mandate == ("AAA",)
    assert any(issue.severity == "Reviewable" and "mandate could not be inferred" in issue.message for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_appends_bare_and_tagged_portfolios_with_mandates(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {"Counter portfolio": "BBB", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10, "Tags": "FeeCalculation-Manual,N BBB AD 000 00 XX,"},
            {"Counter portfolio": "BBB (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 12, "Trade Amount (PF)": 12},
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("BBB", "Person B")],
        portfolio_rows=[],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert result.manual_input_summary is not None
    assert result.manual_input_summary.portfolios_without_mandate == ()
    mapping = load_workbook(reference_dir / "Mapping.xlsx")
    sheet = mapping["Sheet1"]
    rows = {
        (sheet.cell(row=row, column=14).value, sheet.cell(row=row, column=15).value)
        for row in range(5, sheet.max_row + 1)
        if sheet.cell(row=row, column=14).value
    }
    assert ("BBB", "Advisory") in rows
    assert ("BBB (EX)", "Execution Only") in rows
    mapping.close()
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_marks_reviewable_when_mandate_blank(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        portfolio_rows=[("AAA (EX)", None), ("BBB (AD)", "Advisory")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "blank Mandate" in issue.message for issue in result.issues)


def test_check_workbook_marks_reviewable_when_mandate_invalid(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "HKD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        portfolio_rows=[("AAA (EX)", "EO"), ("BBB (AD)", "Advisory")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "is not one of Discretionary, Advisory, Execution Only" in issue.message for issue in result.issues)


def test_check_workbook_marks_reviewable_when_counter_portfolio_cannot_be_parsed(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "ABCDEFG", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "Cannot parse Counter portfolio" in issue.message for issue in result.issues)


def test_check_workbook_marks_reviewable_when_split_totals_not_100(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "C&D (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        contact_rows=[("C&D", "Alain Martin / Benoit Roy")],
        portfolio_rows=[("C&D (EX)", "Execution Only")],
        split_rows=[
            ("C&D (EX)", "C&D", "Alain Martin", "60", "Active"),
            ("C&D (EX)", "C&D", "Benoit Roy", "20", "Active"),
        ],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "sum to 80.00%" in issue.message for issue in result.issues)


def test_check_workbook_blocks_when_mapping_rm_splits_headers_missing(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "C&D (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "USD",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
            }
        ],
    )
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "USD"
    sheet["C5"] = 7.8
    sheet["H5"] = "C&D"
    sheet["I5"] = "Person A / Person B"
    sheet["N5"] = "C&D (EX)"
    sheet["O5"] = "Execution Only"
    split_sheet = workbook.create_sheet("RM Splits")
    split_sheet["A1"] = "Portfolio"
    split_sheet["B1"] = "Owner"
    workbook.save(reference_dir / "Mapping.xlsx")
    workbook.close()

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)
    assert any(issue.category == "Splits" and "Missing mandatory headers" in issue.message for issue in result.issues)


def test_check_workbook_reports_missing_fx_currency_in_manual_summary(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "EUR",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
            }
        ],
        headers=[
            "Counter portfolio",
            "Transaction date",
            "Transaction type",
            "Currency (price)",
            "Trade Amount",
            "Trade Amount (PF)",
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("USD", 7.8), ("HKD", 1.0)],
        contact_rows=[("AAA", "Person A")],
        portfolio_rows=[("AAA (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and "currency EUR" in issue.message for issue in result.issues)
    assert result.manual_input_summary is not None
    assert result.manual_input_summary.currencies_without_fx == ("EUR",)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_blocks_when_amount_is_non_numeric(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": "2.917,8745", "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_on_period_reconciliation_failure(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report_2026-03.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-02-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "Trade Amount (PF)": 10}],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)


def test_check_workbook_blocks_on_aggregate_reconciliation_delta(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[{"Counter portfolio": "AAA (EX)", "Transaction date": "2026-03-05", "Transaction type": "Fee", "Currency (price)": "USD", "Trade Amount": 10, "FX": 10, "HKD Equiv": 10}],
        headers=["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount", "FX", "HKD Equiv"],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("USD", 10.0)])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Warning" and issue.category == "Reconciliation" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_validate_internal_consistency_blocks_on_totals_or_allocations_mismatch():
    issues = validate_internal_consistency(100.0, 120.0, [("C&D", 70.0, 60.0)])
    assert issues
    assert all(issue.severity == "Fatal" for issue in issues)
    assert all(issue.action for issue in issues)


def test_check_workbook_skips_trailing_totals_row_and_reconciles(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
            },
            {
                "Counter portfolio": None,
                "Transaction date": None,
                "Transaction type": None,
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
            },
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("AAA", "Alain Martin")],
        portfolio_rows=[("AAA (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Info" and "Skipped trailing totals row" in issue.message for issue in result.issues)
    assert any(issue.severity == "Info" and "reconciles" in issue.message for issue in result.issues)
    assert not any(issue.severity == "Fatal" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_marks_reviewable_when_blank_counter_row_has_date(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": None,
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
            },
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "Trade Amount (PF)": 10,
            }
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("AAA", "Alain Martin")],
        portfolio_rows=[("AAA (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Reviewable" and issue.category == "Counter portfolio" for issue in result.issues)
    assert any("included under UNASSIGNED" in issue.message for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_blocks_on_invalid_numeric_amount(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "HKD",
                "Trade Amount": "bad",
                "Trade Amount (PF)": 10,
            }
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("AAA", "Alain Martin")],
        portfolio_rows=[("AAA (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    _assert_blocking(result, output_dir)
    assert any(issue.severity == "Fatal" and issue.category == "Enrichment" for issue in result.issues)


def test_check_workbook_warns_when_totals_row_mismatch(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "FX": 1,
                "HKD Equiv": 10,
            },
            {
                "Counter portfolio": None,
                "Transaction date": None,
                "Transaction type": None,
                "Currency (price)": "HKD",
                "Trade Amount": 10,
                "FX": 1,
                "HKD Equiv": 12,
            },
        ],
        headers=[
            "Counter portfolio",
            "Transaction date",
            "Transaction type",
            "Currency (price)",
            "Trade Amount",
            "FX",
            "HKD Equiv",
        ],
    )
    _make_mapping_workbook(
        reference_dir / "Mapping.xlsx",
        fx_rows=[("HKD", 1.0)],
        contact_rows=[("AAA", "Alain Martin")],
        portfolio_rows=[("AAA (EX)", "Execution Only")],
    )

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert any(issue.severity == "Warning" and issue.category == "Totals" and "HKD Equiv" in issue.message for issue in result.issues)
    assert not any(issue.severity == "Fatal" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_uses_export_fx_over_mapping_and_resolves_moved_headers(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "USD",
                "Trade Amount": 10,
                "FX": 2,
                "HKD Equiv": 78,
            }
        ],
        headers=[
            "Transaction type",
            "Currency (price)",
            "Trade Amount",
            "HKD Equiv",
            "FX",
            "Counter portfolio",
            "Transaction date",
        ],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("USD", 7.8)], contact_rows=[("AAA", "Alain Martin")], portfolio_rows=[("AAA (EX)", "Execution Only")])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert result.stats.get("fx_fallback_rows") == 0
    assert not any(issue.severity == "Warning" and issue.category == "Review" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_falls_back_to_mapping_fx_when_export_fx_blank(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "USD",
                "Trade Amount": 10,
                "FX": None,
                "HKD Equiv": 20,
            }
        ],
        headers=[
            "Counter portfolio",
            "Transaction date",
            "Transaction type",
            "Currency (price)",
            "Trade Amount",
            "FX",
            "HKD Equiv",
        ],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("USD", 2.0)], contact_rows=[("AAA", "Alain Martin")], portfolio_rows=[("AAA (EX)", "Execution Only")])

    result = check_workbook(input_dir, reference_dir)

    assert not result.blocked
    assert result.stats.get("fx_fallback_rows") == 0
    assert not any(issue.severity == "Warning" and issue.category == "Review" for issue in result.issues)
    assert not list(output_dir.glob("*.xlsx"))


def test_check_workbook_reports_hkd_equivalent_mismatch_in_review_sheet(tmp_path: Path):
    input_dir, reference_dir, output_dir = _make_input_dirs(tmp_path)
    _make_input_workbook(
        input_dir / "report.xlsx",
        rows=[
            {
                "Counter portfolio": "AAA (EX)",
                "Transaction date": "2026-03-05",
                "Transaction type": "Fee",
                "Currency (price)": "USD",
                "Trade Amount": 10,
                "FX": 2,
                "HKD Equiv": 30,
                "RM": "Alain Martin",
                "Mandate": "Execution Only",
            }
        ],
        headers=[
            "Counter portfolio",
            "Transaction date",
            "Transaction type",
            "Currency (price)",
            "Trade Amount",
            "FX",
            "HKD Equiv",
            "RM",
            "Mandate",
        ],
    )
    _make_mapping_workbook(reference_dir / "Mapping.xlsx", fx_rows=[("USD", 7.8)], contact_rows=[("AAA", "Alain Martin")], portfolio_rows=[("AAA (EX)", "Execution Only")])

    validation = check_workbook(input_dir, reference_dir)
    assert not validation.blocked
    assert any(issue.severity == "Warning" and issue.category == "Review" for issue in validation.issues)

    context = _read_generation_context(validation)
    workbook = build_output_workbook(
        context.report,
        context.enriched_rows,  # type: ignore[arg-type]
        source_headers=context.source_headers,
    )
    assert "Review" not in workbook.sheetnames
    workbook.close()
    assert not list(output_dir.glob("*.xlsx"))
