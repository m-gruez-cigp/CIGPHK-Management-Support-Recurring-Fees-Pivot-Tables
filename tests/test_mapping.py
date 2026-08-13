from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from src.mapping import append_missing_mapping_values, load_mapping_snapshot


def _create_mapping_file(path: Path) -> None:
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
    sheet["I5"] = "Alice"

    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"

    workbook.save(path)
    workbook.close()


def test_mapping_loads_tables_with_header_anywhere(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
    _create_mapping_file(mapping_path)

    snapshot = load_mapping_snapshot(mapping_path)

    assert snapshot.fx_rates == {"USD": 7.8}
    assert snapshot.contact_to_rms == {"AAA": ["Alice"]}
    assert snapshot.portfolio_to_mandate == {"AAA (EX)": "Execution Only"}


def test_mapping_append_preserves_existing_rows_and_creates_backup(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
    _create_mapping_file(mapping_path)

    appended = append_missing_mapping_values(
        mapping_path,
        currencies=["EUR"],
        contacts=["BB1"],
        portfolios=["BB1 (AD)"],
        when=datetime(2026, 8, 7, 12, 30, 45),
    )

    assert appended["currencies"] == ["EUR"]
    assert appended["contacts"] == ["BB1"]
    assert appended["portfolios"] == ["BB1 (AD)"]
    backup_path = tmp_path / "04_Backup" / "Mapping_20260807_123045.xlsx"
    assert backup_path.exists()

    workbook = load_workbook(mapping_path)
    sheet = workbook["Sheet1"]
    assert sheet["B5"].value == "USD"
    assert sheet["C5"].value == 7.8
    assert sheet["H5"].value == "AAA"
    assert sheet["I5"].value == "Alice"
    assert sheet["N5"].value == "AAA (EX)"
    assert sheet["O5"].value == "Execution Only"

    assert sheet["B6"].value == "EUR"
    assert sheet["C6"].value is None
    assert sheet["H6"].value == "BB1"
    assert sheet["I6"].value is None
    assert sheet["N6"].value == "BB1 (AD)"
    assert sheet["O6"].value is None
    assert sheet["I6"].fill.fgColor.rgb.endswith("F4B183")
    assert sheet["C6"].fill.fgColor.rgb.endswith("F4B183")
    assert sheet["O6"].fill.fgColor.rgb.endswith("F4B183")
    workbook.close()

    backup_wb = load_workbook(backup_path)
    backup_sheet = backup_wb["Sheet1"]
    assert backup_sheet["B6"].value is None
    assert backup_sheet["H6"].value is None
    assert backup_sheet["N6"].value is None
    backup_wb.close()


def test_mapping_rerun_preserves_existing_user_values_unchanged(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
    _create_mapping_file(mapping_path)

    append_missing_mapping_values(
        mapping_path,
        currencies=["EUR"],
        contacts=["BB1"],
        portfolios=["BB1 (AD)"],
        when=datetime(2026, 8, 7, 10, 0, 0),
    )
    workbook = load_workbook(mapping_path)
    sheet = workbook["Sheet1"]
    sheet["I6"] = "Benoit Roy"
    workbook.save(mapping_path)
    workbook.close()

    append_missing_mapping_values(
        mapping_path,
        currencies=["EUR"],
        contacts=["BB1"],
        portfolios=["BB1 (AD)"],
        when=datetime(2026, 8, 7, 10, 0, 1),
    )
    workbook = load_workbook(mapping_path)
    sheet = workbook["Sheet1"]
    assert sheet["I5"].value == "Alice"
    assert sheet["I6"].value == "Benoit Roy"
    workbook.close()


def test_mapping_rows_not_reordered_or_deleted_across_runs(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
    _create_mapping_file(mapping_path)

    append_missing_mapping_values(
        mapping_path,
        currencies=["EUR", "GBP"],
        contacts=["BB1", "TD4"],
        portfolios=["BB1 (AD)", "TD4"],
        when=datetime(2026, 8, 7, 11, 0, 0),
    )
    workbook = load_workbook(mapping_path)
    sheet = workbook["Sheet1"]
    before_currency_rows = [sheet["B5"].value, sheet["B6"].value, sheet["B7"].value]
    before_contact_rows = [sheet["H5"].value, sheet["H6"].value, sheet["H7"].value]
    before_portfolio_rows = [sheet["N5"].value, sheet["N6"].value, sheet["N7"].value]
    workbook.close()

    append_missing_mapping_values(
        mapping_path,
        currencies=[],
        contacts=[],
        portfolios=[],
        when=datetime(2026, 8, 7, 11, 0, 1),
    )
    workbook = load_workbook(mapping_path)
    sheet = workbook["Sheet1"]
    after_currency_rows = [sheet["B5"].value, sheet["B6"].value, sheet["B7"].value]
    after_contact_rows = [sheet["H5"].value, sheet["H6"].value, sheet["H7"].value]
    after_portfolio_rows = [sheet["N5"].value, sheet["N6"].value, sheet["N7"].value]
    workbook.close()

    assert after_currency_rows == before_currency_rows
    assert after_contact_rows == before_contact_rows
    assert after_portfolio_rows == before_portfolio_rows


def test_mapping_multiple_rms_per_contact_both_shapes(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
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
    sheet["H6"] = "AAA"
    sheet["I6"] = "Benoit Roy"
    sheet["H7"] = "BB1"
    sheet["I7"] = "Alain Martin / Benoit Roy, Chloe Wu+Alain Martin; Benoit Roy"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    workbook.save(mapping_path)
    workbook.close()

    snapshot = load_mapping_snapshot(mapping_path)
    assert snapshot.contact_to_rms["AAA"] == ["Benoit Roy"]
    assert snapshot.contact_to_rms["BB1"] == ["Alain Martin", "Benoit Roy", "Chloe Wu"]


def test_mapping_same_contact_same_rm_deduplicates_silently(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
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
    sheet["H6"] = "AAA"
    sheet["I6"] = "Alain Martin"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    workbook.save(mapping_path)
    workbook.close()

    snapshot = load_mapping_snapshot(mapping_path)
    assert snapshot.contact_to_rms["AAA"] == ["Alain Martin"]


def test_mapping_last_rm_entry_wins(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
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
    sheet["I5"] = "Alain Martin / Benoit Roy"
    sheet["H6"] = "AAA"
    sheet["I6"] = "Alain Martin / Chloe Wu"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    workbook.save(mapping_path)
    workbook.close()

    snapshot = load_mapping_snapshot(mapping_path)
    assert snapshot.contact_to_rms["AAA"] == ["Alain Martin", "Chloe Wu"]


def test_mapping_round_trip_read_then_append_then_read(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
    _create_mapping_file(mapping_path)

    before = load_mapping_snapshot(mapping_path)
    append_missing_mapping_values(
        mapping_path,
        currencies=["HKD"],
        contacts=[],
        portfolios=["TD4"],
        when=datetime(2026, 8, 7, 1, 1, 1),
    )
    after = load_mapping_snapshot(mapping_path)

    assert before.fx_rates["USD"] == 7.8
    assert after.contact_to_rms["AAA"] == ["Alice"]
    assert "TD4" in after.portfolio_to_mandate


def test_mapping_append_sets_portfolio_mandate_when_provided(tmp_path: Path):
    mapping_path = tmp_path / "Mapping.xlsx"
    _create_mapping_file(mapping_path)

    append_missing_mapping_values(
        mapping_path,
        portfolios=["CCC", "DDD (EX)"],
        portfolio_mandates={"CCC": "Advisory", "DDD (EX)": "Execution Only"},
        when=datetime(2026, 8, 7, 15, 0, 0),
    )

    workbook = load_workbook(mapping_path)
    sheet = workbook["Sheet1"]
    rows = {
        (sheet.cell(row=row, column=14).value, sheet.cell(row=row, column=15).value)
        for row in range(5, sheet.max_row + 1)
        if sheet.cell(row=row, column=14).value
    }
    workbook.close()

    assert ("CCC", "Advisory") in rows
    assert ("DDD (EX)", "Execution Only") in rows
