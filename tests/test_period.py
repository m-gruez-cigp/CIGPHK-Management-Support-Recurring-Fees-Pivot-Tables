from datetime import date

import pytest

from src.period import PeriodResult, parse_date_token, resolve_period


def _resolved(filename: str, data_month: int = 3, data_year: int = 2026) -> PeriodResult:
    return resolve_period(filename, [date(data_year, data_month, 15)])


@pytest.mark.parametrize(
    ("filename", "expected_month"),
    [
        ("RecurringFees_20260315.xlsx", 3),
        ("RecurringFees_2026-03-15.xlsx", 3),
        ("RecurringFees_2026_03_15.xlsx", 3),
        ("RecurringFees_2026.03.15.xlsx", 3),
        ("RecurringFees_2026 03 15.xlsx", 3),
        ("RecurringFees_15032026.xlsx", 3),
        ("RecurringFees_15-03-2026.xlsx", 3),
        ("RecurringFees_15_03_2026.xlsx", 3),
        ("RecurringFees_15.03.2026.xlsx", 3),
        ("RecurringFees_15 03 2026.xlsx", 3),
        ("RecurringFees_03-15-2026.xlsx", 3),
        ("RecurringFees_03_15_2026.xlsx", 3),
        ("RecurringFees_03.15.2026.xlsx", 3),
        ("RecurringFees_15-03-26.xlsx", 3),
        ("RecurringFees_15.03.26.xlsx", 3),
        ("RecurringFees_03-15-26.xlsx", 3),
        ("RecurringFees_202603.xlsx", 3),
        ("RecurringFees_2026-03.xlsx", 3),
        ("RecurringFees_2026_03.xlsx", 3),
        ("RecurringFees_2026.03.xlsx", 3),
        ("RecurringFees_2026 03.xlsx", 3),
        ("RecurringFees_032026.xlsx", 3),
        ("RecurringFees_03-2026.xlsx", 3),
        ("RecurringFees_03_2026.xlsx", 3),
        ("RecurringFees_03.2026.xlsx", 3),
        ("RecurringFees_03 2026.xlsx", 3),
        ("RecurringFees_Mar 2026.xlsx", 3),
        ("RecurringFees_2026 Mar.xlsx", 3),
        ("RecurringFees_mars-2026.xlsx", 3),
        ("RecurringFees_MARS2026.xlsx", 3),
        ("RecurringFees_2026_March.xlsx", 3),
        ("RecurringFees_march26.xlsx", 3),
        ("Report_2026-03_Final_v2.xlsx", 3),
        ("RecurringFees_2026-3-5.xlsx", 3),
        ("RecurringFees_2026-3.xlsx", 3),
        ("RecurringFees_15 mars 2026.xlsx", 3),
        ("RecurringFees_2026 Mar 15.xlsx", 3),
        ("RecurringFees_fevrier_2026.xlsx", 2),
        ("RecurringFees_fev_26.xlsx", 2),
    ],
)
def test_resolve_period_accepts_all_supported_filename_formats(filename: str, expected_month: int):
    result = _resolved(filename, data_month=expected_month)
    assert (result.year, result.month) == (2026, expected_month)


@pytest.mark.parametrize(
    "filename",
    [
        "RecurringFees_Q1 2026.xlsx",
        "RecurringFees_2026Q1.xlsx",
        "RecurringFees_FY26.xlsx",
        "RecurringFees_H1-2026.xlsx",
        "RecurringFees_2026-W12.xlsx",
        "RecurringFees_2026-074.xlsx",
        "RecurringFees_2026-III.xlsx",
        "RecurringFees_45678.xlsx",
        "RecurringFees_15th March 2026.xlsx",
        "RecurringFees_Marz 2026.xlsx",
        "2026/RecurringFees.xlsx",
        "RecurringFees_2026.xlsx",
    ],
)
def test_resolve_period_rejects_not_recognized_filename_formats(filename: str):
    result = _resolved(filename)
    assert result.source == "data"
    assert result.warnings


def test_resolve_period_reconciliation_found_single_equal():
    result = resolve_period("RecurringFees_2026-03.xlsx", [date(2026, 3, 5)])
    assert (result.year, result.month, result.source) == (2026, 3, "both")


def test_resolve_period_reconciliation_found_single_different_blocks():
    with pytest.raises(ValueError, match="Filename says 2026-03 but Transaction date column contains only 2026-02"):
        resolve_period("RecurringFees_2026-03.xlsx", [date(2026, 2, 5)])


def test_resolve_period_reconciliation_found_multiple_months_blocks():
    with pytest.raises(ValueError, match="multiple months"):
        resolve_period("RecurringFees_2026-03.xlsx", [date(2026, 3, 1), date(2026, 4, 1)])


def test_resolve_period_blocks_december_to_january_boundary_mix():
    with pytest.raises(ValueError, match="multiple months"):
        resolve_period("RecurringFees_2026-12.xlsx", [date(2026, 12, 31), date(2027, 1, 1)])


def test_resolve_period_reconciliation_not_found_single_warns():
    result = resolve_period("RecurringFees_file_without_period.xlsx", [date(2026, 3, 1)])
    assert (result.year, result.month, result.source) == (2026, 3, "data")
    assert result.warnings


def test_resolve_period_reconciliation_not_found_multiple_blocks():
    with pytest.raises(ValueError, match="contains multiple months"):
        resolve_period("RecurringFees_file_without_period.xlsx", [date(2026, 3, 1), date(2026, 4, 1)])


def test_resolve_period_reconciliation_found_data_empty_or_unparseable_blocks():
    with pytest.raises(ValueError, match="Dropped Transaction date text values changed period certainty"):
        resolve_period("RecurringFees_2026-03.xlsx", ["not-a-date"])


def test_resolve_period_ambiguous_filename_uses_data_period_when_available():
    result = resolve_period("RecurringFees_03042026.xlsx", [date(2026, 4, 15)])
    assert (result.year, result.month) == (2026, 4)


def test_resolve_period_ambiguous_filename_blocks_without_usable_data_period():
    with pytest.raises(ValueError, match="ambiguous"):
        resolve_period("RecurringFees_03042026.xlsx", [])


def test_resolve_period_two_periods_same_month_is_accepted():
    result = resolve_period("RecurringFees_20260301-20260331.xlsx", [date(2026, 3, 1)])
    assert (result.year, result.month) == (2026, 3)


def test_resolve_period_two_periods_different_months_blocks():
    with pytest.raises(ValueError, match="multiple periods"):
        resolve_period("RecurringFees_20260331-20260401.xlsx", [date(2026, 3, 1)])


def test_parse_date_token_parses_text_dates_via_single_entry_point():
    parsed = parse_date_token("15 mars 2026")
    assert parsed.year == 2026
    assert parsed.month == 3


def test_parse_date_token_accepts_30_day_month_date():
    parsed = parse_date_token("30-04-2026")
    assert (parsed.year, parsed.month) == (2026, 4)


def test_resolve_period_does_not_silently_drop_ambiguous_text_dates():
    transaction_dates = [
        date(2026, 3, 1),
        date(2026, 3, 2),
        date(2026, 3, 3),
        date(2026, 3, 4),
        date(2026, 3, 5),
        date(2026, 3, 6),
        date(2026, 3, 7),
        date(2026, 3, 8),
        ("row 9", "10.04.2026"),
        ("row 10", "11.05.2026"),
    ]
    with pytest.raises(ValueError, match="Dropped 2 value\\(s\\): row 9, row 10"):
        resolve_period("RecurringFees_2026-03.xlsx", transaction_dates)


def test_nbsp_text_date_parses_same_in_parse_and_resolve_paths():
    raw = "\xa02026-03-15\xa0"
    parsed = parse_date_token(raw)
    result = resolve_period("RecurringFees_2026-03.xlsx", [("row 1", raw)])
    assert (parsed.year, parsed.month) == (result.year, result.month)
