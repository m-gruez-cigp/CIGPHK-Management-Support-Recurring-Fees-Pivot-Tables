import pytest
from pathlib import Path
import re

from src.headers import FuzzyHeaderMatch, normalize_header, resolve_headers


def test_normalize_header_nbsp_whitespace_case_and_colon():
    assert normalize_header("  Transaction\xa0Date : ") == "transaction date"


def test_resolve_headers_with_synonyms():
    row = [
        "Counter portfolio",
        "Transaction Date",
        "Currency (Price)",
        "Trade Amount",
        "Trade Amount (PF)",
        "Last modifies",
    ]
    resolved = resolve_headers(
        row,
        required=[
            "Counter portfolio",
            "Transaction date",
            "Currency (price)",
            "Trade Amount",
            "Trade Amount (PF)",
        ],
        optional=["Last modified"],
    )
    assert resolved["Counter portfolio"] == 0
    assert resolved["Transaction date"] == 1
    assert resolved["Currency (price)"] == 2
    assert resolved["Last modified"] == 5


def test_resolve_headers_reports_all_missing_required():
    row = ["foo", "bar", "Counter portfolio"]
    with pytest.raises(ValueError) as exc:
        resolve_headers(
            row,
            required=[
                "Counter portfolio",
                "Transaction date",
                "Currency (price)",
                "Trade Amount",
            ],
            optional=[],
        )
    message = str(exc.value)
    assert "Transaction date" in message
    assert "Currency (price)" in message
    assert "Trade Amount" in message
    assert "Headers found: foo, bar, Counter portfolio" in message


def test_resolve_headers_blocks_on_duplicate_header():
    row = [
        "A",
        "B",
        "C",
        "D",
        "Counter portfolio",
        "F",
        "G",
        "H",
        "I",
        "J",
        "K",
        "L",
        "M",
        "N",
        "O",
        "P",
        "Counter portfolio",
    ]
    with pytest.raises(ValueError, match="Duplicate column 'Counter portfolio' found at columns E and Q"):
        resolve_headers(row, required=["Counter portfolio"], optional=[])


def test_resolve_headers_order_independent():
    required = ["Counter portfolio", "Transaction date", "Currency (price)", "Trade Amount"]
    row_a = ["Counter portfolio", "x", "Transaction date", "Currency (price)", "Trade Amount"]
    row_b = ["Trade Amount", "Currency (price)", "Counter portfolio", "Transaction date", "x"]

    resolved_a = resolve_headers(row_a, required=required, optional=[])
    resolved_b = resolve_headers(row_b, required=required, optional=[])

    assert {name for name in resolved_a} == {name for name in resolved_b}
    for header, index in resolved_a.items():
        assert row_a[index] == header
    for header, index in resolved_b.items():
        assert row_b[index] == header


def test_resolve_headers_ignores_unknown_extra_columns():
    row = [
        "Totally Unknown 1",
        "Counter portfolio",
        "Another Unknown",
        "Currency (price)",
        "Yet Another",
        "Trade Amount",
        "Transaction date",
    ]
    resolved = resolve_headers(
        row,
        required=["Counter portfolio", "Currency (price)", "Trade Amount", "Transaction date"],
        optional=[],
    )
    assert resolved["Counter portfolio"] == 1
    assert resolved["Currency (price)"] == 3
    assert resolved["Trade Amount"] == 5
    assert resolved["Transaction date"] == 6


@pytest.mark.parametrize(
    "actual,expected",
    [
        ("Trade Amont", "Trade Amount"),
        ("Trade Ammount", "Trade Amount"),
        ("Counter portoflio", "Counter portfolio"),
        ("Transactiondate", "Transaction date"),
        ("Currancy (price)", "Currency (price)"),
    ],
)
def test_resolve_headers_accepts_single_unambiguous_fuzzy_match(actual: str, expected: str):
    row = [actual]
    fuzzy: list[FuzzyHeaderMatch] = []
    resolved = resolve_headers(row, required=[expected], optional=[], fuzzy_matches=fuzzy)
    assert resolved[expected] == 0
    assert fuzzy
    assert fuzzy[0].expected == expected
    assert fuzzy[0].actual == actual


def test_resolve_headers_blocks_ambiguous_fuzzy_match():
    row = ["Counter portoflio", "Counter porfolio"]
    with pytest.raises(ValueError, match="Ambiguous fuzzy match"):
        resolve_headers(
            row,
            required=["Counter portfolio"],
            optional=[],
        )


def test_data_read_paths_do_not_use_literal_column_positions():
    root = Path(__file__).resolve().parents[1] / "src"
    files = [
        root / "app.py",
        root / "validate.py",
        root / "enrich.py",
        root / "mapping.py",
        root / "io_excel.py",
    ]
    pattern = re.compile(r"sheet\.cell\(\s*row\s*=\s*[^,]+,\s*column\s*=\s*\d+\s*[\),]")
    hits: list[str] = []
    for path in files:
        text = path.read_text(encoding="utf-8")
        for idx, line in enumerate(text.splitlines(), start=1):
            if pattern.search(line):
                hits.append(f"{path.name}:{idx}")
    assert hits == ["validate.py:457"]
