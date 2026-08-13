import pytest

from src.numbers import parse_amount


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("2,917.8745", 2917.8745),
        ("2917.8745", 2917.8745),
        ("(1,234.56)", -1234.56),
        ("1,234.56-", -1234.56),
        (2917.8745, 2917.8745),
        (" +1,200.00 ", 1200.0),
        ("\xa0", None),
        ("", None),
        (None, None),
    ],
)
def test_parse_amount_supported_inputs(raw, expected):
    assert parse_amount(raw) == expected


@pytest.mark.parametrize("raw", ["abc", "12x", "1,23,4.00"])
def test_parse_amount_rejects_non_numeric_residue(raw):
    with pytest.raises(ValueError, match="Invalid numeric amount"):
        parse_amount(raw, cell_ref="B2")


def test_parse_amount_rejects_european_format():
    with pytest.raises(ValueError, match="European numeric format is not accepted"):
        parse_amount("2.917,8745")

