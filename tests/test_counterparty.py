import pytest

from src.counterparty import parse_counter_portfolio


@pytest.mark.parametrize(
    ("raw", "expected_contact", "expected_code", "expected_client_flag"),
    [
        ("EFD", "EFD", None, False),
        ("VDA2 (EX)", "VDA2", "EX", False),
        ("ADH (DI)", "ADH", "DI", False),
        ("XYZ (AD)", "XYZ", "AD", False),
        ("ADF (EX-Client)", "ADF", "EX", True),
        ("ADF (EX Client)", "ADF", "EX", True),
        ("RLS_EX", "RLS", "EX", False),
        ("RLS_DI", "RLS", "DI", False),
        ("RLS_AD", "RLS", "AD", False),
        ("TD4", "TD4", None, False),
        ("A&G", "A&G", None, False),
        ("P&C1", "P&C1", None, False),
        ("P&C1 (AD)", "P&C1", "AD", False),
        ("  vda2 (ex)  ", "VDA2", "EX", False),
        ("VDA2  (EX)", "VDA2", "EX", False),
        ("VDA2(EX)", "VDA2", "EX", False),
    ],
)
def test_parse_counter_portfolio_supported_forms(raw, expected_contact, expected_code, expected_client_flag):
    parsed = parse_counter_portfolio(raw)
    assert parsed.contact == expected_contact
    assert parsed.mandate_code == expected_code
    assert parsed.is_client_flag is expected_client_flag


@pytest.mark.parametrize("raw", ["", None, "(EX)", "ABCDEFG", "12"])
def test_parse_counter_portfolio_rejects_malformed_inputs(raw):
    with pytest.raises(ValueError, match="Cannot parse Counter portfolio"):
        parse_counter_portfolio(raw)


def test_parse_counter_portfolio_allows_well_formed_new_contact_with_known_prefix():
    parsed = parse_counter_portfolio("AAZ (EX)", known_contacts={"AA"})
    assert parsed.contact == "AAZ"
    assert parsed.mandate_code == "EX"


def test_parse_counter_portfolio_reports_known_contact_prefix_on_genuine_missplit():
    with pytest.raises(ValueError, match="known contact 'P&C1' is a prefix"):
        parse_counter_portfolio("P&C10 (AD)", known_contacts={"P&C1"})
