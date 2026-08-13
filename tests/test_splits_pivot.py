from __future__ import annotations

import pytest

from src.enrich import EnrichedRow, resolve_row_currency
from src.pivot import build_pivot_report
from src.splits import (
    JointPortfolio,
    SplitRow,
    build_split_rows,
    canonical_group_label,
    split_group_label,
    validate_split_rows,
)


def make_row(
    row_number: int,
    counter_portfolio: str,
    fee_type: str,
    rm: str,
    hkd: float,
    *,
    mandate: str = "Advisory",
) -> EnrichedRow:
    return EnrichedRow(
        row_number=row_number,
        raw={"Counter portfolio": counter_portfolio, "Transaction type": fee_type},
        parsed_counter_portfolio=None,
        fx=1.0,
        local_amount=hkd,
        trade_amount_pf=hkd,
        hkd_equivalent=hkd,
        rm=rm,
        mandate=mandate,
    )


def test_group_label_canonicalisation_and_parsing() -> None:
    assert canonical_group_label(["Benoit Roy", "Alain Martin", "Benoit Roy"]) == "Alain Martin & Benoit Roy"
    assert split_group_label("Alain Martin & Benoit Roy") == ("Alain Martin", "Benoit Roy")
    assert canonical_group_label(["Xuan-Lam Nguyen Tang (Xuan-Lam NT)", "Nicolas Staerkle (Nicolas St.)"]) == (
        "Nicolas Staerkle (Nicolas St.) & Xuan-Lam Nguyen Tang (Xuan-Lam NT)"
    )
    assert canonical_group_label(["Philippe Herminjard (Philippe Herminjard)", "Xuan-Lam Nguyen Tang (Xuan-Lam NT)"]) == (
        "Xuan-Lam Nguyen Tang (Xuan-Lam NT) & Philippe Herminjard (Philippe Herminjard)"
    )
    assert canonical_group_label(["Zulu RM", "Alpha RM"]) == "Alpha RM & Zulu RM"


def test_build_split_rows_defaults_refreshes_and_ignores_singletons() -> None:
    portfolios = [
        JointPortfolio("AAA (EX)", "AAA", ("Benoit Roy", "Alain Martin")),
        JointPortfolio("BB1 (DI)", "BB1", ("Benoit Roy", "Alain Martin")),
        JointPortfolio("Solo", "SO1", ("Solo RM",)),
    ]
    existing_rows = [
        SplitRow("AAA (EX)", "AAA", "Alain Martin", 70.0, "Active"),
        SplitRow("AAA (EX)", "AAA", "Benoit Roy", 30.0, "Active"),
        SplitRow("Old (AD)", "OLD", "Retired RM", 100.0, "Active"),
    ]

    rows, ignored = build_split_rows(portfolios, existing_rows=existing_rows)

    assert ignored == ("Solo",)
    lookup = {(row.counter_portfolio, row.rm): row for row in rows}
    assert lookup[("AAA (EX)", "Alain Martin")].split_pct == pytest.approx(70.0)
    assert lookup[("AAA (EX)", "Benoit Roy")].split_pct == pytest.approx(30.0)
    assert lookup[("BB1 (DI)", "Alain Martin")].split_pct == pytest.approx(50.0)
    assert lookup[("BB1 (DI)", "Benoit Roy")].split_pct == pytest.approx(50.0)
    assert lookup[("Old (AD)", "Retired RM")].status == "Obsolete"


@pytest.mark.parametrize(
    "rows, expected",
    [
        (
            [
                SplitRow("AAA (EX)", "AAA", "Alain Martin", -10.0, "Active"),
                SplitRow("AAA (EX)", "AAA", "Benoit Roy", 110.0, "Active"),
            ],
            "between 0 and 100",
        ),
        (
            [
                SplitRow("AAA (EX)", "AAA", "Alain Martin", "x", "Active"),  # type: ignore[arg-type]
                SplitRow("AAA (EX)", "AAA", "Benoit Roy", 100.0, "Active"),
            ],
            "must be numeric",
        ),
    ],
)
def test_validate_split_rows_blocks_bad_values(rows: list[SplitRow], expected: str) -> None:
    with pytest.raises(ValueError, match=expected):
        validate_split_rows(rows)


def test_build_pivot_report_matches_worked_example() -> None:
    rows = [
        make_row(1, "AAA", "Management Fee", "Alain Martin", 100.0),
        make_row(2, "BB1", "Custody Fee", "Benoit Roy", 200.0),
        make_row(3, "C&D", "Advisory Fee", "Alain Martin & Benoit Roy", 300.0),
    ]
    split_rows = [
        SplitRow("C&D", "C&D", "Alain Martin", 70.0, "Active"),
        SplitRow("C&D", "C&D", "Benoit Roy", 30.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)

    assert report.fee_types == ("Advisory Fee", "Custody Fee", "Management Fee")
    assert report.grand_total_b == pytest.approx(600.0)
    assert report.grand_total_c == pytest.approx(600.0)

    alain, joint, benoit = report.sections
    assert alain.label == "Alain Martin"
    assert benoit.label == "Benoit Roy"
    assert joint.label == "Alain Martin & Benoit Roy"
    assert joint.is_joint is True

    assert alain.total_b == pytest.approx(100.0)
    assert alain.total_c == pytest.approx(310.0)
    assert [(row.fee_type, row.value_b, row.value_c, row.memo) for row in alain.fee_rows] == [
        ("Advisory Fee", None, pytest.approx(210.0), False),
        ("Management Fee", pytest.approx(100.0), pytest.approx(100.0), False),
    ]

    assert benoit.total_b == pytest.approx(200.0)
    assert benoit.total_c == pytest.approx(290.0)
    assert [(row.fee_type, row.value_b, row.value_c, row.memo) for row in benoit.fee_rows] == [
        ("Advisory Fee", None, pytest.approx(90.0), False),
        ("Custody Fee", pytest.approx(200.0), pytest.approx(200.0), False),
    ]

    assert joint.total_b == pytest.approx(300.0)
    assert joint.total_c == pytest.approx(300.0)
    assert len(joint.fee_rows) == 1
    assert joint.fee_rows[0].fee_type == "Advisory Fee"
    assert joint.fee_rows[0].value_b == pytest.approx(300.0)
    assert joint.fee_rows[0].value_c == pytest.approx(300.0)
    assert joint.fee_rows[0].memo is True


def test_build_pivot_report_orders_shared_rm_sections_and_fee_types_alphabetically() -> None:
    rows = [
        make_row(1, "A1", "Management Fee", "Aaron", 50.0, mandate="Advisory"),
        make_row(2, "Z1", "Custody Fee", "Zed", 60.0, mandate="Discretionary"),
        make_row(3, "BC1", "Alpha Fee", "Bob & Carl", 100.0, mandate="Execution Only"),
        make_row(4, "BC1", "Alpha Fee", "Bob & Carl", 200.0, mandate="Execution Only"),
        make_row(5, "DE1", "Beta Fee B", "Dana & Erin", 10.0, mandate="Advisory"),
        make_row(6, "DE1", "Beta Fee A", "Dana & Erin", 20.0, mandate="Advisory"),
        make_row(7, "DE1", "Beta Fee C", "Dana & Erin", 30.0, mandate="Advisory"),
        make_row(8, "S1", "Zoho Fee", "Sebastien Waefler (Sebastien W.)", 5.0, mandate="Discretionary"),
    ]
    split_rows = [
        SplitRow("BC1", "BC1", "Bob", 60.0, "Active"),
        SplitRow("BC1", "BC1", "Carl", 40.0, "Active"),
        SplitRow("DE1", "DE1", "Dana", 70.0, "Active"),
        SplitRow("DE1", "DE1", "Erin", 30.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)

    assert [section.label for section in report.sections] == [
        "Aaron",
        "Bob",
        "Bob & Carl",
        "Carl",
        "Dana",
        "Dana & Erin",
        "Erin",
        "Zed",
        "Sebastien Waefler (Sebastien W.)",
    ]
    assert [row.fee_type for row in next(section for section in report.sections if section.label == "Bob").fee_rows] == ["Alpha Fee"]
    assert [row.fee_type for row in next(section for section in report.sections if section.label == "Carl").fee_rows] == ["Alpha Fee"]
    assert [row.fee_type for row in next(section for section in report.sections if section.label == "Dana").fee_rows] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]
    assert [row.fee_type for row in next(section for section in report.sections if section.label == "Erin").fee_rows] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]

    bob_joint = next(section for section in report.sections if section.label == "Bob & Carl")
    dana_joint = next(section for section in report.sections if section.label == "Dana & Erin")
    assert [(row.fee_type, row.value_b, row.value_c, row.memo) for row in bob_joint.fee_rows] == [
        ("Alpha Fee", pytest.approx(300.0), pytest.approx(300.0), True)
    ]
    assert [row.fee_type for row in dana_joint.fee_rows] == ["Beta Fee A", "Beta Fee B", "Beta Fee C"]

    assert [section.label for section in report.mandate_sections] == [
        "Advisory",
        "Discretionary",
        "Execution Only",
    ]
    advisory = report.mandate_sections[0]
    discretionary = report.mandate_sections[1]
    execution_only = report.mandate_sections[2]
    assert [rm.label for rm in advisory.rm_sections] == ["Aaron", "Dana", "Dana & Erin", "Erin"]
    assert [row.fee_type for row in advisory.rm_sections[0].fee_rows] == ["Management Fee"]
    assert [row.fee_type for row in advisory.rm_sections[1].fee_rows] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]
    assert [row.fee_type for row in advisory.rm_sections[2].fee_rows] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]
    assert [rm.label for rm in discretionary.rm_sections] == ["Zed", "Sebastien Waefler (Sebastien W.)"]
    assert [row.fee_type for row in discretionary.rm_sections[0].fee_rows] == ["Custody Fee"]
    assert [row.fee_type for row in discretionary.rm_sections[1].fee_rows] == ["Zoho Fee"]
    assert [rm.label for rm in execution_only.rm_sections] == ["Bob", "Bob & Carl", "Carl"]
    assert [row.fee_type for row in execution_only.rm_sections[0].fee_rows] == ["Alpha Fee"]


def test_build_pivot_report_normalizes_fee_type_whitespace_and_case() -> None:
    rows = [
        make_row(1, "AAA", "  Custody Fee  ", "Alice", 100.0),
        make_row(2, "BBB", "custody fee", "Bob", 200.0),
    ]

    report = build_pivot_report(rows)

    assert report.fee_types == ("Custody Fee",)
    assert report.sections[0].fee_rows[0].fee_type == "Custody Fee"


def test_build_pivot_report_excludes_withdrawal_rows_from_both_pivots() -> None:
    rows = [
        make_row(1, "AAA", "Management Fee", "Alice", 100.0),
        make_row(2, "AAA", "Withdrawal", "Alice", 999.0),
        make_row(3, "BBB", "Management Fee", "Bob", 500.0),
        make_row(4, "BBB", "Withdrawal", "Bob", 500.0),
    ]

    report = build_pivot_report(rows)

    assert report.withdrawal_rows_excluded == 2
    assert report.grand_total_b == pytest.approx(600.0)
    assert report.grand_total_c == pytest.approx(600.0)
    assert report.fee_types == ("Management Fee",)
    assert [section.label for section in report.sections] == ["Alice", "Bob"]
    assert all(row.fee_type != "Withdrawal" for section in report.sections for row in section.fee_rows)
    assert [section.label for section in report.mandate_sections] == ["Advisory"]
    assert all(
        row.fee_type != "Withdrawal"
        for section in report.mandate_sections
        for rm_section in section.rm_sections
        for row in rm_section.fee_rows
    )


def test_build_pivot_report_orders_sections_and_conserves_totals() -> None:
    rows = [
        make_row(1, "AAA", "Management Fee", "Alice", 100.0),
        make_row(2, "AAA", "Management Fee", "Alice", -25.0),
        make_row(3, "BB1", "Advisory Fee", "Bob & Charlie", 300.0),
    ]
    split_rows = [
        SplitRow("BB1", "BB1", "Bob", 70.0, "Active"),
        SplitRow("BB1", "BB1", "Charlie", 30.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)

    assert [section.label for section in report.sections] == [
        "Alice",
        "Bob",
        "Bob & Charlie",
        "Charlie",
    ]
    assert report.fee_types == ("Advisory Fee", "Management Fee")
    assert report.sections[0].total_b == pytest.approx(75.0)
    assert report.sections[0].total_c == pytest.approx(75.0)
    assert report.sections[0].fee_rows[0].value_b == pytest.approx(75.0)
    assert report.sections[0].fee_rows[0].value_c == pytest.approx(75.0)
    assert report.sections[1].fee_rows[0].value_b is None
    assert report.sections[1].fee_rows[0].value_c == pytest.approx(210.0)
    assert report.sections[2].fee_rows[0].value_b == pytest.approx(300.0)
    assert report.sections[2].fee_rows[0].value_c == pytest.approx(300.0)
    assert report.sections[2].is_joint is True
    assert report.grand_total_b == pytest.approx(report.grand_total_c)
    assert report.grand_total_b == pytest.approx(375.0)


def test_build_pivot_report_keeps_zero_values_visible() -> None:
    rows = [
        make_row(1, "AAA", "Management Fee", "Alice", 100.0),
        make_row(2, "AAA", "Management Fee", "Alice", -100.0),
    ]

    report = build_pivot_report(rows)

    section = report.sections[0]
    assert section.total_b == pytest.approx(0.0)
    assert section.total_c == pytest.approx(0.0)
    assert section.fee_rows[0].value_b == pytest.approx(0.0)
    assert section.fee_rows[0].value_c == pytest.approx(0.0)


def test_build_pivot_report_adds_unassigned_section_and_keeps_totals_equal() -> None:
    rows = [
        make_row(1, "AAA", "Management Fee", "Alice", 100.0),
        make_row(2, "BBB", "Custody Fee", None, 250.0),  # type: ignore[arg-type]
    ]

    report = build_pivot_report(rows)

    assert report.grand_total_b == pytest.approx(350.0)
    assert report.grand_total_c == pytest.approx(350.0)
    assert report.sections[-1].label == "UNASSIGNED"
    assert report.sections[-1].is_joint is False
    assert report.sections[-1].total_b == pytest.approx(250.0)
    assert report.sections[-1].total_c == pytest.approx(250.0)


def test_build_pivot_report_adds_mandate_breakdown_and_reconciles_with_rm_totals() -> None:
    rows = [
        make_row(1, "AAA (AD)", "Management Fee", "Alice", 100.0, mandate="Advisory"),
        make_row(2, "BBB (DI)", "Custody Fee", "Bob & Carol", 300.0, mandate="Discretionary"),
        make_row(3, "CCC (EX)", "Advisory Fee", "Bob & Carol", 200.0, mandate="Execution Only"),
    ]
    split_rows = [
        SplitRow("BBB (DI)", "BBB", "Bob", 60.0, "Active"),
        SplitRow("BBB (DI)", "BBB", "Carol", 40.0, "Active"),
        SplitRow("CCC (EX)", "CCC", "Bob", 60.0, "Active"),
        SplitRow("CCC (EX)", "CCC", "Carol", 40.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)

    assert [section.label for section in report.sections] == ["Alice", "Bob", "Bob & Carol", "Carol"]
    assert report.grand_total_c == pytest.approx(600.0)
    assert report.mandate_grand_total_b == pytest.approx(600.0)
    assert report.mandate_grand_total_c == pytest.approx(600.0)
    assert report.mandate_vs_rm_grand_total_delta == pytest.approx(0.0)
    assert [section.label for section in report.mandate_sections] == [
        "Advisory",
        "Discretionary",
        "Execution Only",
    ]

    advisory = next(section for section in report.mandate_sections if section.label == "Advisory")
    discretionary = next(section for section in report.mandate_sections if section.label == "Discretionary")
    execution_only = next(section for section in report.mandate_sections if section.label == "Execution Only")

    assert advisory.total_b == pytest.approx(100.0)
    assert advisory.total_c == pytest.approx(100.0)
    assert [rm.label for rm in advisory.rm_sections] == ["Alice"]
    assert [rm.label for rm in discretionary.rm_sections] == ["Bob", "Bob & Carol", "Carol"]
    assert [rm.label for rm in execution_only.rm_sections] == ["Bob", "Bob & Carol", "Carol"]
    bob_discretionary = next(row for row in next(rm for rm in discretionary.rm_sections if rm.label == "Bob").fee_rows if row.fee_type == "Custody Fee")
    carol_discretionary = next(row for row in next(rm for rm in discretionary.rm_sections if rm.label == "Carol").fee_rows if row.fee_type == "Custody Fee")
    bob_execution = next(row for row in next(rm for rm in execution_only.rm_sections if rm.label == "Bob").fee_rows if row.fee_type == "Advisory Fee")
    carol_execution = next(row for row in next(rm for rm in execution_only.rm_sections if rm.label == "Carol").fee_rows if row.fee_type == "Advisory Fee")

    assert bob_discretionary.value_b is None
    assert bob_discretionary.value_c == pytest.approx(180.0)
    assert carol_discretionary.value_b is None
    assert carol_discretionary.value_c == pytest.approx(120.0)
    assert bob_discretionary.value_c + carol_discretionary.value_c == pytest.approx(300.0)
    assert bob_execution.value_b is None
    assert bob_execution.value_c == pytest.approx(120.0)
    assert carol_execution.value_b is None
    assert carol_execution.value_c == pytest.approx(80.0)


def test_build_pivot_report_reuses_the_shared_label_under_each_mandate() -> None:
    shared_label = "Nicolas Staerkle (Nicolas St.) & Xuan-Lam Nguyen Tang (Xuan-Lam NT)"
    rows = [
        make_row(1, "Shared AD", "Management Fee", shared_label, 100.0, mandate="Advisory"),
        make_row(2, "Shared DI", "Custody Fee", shared_label, 200.0, mandate="Discretionary"),
    ]
    split_rows = [
        SplitRow("Shared AD", "Shared", "Nicolas Staerkle (Nicolas St.)", 60.0, "Active"),
        SplitRow("Shared AD", "Shared", "Xuan-Lam Nguyen Tang (Xuan-Lam NT)", 40.0, "Active"),
        SplitRow("Shared DI", "Shared", "Nicolas Staerkle (Nicolas St.)", 60.0, "Active"),
        SplitRow("Shared DI", "Shared", "Xuan-Lam Nguyen Tang (Xuan-Lam NT)", 40.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)

    assert report.grand_total_b == pytest.approx(report.grand_total_c)
    pivot_one_joint = next(section for section in report.sections if section.is_joint)
    assert pivot_one_joint.label == shared_label
    for mandate in report.mandate_sections:
        joint = next(section for section in mandate.rm_sections if section.is_joint)
        assert joint.label == shared_label
        assert joint.label == pivot_one_joint.label
        assert joint.total_b == pytest.approx(joint.total_c)


def test_account_currency_fallback_and_blank_mandatory_fields_route_to_unassigned() -> None:
    assert resolve_row_currency({"Currency (price)": "", "Account": "123-USD-456"}) == ("USD", "Account")
    assert resolve_row_currency({"Currency (price)": "EUR", "Account": "123-USD-456"}) == ("EUR", "Currency (price)")
    assert resolve_row_currency({"Account": "12345"}) == (None, None)

    row = make_row(1, "AAA", "", None, 100.0)
    report = build_pivot_report([row])

    assert report.grand_total_b == pytest.approx(report.grand_total_c)
    assert report.sections[-1].label == "UNASSIGNED"
    assert report.sections[-1].fee_rows[0].fee_type == "UNASSIGNED"


def test_build_pivot_report_orders_all_rms_as_one_alphabetical_list_with_named_exception_last() -> None:
    rows = [
        make_row(1, "A1", "Management Fee", "Alice", 10.0, mandate="Advisory"),
        make_row(2, "B1", "Management Fee", "Bob", 20.0, mandate="Advisory"),
        make_row(3, "BC1", "Management Fee", "Bob & Charlie", 30.0, mandate="Advisory"),
        make_row(4, "C1", "Management Fee", "Charlie", 40.0, mandate="Advisory"),
        make_row(5, "S1", "Management Fee", "Sebastien Waefler (Sebastien W.)", 50.0, mandate="Advisory"),
    ]
    split_rows = [
        SplitRow("BC1", "BC1", "Bob", 60.0, "Active"),
        SplitRow("BC1", "BC1", "Charlie", 40.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)

    assert [section.label for section in report.sections] == [
        "Alice",
        "Bob",
        "Bob & Charlie",
        "Charlie",
        "Sebastien Waefler (Sebastien W.)",
    ]
    assert report.sections[-1].label == "Sebastien Waefler (Sebastien W.)"
