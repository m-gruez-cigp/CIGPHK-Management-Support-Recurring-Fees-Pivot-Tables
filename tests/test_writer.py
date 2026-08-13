from __future__ import annotations

import pytest
from openpyxl import Workbook

from src import styles
from src.enrich import EnrichedRow, ReviewRow, build_enriched_row
from src.pivot import build_pivot_report
from src.splits import SplitRow
from src.writer import ProblemRow, build_output_workbook


def make_row(
    row_number: int,
    counter_portfolio: str,
    fee_type: str,
    rm: str,
    hkd: float,
    *,
    trade_amount_pf: float | None = None,
    mandate: str = "Advisory",
) -> EnrichedRow:
    trade_amount_pf = hkd if trade_amount_pf is None else trade_amount_pf
    review_flag = None
    review_reasons: tuple[str, ...] = ()
    if trade_amount_pf != hkd:
        review_flag = ReviewRow(
            row_number=row_number,
            counter_portfolio=counter_portfolio,
            currency="HKD",
            cashflow=hkd,
            fx=1.0,
            computed_hkd_equivalent=hkd,
            export_hkd_equivalent=trade_amount_pf,
            delta=hkd - trade_amount_pf,
        )
        review_reasons = ("HKD Equivalent",)
    return EnrichedRow(
        row_number=row_number,
        raw={"Counter portfolio": counter_portfolio, "Transaction type": fee_type},
        parsed_counter_portfolio=None,
        fx=1.25,
        fx_source="export",
        cashflow=hkd,
        local_amount=hkd,
        export_fx=1.25,
        export_hkd_equivalent=trade_amount_pf,
        trade_amount_pf=trade_amount_pf,
        hkd_equivalent=hkd,
        rm=rm,
        mandate=mandate,
        review_flag=review_flag,
        review_reasons=review_reasons,
    )


def test_build_output_workbook_formats_output_sheets() -> None:
    report = build_pivot_report(
        [
            make_row(1, "AAA", "Management Fee", "Alain Martin", 100.0),
            make_row(2, "BB1", "Custody Fee", "Benoit Roy", 200.0),
            make_row(3, "C&D", "Advisory Fee", "Alain Martin & Benoit Roy", 300.0),
        ],
        split_rows=[
            SplitRow("C&D", "C&D", "Alain Martin", 70.0, "Active"),
            SplitRow("C&D", "C&D", "Benoit Roy", 30.0, "Active"),
        ],
    )

    mapping_workbook = Workbook()
    mapping_sheet = mapping_workbook.active
    mapping_sheet.title = "Sheet1"
    mapping_sheet["E1"] = "Contact"
    mapping_sheet["K1"] = "Counter portfolio"
    mapping_sheet["L1"] = "Mandate"
    mapping_sheet["E2"] = "AAA"
    mapping_sheet["K2"] = "AAA (EX)"
    mapping_sheet["L2"] = "Execution Only"

    workbook = build_output_workbook(
        report,
        [
            make_row(1, "AAA", "Management Fee", "Alain Martin", 100.0, trade_amount_pf=95.0),
            make_row(2, "BB1", "Custody Fee", "Benoit Roy", 200.0),
            make_row(3, "C&D", "Advisory Fee", "Alain Martin & Benoit Roy", 300.0),
        ],
        split_rows=[
            SplitRow("C&D", "C&D", "Alain Martin", 70.0, "Active"),
            SplitRow("C&D", "C&D", "Benoit Roy", 30.0, "Active"),
        ],
        source_headers=["Counter portfolio", "Transaction type"],
        mapping_sheet=mapping_sheet,
    )

    assert workbook.sheetnames == ["Table Export (enriched)", "Sheet1", "Control", "Output"]

    output = workbook["Output"]
    assert output["A1"].value == "Row Labels"
    assert output["G1"].value == "Mandate"
    assert output["H1"].value == "RM"
    assert output["I1"].value == "Fee type"
    assert output["J1"].value == "Sum of HKD Equiv"
    assert output["K1"].value == "Sum of HKD Equiv (RM Split)"
    assert output["A2"].font.bold is True
    joint_row = next(row for row in range(2, output.max_row + 1) if output.cell(row=row, column=1).value == "Alain Martin & Benoit Roy")
    assert output.cell(row=joint_row, column=3).font.italic is True
    assert output.cell(row=joint_row, column=3).font.color.type == "rgb"
    assert output.cell(row=joint_row, column=3).font.color.rgb.endswith(styles.MEMO_FONT_COLOR)
    assert output.cell(row=joint_row + 1, column=3).font.italic is True
    assert output.cell(row=joint_row + 1, column=3).font.color.type == "rgb"
    assert output.cell(row=joint_row + 1, column=3).font.color.rgb.endswith(styles.MEMO_FONT_COLOR)
    assert output["A3"].alignment.indent == 1
    assert output["B3"].number_format == styles.HKD_NUMBER_FORMAT
    assert output["C3"].number_format == styles.HKD_NUMBER_FORMAT
    assert output["B13"].font.bold is True
    assert output["B13"].border.top.style == "double"
    assert output["C5"].border.bottom.style == "medium"
    assert output["C5"].border.bottom.color.rgb.endswith(styles.RM_SEPARATOR_BLUE)
    assert output["C12"].border.bottom.style == "medium"
    assert output["C12"].border.bottom.color.rgb.endswith(styles.RM_SEPARATOR_BLUE)
    assert output["G2"].value == "Advisory"
    assert output["J2"].value == pytest.approx(600.0)
    assert output["K2"].value == pytest.approx(600.0)
    advisory_grand_row = next(row for row in range(2, output.max_row + 1) if output.cell(row=row, column=7).value == "Grand Total")
    assert output.cell(row=advisory_grand_row, column=10).value == pytest.approx(600.0)
    assert output.cell(row=advisory_grand_row, column=11).value == pytest.approx(600.0)

    enriched = workbook["Table Export (enriched)"]
    assert enriched["A1"].value == "Counter portfolio"
    assert enriched["C1"].value == "FX"
    assert enriched["D1"].value == "HKD Equiv"
    assert enriched["E1"].value == "RM"
    assert enriched["F1"].value == "Mandate"
    assert enriched["C2"].value == pytest.approx(1.25)
    assert enriched["D2"].value == pytest.approx(100.0)
    assert enriched["E2"].value == "Alain Martin"
    assert enriched["F2"].value == "Advisory"
    assert workbook["Table Export (enriched)"].freeze_panes == "A2"
    assert workbook["Table Export (enriched)"].auto_filter.ref == "A1:F1"
    assert enriched["C2"].number_format == styles.FX_RATE_NUMBER_FORMAT
    assert enriched["D2"].number_format == styles.HKD_NUMBER_FORMAT

    sheet1 = workbook["Sheet1"]
    assert sheet1["E1"].value == "Contact"
    assert sheet1["K1"].value == "Counter portfolio"
    assert sheet1["L2"].value == "Execution Only"
    control = workbook["Control"]
    assert control["A1"].value == "Counter portfolio"
    assert control["D1"].value == "Split %"
    assert control["C2"].value == "Alain Martin"
    assert control["D2"].value == pytest.approx(70.0)
    assert control["A3"].border.bottom.style == "medium"
    assert control["A3"].border.bottom.color.rgb.endswith(styles.RM_SEPARATOR_BLUE)
    mapping_workbook.close()


def test_build_output_workbook_canonicalizes_shared_rm_groups_and_keeps_fee_labels_for_both_solos() -> None:
    mapping = {
        "fx_rates": {"hkd": 1.0},
        "contact_to_rms": {"c&d": ["Alain Martin", "Benoit Roy"], "e&f": ["Alain Martin", "Benoit Roy"]},
        "portfolio_to_mandate": {"c&d (ex)": "Execution Only", "e&f (ad)": "Advisory"},
    }

    raw_rows = [
        {"Counter portfolio": "C&D (EX)", "Transaction type": "Custody Fee", "Currency (price)": "HKD", "Trade Amount": 100.0, "RM": "Alain Martin"},
        {"Counter portfolio": "C&D (EX)", "Transaction type": "Custody Fee", "Currency (price)": "HKD", "Trade Amount": 200.0, "RM": "Alain Martin"},
        {"Counter portfolio": "E&F (AD)", "Transaction type": "Advisory Fee", "Currency (price)": "HKD", "Trade Amount": 10.0, "RM": "Alain Martin"},
        {"Counter portfolio": "E&F (AD)", "Transaction type": "Management Fee", "Currency (price)": "HKD", "Trade Amount": 20.0, "RM": "Alain Martin"},
        {"Counter portfolio": "E&F (AD)", "Transaction type": "Other Fee", "Currency (price)": "HKD", "Trade Amount": 30.0, "RM": "Alain Martin"},
    ]
    enriched_rows = [
        build_enriched_row(index, row, mapping, known_contacts={"c&d", "e&f"})
        for index, row in enumerate(raw_rows, start=1)
    ]
    split_rows = [
        SplitRow("C&D (EX)", "C&D", "Alain Martin", 60.0, "Active"),
        SplitRow("C&D (EX)", "C&D", "Benoit Roy", 40.0, "Active"),
        SplitRow("E&F (AD)", "E&F", "Alain Martin", 70.0, "Active"),
        SplitRow("E&F (AD)", "E&F", "Benoit Roy", 30.0, "Active"),
    ]

    report = build_pivot_report(enriched_rows, split_rows=split_rows)
    workbook = build_output_workbook(report, enriched_rows, split_rows=split_rows, source_headers=["Counter portfolio", "Transaction type", "Currency (price)", "Trade Amount", "RM"])

    assert workbook["Table Export (enriched)"]["H2"].value == "Alain Martin & Benoit Roy"

    output = workbook["Output"]
    assert output["G1"].value == "Mandate"
    assert output["H1"].value == "RM"
    assert output["I1"].value == "Fee type"

    def find_row(label: str, column: int) -> int:
        for row in range(2, output.max_row + 1):
            if output.cell(row=row, column=column).value == label:
                return row
        raise AssertionError(label)

    advisory_row = find_row("Advisory", 7)
    execution_row = find_row("Execution Only", 7)
    assert advisory_row < execution_row

    alain_rows = [row for row in range(2, output.max_row + 1) if output.cell(row=row, column=8).value == "Alain Martin"]
    benoit_rows = [row for row in range(2, output.max_row + 1) if output.cell(row=row, column=8).value == "Benoit Roy"]
    assert alain_rows
    assert benoit_rows
    assert any(output.cell(row=row, column=10).value != output.cell(row=row, column=11).value for row in alain_rows)
    assert any(output.cell(row=row, column=10).value != output.cell(row=row, column=11).value for row in benoit_rows)


def test_build_output_workbook_keeps_shared_rm_fee_labels_and_orders_sections() -> None:
    rows = [
        make_row(1, "A1", "Management Fee", "Aaron", 50.0, trade_amount_pf=50.0, mandate="Advisory"),
        make_row(2, "Z1", "Custody Fee", "Zed", 60.0, trade_amount_pf=60.0, mandate="Discretionary"),
        make_row(3, "BC1", "Alpha Fee", "Bob & Carl", 100.0, trade_amount_pf=100.0, mandate="Execution Only"),
        make_row(4, "BC1", "Alpha Fee", "Bob & Carl", 200.0, trade_amount_pf=200.0, mandate="Execution Only"),
        make_row(5, "DE1", "Beta Fee B", "Dana & Erin", 10.0, trade_amount_pf=10.0, mandate="Advisory"),
        make_row(6, "DE1", "Beta Fee A", "Dana & Erin", 20.0, trade_amount_pf=20.0, mandate="Advisory"),
        make_row(7, "DE1", "Beta Fee C", "Dana & Erin", 30.0, trade_amount_pf=30.0, mandate="Advisory"),
        make_row(8, "S1", "Zoho Fee", "Sebastien Waefler (Sebastien W.)", 5.0, trade_amount_pf=5.0, mandate="Discretionary"),
    ]
    split_rows = [
        SplitRow("BC1", "BC1", "Bob", 60.0, "Active"),
        SplitRow("BC1", "BC1", "Carl", 40.0, "Active"),
        SplitRow("DE1", "DE1", "Dana", 70.0, "Active"),
        SplitRow("DE1", "DE1", "Erin", 30.0, "Active"),
    ]

    report = build_pivot_report(rows, split_rows=split_rows)
    workbook = build_output_workbook(
        report,
        rows,
        split_rows=split_rows,
        source_headers=["Counter portfolio", "Transaction type", "Currency (price)", "Trade Amount", "Trade Amount (PF)"],
    )
    output = workbook["Output"]

    def find_row(label: str, column: int = 1) -> int:
        for row in range(2, output.max_row + 1):
            if output.cell(row=row, column=column).value == label:
                return row
        raise AssertionError(label)

    bob_row = find_row("Bob")
    carl_row = find_row("Carl")
    dana_row = find_row("Dana")
    erin_row = find_row("Erin")
    joint_bc_row = find_row("Bob & Carl")
    joint_de_row = find_row("Dana & Erin")
    sebastien_row = find_row("Sebastien Waefler (Sebastien W.)")

    assert output.cell(row=bob_row + 1, column=1).value == "Alpha Fee"
    assert output.cell(row=bob_row + 1, column=2).value is None
    assert output.cell(row=bob_row + 1, column=3).value == pytest.approx(180.0)
    assert output.cell(row=carl_row + 1, column=1).value == "Alpha Fee"
    assert output.cell(row=carl_row + 1, column=2).value is None
    assert output.cell(row=carl_row + 1, column=3).value == pytest.approx(120.0)

    assert [output.cell(row=row, column=1).value for row in range(dana_row + 1, dana_row + 4)] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]
    assert [output.cell(row=row, column=1).value for row in range(erin_row + 1, erin_row + 4)] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]

    assert output.cell(row=joint_bc_row + 1, column=1).value == "Alpha Fee"
    assert output.cell(row=joint_bc_row + 1, column=2).value == pytest.approx(300.0)
    assert output.cell(row=joint_bc_row + 1, column=3).value == pytest.approx(300.0)
    assert [output.cell(row=row, column=1).value for row in range(joint_de_row + 1, joint_de_row + 4)] == [
        "Beta Fee A",
        "Beta Fee B",
        "Beta Fee C",
    ]

    assert output.cell(row=sebastien_row, column=1).value == "Sebastien Waefler (Sebastien W.)"
    assert sebastien_row > joint_de_row

    assert output["G2"].value == "Advisory"
    assert output["H3"].value == "Aaron"
    assert output["I4"].value == "Management Fee"
    assert output["H6"].value == "Dana"
    assert output["I7"].value == "Beta Fee A"
    assert output["H11"].value == "Dana & Erin"
    assert output["I12"].value == "Beta Fee A"
    mandate_rows = {
        output.cell(row=row, column=7).value: row
        for row in range(2, output.max_row + 1)
        if output.cell(row=row, column=7).value
    }
    assert set(("Discretionary", "Execution Only")).issubset(mandate_rows)
    assert any(
        output.cell(row=row, column=8).value == "Sebastien Waefler (Sebastien W.)"
        for row in range(mandate_rows["Discretionary"], output.max_row + 1)
    )
    assert any(
        output.cell(row=row, column=8).value == "Bob & Carl"
        for row in range(mandate_rows["Execution Only"], output.max_row + 1)
    )


def test_build_output_workbook_marks_unassigned_rows() -> None:
    report = build_pivot_report(
        [
            make_row(1, "AAA", "Management Fee", "Alice", 100.0),
            make_row(2, "BBB", "Custody Fee", None, 200.0),  # type: ignore[arg-type]
        ]
    )
    workbook = build_output_workbook(report, [])
    output = workbook["Output"]
    assert output["D1"].value is not None
    assert "UNASSIGNED" in output["D1"].value


def test_build_output_workbook_writes_control_problem_rows_and_keeps_totals_tied() -> None:
    rows = [
        make_row(1, "AAA", "Management Fee", "Alice", 100.0),
        make_row(2, "", "Custody Fee", None, 200.0),  # type: ignore[arg-type]
    ]
    report = build_pivot_report(rows)
    workbook = build_output_workbook(
        report,
        rows,
        problem_rows=[
            ProblemRow(
                2,
                "Counter portfolio",
                "Counter portfolio is blank on a row that contains other data; the row will be included under UNASSIGNED.",
                "2026-03-01",
                200.0,
            )
        ],
    )

    assert report.grand_total_b == pytest.approx(report.grand_total_c)
    control = workbook["Control"]
    assert control["G1"].value == "Problem Rows"
    assert control["G2"].value == "Source row"
    assert control["H2"].value == "Field"
    assert control["I2"].value == "Reason"
    assert control["J2"].value == "Corrected value"
    assert control["K2"].value == "Transaction date"
    assert control["L2"].value == "Trade Amount"
    assert control["G3"].value == 2
    assert control["H3"].value == "Counter portfolio"
    assert "UNASSIGNED" in workbook["Output"]["D1"].value


def test_build_output_workbook_leaves_unresolved_generated_cells_blank() -> None:
    unresolved = EnrichedRow(
        row_number=4,
        raw={"Counter portfolio": "AAA (EX)", "Currency (price)": "USD", "Cashflow": 10},
        parsed_counter_portfolio=None,
        fx=None,
        fx_source=None,
        cashflow=10.0,
        local_amount=10.0,
        export_fx=None,
        export_hkd_equivalent=None,
        trade_amount_pf=None,
        hkd_equivalent=None,
        rm=None,
        mandate=None,
        review_reasons=("FX", "RM", "Mandate"),
    )

    workbook = build_output_workbook(
        build_pivot_report([unresolved]),
        [unresolved],
        source_headers=["Counter portfolio", "Currency (price)", "Cashflow"],
    )

    enriched = workbook["Table Export (enriched)"]
    assert enriched["D2"].value is None
    assert enriched["E2"].value is None
    assert enriched["F2"].value is None
    assert enriched["G2"].value is None
    assert "Review" not in workbook.sheetnames
