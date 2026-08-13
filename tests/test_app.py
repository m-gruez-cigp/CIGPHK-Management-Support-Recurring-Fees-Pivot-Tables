from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

from datetime import datetime

from openpyxl import Workbook, load_workbook
import pytest

from src import app
from src.enrich import EnrichedRow
from src.validate import ManualInputSummary, ValidationResult


def test_workspace_root_uses_exe_directory_when_frozen(monkeypatch) -> None:
    monkeypatch.setattr(app.sys, "frozen", True, raising=False)
    monkeypatch.setattr(app.sys, "executable", r"C:\dist\RecurringFeesAutomation.exe", raising=False)

    assert app._workspace_root() == Path(r"C:\dist")


def test_run_generate_keeps_single_xlsx_in_output_root(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)

    (output_dir / "old_a.xlsx").write_text("x", encoding="utf-8")
    (output_dir / "old_b.xlsx").write_text("x", encoding="utf-8")
    (log_dir / "keep.xlsx").write_text("x", encoding="utf-8")

    period = SimpleNamespace(year=2026, month=3, source="both")
    validation = ValidationResult(
        input_file=input_dir / "report.xlsx",
        reference_file=reference_dir / "Mapping.xlsx",
        issues=[],
        period=period,
        stats={},
    )
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.save(validation.reference_file)
    workbook.close()
    context = app.GenerationContext(
        validation=validation,
        source_headers=[],
        enriched_rows=[],
        split_rows=[],
        report=SimpleNamespace(sections=[], fee_types=[], grand_total_b=0.0, grand_total_c=0.0),
    )

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)
    monkeypatch.setattr(app, "_run_check", lambda: (validation, log_dir / "issues.xlsx"))
    monkeypatch.setattr(app, "_read_generation_context", lambda _validation, _existing_control_rows=(): context)
    monkeypatch.setattr(app, "_build_run_report_items", lambda _context: [])

    def _fake_build_output_workbook(*_args, **_kwargs):
        workbook = Workbook()
        workbook.active.title = "Output"
        return workbook

    monkeypatch.setattr(app, "build_output_workbook", _fake_build_output_workbook)

    _validation, _issues_path, output_path = app._run_generate()

    root_xlsx = sorted(path.name for path in output_dir.glob("*.xlsx"))
    assert root_xlsx == [output_path.name]
    assert (log_dir / "keep.xlsx").exists()


def test_write_manual_input_log_lists_contacts_and_portfolios(tmp_path: Path, monkeypatch) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    log_dir.mkdir(parents=True)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)

    validation = ValidationResult(
        input_file=Path("in.xlsx"),
        reference_file=Path("map.xlsx"),
        issues=[],
        manual_input_summary=ManualInputSummary(
            contacts_without_rm=("AAA", "BBB"),
            portfolios_without_mandate=("AAA",),
        ),
    )

    log_path = app._write_manual_input_log(validation)

    assert log_path is not None and log_path.exists()
    text = log_path.read_text(encoding="utf-8")
    assert "Contacts added without RM:" in text
    assert "- AAA" in text
    assert "Counter portfolios added without Mandate:" in text


def test_report_check_sorts_by_severity_and_prints_full_path(tmp_path: Path) -> None:
    lines: list[str] = []
    fake_app = app.App.__new__(app.App)
    fake_app._append = lines.append  # type: ignore[method-assign]
    fake_app._report_manual_inputs = lambda _validation: None  # type: ignore[method-assign]

    validation = ValidationResult(
        input_file=Path("in.xlsx"),
        reference_file=Path("map.xlsx"),
        issues=[
            SimpleNamespace(severity="Info", category="A", location="L3", message="info", action="x"),
            SimpleNamespace(severity="Fatal", category="B", location="L1", message="block", action="x"),
            SimpleNamespace(severity="Warning", category="C", location="L2", message="warn", action="x"),
        ],
        manual_input_summary=ManualInputSummary(),
    )
    issues_path = (tmp_path / "03_Output" / "logs" / "Issues_1.xlsx")
    issues_path.parent.mkdir(parents=True)
    issues_path.write_text("x", encoding="utf-8")

    app.App._report_check(fake_app, validation, issues_path)

    assert str(issues_path.resolve()) in lines[0]
    issue_lines = [line for line in lines if line.startswith(("Fatal ", "Reviewable ", "Warning ", "Info "))]
    assert issue_lines[0].startswith("Fatal ")
    assert issue_lines[1].startswith("Warning ")
    assert issue_lines[2].startswith("Info ")


def test_run_generate_proceeds_with_reviewable_only(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)

    period = SimpleNamespace(year=2026, month=3, source="both")
    validation = ValidationResult(
        input_file=input_dir / "report.xlsx",
        reference_file=reference_dir / "Mapping.xlsx",
        issues=[SimpleNamespace(severity="Reviewable", category="Counter portfolio", location="Table Export!E2", message="Counter portfolio is blank on a row that contains other data; the row will be included under UNASSIGNED.", action="x")],
        period=period,
        stats={},
        manual_input_summary=ManualInputSummary(contacts_without_rm=("AAA",)),
    )
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.save(validation.reference_file)
    workbook.close()
    context = app.GenerationContext(
        validation=validation,
        source_headers=[],
        enriched_rows=[
            EnrichedRow(
                row_number=2,
                raw={"Transaction date": "2026-03-01", "Trade Amount": 100.0},
                parsed_counter_portfolio=None,
                fx=None,
                hkd_equivalent=None,
            )
        ],
        split_rows=[],
        report=SimpleNamespace(sections=[], fee_types=[], grand_total_b=0.0, grand_total_c=0.0),
    )
    captured: dict[str, object] = {}

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "_run_check", lambda: (validation, log_dir / "issues.xlsx"))
    monkeypatch.setattr(app, "_read_generation_context", lambda _validation, _existing_control_rows=(): context)
    monkeypatch.setattr(app, "_build_run_report_items", lambda _context: [])

    def _fake_build_output_workbook(*_args, **_kwargs):
        captured["problem_rows"] = _kwargs.get("problem_rows")
        workbook = Workbook()
        workbook.active.title = "Output"
        return workbook

    monkeypatch.setattr(app, "build_output_workbook", _fake_build_output_workbook)

    _validation, _issues_path, output_path = app._run_generate()

    assert output_path.exists()
    assert captured["problem_rows"] == [
        app.ProblemRow(
            2,
            "Counter portfolio",
            "Counter portfolio is blank on a row that contains other data; the row will be included under UNASSIGNED.",
            "2026-03-01",
            100.0,
        )
    ]


def _write_optional_header_fixture(
    input_path: Path,
    mapping_path: Path,
    *,
    missing_header: str,
) -> None:
    headers = ["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount"]
    headers.remove(missing_header)
    input_workbook = Workbook()
    input_sheet = input_workbook.active
    input_sheet.title = "Table Export"
    input_sheet.append(headers)
    values = {
        "Counter portfolio": "AAA (EX)",
        "Transaction date": "2026-03-05",
        "Transaction type": "Fee",
        "Currency (price)": "HKD",
        "Trade Amount": 10.0,
    }
    input_sheet.append([values[header] for header in headers])
    input_workbook.save(input_path)
    input_workbook.close()

    mapping_workbook = Workbook()
    mapping_sheet = mapping_workbook.active
    mapping_sheet.title = "Sheet1"
    mapping_sheet["B4"] = "Currency"
    mapping_sheet["C4"] = "HKD per 1 unit"
    mapping_sheet["B5"] = "HKD"
    mapping_sheet["C5"] = 1.0
    mapping_sheet["H4"] = "Contact"
    mapping_sheet["I4"] = "RM"
    mapping_sheet["H5"] = "AAA"
    mapping_sheet["I5"] = "Person A"
    mapping_sheet["N4"] = "Counter portfolio"
    mapping_sheet["O4"] = "Mandate"
    mapping_sheet["N5"] = "AAA (EX)"
    mapping_sheet["O5"] = "Execution Only"
    mapping_workbook.save(mapping_path)
    mapping_workbook.close()


@pytest.mark.parametrize("missing_header", ["Counter portfolio", "Currency (price)", "Transaction type"])
def test_run_generate_handles_missing_optional_headers_as_problem_rows(
    monkeypatch,
    tmp_path: Path,
    missing_header: str,
) -> None:
    input_dir = tmp_path / "01_Input"
    reference_dir = tmp_path / "02_Reference"
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    input_dir.mkdir()
    reference_dir.mkdir()
    log_dir.mkdir(parents=True)
    _write_optional_header_fixture(input_dir / "report.xlsx", reference_dir / "Mapping.xlsx", missing_header=missing_header)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)
    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)

    validation, _issues_path, output_path = app._run_generate()

    assert not validation.blocked
    assert output_path.exists()
    workbook = load_workbook(output_path, data_only=False)
    control = workbook["Control"]
    assert any(
        control.cell(row=row, column=8).value == missing_header
        for row in range(3, control.max_row + 1)
    )
    workbook.close()


def test_worker_writes_full_traceback_to_crash_log(monkeypatch, tmp_path: Path) -> None:
    log_dir = tmp_path / "03_Output" / "logs"
    fake_app = app.App.__new__(app.App)
    fake_app.queue = app.queue.Queue()
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "_run_generate", lambda: (_ for _ in ()).throw(RuntimeError("short error")))

    fake_app._worker("generate")

    kind, exception = fake_app.queue.get_nowait()
    assert kind == "error"
    assert str(exception) == "short error"
    crash_text = (log_dir / "crash.txt").read_text(encoding="utf-8")
    assert "RuntimeError: short error" in crash_text
    assert 'src\\app.py", line' in crash_text


def test_run_apply_control_splits_preserves_problem_rows(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    output_dir.mkdir(parents=True)

    report = SimpleNamespace(
        sections=[],
        grand_total_b=0.0,
        grand_total_c=0.0,
        fee_types=(),
        withdrawal_rows_excluded=0,
        mandate_sections=[],
        mandate_grand_total_b=0.0,
        mandate_grand_total_c=0.0,
        mandate_vs_rm_grand_total_delta=0.0,
    )
    enriched_rows = [
        EnrichedRow(
            row_number=2,
            raw={"Counter portfolio": "", "Transaction type": "Management Fee"},
            parsed_counter_portfolio=None,
            fx=1.0,
            fx_source="mapping",
            local_amount=100.0,
            hkd_equivalent=100.0,
            rm=None,
            mandate=None,
        )
    ]
    workbook = app.build_output_workbook(
        report,
        enriched_rows,
        source_headers=["Counter portfolio", "Transaction type"],
        problem_rows=[
            app.ProblemRow(
                2,
                "Counter portfolio",
                "Counter portfolio is blank on a row that contains other data; the row will be included under UNASSIGNED.",
                "2026-03-01",
                100.0,
            )
        ],
    )
    output_path = output_dir / "Recurring_Fees_2026-03.xlsx"
    workbook.save(output_path)
    workbook.close()

    captured: dict[str, object] = {}

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "_discover_single_output_workbook", lambda: output_path)
    monkeypatch.setattr(app, "_load_split_rows", lambda _path, _sheet: [])
    monkeypatch.setattr(app, "rewrite_control_and_output_tabs", lambda *args, **kwargs: captured.update({"problem_rows": kwargs.get("problem_rows")}))

    result = app._run_apply_control_splits()

    assert result.output_path == output_path
    assert captured["problem_rows"] == [
        app.ProblemRow(
            2,
            "Counter portfolio",
            "Counter portfolio is blank on a row that contains other data; the row will be included under UNASSIGNED.",
            "2026-03-01",
            100.0,
        )
    ]


def test_run_generate_aborts_on_fatal(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    validation = ValidationResult(
        input_file=Path("in.xlsx"),
        reference_file=Path("map.xlsx"),
        issues=[SimpleNamespace(severity="Fatal", category="Input", location="L1", message="fatal", action="x")],
    )
    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "_run_check", lambda: (validation, log_dir / "issues.xlsx"))

    result, _issues_path, output_path = app._run_generate()

    assert result.blocked
    assert output_path == Path()


def _write_override_fixture(output_path: Path, source_path: Path, *, corrected_value: object = "Corrected portfolio") -> None:
    source = Workbook()
    source_sheet = source.active
    source_sheet.title = "Table Export"
    source_sheet.delete_rows(1)
    source_sheet.append(["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount"])
    source_sheet.append(["", "2026-03-01", "Management Fee", "HKD", 100.0])
    source.save(source_path)
    source.close()

    output = Workbook()
    control = output.active
    control.title = "Control"
    control.cell(row=1, column=7, value="Problem Rows")
    for column, value in enumerate(
        ("Source row", "Field", "Reason", "Corrected value", "Transaction date", "Trade Amount"),
        start=7,
    ):
        control.cell(row=2, column=column, value=value)
    for column, value in enumerate(
        (2, "Counter portfolio", "Counter portfolio is blank.", corrected_value, "2026-03-01", 100.0),
        start=7,
    ):
        control.cell(row=3, column=column, value=value)
    output.save(output_path)
    output.close()


def test_run_override_writes_corrected_source_cell_after_creating_backup(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    input_dir = tmp_path / "01_Input"
    backup_dir = tmp_path / "04_Backup"
    output_dir.mkdir()
    input_dir.mkdir()
    source_path = input_dir / "export.xlsx"
    output_path = output_dir / "Recurring_Fees_2026-03.xlsx"
    _write_override_fixture(output_path, source_path)
    validation = ValidationResult(input_file=source_path, reference_file=None, issues=[])

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "BACKUP_DIR", backup_dir)
    monkeypatch.setattr(app, "check_workbook", lambda *_args: validation)

    result = app._run_override()

    assert result.cells_written == 1
    assert result.rows_skipped_mismatch == 0
    assert result.rows_without_corrected_value == 0
    assert result.backup_path.exists()
    workbook = load_workbook(source_path)
    assert workbook["Table Export"]["A2"].value == "Corrected portfolio"
    workbook.close()
    backup = load_workbook(result.backup_path)
    assert backup["Table Export"]["A2"].value is None
    backup.close()


def test_run_override_skips_when_identifying_fields_no_longer_match(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir()
    input_dir.mkdir()
    source_path = input_dir / "export.xlsx"
    output_path = output_dir / "Recurring_Fees_2026-03.xlsx"
    _write_override_fixture(output_path, source_path)
    source = load_workbook(source_path)
    source["Table Export"]["E2"] = 200.0
    source.save(source_path)
    source.close()
    validation = ValidationResult(input_file=source_path, reference_file=None, issues=[])

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "BACKUP_DIR", tmp_path / "04_Backup")
    monkeypatch.setattr(app, "check_workbook", lambda *_args: validation)

    result = app._run_override()

    assert result.cells_written == 0
    assert result.rows_skipped_mismatch == 1
    workbook = load_workbook(source_path)
    assert workbook["Table Export"]["A2"].value is None
    workbook.close()


def test_run_override_aborts_without_writing_when_backup_fails(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir()
    input_dir.mkdir()
    source_path = input_dir / "export.xlsx"
    output_path = output_dir / "Recurring_Fees_2026-03.xlsx"
    _write_override_fixture(output_path, source_path)
    validation = ValidationResult(input_file=source_path, reference_file=None, issues=[])

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "BACKUP_DIR", tmp_path / "04_Backup")
    monkeypatch.setattr(app, "check_workbook", lambda *_args: validation)
    monkeypatch.setattr(app.shutil, "copy2", lambda *_args: (_ for _ in ()).throw(OSError("disk full")))

    with pytest.raises(ValueError, match="backup could not be created"):
        app._run_override()

    workbook = load_workbook(source_path)
    assert workbook["Table Export"]["A2"].value is None
    workbook.close()


def _make_mapping_workbook(path: Path) -> None:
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
    sheet["B6"] = "HKD"
    sheet["C6"] = 1.0
    sheet["H5"] = "AAA"
    sheet["I5"] = "Alice RM"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    workbook.save(path)
    workbook.close()


def _make_input_workbook(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Table Export"
    headers = [
        "Created",
        "Last modified",
        "Settlement date",
        "Counter portfolio",
        "Transaction date",
        "Transaction type",
        "Currency (price)",
        "Trade Amount",
        "Cashflow",
        "Description",
    ]
    for col, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=col, value=header)
    sheet.cell(row=2, column=1, value=datetime(2026, 3, 1, 12, 30, 0))
    sheet.cell(row=2, column=2, value=datetime(2026, 3, 2, 8, 0, 0))
    sheet.cell(row=2, column=3, value=datetime(2026, 3, 4))
    sheet.cell(row=2, column=4, value="AAA (EX)")
    sheet.cell(row=2, column=5, value=datetime(2026, 3, 5))
    sheet.cell(row=2, column=6, value="Management Fee")
    sheet.cell(row=2, column=7, value="USD")
    sheet.cell(row=2, column=8, value=100.0)
    sheet.cell(row=2, column=9, value=100.0)
    sheet.cell(row=2, column=10, value="carry dates/text unchanged")
    sheet.cell(row=3, column=1, value=datetime(2026, 3, 6, 9, 0, 0))
    sheet.cell(row=3, column=2, value=datetime(2026, 3, 6, 9, 5, 0))
    sheet.cell(row=3, column=3, value=datetime(2026, 3, 7))
    sheet.cell(row=3, column=4, value="BBB1 (AD)")
    sheet.cell(row=3, column=5, value=datetime(2026, 3, 8))
    sheet.cell(row=3, column=6, value="Custody Fee")
    sheet.cell(row=3, column=7, value="HKD")
    sheet.cell(row=3, column=8, value=20.0)
    sheet.cell(row=3, column=9, value=20.0)
    sheet.cell(row=3, column=10, value="forces mapping append")
    workbook.save(path)
    workbook.close()


def _set_control_splits(path: Path, values: list[tuple[str, str, str, float]]) -> None:
    workbook = load_workbook(path, data_only=False)
    try:
        sheet = workbook["Control"]
        row = 2
        while sheet.cell(row=row, column=1).value is not None:
            row += 1
        for idx in range(2, row):
            for col in range(1, 6):
                sheet.cell(row=idx, column=col, value=None)
        for row_index, (portfolio, contact, rm, split_pct) in enumerate(values, start=2):
            sheet.cell(row=row_index, column=1, value=portfolio)
            sheet.cell(row=row_index, column=2, value=contact)
            sheet.cell(row=row_index, column=3, value=rm)
            sheet.cell(row=row_index, column=4, value=split_pct)
            sheet.cell(row=row_index, column=5, value="Active")
        workbook.save(path)
    finally:
        workbook.close()


def _output_split_values(path: Path) -> dict[str, float]:
    workbook = load_workbook(path, data_only=False)
    try:
        sheet = workbook["Control"]
        splits: dict[str, float] = {}
        row = 2
        while True:
            rm = sheet.cell(row=row, column=3).value
            split = sheet.cell(row=row, column=4).value
            if rm is None and split is None:
                break
            if rm is not None and split is not None:
                splits[str(rm)] = float(split)
            row += 1
        return splits
    finally:
        workbook.close()


def _output_column_c_by_rm(path: Path) -> dict[str, float]:
    workbook = load_workbook(path, data_only=False)
    try:
        sheet = workbook["Output"]
        values: dict[str, float] = {}
        row = 2
        while row <= sheet.max_row:
            label = sheet.cell(row=row, column=1).value
            if isinstance(label, str) and label not in {"Grand Total"} and sheet.cell(row=row, column=1).font.bold:
                fee_value = sheet.cell(row=row + 1, column=3).value
                if isinstance(fee_value, (int, float)):
                    values[label] = float(fee_value)
            row += 1
        return values
    finally:
        workbook.close()


def test_run_generate_writes_lossless_enriched_and_sheet1_tabs(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_mapping_workbook(reference_dir / "Mapping.xlsx")
    _make_input_workbook(input_dir / "report_2026-03.xlsx")

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues_path, output_path = app._run_generate()

    assert not validation.blocked
    output_wb = load_workbook(output_path, data_only=False)
    source_wb = load_workbook(input_dir / "report_2026-03.xlsx", data_only=False)
    mapping_wb = load_workbook(reference_dir / "Mapping.xlsx", data_only=False)
    try:
        assert output_wb.sheetnames == ["Table Export (enriched)", "Sheet1", "Control", "Output"]
        assert "Run Report" not in output_wb.sheetnames
        assert "Issues" not in output_wb.sheetnames

        enriched = output_wb["Table Export (enriched)"]
        source = source_wb["Table Export"]
        expected_headers = [source.cell(row=1, column=col).value for col in range(1, source.max_column + 1)]
        actual_headers = [enriched.cell(row=1, column=col).value for col in range(1, source.max_column + 1)]
        assert actual_headers == expected_headers
        for col in range(1, source.max_column + 1):
            assert enriched.cell(row=2, column=col).value == source.cell(row=2, column=col).value

        header_index = {enriched.cell(row=1, column=col).value: col for col in range(1, enriched.max_column + 1)}
        assert enriched.cell(row=2, column=header_index["FX"]).value == 7.8
        assert enriched.cell(row=2, column=header_index["HKD Equiv"]).value == 780.0
        assert enriched.cell(row=2, column=header_index["RM"]).value == "Alice RM"
        assert enriched.cell(row=2, column=header_index["Mandate"]).value == "Execution Only"

        output_sheet1 = output_wb["Sheet1"]
        mapping_sheet1 = mapping_wb["Sheet1"]
        assert output_sheet1.max_row == mapping_sheet1.max_row
        assert output_sheet1.max_column == mapping_sheet1.max_column
        for row in range(1, mapping_sheet1.max_row + 1):
            for col in range(1, mapping_sheet1.max_column + 1):
                assert output_sheet1.cell(row=row, column=col).value == mapping_sheet1.cell(row=row, column=col).value
    finally:
        output_wb.close()
        source_wb.close()
        mapping_wb.close()


def test_run_generate_creates_control_defaults_and_persists_overrides(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_input_workbook(input_dir / "report_2026-03.xlsx")
    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "HKD"
    sheet["C5"] = 1.0
    sheet["H5"] = "BBB"
    sheet["I5"] = "RM One / RM Two"
    sheet["N5"] = "BBB1 (AD)"
    sheet["O5"] = "Advisory"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation1, _issues1, output1 = app._run_generate()
    assert not validation1.blocked
    assert _output_split_values(output1) == {"RM One": 50.0, "RM Two": 50.0}
    assert _output_column_c_by_rm(output1)["RM One"] == pytest.approx(10.0)
    assert _output_column_c_by_rm(output1)["RM Two"] == pytest.approx(10.0)

    _set_control_splits(output1, [("BBB1 (AD)", "BBB", "RM One", 70.0), ("BBB1 (AD)", "BBB", "RM Two", 30.0)])

    validation2, _issues2, output2 = app._run_generate()
    assert not validation2.blocked
    assert _output_split_values(output2) == {"RM One": 70.0, "RM Two": 30.0}
    assert _output_column_c_by_rm(output2)["RM One"] == pytest.approx(14.0)
    assert _output_column_c_by_rm(output2)["RM Two"] == pytest.approx(6.0)


def test_run_generate_marks_non_100_control_split_reviewable_not_fatal(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_input_workbook(input_dir / "report_2026-03.xlsx")
    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "HKD"
    sheet["C5"] = 1.0
    sheet["H5"] = "BBB"
    sheet["I5"] = "RM One / RM Two / RM Three"
    sheet["N5"] = "BBB1 (AD)"
    sheet["O5"] = "Advisory"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    _validation1, _issues1, output1 = app._run_generate()
    _set_control_splits(
        output1,
        [
            ("BBB1 (AD)", "BBB", "RM One", 80.0),
            ("BBB1 (AD)", "BBB", "RM Two", 30.0),
            ("BBB1 (AD)", "BBB", "RM Three", 10.0),
        ],
    )

    validation2, _issues2, output2 = app._run_generate()
    assert not validation2.blocked
    assert any(
        issue.severity == "Reviewable" and "sum to" in issue.message and "not 100%" in issue.message
        for issue in validation2.issues
    )
    assert _output_column_c_by_rm(output2)["RM One"] == pytest.approx(16.0)
    assert _output_column_c_by_rm(output2)["RM Two"] == pytest.approx(6.0)


def test_run_generate_allows_mapping_rm_splits_header_with_zero_rows(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_input_workbook(input_dir / "report_2026-03.xlsx")

    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "USD"
    sheet["C5"] = 7.8
    sheet["B6"] = "HKD"
    sheet["C6"] = 1.0
    sheet["H5"] = "AAA"
    sheet["I5"] = "Alice RM"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    split_sheet = mapping.create_sheet("RM Splits")
    split_sheet["A1"] = "Counter portfolio"
    split_sheet["B1"] = "Contact"
    split_sheet["C1"] = "RM"
    split_sheet["D1"] = "Split %"
    split_sheet["E1"] = "Status"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues_path, output_path = app._run_generate()

    assert not validation.blocked
    assert output_path.exists()


def test_run_generate_writes_one_control_row_per_shared_rm(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Table Export"
    headers = ["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount"]
    for col, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=col, value=header)
    sheet.cell(row=2, column=1, value="SHR1 (AD)")
    sheet.cell(row=2, column=2, value=datetime(2026, 3, 5))
    sheet.cell(row=2, column=3, value="Management Fee")
    sheet.cell(row=2, column=4, value="HKD")
    sheet.cell(row=2, column=5, value=30.0)
    workbook.save(input_dir / "report_2026-03.xlsx")
    workbook.close()

    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "HKD"
    sheet["C5"] = 1.0
    sheet["H5"] = "SHR"
    sheet["I5"] = "RM One / RM Two / RM Three"
    sheet["N5"] = "SHR1 (AD)"
    sheet["O5"] = "Advisory"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues_path, output_path = app._run_generate()

    assert not validation.blocked
    assert _output_split_values(output_path) == {
        "RM One": pytest.approx(100.0 / 3.0),
        "RM Three": pytest.approx(100.0 / 3.0),
        "RM Two": pytest.approx(100.0 / 3.0),
    }


def test_run_generate_uses_trade_amount_times_mapping_fx_for_enriched_and_pivot(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Table Export"
    headers = ["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount", "Cashflow"]
    for col, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=col, value=header)
    sheet.cell(row=2, column=1, value="AAA (EX)")
    sheet.cell(row=2, column=2, value=datetime(2026, 3, 5))
    sheet.cell(row=2, column=3, value="Management Fee")
    sheet.cell(row=2, column=4, value="USD")
    sheet.cell(row=2, column=5, value=10.0)
    sheet.cell(row=2, column=6, value=999.0)
    workbook.save(input_dir / "report_2026-03.xlsx")
    workbook.close()

    mapping = Workbook()
    ms = mapping.active
    ms.title = "Sheet1"
    ms["B4"] = "Currency"
    ms["C4"] = "HKD per 1 unit"
    ms["H4"] = "Contact"
    ms["I4"] = "RM"
    ms["N4"] = "Counter portfolio"
    ms["O4"] = "Mandate"
    ms["B5"] = "USD"
    ms["C5"] = 2.0
    ms["B6"] = "HKD"
    ms["C6"] = 1.0
    ms["H5"] = "AAA"
    ms["I5"] = "RM One"
    ms["N5"] = "AAA (EX)"
    ms["O5"] = "Execution Only"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues, output = app._run_generate()
    assert not validation.blocked

    wb = load_workbook(output, data_only=False)
    try:
        enriched = wb["Table Export (enriched)"]
        header = {enriched.cell(row=1, column=col).value: col for col in range(1, enriched.max_column + 1)}
        assert enriched.cell(row=2, column=header["HKD Equiv"]).value == pytest.approx(20.0)
        output_sheet = wb["Output"]
        assert output_sheet["B3"].value == pytest.approx(20.0)
        assert output_sheet["C3"].value == pytest.approx(20.0)
    finally:
        wb.close()


def test_run_generate_runs_check_and_generate_path(monkeypatch, tmp_path: Path) -> None:
    called = {"check": 0}
    validation = ValidationResult(
        input_file=tmp_path / "01_Input" / "report.xlsx",
        reference_file=tmp_path / "02_Reference" / "Mapping.xlsx",
        issues=[],
        period=SimpleNamespace(year=2026, month=3, source="both"),
        stats={},
    )
    context = app.GenerationContext(
        validation=validation,
        source_headers=[],
        enriched_rows=[],
        split_rows=[],
        report=SimpleNamespace(sections=[], fee_types=[], grand_total_b=0.0, grand_total_c=0.0),
    )
    output_dir = tmp_path / "03_Output"
    output_dir.mkdir(parents=True)
    (tmp_path / "02_Reference").mkdir(parents=True)
    wb = Workbook()
    wb.active.title = "Sheet1"
    wb.save(validation.reference_file)
    wb.close()

    def fake_check():
        called["check"] += 1
        return validation, output_dir / "logs" / "issues.xlsx"

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "_run_check", fake_check)
    monkeypatch.setattr(app, "_read_generation_context", lambda _v, _rows=(): context)
    monkeypatch.setattr(app, "_load_previous_control_split_rows", lambda: [])
    monkeypatch.setattr(app, "build_output_workbook", lambda *args, **kwargs: Workbook())

    app._run_generate()
    assert called["check"] == 1


def test_apply_control_splits_autobalances_two_rm_and_keeps_enriched_and_sheet1(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_input_workbook(input_dir / "report_2026-03.xlsx")
    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "HKD"
    sheet["C5"] = 1.0
    sheet["H5"] = "BBB"
    sheet["I5"] = "RM One / RM Two"
    sheet["N5"] = "BBB1 (AD)"
    sheet["O5"] = "Advisory"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues, output_path = app._run_generate()
    assert not validation.blocked
    _set_control_splits(output_path, [("BBB1 (AD)", "BBB", "RM One", 70.0), ("BBB1 (AD)", "BBB", "RM Two", 5.0)])

    before = load_workbook(output_path, data_only=False)
    enriched_snapshot = [before["Table Export (enriched)"].cell(row=2, column=col).value for col in range(1, before["Table Export (enriched)"].max_column + 1)]
    sheet1_snapshot = [before["Sheet1"].cell(row=1, column=col).value for col in range(1, before["Sheet1"].max_column + 1)]
    before.close()

    called = {"input": 0, "ref": 0}
    real_load = app.load_workbook

    def tracking_load(path, *args, **kwargs):
        text = str(path)
        if "01_Input" in text:
            called["input"] += 1
        if "02_Reference" in text:
            called["ref"] += 1
        return real_load(path, *args, **kwargs)

    monkeypatch.setattr(app, "load_workbook", tracking_load)
    result = app._run_apply_control_splits()

    assert called["input"] == 0
    assert called["ref"] == 0

    after = load_workbook(output_path, data_only=False)
    try:
        enriched_after = [after["Table Export (enriched)"].cell(row=2, column=col).value for col in range(1, after["Table Export (enriched)"].max_column + 1)]
        sheet1_after = [after["Sheet1"].cell(row=1, column=col).value for col in range(1, after["Sheet1"].max_column + 1)]
        assert enriched_after == enriched_snapshot
        assert sheet1_after == sheet1_snapshot
        splits = _output_split_values(output_path)
        assert splits["RM One"] == pytest.approx(70.0)
        assert splits["RM Two"] == pytest.approx(30.0)
    finally:
        after.close()


def test_apply_control_splits_preserves_edited_splits_and_default_new_pairs(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_input_workbook(input_dir / "report_2026-03.xlsx")
    workbook = load_workbook(input_dir / "report_2026-03.xlsx", data_only=False)
    try:
        sheet = workbook["Table Export"]
        sheet.cell(row=4, column=1, value=datetime(2026, 3, 9, 9, 0, 0))
        sheet.cell(row=4, column=2, value=datetime(2026, 3, 9, 9, 5, 0))
        sheet.cell(row=4, column=3, value=datetime(2026, 3, 10))
        sheet.cell(row=4, column=4, value="CCC2 (AD)")
        sheet.cell(row=4, column=5, value=datetime(2026, 3, 11))
        sheet.cell(row=4, column=6, value="Management Fee")
        sheet.cell(row=4, column=7, value="HKD")
        sheet.cell(row=4, column=8, value=40.0)
        sheet.cell(row=4, column=9, value=40.0)
        sheet.cell(row=4, column=10, value="new shared portfolio")
        workbook.save(input_dir / "report_2026-03.xlsx")
    finally:
        workbook.close()

    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "USD"
    sheet["C5"] = 7.8
    sheet["B6"] = "HKD"
    sheet["C6"] = 1.0
    sheet["H5"] = "AAA"
    sheet["I5"] = "Alice RM"
    sheet["N5"] = "AAA (EX)"
    sheet["O5"] = "Execution Only"
    sheet["H6"] = "BBB"
    sheet["I6"] = "RM One / RM Two"
    sheet["N6"] = "BBB1 (AD)"
    sheet["O6"] = "Advisory"
    sheet["H7"] = "CCC"
    sheet["I7"] = "RM Three / RM Four"
    sheet["N7"] = "CCC2 (AD)"
    sheet["O7"] = "Discretionary"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues_path, output_path = app._run_generate()
    assert not validation.blocked
    _set_control_splits(output_path, [
        ("BBB1 (AD)", "BBB", "RM One", 80.0),
        ("BBB1 (AD)", "BBB", "RM Two", 20.0),
    ])

    result = app._run_apply_control_splits()
    first_pass = _output_column_c_by_rm(output_path)
    assert first_pass["RM One"] == pytest.approx(16.0)
    assert first_pass["RM Two"] == pytest.approx(4.0)
    assert first_pass["RM Three"] == pytest.approx(20.0)
    assert first_pass["RM Four"] == pytest.approx(20.0)

    result = app._run_apply_control_splits()
    second_pass = _output_column_c_by_rm(output_path)
    assert second_pass["RM One"] == pytest.approx(16.0)
    assert second_pass["RM Two"] == pytest.approx(4.0)
    assert second_pass["RM Three"] == pytest.approx(20.0)
    assert second_pass["RM Four"] == pytest.approx(20.0)
    assert result.split_issues == ()


def test_apply_control_splits_reports_non_100_totals(monkeypatch, tmp_path: Path) -> None:
    output_dir = tmp_path / "03_Output"
    log_dir = output_dir / "logs"
    reference_dir = tmp_path / "02_Reference"
    input_dir = tmp_path / "01_Input"
    output_dir.mkdir(parents=True)
    log_dir.mkdir(parents=True)
    reference_dir.mkdir(parents=True)
    input_dir.mkdir(parents=True)
    _make_input_workbook(input_dir / "report_2026-03.xlsx")
    mapping = Workbook()
    sheet = mapping.active
    sheet.title = "Sheet1"
    sheet["B4"] = "Currency"
    sheet["C4"] = "HKD per 1 unit"
    sheet["H4"] = "Contact"
    sheet["I4"] = "RM"
    sheet["N4"] = "Counter portfolio"
    sheet["O4"] = "Mandate"
    sheet["B5"] = "HKD"
    sheet["C5"] = 1.0
    sheet["H5"] = "BBB"
    sheet["I5"] = "RM One / RM Two / RM Three"
    sheet["N5"] = "BBB1 (AD)"
    sheet["O5"] = "Advisory"
    mapping.save(reference_dir / "Mapping.xlsx")
    mapping.close()

    monkeypatch.setattr(app, "OUTPUT_DIR", output_dir)
    monkeypatch.setattr(app, "LOG_DIR", log_dir)
    monkeypatch.setattr(app, "INPUT_DIR", input_dir)
    monkeypatch.setattr(app, "REFERENCE_DIR", reference_dir)

    validation, _issues, output_path = app._run_generate()
    assert not validation.blocked
    _set_control_splits(
        output_path,
        [
            ("BBB1 (AD)", "BBB", "RM One", 60.0),
            ("BBB1 (AD)", "BBB", "RM Two", 20.0),
            ("BBB1 (AD)", "BBB", "RM Three", 10.0),
        ],
    )

    result = app._run_apply_control_splits()

    assert any(issue.severity == "Reviewable" and "not 100%" in issue.message for issue in result.split_issues)
