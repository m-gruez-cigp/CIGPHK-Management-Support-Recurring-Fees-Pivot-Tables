from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import queue
import shutil
import threading
import sys
import traceback
import tkinter as tk
from tkinter import messagebox, ttk
from zipfile import BadZipFile
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

import config
from src.enrich import EnrichedRow, build_enriched_row, strip_preexisting_enrichment_headers
from src.headers import resolve_headers
from src.io_excel import find_sheet, resolve_header_row
from src.mapping import load_mapping_snapshot
from src.mapping import resolve_header_row_lenient
from src.numbers import parse_amount
from src.naming import backup_directory_for, issues_workbook_path, manual_input_log_path, output_workbook_name
from src.period import resolve_period
from src.pivot import build_pivot_report
from src.splits import JointPortfolio, SplitRow, active_split_totals, build_split_rows, normalize_key, split_group_label
from src.validate import Issue, ValidationResult, check_workbook
from src.writer import ProblemRow, build_output_workbook, rewrite_control_and_output_tabs

def _workspace_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


WORKSPACE_ROOT = _workspace_root()
INPUT_DIR = WORKSPACE_ROOT / "01_Input"
OUTPUT_DIR = WORKSPACE_ROOT / "03_Output"
REFERENCE_DIR = WORKSPACE_ROOT / "02_Reference"
LOG_DIR = OUTPUT_DIR / "logs"
BACKUP_DIR = backup_directory_for(OUTPUT_DIR / "placeholder.xlsx")


@dataclass(frozen=True)
class GenerationContext:
    validation: ValidationResult
    source_headers: list[str]
    enriched_rows: list[object]
    split_rows: list[SplitRow]
    report: object
    header_scan_width: int = 0
    last_column_inspected: int = 0


@dataclass(frozen=True)
class ApplyControlSplitsResult:
    output_path: Path
    split_issues: tuple[Issue, ...]


@dataclass(frozen=True)
class OverrideResult:
    backup_path: Path
    cells_written: int
    rows_skipped_mismatch: int
    rows_without_corrected_value: int


def _timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _output_filename(year: int, month: int) -> str:
    class _Period:
        def __init__(self, y: int, m: int) -> None:
            self.year = y
            self.month = m

    return output_workbook_name(_Period(year, month))


def _severity_rank(issue: Issue) -> int:
    order = {"fatal": 0, "reviewable": 1, "warning": 2, "info": 3}
    return order.get(issue.severity.casefold(), 99)


def _issue_sort_key(issue: Issue) -> tuple[int, str, str]:
    return (_severity_rank(issue), issue.category.casefold(), issue.location.casefold())


def _present(value: object) -> bool:
    return value is not None and not (isinstance(value, str) and value.replace("\xa0", " ").strip() == "")


def _control_problem_rows_from_issues(issues: Sequence[Issue], enriched_rows: Sequence[EnrichedRow]) -> list[ProblemRow]:
    enriched_by_row = {row.row_number: row for row in enriched_rows}
    problem_rows: list[ProblemRow] = []
    for issue in issues:
        if issue.severity != "Reviewable":
            continue
        if issue.category not in {"Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount"}:
            continue
        match = re.search(r"(\d+)$", issue.location)
        if match is None:
            continue
        source_row = int(match.group(1))
        enriched = enriched_by_row.get(source_row)
        if enriched is None:
            continue
        problem_rows.append(
            ProblemRow(
                source_row=source_row,
                field=issue.category,
                reason=issue.message,
                transaction_date=enriched.raw.get("Transaction date"),
                trade_amount=enriched.raw.get("Trade Amount"),
            )
        )
    problem_rows.sort(key=lambda row: (row.source_row, row.field.casefold(), row.reason.casefold()))
    return problem_rows


def _control_problem_rows_from_workbook(path: Path) -> list[ProblemRow]:
    workbook = load_workbook(path, data_only=False)
    try:
        if "Control" not in workbook.sheetnames:
            return []
        sheet = workbook["Control"]
        problem_start_col = 7
        source_row_col = problem_start_col
        field_col = problem_start_col + 1
        reason_col = problem_start_col + 2
        corrected_value_col = problem_start_col + 3
        transaction_date_col = problem_start_col + 4
        trade_amount_col = problem_start_col + 5
        rows: list[ProblemRow] = []
        for row in range(3, sheet.max_row + 1):
            source_row = sheet.cell(row=row, column=source_row_col).value
            field = sheet.cell(row=row, column=field_col).value
            reason = sheet.cell(row=row, column=reason_col).value
            if not _present(source_row) and not _present(field) and not _present(reason):
                continue
            if not (_present(source_row) and _present(field) and _present(reason)):
                continue
            rows.append(
                ProblemRow(
                    source_row=int(source_row),
                    field=str(field),
                    reason=str(reason),
                    corrected_value=sheet.cell(row=row, column=corrected_value_col).value,
                    transaction_date=sheet.cell(row=row, column=transaction_date_col).value,
                    trade_amount=sheet.cell(row=row, column=trade_amount_col).value,
                )
            )
        return rows
    finally:
        workbook.close()


def _write_issues_workbook(path: Path, issues: list[Issue]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Issues"
    headers = ("Severity", "Category", "Sheet", "Row/Cell", "Message", "Action required")
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    for row_index, issue in enumerate(sorted(issues, key=_issue_sort_key), start=2):
        values = (issue.severity, issue.category, "", issue.location, issue.message, issue.action)
        for col, value in enumerate(values, start=1):
            sheet.cell(row=row_index, column=col, value=value)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    workbook.close()


def _backup_existing(path: Path) -> None:
    if not path.exists():
        return
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    destination = BACKUP_DIR / f"{path.stem}_{_timestamp()}{path.suffix}"
    shutil.move(str(path), str(destination))


def _clear_output_root_xlsx() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    for candidate in OUTPUT_DIR.glob("*.xlsx"):
        if candidate.is_file():
            candidate.unlink()


def _write_manual_input_log(validation: ValidationResult) -> Path | None:
    summary = validation.manual_input_summary
    if summary is None:
        return None
    if not summary.contacts_without_rm and not summary.portfolios_without_mandate and not summary.currencies_without_fx:
        return None
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    path = manual_input_log_path(LOG_DIR, _timestamp())
    lines = [
        "Manual mapping inputs required for this run:",
        "",
    ]
    if summary.contacts_without_rm:
        lines.append("Contacts added without RM:")
        lines.extend(f"- {contact}" for contact in summary.contacts_without_rm)
        lines.append("")
    if summary.portfolios_without_mandate:
        lines.append("Counter portfolios added without Mandate:")
        lines.extend(f"- {portfolio}" for portfolio in summary.portfolios_without_mandate)
        lines.append("")
    if summary.currencies_without_fx:
        lines.append("Currencies missing FX in Mapping:")
        lines.extend(f"- {currency}" for currency in summary.currencies_without_fx)
        lines.append("")
    path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return path


def _write_crash_traceback() -> Path:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    path = LOG_DIR / "crash.txt"
    path.write_text(traceback.format_exc(), encoding="utf-8")
    return path


def _split_review_issues(split_rows: Sequence[SplitRow]) -> tuple[Issue, ...]:
    issues: list[Issue] = []
    for _portfolio_key, (portfolio, total) in active_split_totals(split_rows).items():
        if abs(total - 100.0) > config.SPLIT_TOL:
            issues.append(
                Issue(
                    severity="Reviewable",
                    category="Control",
                    location=f"Control:{portfolio}",
                    message=f"Splits for '{portfolio}' sum to {total:.2f}%, not 100%.",
                    action="Adjust the active Split % rows for this portfolio.",
                )
            )
    return tuple(issues)


def _load_split_rows(path: Path, sheet_name: str) -> list[SplitRow]:
    try:
        workbook = load_workbook(path, data_only=False)
    except (BadZipFile, OSError, ValueError):
        return []
    try:
        sheet = find_sheet(workbook, sheet_name)
    except ValueError:
        workbook.close()
        return []

    resolution = resolve_header_row_lenient(
        sheet,
        required=["Counter portfolio", "Contact", "RM", "Split %", "Status"],
        optional=[],
        scan_rows=config.HEADER_SCAN_ROWS,
        scan_cols=max(sheet.max_column, 1),
        anchor_rows=config.HEADER_ANCHOR_ROWS,
    )
    header_row = resolution.row_index
    header_columns = resolution.columns
    rows: list[SplitRow] = []
    for row in range(header_row + 1, sheet.max_row + 1):
        counter_portfolio = sheet.cell(row=row, column=header_columns["Counter portfolio"] + 1).value
        contact = sheet.cell(row=row, column=header_columns["Contact"] + 1).value
        rm = sheet.cell(row=row, column=header_columns["RM"] + 1).value
        split_pct = sheet.cell(row=row, column=header_columns["Split %"] + 1).value
        status = sheet.cell(row=row, column=header_columns["Status"] + 1).value
        if not any(_present(value) for value in (counter_portfolio, contact, rm, split_pct, status)):
            continue
        parsed_split = parse_amount(split_pct, cell_ref=f"{sheet.title}!{row}")
        if parsed_split is None:
            continue
        rows.append(
            SplitRow(
                counter_portfolio=str(counter_portfolio).strip(),
                contact=str(contact).strip(),
                rm=str(rm).strip(),
                split_pct=float(parsed_split),
                status=str(status).strip() or "Obsolete",
            )
        )
    workbook.close()
    return rows


def _auto_balance_two_rm_portfolios(rows: Sequence[SplitRow]) -> list[SplitRow]:
    grouped: dict[str, list[SplitRow]] = {}
    for row in rows:
        if row.status.casefold() != "active":
            continue
        grouped.setdefault(normalize_key(row.counter_portfolio), []).append(row)
    adjusted: list[SplitRow] = []
    seen: set[tuple[str, str]] = set()
    for row in rows:
        key = normalize_key(row.counter_portfolio)
        if row.status.casefold() != "active" or len(grouped.get(key, [])) != 2:
            adjusted.append(row)
            continue
        first, second = grouped[key][0], grouped[key][1]
        pair1 = (normalize_key(first.counter_portfolio), normalize_key(first.rm))
        pair2 = (normalize_key(second.counter_portfolio), normalize_key(second.rm))
        if pair1 in seen or pair2 in seen:
            continue
        seen.add(pair1)
        seen.add(pair2)
        complement = 100.0 - float(first.split_pct)
        adjusted.append(first)
        adjusted.append(
            SplitRow(
                counter_portfolio=second.counter_portfolio,
                contact=second.contact,
                rm=second.rm,
                split_pct=complement,
                status=second.status,
            )
        )
    return adjusted


def _load_previous_control_split_rows() -> list[SplitRow]:
    existing_outputs = sorted(path for path in OUTPUT_DIR.glob("*.xlsx") if path.is_file())
    if not existing_outputs:
        return []
    return _load_split_rows(existing_outputs[0], "Control")


def _read_generation_context(validation: ValidationResult, existing_control_rows: Sequence[SplitRow] = ()) -> GenerationContext:
    if validation.input_file is None:
        raise ValueError("No input file available.")
    if validation.reference_file is None:
        raise ValueError("No reference file available.")

    workbook = load_workbook(validation.input_file, data_only=False)
    sheet = find_sheet(workbook, "Table Export")
    header_resolution = resolve_header_row(
        sheet,
        required=[],
        optional=[
            "Counter portfolio",
            "Transaction date",
            "Transaction type",
            "Currency (price)",
            "FX",
            "HKD Equiv",
            "HKD Equivalent",
            "RM",
            "Mandate",
            "Trade Amount",
            "Trade Amount (PF)",
            "Amount",
            "Unit price",
            "Portfolio Currency",
            "Account",
            "Description",
            "Tags",
            "Portfolio ID",
            "Portfolio name",
            *sorted(config.PREEXISTING_ENRICHMENT_HEADERS),
        ],
        scan_rows=config.HEADER_SCAN_ROWS,
        scan_cols=max(sheet.max_column, 1),
        anchor_rows=config.HEADER_ANCHOR_ROWS,
    )
    header_row = header_resolution.row_index
    header_columns = header_resolution.columns
    if "Trade Amount" not in header_columns and not {"Amount", "Unit price"}.issubset(header_columns):
        workbook.close()
        raise ValueError("No usable amount columns found. Provide Trade Amount, or both Amount and Unit price.")
    header_scan_width = max(sheet.max_column, 1)
    source_columns: list[tuple[str, int]] = []
    for col in range(1, sheet.max_column + 1):
        raw_header = sheet.cell(row=header_row, column=col).value
        if raw_header is None:
            continue
        header = str(raw_header).replace("\xa0", " ").strip()
        if header == "":
            continue
        source_columns.append((header, col))
    source_headers, _ = strip_preexisting_enrichment_headers([name for name, _ in source_columns])
    source_header_set = set(source_headers)
    source_column_lookup = {name: col for name, col in source_columns if name in source_header_set}

    mapping_path = validation.reference_file
    mapping = load_mapping_snapshot(mapping_path)
    known_contacts = set(mapping.contact_to_rms.keys())
    enrichment_mapping = {
        "fx_rates": {currency.casefold(): rate for currency, rate in mapping.fx_rates.items()},
        "contact_to_rms": {contact.casefold(): rms for contact, rms in mapping.contact_to_rms.items()},
        "portfolio_to_mandate": {portfolio.casefold(): mandate for portfolio, mandate in mapping.portfolio_to_mandate.items()},
    }
    enriched_rows: list[object] = []
    joint_portfolios: dict[tuple[str, str], JointPortfolio] = {}

    for row in range(header_row + 1, sheet.max_row + 1):
        row_data = {name: sheet.cell(row=row, column=index + 1).value for name, index in header_columns.items()}
        raw_row = {name: sheet.cell(row=row, column=col).value for name, col in source_column_lookup.items()}
        if not any(_present(value) for value in row_data.values()):
            continue
        if not _present(row_data.get("Counter portfolio")) and not any(
            _present(row_data.get(name)) for name in ("Cashflow", "FX", "HKD Equivalent", "Trade Amount", "Trade Amount (PF)", "Amount", "Unit price")
        ):
            continue
        enriched = build_enriched_row(
            row,
            raw_row,
            enrichment_mapping,
            known_contacts=known_contacts,
        )
        enriched_rows.append(enriched)
        if enriched.parsed_counter_portfolio is not None and enriched.rm is not None:
            members = split_group_label(enriched.rm)
            if len(members) > 1:
                counter_portfolio = str(enriched.raw.get("Counter portfolio") or "").strip()
                joint_portfolios[(counter_portfolio, enriched.parsed_counter_portfolio.contact or "")] = JointPortfolio(
                    counter_portfolio=counter_portfolio,
                    contact=enriched.parsed_counter_portfolio.contact or "",
                    rms=members,
                )

    existing_split_rows = _load_split_rows(mapping_path, "RM Splits")
    existing_split_by_pair = {(normalize_key(row.counter_portfolio), normalize_key(row.rm)): row for row in existing_split_rows}
    for row in existing_control_rows:
        existing_split_by_pair[(normalize_key(row.counter_portfolio), normalize_key(row.rm))] = row
    split_rows, _ignored = build_split_rows(list(joint_portfolios.values()), existing_rows=list(existing_split_by_pair.values()))
    split_rows = _auto_balance_two_rm_portfolios(split_rows)
    validation.issues.extend(_split_review_issues(split_rows))
    report = build_pivot_report(enriched_rows, split_rows=split_rows)
    if abs(report.mandate_vs_rm_grand_total_delta) > 1e-6:
        validation.issues.append(
            Issue(
                severity="Warning",
                category="Output",
                location="Output!I",
                message=(
                    "Mandate split grand total does not reconcile with RM split grand total: "
                    f"delta {report.mandate_vs_rm_grand_total_delta:+.6f}."
                ),
                action="Review RM Splits and mandate mapping before distributing the workbook.",
            )
        )
    workbook.close()
    return GenerationContext(
        validation=validation,
        source_headers=source_headers,
        enriched_rows=enriched_rows,
        split_rows=split_rows,
        report=report,
        header_scan_width=header_scan_width,
        last_column_inspected=header_scan_width,
    )


def _build_run_report_items(context: GenerationContext) -> list[tuple[str, object]]:
    validation = context.validation
    period = validation.period
    period_text = "unknown"
    if period is not None:
        period_text = f"{period.year:04d}-{period.month:02d} ({period.source})"

    solo_groups = sum(1 for section in context.report.sections if not section.is_joint)
    joint_groups = sum(1 for section in context.report.sections if section.is_joint)
    reference_file = context.validation.reference_file
    if reference_file is None:
        raise ValueError("No reference file available.")
    fx_rates = ", ".join(
        f"{currency}={rate}"
        for currency, rate in sorted(load_mapping_snapshot(reference_file).fx_rates.items())
        if rate is not None
    )
    return [
        ("Input filename", validation.input_file.name if validation.input_file else ""),
        ("Resolved period", period_text),
        ("Rows read", validation.stats.get("read_rows", 0)),
        ("Rows kept", validation.stats.get("kept_rows", 0)),
        ("Rows skipped", validation.stats.get("skipped_rows", 0)),
        ("Reversal rows", validation.stats.get("reversals", 0)),
        ("Mapping FX fallback rows", validation.stats.get("fx_fallback_rows", 0)),
        ("Solo groups", solo_groups),
        ("Joint groups", joint_groups),
        ("Fee types", len(context.report.fee_types)),
        ("FX rates", fx_rates),
        ("Pivot formula", "Trade Amount × Mapping FX"),
        ("Header scan width", context.header_scan_width),
        ("Last column inspected", context.last_column_inspected),
        ("Grand Total B", f"{context.report.grand_total_b:.2f}"),
        ("Grand Total C", f"{context.report.grand_total_c:.2f}"),
        ("Mandate Grand Total H", f"{context.report.mandate_grand_total_b:.2f}"),
        ("Mandate Grand Total I", f"{context.report.mandate_grand_total_c:.2f}"),
    ]


def _run_check() -> tuple[ValidationResult, Path]:
    validation = check_workbook(INPUT_DIR, REFERENCE_DIR)
    issues_path = issues_workbook_path(LOG_DIR, _timestamp())
    _write_issues_workbook(issues_path, validation.issues)
    return validation, issues_path


def _run_generate() -> tuple[ValidationResult, Path, Path]:
    validation, issues_path = _run_check()
    if validation.blocked:
        return validation, issues_path, Path()
    existing_control_rows = _load_previous_control_split_rows()
    context = _read_generation_context(validation, existing_control_rows)
    problem_rows = _control_problem_rows_from_issues(validation.issues, context.enriched_rows)  # type: ignore[arg-type]
    period = context.validation.period
    output_path = (
        OUTPUT_DIR / _output_filename(period.year, period.month)
        if period is not None
        else OUTPUT_DIR / f"Recurring_Fees_unresolved_period_{_timestamp()}.xlsx"
    )
    _clear_output_root_xlsx()
    mapping_workbook = load_workbook(validation.reference_file, data_only=False)  # type: ignore[arg-type]
    try:
        mapping_sheet = find_sheet(mapping_workbook, "Sheet1")
        workbook = build_output_workbook(
            context.report,
            context.enriched_rows,  # type: ignore[arg-type]
            split_rows=context.split_rows,
            problem_rows=problem_rows,
            source_headers=context.source_headers,
            mapping_sheet=mapping_sheet,
        )
        workbook.save(output_path)
        workbook.close()
    finally:
        mapping_workbook.close()
    return validation, issues_path, output_path


def _discover_single_output_workbook() -> Path:
    files = [path for path in sorted(OUTPUT_DIR.glob("*.xlsx")) if path.is_file() and not path.name.startswith("~$")]
    if not files:
        raise ValueError("No output workbook found. Run Generate Output first.")
    if len(files) > 1:
        names = ", ".join(path.name for path in files)
        raise ValueError(f"Multiple output workbooks found in 03_Output/: {names}. Keep exactly one workbook.")
    return files[0]


def _read_enriched_rows_from_output(path: Path) -> list[EnrichedRow]:
    workbook = load_workbook(path, data_only=False)
    sheet = find_sheet(workbook, "Table Export (enriched)")
    header_row = 1
    headers = [sheet.cell(row=header_row, column=col).value for col in range(1, sheet.max_column + 1)]
    header_map = {str(value).strip(): idx for idx, value in enumerate(headers) if isinstance(value, str) and value.strip()}
    required = ("Counter portfolio", "Transaction type", "HKD Equiv", "RM")
    for name in required:
        if name not in header_map:
            workbook.close()
            raise ValueError(f"Table Export (enriched) is missing '{name}' header.")
    rows: list[EnrichedRow] = []
    for row in range(2, sheet.max_row + 1):
        row_dict = {name: sheet.cell(row=row, column=index + 1).value for name, index in header_map.items()}
        if not any(_present(value) for value in row_dict.values()):
            continue
        hkd_value = parse_amount(row_dict.get("HKD Equiv"))
        rows.append(
            EnrichedRow(
                row_number=row,
                raw={
                    "Counter portfolio": row_dict.get("Counter portfolio"),
                    "Transaction type": row_dict.get("Transaction type"),
                },
                parsed_counter_portfolio=None,
                fx=None,
                hkd_equivalent=hkd_value,
                rm=None if row_dict.get("RM") is None else str(row_dict.get("RM")).strip(),
                mandate=None if row_dict.get("Mandate") is None else str(row_dict.get("Mandate")).strip(),
            )
        )
    workbook.close()
    return rows


def _run_apply_control_splits() -> ApplyControlSplitsResult:
    output_path = _discover_single_output_workbook()
    split_rows = _load_split_rows(output_path, "Control")
    split_rows = _auto_balance_two_rm_portfolios(split_rows)
    split_issues = _split_review_issues(split_rows)
    problem_rows = _control_problem_rows_from_workbook(output_path)
    report = build_pivot_report(_read_enriched_rows_from_output(output_path), split_rows=split_rows)
    rewrite_control_and_output_tabs(output_path, report, split_rows, problem_rows=problem_rows)
    return ApplyControlSplitsResult(output_path=output_path, split_issues=split_issues)


def _values_match(recorded: object, actual: object) -> bool:
    if recorded == actual:
        return True
    return _present(recorded) and _present(actual) and str(recorded).strip() == str(actual).strip()


def _run_override() -> OverrideResult:
    output_path = _discover_single_output_workbook()
    problem_rows = _control_problem_rows_from_workbook(output_path)
    if not problem_rows:
        raise ValueError("Problem Rows is empty. Generate Output after identifying rows that need correction.")

    validation = check_workbook(INPUT_DIR, REFERENCE_DIR)
    if validation.input_file is None:
        raise ValueError("No input workbook found in 01_Input/.")
    source_path = validation.input_file
    corrected_rows = [row for row in problem_rows if _present(row.corrected_value)]
    without_corrected_value = len(problem_rows) - len(corrected_rows)

    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup_path = BACKUP_DIR / f"{source_path.stem}_backup_{_timestamp()}.xlsx"
    try:
        shutil.copy2(source_path, backup_path)
    except OSError as exc:
        raise ValueError(f"Override aborted because the input backup could not be created: {exc}") from exc
    if not backup_path.is_file():
        raise ValueError("Override aborted because the input backup was not created.")

    workbook = load_workbook(source_path, data_only=False)
    try:
        sheet = find_sheet(workbook, "Table Export")
        required_headers = ["Counter portfolio", "Transaction date", "Transaction type", "Currency (price)", "Trade Amount"]
        try:
            header = resolve_header_row(
                sheet,
                required=required_headers,
                optional=[],
                scan_rows=config.HEADER_SCAN_ROWS,
                scan_cols=max(sheet.max_column, 1),
                anchor_rows=config.HEADER_ANCHOR_ROWS,
            ).columns
        except ValueError:
            header = {}
            for row_index in range(1, min(sheet.max_row, config.HEADER_SCAN_ROWS) + 1):
                values = [sheet.cell(row=row_index, column=column).value for column in range(1, sheet.max_column + 1)]
                try:
                    header = resolve_headers(values, required=required_headers, optional=[])
                    break
                except ValueError:
                    continue
            if not header:
                raise ValueError("The source Table Export sheet is missing mandatory headers required for Override.")
        written = 0
        skipped = 0
        for problem in corrected_rows:
            if problem.field not in header:
                skipped += 1
                continue
            source_row = problem.source_row
            date_actual = sheet.cell(row=source_row, column=header["Transaction date"] + 1).value
            amount_actual = sheet.cell(row=source_row, column=header["Trade Amount"] + 1).value
            if not (
                _values_match(problem.transaction_date, date_actual)
                and _values_match(problem.trade_amount, amount_actual)
            ):
                skipped += 1
                continue
            sheet.cell(row=source_row, column=header[problem.field] + 1, value=problem.corrected_value)
            written += 1
        if written:
            workbook.save(source_path)
    finally:
        workbook.close()
    return OverrideResult(
        backup_path=backup_path,
        cells_written=written,
        rows_skipped_mismatch=skipped,
        rows_without_corrected_value=without_corrected_value,
    )


class App:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Recurring Fees Automation")
        self.root.geometry("840x520")
        self.queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._running = False

        top = ttk.Frame(self.root, padding=12)
        top.pack(fill="x")
        self.generate_button = ttk.Button(top, text="Generate Output", command=lambda: self._start("generate"))
        self.generate_button.pack(side="left")
        self.apply_splits_button = ttk.Button(top, text="Apply Control Splits", command=lambda: self._start("apply_splits"))
        self.apply_splits_button.pack(side="left", padx=(8, 0))
        self.override_button = ttk.Button(top, text="Override", command=lambda: self._start("override"))
        self.override_button.pack(side="left", padx=(8, 0))

        text_frame = ttk.Frame(self.root, padding=(12, 0, 12, 12))
        text_frame.pack(fill="both", expand=True)
        self.log = tk.Text(text_frame, wrap="word", height=20)
        scrollbar = ttk.Scrollbar(text_frame, command=self.log.yview)
        self.log.configure(yscrollcommand=scrollbar.set)
        self.log.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self._append("Ready.")
        self.root.after(100, self._poll_queue)

    def _append(self, message: str) -> None:
        self.log.insert("end", message + "\n")
        self.log.see("end")

    def _set_running(self, running: bool) -> None:
        self._running = running
        state = "disabled" if running else "normal"
        self.generate_button.configure(state=state)
        self.apply_splits_button.configure(state=state)
        self.override_button.configure(state=state)

    def _start(self, mode: str) -> None:
        if self._running:
            return
        self._set_running(True)
        self._append(f"▶ Starting {mode}...")
        thread = threading.Thread(target=self._worker, args=(mode,), daemon=True)
        thread.start()

    def _worker(self, mode: str) -> None:
        try:
            if mode == "generate":
                validation, issues_path, output_path = _run_generate()
                self.queue.put(("generate", (validation, issues_path, output_path)))
            elif mode == "apply_splits":
                result = _run_apply_control_splits()
                self.queue.put(("apply_splits", result))
            elif mode == "override":
                self.queue.put(("override", _run_override()))
        except Exception as exc:  # pragma: no cover - surfaced in UI
            _write_crash_traceback()
            self.queue.put(("error", exc))

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "error":
                    self._append(f"❌ {payload}")
                    messagebox.showerror("Recurring Fees Automation", str(payload))
                    self._set_running(False)
                    continue
                if kind == "generate":
                    validation, issues_path, output_path = payload  # type: ignore[misc]
                    self._report_generate(validation, issues_path, output_path)
                elif kind == "apply_splits":
                    result = payload  # type: ignore[misc]
                    if result.split_issues:
                        self._report_control_split_issues(result.split_issues)
                    self._append(f"✅ Control and Output tabs refreshed: {result.output_path}")
                elif kind == "override":
                    result = payload  # type: ignore[misc]
                    self._append(
                        f"✅ Override complete: {result.cells_written} cell(s) written; "
                        f"{result.rows_skipped_mismatch} row(s) skipped due to mismatch; "
                        f"{result.rows_without_corrected_value} row(s) had no corrected value."
                    )
                    self._append(f"✅ Input backup created: {result.backup_path}")
                self._set_running(False)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _report_check(self, validation: ValidationResult, issues_path: Path) -> None:
        fatal = [issue for issue in validation.issues if issue.severity == "Fatal"]
        reviewable = [issue for issue in validation.issues if issue.severity == "Reviewable"]
        warnings = [issue for issue in validation.issues if issue.severity == "Warning"]
        infos = [issue for issue in validation.issues if issue.severity == "Info"]
        self._append(f"✅ Issues workbook written: {issues_path.resolve()}")
        contacts_needing_rm = len(validation.manual_input_summary.contacts_without_rm) if validation.manual_input_summary else 0
        currencies_missing_fx = len(validation.manual_input_summary.currencies_without_fx) if validation.manual_input_summary else 0
        self._append(
            f"Fatal: {len(fatal)} | Reviewable: {len(reviewable)} | Warning: {len(warnings)} | Info: {len(infos)}"
        )
        self._append(f"Details: contacts needing RM input = {contacts_needing_rm}; currencies missing FX = {currencies_missing_fx}")
        for issue in sorted(validation.issues, key=_issue_sort_key)[:10]:
            self._append(f"{issue.severity} {issue.category} {issue.location}: {issue.message}")
        if fatal:
            self._append("❌ Check blocked (fatal issues present).")
        else:
            self._append("✅ No fatal issues — ready to generate.")
        self._report_control_split_issues(
            [
                issue
                for issue in validation.issues
                if issue.severity == "Reviewable"
                and issue.category == "Control"
                and "Splits for '" in issue.message
            ]
        )
        self._report_manual_inputs(validation)

    def _report_generate(self, validation: ValidationResult, issues_path: Path, output_path: Path) -> None:
        if validation.blocked:
            fatal = [issue for issue in sorted(validation.issues, key=_issue_sort_key) if issue.severity == "Fatal"]
            self._report_check(validation, issues_path)
            if fatal:
                self._append(f"❌ Generate aborted due to fatal issue: {fatal[0].message}")
            else:
                self._append("❌ Generate aborted.")
            return
        reviewable_count = sum(1 for issue in validation.issues if issue.severity == "Reviewable")
        contacts_needing_rm = len(validation.manual_input_summary.contacts_without_rm) if validation.manual_input_summary else 0
        currencies_missing_fx = len(validation.manual_input_summary.currencies_without_fx) if validation.manual_input_summary else 0
        self._append(
            f"▶ Proceeding with {reviewable_count} reviewable issue(s); contacts needing RM input: {contacts_needing_rm}; currencies missing FX: {currencies_missing_fx}."
        )
        self._append(f"📄 Issues workbook: {issues_path.resolve()}")
        self._append(f"✅ Output written: {output_path}")
        self._append(
            f"✅ Generation completed with reviewable issue(s): {reviewable_count}; contacts needing RM input: {contacts_needing_rm}; currencies missing FX: {currencies_missing_fx}."
        )
        self._report_control_split_issues(
            [
                issue
                for issue in validation.issues
                if issue.severity == "Reviewable"
                and issue.category == "Control"
                and "Splits for '" in issue.message
            ]
        )
        self._report_manual_inputs(validation)

    def _report_manual_inputs(self, validation: ValidationResult) -> None:
        summary = validation.manual_input_summary
        if summary is None:
            return
        if not summary.contacts_without_rm and not summary.portfolios_without_mandate and not summary.currencies_without_fx:
            return
        self._append("⚠️ Manual mapping input required:")
        if summary.contacts_without_rm:
            self._append("Contacts without RM: " + ", ".join(summary.contacts_without_rm))
        if summary.portfolios_without_mandate:
            self._append("Counter portfolios without Mandate: " + ", ".join(summary.portfolios_without_mandate))
        if summary.currencies_without_fx:
            self._append("Currencies missing FX: " + ", ".join(summary.currencies_without_fx))
        log_path = _write_manual_input_log(validation)
        if log_path is not None:
            self._append(f"📝 Manual-input log written: {log_path.name}")

    def _report_control_split_issues(self, issues: Sequence[Issue]) -> None:
        if not issues:
            return
        self._append("⚠️ Control split issue(s):")
        for issue in sorted(issues, key=_issue_sort_key):
            self._append(f"{issue.severity} {issue.category} {issue.location}: {issue.message}")

    def run(self) -> None:
        self.root.mainloop()


def main() -> None:
    App().run()


if __name__ == "__main__":
    main()
