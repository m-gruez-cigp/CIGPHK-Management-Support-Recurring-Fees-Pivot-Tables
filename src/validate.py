from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from zipfile import BadZipFile

import config
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from src.enrich import (
    build_enriched_row,
    is_reversal_description,
    resolve_counter_portfolio,
    resolve_row_currency,
    strip_preexisting_enrichment_headers,
)
from src.headers import normalize_header
from src.io_excel import find_sheet, resolve_header_row
from src.mandates import infer_mandate_label, mandate_label_from_code
from src.mapping import (
    append_missing_mapping_values,
    bootstrap_legacy_mapping_workbook,
    resolve_header_row_lenient,
)
from src.numbers import parse_amount
from src.naming import XLSX_SUFFIX
from src.period import resolve_period


@dataclass(frozen=True)
class Issue:
    severity: str
    category: str
    location: str
    message: str
    action: str


@dataclass(frozen=True)
class ValidationResult:
    input_file: Path | None
    reference_file: Path | None
    issues: list[Issue]
    period: object | None = None
    stats: dict[str, int] = field(default_factory=dict)
    manual_input_summary: ManualInputSummary | None = None

    @property
    def blocked(self) -> bool:
        return any(issue.severity == "Fatal" for issue in self.issues)


@dataclass(frozen=True)
class MappingState:
    fx_rates: dict[str, float | None]
    contact_to_rms: dict[str, list[str]]
    portfolio_to_mandate: dict[str, str | None]
    hkd_missing: bool
    blank_rm_contacts: tuple[str, ...] = ()


@dataclass(frozen=True)
class ManualInputSummary:
    contacts_without_rm: tuple[str, ...] = ()
    portfolios_without_mandate: tuple[str, ...] = ()
    currencies_without_fx: tuple[str, ...] = ()


def _issue(severity: str, category: str, location: str, message: str, action: str) -> Issue:
    return Issue(severity=severity, category=category, location=location, message=message, action=action)


def _emit_fuzzy_header_issues(issues: list[Issue], *, category: str, sheet_name: str, row_index: int, fuzzy_matches: tuple[object, ...]) -> None:
    for match in fuzzy_matches:
        expected = getattr(match, "expected")
        actual = getattr(match, "actual")
        mandatory = bool(getattr(match, "mandatory"))
        severity = "Warning" if mandatory else "Info"
        issues.append(
            _issue(
                severity,
                category,
                f"{sheet_name}!{row_index}",
                f"Fuzzy header match applied: expected '{expected}', matched '{actual}'.",
                "Rename the header to the canonical text to avoid fuzzy matching.",
            )
        )


def _key(value: object) -> str:
    return " ".join(str(value).replace("\xa0", " ").split()).casefold()


def _present(value: object) -> bool:
    return value is not None and not (isinstance(value, str) and value.replace("\xa0", " ").strip() == "")


def _row_location(sheet, column_index: int | None, row: int) -> str:
    if column_index is None:
        return f"{sheet.title}!{row}"
    return f"{sheet.title}!{get_column_letter(column_index + 1)}{row}"


def _row_has_nonzero_amount(row_data: dict[str, object]) -> bool:
    for name in ["Cashflow", "FX", "HKD Equivalent", "Trade Amount", "Trade Amount (PF)", "Amount", "Unit price"]:
        value = row_data.get(name)
        if not _present(value):
            continue
        try:
            parsed = parse_amount(value)
        except ValueError:
            return True
        if parsed not in (None, 0):
            return True
    return False


def _row_has_populated_amount(row_data: dict[str, object]) -> bool:
    return any(
        _present(row_data.get(name))
        for name in ["Cashflow", "FX", "HKD Equivalent", "Trade Amount", "Trade Amount (PF)", "Amount", "Unit price"]
    )


def _is_withdrawal_transaction_type(value: object) -> bool:
    return _key(value) == "withdrawal"


def _short_contact_code(contact: str) -> str:
    match = re.match(r"^(.*\D)(\d+)$", contact)
    if match is None:
        return contact
    return match.group(1)


def _discover_single_workbook(
    folder: Path,
    *,
    folder_label: str,
    category: str,
    empty_message: str,
    empty_action: str,
    multiple_action: str,
    allow_legacy_xls: bool,
) -> tuple[Path | None, list[Issue]]:
    files = [path for path in sorted(folder.iterdir()) if path.is_file() and not path.name.startswith("~$")]
    workbooks = [path for path in files if path.suffix.lower() in {XLSX_SUFFIX, ".xlsm", ".xls"}]
    if not workbooks:
        return None, [_issue("Fatal", category, str(folder), empty_message, empty_action)]
    if len(workbooks) > 1:
        names = ", ".join(path.name for path in workbooks)
        return None, [
            _issue(
                "Fatal",
                category,
                str(folder),
                f"Multiple workbook files found in {folder_label}: {names}. Keep exactly one workbook file in {folder_label}.",
                multiple_action,
            )
        ]
    chosen = workbooks[0]
    if chosen.suffix.lower() == ".xls" and not allow_legacy_xls:
        return None, [
            _issue(
                "Fatal",
                category,
                str(chosen),
                "Legacy .xls is not supported. Open it in Excel and Save As .xlsx.",
                "Save the workbook as .xlsx, then rerun.",
            )
        ]
    return chosen, []


def _read_mapping_state(mapping_path: Path, issues: list[Issue]) -> MappingState:
    try:
        created_tables = bootstrap_legacy_mapping_workbook(mapping_path)
    except (BadZipFile, OSError, ValueError) as exc:
        raise ValueError(str(exc))
    for created in created_tables:
        issues.append(
            _issue(
                "Info",
                "Mapping",
                mapping_path.as_posix(),
                f"Legacy Mapping.xlsx table {created.table_name} had no header row; one was created automatically: {', '.join(created.headers)}.",
                "Review the Mapping.xlsx table headers and rerun check.",
            )
        )
    workbook = load_workbook(mapping_path, data_only=False)
    sheet = find_sheet(workbook, "Sheet1")
    missing_tables: list[str] = []
    fx_row = fx_col = rate_col = None
    contact_row = contact_col = rm_col = None
    portfolio_row = portfolio_col = mandate_col = None
    try:
        fx_resolution = resolve_header_row_lenient(
            sheet,
            required=["Currency", config.FX_RATE_HEADER],
            optional=[],
            scan_rows=config.HEADER_SCAN_ROWS,
            scan_cols=max(sheet.max_column, 1),
            anchor_rows=config.HEADER_ANCHOR_ROWS,
        )
        fx_row = fx_resolution.row_index
        fx_col = fx_resolution.columns["Currency"] + 1
        rate_col = fx_resolution.columns[config.FX_RATE_HEADER] + 1
        _emit_fuzzy_header_issues(
            issues,
            category="Mapping",
            sheet_name=sheet.title,
            row_index=fx_resolution.row_index,
            fuzzy_matches=fx_resolution.fuzzy_matches,
        )
    except ValueError:
        missing_tables.append("FX")
    try:
        contact_resolution = resolve_header_row_lenient(
            sheet,
            required=["Contact", "RM"],
            optional=[],
            scan_rows=config.HEADER_SCAN_ROWS,
            scan_cols=max(sheet.max_column, 1),
            anchor_rows=config.HEADER_ANCHOR_ROWS,
        )
        contact_row = contact_resolution.row_index
        contact_col = contact_resolution.columns["Contact"] + 1
        rm_col = contact_resolution.columns["RM"] + 1
        _emit_fuzzy_header_issues(
            issues,
            category="Mapping",
            sheet_name=sheet.title,
            row_index=contact_resolution.row_index,
            fuzzy_matches=contact_resolution.fuzzy_matches,
        )
    except ValueError:
        missing_tables.append("Contact/RM")
    try:
        portfolio_resolution = resolve_header_row_lenient(
            sheet,
            required=["Counter portfolio", "Mandate"],
            optional=[],
            scan_rows=config.HEADER_SCAN_ROWS,
            scan_cols=max(sheet.max_column, 1),
            anchor_rows=config.HEADER_ANCHOR_ROWS,
        )
        portfolio_row = portfolio_resolution.row_index
        portfolio_col = portfolio_resolution.columns["Counter portfolio"] + 1
        mandate_col = portfolio_resolution.columns["Mandate"] + 1
        _emit_fuzzy_header_issues(
            issues,
            category="Mapping",
            sheet_name=sheet.title,
            row_index=portfolio_resolution.row_index,
            fuzzy_matches=portfolio_resolution.fuzzy_matches,
        )
    except ValueError:
        missing_tables.append("Counter portfolio/Mandate")
    if missing_tables:
        workbook.close()
        raise ValueError("; ".join(f"{table} table in Mapping.xlsx: no header row found and data could not be confidently bootstrapped." for table in missing_tables))

    fx_rates: dict[str, float | None] = {}
    contact_rows: dict[str, list[tuple[int, list[str]]]] = {}
    portfolio_to_mandate: dict[str, str | None] = {}
    hkd_missing = True

    assert fx_row is not None and fx_col is not None and rate_col is not None
    for row in range(fx_row + 1, sheet.max_row + 1):
        currency = sheet.cell(row=row, column=fx_col).value
        rate = sheet.cell(row=row, column=rate_col).value
        if not _present(currency) and not _present(rate):
            continue
        if not _present(currency):
            continue
        currency_key = _key(currency)
        if currency_key == config.BASE_CURRENCY.casefold():
            hkd_missing = False
        if not _present(rate):
            issues.append(
                _issue(
                    "Reviewable",
                    "Mapping",
                    f"{sheet.title}!{get_column_letter(fx_col)}{row}:{get_column_letter(rate_col)}{row}",
                    f"FX rate is blank for currency {str(currency).strip()}.",
                    "Fill the HKD per 1 unit cell in Mapping.xlsx, or fill FX in the export.",
                )
            )
            fx_rates[currency_key] = None
            continue
        try:
            parsed = parse_amount(rate, cell_ref=f"{sheet.title}!{get_column_letter(rate_col)}{row}")
        except (BadZipFile, OSError, ValueError) as exc:
            issues.append(_issue("Reviewable", "Mapping", f"{sheet.title}!{get_column_letter(rate_col)}{row}", str(exc), "Replace the rate with a numeric HKD-per-unit value, or fill FX in the export."))
            fx_rates[currency_key] = None
            continue
        if parsed is None or parsed <= 0:
            issues.append(_issue("Reviewable", "Mapping", f"{sheet.title}!{get_column_letter(rate_col)}{row}", f"FX rate for {str(currency).strip()} must be greater than 0.", "Enter a positive HKD-per-unit rate, or fill FX in the export."))
            fx_rates[currency_key] = parsed
            continue
        if currency_key == config.BASE_CURRENCY.casefold() and parsed != 1.0:
            issues.append(_issue("Reviewable", "Mapping", f"{sheet.title}!{get_column_letter(rate_col)}{row}", f"{config.BASE_CURRENCY} must equal 1.0 in Mapping.xlsx.", "Set the HKD row to exactly 1.0, or fill FX in the export."))
        if currency_key in config.FX_SANITY_BANDS:
            low, high = config.FX_SANITY_BANDS[currency_key.upper()]
            if not (low <= parsed <= high):
                issues.append(_issue("Warning", "Mapping", f"{sheet.title}!{get_column_letter(rate_col)}{row}", f"FX rate for {str(currency).strip()} is outside the sanity band {low:g}-{high:g}.", "Recheck the rate for a decimal-point slip."))
        fx_rates[currency_key] = parsed

    assert contact_row is not None and contact_col is not None and rm_col is not None
    for row in range(contact_row + 1, sheet.max_row + 1):
        contact = sheet.cell(row=row, column=contact_col).value
        rm = sheet.cell(row=row, column=rm_col).value
        if not _present(contact) and not _present(rm):
            continue
        if not _present(contact):
            continue
        contact_key = _key(contact)
        names = []
        if _present(rm):
            from src.mapping import _parse_rm_cell

            names = _parse_rm_cell(rm)
        contact_rows.setdefault(contact_key, []).append((row, names))

    contact_to_rms: dict[str, list[str]] = {}
    blank_rm_contacts: set[str] = set()
    for contact_key, rows in contact_rows.items():
        if not rows:
            contact_to_rms[contact_key] = []
            continue
        last_non_blank: tuple[int, list[str]] | None = None
        for row, names in reversed(rows):
            if names:
                last_non_blank = (row, names)
                break
        if last_non_blank is None:
            last_row = rows[-1][0]
            blank_rm_contacts.add(contact_key.upper())
            issues.append(
                _issue(
                    "Reviewable",
                    "Mapping",
                    f"{sheet.title}!{get_column_letter(rm_col)}{last_row}",
                    f"Contact {contact_key.upper()} has a blank RM value.",
                    "Fill the RM cell in Mapping.xlsx.",
                )
            )
            contact_to_rms[contact_key] = []
            continue
        chosen_row, chosen_names = last_non_blank
        if len(rows) > 1:
            issues.append(
                _issue(
                    "Info",
                    "Mapping",
                    f"{sheet.title}!{get_column_letter(rm_col)}{chosen_row}",
                    f"Contact {contact_key.upper()}: multiple RM entries found, using the last non-blank one (row {chosen_row}).",
                    "None. The last non-blank RM entry is used for this contact.",
                )
            )
        contact_to_rms[contact_key] = list(chosen_names)

    assert portfolio_row is not None and portfolio_col is not None and mandate_col is not None
    for row in range(portfolio_row + 1, sheet.max_row + 1):
        portfolio = sheet.cell(row=row, column=portfolio_col).value
        mandate = sheet.cell(row=row, column=mandate_col).value
        if not _present(portfolio) and not _present(mandate):
            continue
        if not _present(portfolio):
            continue
        portfolio_key = _key(portfolio)
        if not _present(mandate):
            issues.append(
                _issue(
                    "Reviewable",
                    "Mapping",
                    f"{sheet.title}!{get_column_letter(mandate_col)}{row}",
                    f"Counter portfolio {str(portfolio).strip()} has a blank Mandate value.",
                    "Fill the Mandate cell in Mapping.xlsx.",
                )
            )
            portfolio_to_mandate[portfolio_key] = None
            continue
        mandate_text = " ".join(str(mandate).replace("\xa0", " ").split())
        if mandate_text.casefold() not in {
            label.casefold() for label in (mandate_label_from_code("EX"), mandate_label_from_code("AD"), mandate_label_from_code("DI")) if label is not None
        }:
            issues.append(
                _issue(
                    "Reviewable",
                    "Mapping",
                    f"{sheet.title}!{get_column_letter(mandate_col)}{row}",
                    f"Mandate '{mandate_text}' is not one of Discretionary, Advisory, Execution Only.",
                    "Choose exactly one of the three allowed Mandate values.",
                )
            )
            portfolio_to_mandate[portfolio_key] = mandate_text
            continue
        for code in ("EX", "AD", "DI"):
            label = mandate_label_from_code(code)
            if label is not None and mandate_text.casefold() == label.casefold():
                portfolio_to_mandate[portfolio_key] = label
                break

    workbook.close()
    return MappingState(
        fx_rates=fx_rates,
        contact_to_rms=contact_to_rms,
        portfolio_to_mandate=portfolio_to_mandate,
        hkd_missing=hkd_missing,
        blank_rm_contacts=tuple(sorted(blank_rm_contacts)),
    )


def _resolve_export_headers(sheet) -> tuple[int, dict[str, int], list[str], tuple[object, ...]]:
    resolution = resolve_header_row(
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
    headers = [sheet.cell(row=resolution.row_index, column=col + 1).value for col in range(max(sheet.max_column, 1))]
    if "Trade Amount" not in resolution.columns and not {"Amount", "Unit price"}.issubset(resolution.columns):
        raise ValueError("No usable amount columns found. Provide Trade Amount, or both Amount and Unit price.")
    _, dropped = strip_preexisting_enrichment_headers([value for value in headers if value is not None])
    return resolution.row_index, resolution.columns, dropped, resolution.fuzzy_matches


def _first_cells(sheet, count: int) -> str:
    values: list[str] = []
    for row in range(1, min(sheet.max_row, count) + 1):
        value = sheet.cell(row=row, column=1).value
        values.append(f"{row}:{value!r}")
    return ", ".join(values)


def _long_code_source(row_data: dict[str, object]) -> object:
    for key in ("Tags", "Portfolio ID", "Portfolio name", "Description"):
        value = row_data.get(key)
        if _present(value):
            return value
    return None


def _validate_split_sheet(sheet, issues: list[Issue]) -> None:
    required_headers = ["Counter portfolio", "Contact", "RM", "Split %", "Status"]
    try:
        header_resolution = resolve_header_row_lenient(
            sheet,
            required=required_headers,
            optional=[],
            scan_rows=config.HEADER_SCAN_ROWS,
            scan_cols=max(sheet.max_column, 1),
            anchor_rows=config.HEADER_ANCHOR_ROWS,
        )
    except ValueError as exc:
        issues.append(
            _issue(
                "Fatal",
                "Splits",
                sheet.title,
                str(exc),
                "Add the exact headers Counter portfolio, Contact, RM, Split %, Status to RM Splits.",
            )
        )
        return
    _header_row = header_resolution.row_index
    col = header_resolution.columns
    _emit_fuzzy_header_issues(
        issues,
        category="Splits",
        sheet_name=sheet.title,
        row_index=_header_row,
        fuzzy_matches=header_resolution.fuzzy_matches,
    )
    active_totals: dict[str, float] = {}
    for row in range(_header_row + 1, sheet.max_row + 1):
        portfolio = sheet.cell(row=row, column=col["Counter portfolio"] + 1).value
        rm = sheet.cell(row=row, column=col["RM"] + 1).value
        split = sheet.cell(row=row, column=col["Split %"] + 1).value
        status = sheet.cell(row=row, column=col["Status"] + 1).value
        if not _present(portfolio) and not _present(rm) and not _present(split) and not _present(status):
            continue
        if not _present(split):
            issues.append(_issue("Reviewable", "Splits", f"{sheet.title}!{get_column_letter(col['Split %'] + 1)}{row}", "Split % is blank.", "Enter a numeric percentage between 0 and 100."))
            continue
        try:
            value = parse_amount(split, cell_ref=f"{sheet.title}!{get_column_letter(col['Split %'] + 1)}{row}")
        except ValueError as exc:
            issues.append(_issue("Reviewable", "Splits", f"{sheet.title}!{get_column_letter(col['Split %'] + 1)}{row}", str(exc), "Enter a numeric percentage between 0 and 100."))
            continue
        if value is None or value < 0 or value > 100:
            issues.append(_issue("Reviewable", "Splits", f"{sheet.title}!{get_column_letter(col['Split %'] + 1)}{row}", f"Split % must be between 0 and 100, got {value}.", "Fix the percentage."))  # noqa: E501
            continue
        if status is not None and str(status).strip().casefold() == "active":
            active_totals.setdefault(_key(portfolio), 0.0)
            active_totals[_key(portfolio)] += value
    for portfolio_key, total in active_totals.items():
        if abs(total - 100.0) > config.SPLIT_TOL:
            issues.append(
                _issue(
                    "Reviewable",
                    "Splits",
                    portfolio_key,
                    f"Splits for '{portfolio_key}' sum to {total:.2f}%, must be 100%.",
                    "Adjust the active Split % rows for that portfolio.",
                )
            )


def validate_internal_consistency(grand_total_b: float, grand_total_c: float, allocations: list[tuple[str, float, float]]) -> list[Issue]:
    issues: list[Issue] = []
    if abs(grand_total_b - grand_total_c) > 1e-6:
        issues.append(_issue("Fatal", "Invariant", "Output", f"Grand Total B ({grand_total_b:.6f}) does not match Grand Total C ({grand_total_c:.6f}).", "Report the bug; the workbook must not be written."))
    for label, expected, actual in allocations:
        if abs(expected - actual) > 1e-6:
            issues.append(_issue("Fatal", "Invariant", label, f"Allocated amount {actual:.6f} does not sum back to {expected:.6f}.", "Report the bug; the workbook must not be written."))
    return issues


def check_workbook(input_dir: Path, reference_dir: Path) -> ValidationResult:
    issues: list[Issue] = []
    read_rows = 0
    kept_rows = 0
    skipped_rows = 0
    reversals = 0
    mismatch_rows = 0
    fx_fallback_rows = 0
    account_currency_fallback_rows = 0
    tags_counter_portfolio_fallback_rows = 0
    portfolio_name_counter_portfolio_fallback_rows = 0
    withdrawal_rows_excluded = 0
    manual_contacts_without_rm: set[str] = set()
    manual_portfolios_without_mandate: set[str] = set()
    blank_fx_currencies: set[str] = set()
    totals_row_number: int | None = None
    totals_row_data: dict[str, object] | None = None
    input_file, discovery_issues = _discover_single_workbook(
        input_dir,
        folder_label="01_Input/",
        category="Input discovery",
        empty_message="No input workbook found in 01_Input/.",
        empty_action="Place exactly one .xlsx or .xlsm monthly export in 01_Input/.",
        multiple_action="Remove extra workbook files so only one monthly export remains in 01_Input/.",
        allow_legacy_xls=False,
    )
    issues.extend(discovery_issues)
    reference_file, reference_issues = _discover_single_workbook(
        reference_dir,
        folder_label="02_Reference/",
        category="Mapping discovery",
        empty_message="No reference workbook found in 02_Reference/.",
        empty_action="Place exactly one Mapping workbook in 02_Reference/.",
        multiple_action="Keep exactly one Mapping workbook in 02_Reference/ and move the others out.",
        allow_legacy_xls=False,
    )
    issues.extend(reference_issues)
    if input_file is None or reference_file is None:
        return ValidationResult(
            input_file=input_file,
            reference_file=reference_file,
            issues=issues,
            stats={"read_rows": 0, "kept_rows": 0, "skipped_rows": 0, "reversals": 0, "mismatch_rows": 0, "fx_fallback_rows": 0, "account_currency_fallback_rows": 0, "withdrawal_rows_excluded": 0},
        )

    try:
        workbook = load_workbook(input_file, data_only=False)
    except (BadZipFile, OSError, ValueError) as exc:
        issues.append(_issue("Fatal", "Input", str(input_file), f"Input workbook is unreadable: {exc}", "Replace it with a readable .xlsx or .xlsm export."))
        return ValidationResult(input_file=input_file, reference_file=reference_file, issues=issues,         stats={"read_rows": 0, "kept_rows": 0, "skipped_rows": 0, "reversals": 0, "mismatch_rows": 0, "fx_fallback_rows": 0, "account_currency_fallback_rows": 0, "withdrawal_rows_excluded": 0})
    if any(normalize_header(name) == "run report" for name in workbook.sheetnames):
        issues.append(_issue("Fatal", "Input", "Workbook", "This file is a generated output, not a raw export.", "Drop the raw export into 01_Input/ instead."))
    try:
        sheet = find_sheet(workbook, "Table Export")
    except ValueError as exc:
        issues.append(_issue("Fatal", "Input", "Workbook", str(exc), "Rename the sheet to Table Export."))
        workbook.close()
        return ValidationResult(input_file=input_file, reference_file=reference_file, issues=issues, stats={"read_rows": 0, "kept_rows": 0, "skipped_rows": 0, "reversals": 0, "mismatch_rows": 0, "fx_fallback_rows": 0, "withdrawal_rows_excluded": 0})

    try:
        header_row, header, dropped_headers, fuzzy_matches = _resolve_export_headers(sheet)
    except ValueError as exc:
        message = str(exc)
        if "Header row not found" in message:
            issues.append(_issue("Fatal", "Headers", sheet.title, f"Header row not found in the first {config.HEADER_SCAN_ROWS} rows. First cells: {_first_cells(sheet, config.HEADER_SCAN_ROWS)}.", "Move the export headers into the scan window and try again."))
        else:
            issues.append(_issue("Fatal", "Headers", sheet.title, message, "Fix the header row in the export."))
        workbook.close()
        return ValidationResult(input_file=input_file, reference_file=reference_file, issues=issues, stats={"read_rows": 0, "kept_rows": 0, "skipped_rows": 0, "reversals": 0, "mismatch_rows": 0, "fx_fallback_rows": 0, "withdrawal_rows_excluded": 0})
    if dropped_headers:
        issues.append(_issue("Info", "Enrichment", sheet.title, f"Dropped pre-existing enrichment columns: {', '.join(dropped_headers)}.", "None. The columns are recomputed from the source data."))
    _emit_fuzzy_header_issues(
        issues,
        category="Headers",
        sheet_name=sheet.title,
        row_index=header_row,
        fuzzy_matches=fuzzy_matches,
    )

    mapping_path = reference_file

    try:
        mapping_state = _read_mapping_state(mapping_path, issues)
    except (BadZipFile, OSError, ValueError) as exc:
        issues.append(
            _issue(
                "Fatal",
                "Mapping",
                mapping_path.as_posix(),
                str(exc),
                "Open Mapping.xlsx and add the canonical headers for the named table, then rerun Check inputs.",
            )
        )
        workbook.close()
        return ValidationResult(
            input_file=input_file,
            reference_file=reference_file,
            issues=issues,
            stats={"read_rows": read_rows, "kept_rows": kept_rows, "skipped_rows": skipped_rows, "reversals": reversals, "mismatch_rows": mismatch_rows, "fx_fallback_rows": fx_fallback_rows, "account_currency_fallback_rows": account_currency_fallback_rows, "withdrawal_rows_excluded": withdrawal_rows_excluded},
        )
    if mapping_state.hkd_missing:
        append_missing_mapping_values(mapping_path, currencies=[config.BASE_CURRENCY])
        issues.append(_issue("Info", "Mapping", mapping_path.as_posix(), f"Auto-added {config.BASE_CURRENCY} = 1.0 to Mapping.xlsx.", "Review the HKD row and keep it at 1.0."))
        mapping_state.fx_rates[_key(config.BASE_CURRENCY)] = 1.0
    manual_contacts_without_rm.update(mapping_state.blank_rm_contacts)

    used_currencies: set[str] = set()
    missing_currencies: set[str] = set()
    missing_contacts: set[str] = set()
    pending_portfolio_mandates: dict[str, str | None] = {}
    hkd_total = 0.0
    pf_total = 0.0
    enriched_rows = []
    transaction_dates: list[tuple[str, object]] = []

    known_contacts = set(mapping_state.contact_to_rms.keys())
    transaction_date_col = header.get("Transaction date")
    counter_portfolio_col = header.get("Counter portfolio")
    currency_col = header.get("Currency (price)")
    last_populated_row = 0
    for row in range(header_row + 1, sheet.max_row + 1):
        if any(_present(sheet.cell(row=row, column=col + 1).value) for col in header.values()):
            last_populated_row = row

    for row in range(header_row + 1, sheet.max_row + 1):
        read_rows += 1
        row_data = {name: sheet.cell(row=row, column=index + 1).value for name, index in header.items()}
        if not any(_present(value) for value in row_data.values()):
            skipped_rows += 1
            continue
        resolved_counter_portfolio, counter_portfolio_source = resolve_counter_portfolio(row_data)
        counter_blank = resolved_counter_portfolio is None
        date_present = _present(row_data.get("Transaction date"))
        type_present = _present(row_data.get("Transaction type"))
        amount_present = _row_has_populated_amount(row_data)
        if counter_blank and not date_present and not type_present and amount_present and row == last_populated_row:
            totals_row_number = row
            totals_row_data = dict(row_data)
            issues.append(_issue("Info", "Totals", f"{sheet.title}!{row}", f"Skipped trailing totals row {row} in Table Export.", "None. The totals row is used only for reconciliation."))
            skipped_rows += 1
            continue
        other_data_present = any(_present(value) for name, value in row_data.items() if name != "Counter portfolio")
        if counter_blank and other_data_present:
            issues.append(
                _issue(
                    "Reviewable",
                    "Counter portfolio",
                    f"{sheet.title}!{get_column_letter((counter_portfolio_col or 0) + 1)}{row}",
                    "Counter portfolio is blank on a row that contains other data; the row will be included under UNASSIGNED.",
                    "Fill the Counter portfolio cell or remove the row if it should not appear in output.",
                )
            )
        elif counter_portfolio_source == "Tags":
            tags_counter_portfolio_fallback_rows += 1
        elif counter_portfolio_source == "Portfolio name":
            portfolio_name_counter_portfolio_fallback_rows += 1
        if not _present(row_data.get("Transaction type")):
            issues.append(
                _issue(
                    "Reviewable",
                    "Transaction type",
                    f"{sheet.title}!{get_column_letter(header.get('Transaction type', 0) + 1)}{row}",
                    "Transaction type is blank on a row that contains other data.",
                    "Fill the Transaction type cell or remove the row.",
                )
            )
        if not date_present:
            issues.append(
                _issue(
                    "Reviewable",
                    "Transaction date",
                    f"{sheet.title}!{get_column_letter((transaction_date_col or 0) + 1)}{row}",
                    "Transaction date is blank on a row that contains other data; the row will be included under UNASSIGNED.",
                    "Fill the Transaction date cell.",
                )
            )
        resolved_currency, currency_source = resolve_row_currency(row_data)
        if resolved_currency is None:
            issues.append(
                _issue(
                    "Reviewable",
                    "Currency (price)",
                    f"{sheet.title}!{get_column_letter((currency_col or 0) + 1)}{row}",
                    "Currency is unresolved from Currency (price) and Account; the row will be included under UNASSIGNED.",
                    "Fill Currency (price), or use an Account containing a three-letter ISO currency code.",
                )
            )
        elif currency_source == "Account":
            account_currency_fallback_rows += 1
        if not _present(row_data.get("Trade Amount")) and not (
            _present(row_data.get("Amount")) and _present(row_data.get("Unit price"))
        ):
            issues.append(
                _issue(
                    "Reviewable",
                    "Trade Amount",
                    f"{sheet.title}!{get_column_letter(header.get('Trade Amount', 0) + 1)}{row}",
                    "Trade Amount is blank and Amount × Unit price is unavailable; the row will be included under UNASSIGNED.",
                    "Fill Trade Amount, or both Amount and Unit price.",
                )
            )
        if _is_withdrawal_transaction_type(row_data.get("Transaction type")):
            withdrawal_rows_excluded += 1

        row_ref = f"{sheet.title}!{get_column_letter((transaction_date_col or 0) + 1)}{row}"
        if date_present:
            transaction_dates.append((row_ref, row_data["Transaction date"]))

        if resolved_counter_portfolio is not None:
            row_data["Counter portfolio"] = resolved_counter_portfolio
        enriched = build_enriched_row(row, row_data, {"fx_rates": mapping_state.fx_rates, "contact_to_rms": mapping_state.contact_to_rms, "portfolio_to_mandate": mapping_state.portfolio_to_mandate}, known_contacts=known_contacts)
        enriched_rows.append(enriched)

        for error in enriched.errors:
            error_key = error.casefold()
            severity = "Fatal" if any(
                token in error_key
                for token in ("cashflow", "fx", "hkd equivalent", "trade amount", "amount", "unit price", "numeric")
            ) else "Reviewable"
            issues.append(_issue(severity, "Enrichment", row_ref, error, "Fix the highlighted cell in the source export or Mapping.xlsx."))

        if is_reversal_description(row_data.get("Description")):
            reversals += 1

        if enriched.parsed_counter_portfolio is None:
            if _present(row_data.get("Counter portfolio")):
                issues.append(_issue("Reviewable", "Counter portfolio", _row_location(sheet, counter_portfolio_col, row), f"Cannot parse Counter portfolio '{row_data.get('Counter portfolio')}'. Expected forms: ABC, ABC (EX), ABC (EX-Client), ABC_EX.", "Correct the Counter portfolio string in the source export."))
            continue

        contact = enriched.parsed_counter_portfolio.contact or ""
        contact_key = _key(contact)
        short_contact = _short_contact_code(contact)
        short_contact_key = _key(short_contact)
        if contact_key not in mapping_state.contact_to_rms and short_contact_key not in mapping_state.contact_to_rms:
            issues.append(_issue("Reviewable", "Mapping", _row_location(sheet, counter_portfolio_col, row), f"Contact {contact} is not present in Mapping.xlsx.", "Add the contact to Mapping.xlsx and fill in the RM."))
            if contact != short_contact:
                missing_contacts.add(contact)
                manual_contacts_without_rm.add(contact)
            else:
                missing_contacts.add(short_contact)
                manual_contacts_without_rm.add(short_contact)

        portfolio_key = _key(row_data.get("Counter portfolio"))
        if portfolio_key not in mapping_state.portfolio_to_mandate:
            counter_portfolio = str(row_data.get("Counter portfolio")).strip()
            inferred_mandate = infer_mandate_label(counter_portfolio, _long_code_source(row_data))
            existing_pending = pending_portfolio_mandates.get(counter_portfolio)
            if existing_pending is None or inferred_mandate is not None:
                pending_portfolio_mandates[counter_portfolio] = inferred_mandate
            if inferred_mandate is None:
                issues.append(_issue("Reviewable", "Mapping", f"{sheet.title}!{get_column_letter((counter_portfolio_col or 0) + 1)}{row}", f"Counter portfolio {counter_portfolio} is not present in Mapping.xlsx and mandate could not be inferred.", "Add the counter portfolio to Mapping.xlsx and fill in the Mandate."))
                manual_portfolios_without_mandate.add(counter_portfolio)
        elif mapping_state.portfolio_to_mandate[portfolio_key] is None:
            issues.append(_issue("Reviewable", "Mapping", f"{mapping_path.as_posix()}", f"Counter portfolio {row_data.get('Counter portfolio')} has a blank Mandate in Mapping.xlsx.", "Fill the Mandate cell for that counter portfolio."))

        currency = resolved_currency
        if enriched.fx is None:
            currency_key = _key(currency)
            if currency_key not in mapping_state.fx_rates:
                issues.append(
                    _issue(
                        "Reviewable",
                        "Mapping",
                        f"{sheet.title}!{get_column_letter((currency_col or 0) + 1)}{row}",
                        f"FX could not be resolved for currency {currency}.",
                        "Add the currency to Mapping.xlsx and enter an HKD-per-unit rate.",
                    )
                )
                missing_currencies.add(str(currency).strip().upper())
            else:
                rate = mapping_state.fx_rates[currency_key]
                if rate is None:
                    issues.append(_issue("Reviewable", "Mapping", f"{mapping_path.as_posix()}", f"FX rate is blank for currency {currency}.", "Fill the HKD per 1 unit cell in Mapping.xlsx."))
                    blank_fx_currencies.add(str(currency).strip().upper())
                elif rate <= 0:
                    issues.append(_issue("Reviewable", "Mapping", f"{mapping_path.as_posix()}", f"FX rate for {currency} must be greater than 0.", "Enter a positive HKD-per-unit rate."))
                elif currency_key == config.BASE_CURRENCY.casefold() and rate != 1.0:
                    issues.append(_issue("Reviewable", "Mapping", f"{mapping_path.as_posix()}", f"{config.BASE_CURRENCY} must equal 1.0 in Mapping.xlsx.", "Set the HKD row to exactly 1.0."))
                elif currency_key.upper() in config.FX_SANITY_BANDS:
                    low, high = config.FX_SANITY_BANDS[currency_key.upper()]
                    if not (low <= rate <= high):
                        issues.append(_issue("Warning", "Mapping", f"{mapping_path.as_posix()}", f"FX rate for {currency} is outside the sanity band {low:g}-{high:g}.", "Recheck the rate for a decimal-point slip."))
                fx_fallback_rows += 1

        if _present(row_data.get("Counter portfolio")) and not _row_has_nonzero_amount(row_data):
            issues.append(_issue("Info", "Amounts", f"{sheet.title}!{row}", "Row has a counter portfolio but blank/zero amount.", "Check whether this transaction should stay in the export."))

        if enriched.fx_source == "mapping" or enriched.fx_source == "export":
            used_currencies.add(str(currency).strip().upper())

        if enriched.local_amount is not None and enriched.hkd_equivalent is not None:
            hkd_total += enriched.hkd_equivalent
        if enriched.export_hkd_equivalent is not None:
            pf_total += enriched.export_hkd_equivalent
        if enriched.review_flag is not None:
            mismatch_rows += 1
            issues.append(
                _issue(
                    "Warning",
                    "Review",
                    f"{sheet.title}!{row}",
                    f"Computed HKD Equivalent differs from export HKD Equivalent by {enriched.review_flag.delta:.6f}.",
                    "Check the Trade Amount, FX, and export HKD Equivalent cells.",
                )
            )

        if enriched.fx is not None and enriched.local_amount is not None and enriched.hkd_equivalent is not None:
            kept_rows += 1

    cashflow_total = sum((row.local_amount for row in enriched_rows if row.local_amount is not None), 0.0)
    period_result = None
    if transaction_dates:
        try:
            period_result = resolve_period(input_file.name, transaction_dates)
        except ValueError as exc:
            issues.append(_issue("Fatal", "Period", sheet.title, str(exc), "Rename the file or fix the Transaction date values."))

    if totals_row_number is not None and totals_row_data is not None:
        reconciled_columns: list[str] = []
        for column_name, computed_total in (
            ("Trade Amount", cashflow_total),
            ("HKD Equivalent", hkd_total),
        ):
            expected_value = totals_row_data.get(column_name)
            if not _present(expected_value):
                continue
            try:
                expected_numeric = parse_amount(expected_value, cell_ref=f"{sheet.title}!{column_name}{totals_row_number}")
            except ValueError:
                continue
            if expected_numeric is None:
                continue
            delta = computed_total - float(expected_numeric)
            if abs(delta) > 1e-6:
                issues.append(
                    _issue(
                        "Warning",
                        "Totals",
                        f"{sheet.title}!{totals_row_number}",
                        f"Totals row mismatch for {column_name}: computed {computed_total:.6f}, totals row {float(expected_numeric):.6f}, delta {delta:+.6f}.",
                        "Check the trailing totals row in Table Export.",
                    )
                )
            else:
                reconciled_columns.append(column_name)
        if reconciled_columns and not any(issue.severity == "Warning" and issue.category == "Totals" and issue.location == f"{sheet.title}!{totals_row_number}" for issue in issues):
            issues.append(
                _issue(
                    "Info",
                    "Totals",
                    f"{sheet.title}!{totals_row_number}",
                    f"Trailing totals row {totals_row_number} reconciles for {', '.join(reconciled_columns)}.",
                    "None. The export totals match the computed totals.",
                )
            )

    if missing_currencies or missing_contacts or pending_portfolio_mandates:
        append_missing_mapping_values(
            mapping_path,
            currencies=sorted(missing_currencies),
            contacts=sorted(missing_contacts),
            portfolios=sorted(pending_portfolio_mandates.keys()),
            portfolio_mandates=pending_portfolio_mandates,
        )

    if pf_total:
        aggregate_delta = abs(hkd_total - pf_total)
        if aggregate_delta / abs(pf_total) > config.RECON_BLOCK_PCT:
            issues.append(_issue("Warning", "Reconciliation", sheet.title, f"Aggregate computed HKD Equivalent vs export HKD Equivalent delta is {aggregate_delta:.6f}.", "Check the FX rates before generating output."))

    if withdrawal_rows_excluded:
        issues.append(
            _issue(
                "Info",
                "Pivot",
                sheet.title,
                f"Excluded {withdrawal_rows_excluded} Withdrawal row(s) from both pivots.",
                "None. Withdrawal rows stay in Table Export (enriched) but are omitted from the pivots.",
            )
        )
    if account_currency_fallback_rows:
        issues.append(
            _issue(
                "Info",
                "Currency",
                sheet.title,
                f"Used Account currency fallback for {account_currency_fallback_rows} row(s).",
                "None. Currency (price) was blank or unavailable on those rows.",
            )
        )
    issues.append(
        _issue(
            "Info",
            "Counter portfolio",
            sheet.title,
            f"Used Tags counter portfolio fallback for {tags_counter_portfolio_fallback_rows} row(s).",
            "None. Counter portfolio was reconstructed from the Tags mandate anchor.",
        )
    )
    issues.append(
        _issue(
            "Info",
            "Counter portfolio",
            sheet.title,
            f"Used Portfolio name counter portfolio fallback for {portfolio_name_counter_portfolio_fallback_rows} row(s).",
            "None. Counter portfolio was reconstructed from the Portfolio name mandate anchor.",
        )
    )
    if reversals:
        issues.append(
            _issue(
                "Info",
                "Reversal",
                sheet.title,
                f"Applied negative HKD Equivalent to {reversals} Reversal row(s).",
                "None. Reversal rows remain in the enriched export and both pivots.",
            )
        )

    workbook.close()
    mapping_workbook = load_workbook(mapping_path, data_only=False)
    try:
        try:
            split_sheet = find_sheet(mapping_workbook, "RM Splits")
        except ValueError:
            split_sheet = None
        if split_sheet is not None:
            _validate_split_sheet(split_sheet, issues)
    finally:
        mapping_workbook.close()
    return ValidationResult(
        input_file=input_file,
        reference_file=reference_file,
        issues=issues,
        period=period_result,
        stats={
            "read_rows": read_rows,
            "kept_rows": kept_rows,
            "skipped_rows": skipped_rows,
            "reversals": reversals,
            "mismatch_rows": mismatch_rows,
            "fx_fallback_rows": fx_fallback_rows,
            "account_currency_fallback_rows": account_currency_fallback_rows,
            "tags_counter_portfolio_fallback_rows": tags_counter_portfolio_fallback_rows,
            "portfolio_name_counter_portfolio_fallback_rows": portfolio_name_counter_portfolio_fallback_rows,
            "withdrawal_rows_excluded": withdrawal_rows_excluded,
        },
        manual_input_summary=ManualInputSummary(
            contacts_without_rm=tuple(sorted(manual_contacts_without_rm)),
            portfolios_without_mandate=tuple(sorted(manual_portfolios_without_mandate)),
            currencies_without_fx=tuple(sorted(missing_currencies | blank_fx_currencies)),
        ),
    )
