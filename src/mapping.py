from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
import shutil

from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.worksheet.worksheet import Worksheet

import config
from src.naming import XLSX_SUFFIX, backup_directory_for
from src.headers import FuzzyHeaderMatch, normalize_header, resolve_headers
from src.io_excel import HeaderResolution, open_workbook, resolve_header_row, save_workbook
from src import styles


_SHEET1 = "Sheet1"
_MAPPING_HEADERS = {
    "Currency",
    "HKD per 1 unit",
    "Contact",
    "RM",
    "Counter portfolio",
    "Mandate",
}
_ANCHOR_SENTINEL = "__anchor__"


@dataclass(frozen=True)
class MappingSnapshot:
    fx_rates: dict[str, float | None]
    contact_to_rms: dict[str, list[str]]
    portfolio_to_mandate: dict[str, str | None]


@dataclass(frozen=True)
class LegacyTableBootstrap:
    table_name: str
    headers: tuple[str, str]


def _is_non_empty(value: object) -> bool:
    if value is None:
        return False
    if isinstance(value, str) and value.strip() == "":
        return False
    return True


def _header_has_anchor(sheet: Worksheet, row: int, col: int) -> bool:
    for offset in range(1, config.HEADER_ANCHOR_ROWS + 1):
        if _is_non_empty(sheet.cell(row=row + offset, column=col).value):
            return True
    return False


def _looks_like_mapping_header_row(sheet: Worksheet, row: int) -> bool:
    normalized_mapping_headers = {normalize_header(header) for header in _MAPPING_HEADERS}
    max_col = min(max(sheet.max_column, 1), 40)
    count = 0
    for col in range(1, max_col + 1):
        value = sheet.cell(row=row, column=col).value
        if not isinstance(value, str) or value.strip() == "":
            continue
        if normalize_header(value) in normalized_mapping_headers:
            count += 1
            if count >= 2:
                return True
    return False


def resolve_header_row_lenient(
    sheet: Worksheet,
    *,
    required: list[str],
    optional: list[str],
    scan_rows: int,
    scan_cols: int,
    anchor_rows: int,
) -> HeaderResolution:
    try:
        resolution = resolve_header_row(
            sheet,
            required=required,
            optional=optional,
            scan_rows=scan_rows,
            scan_cols=scan_cols,
            anchor_rows=anchor_rows,
        )
        return resolution
    except ValueError as exc:
        original_error = exc

    required_by_normalized = {normalize_header(name): name for name in required}
    max_row = min(sheet.max_row, scan_rows)
    max_col = min(max(sheet.max_column, 1), scan_cols)
    for row in range(1, max_row + 1):
        row_values = [sheet.cell(row=row, column=col).value for col in range(1, max_col + 1)]
        has_required_anchor = False
        for col in range(1, max_col + 1):
            value = sheet.cell(row=row, column=col).value
            if not isinstance(value, str) or value.strip() == "":
                continue
            normalized = normalize_header(value)
            required_name = required_by_normalized.get(normalized)
            if required_name is not None:
                has_required_anchor = True
                break
        if not has_required_anchor:
            continue
        fuzzy_matches: list[FuzzyHeaderMatch] = []
        try:
            columns = resolve_headers(
                row_values,
                required=required,
                optional=optional,
                fuzzy_matches=fuzzy_matches,
            )
        except ValueError:
            continue
        return HeaderResolution(row_index=row, columns=columns, fuzzy_matches=tuple(fuzzy_matches))

    raise ValueError(str(original_error))


def _find_header_cell(sheet: Worksheet, expected: str) -> tuple[int, int] | None:
    target = normalize_header(expected)
    max_row = min(sheet.max_row, config.HEADER_SCAN_ROWS)
    max_col = min(max(sheet.max_column, 1), 40)
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            value = sheet.cell(row=row, column=col).value
            if not isinstance(value, str) or value.strip() == "":
                continue
            if normalize_header(value) != target:
                continue
            if _header_has_anchor(sheet, row, col) or _looks_like_mapping_header_row(sheet, row):
                return (row, col)
    return None


def _find_or_create_sheet1(workbook: Workbook) -> Worksheet:
    if _SHEET1 in workbook.sheetnames:
        return workbook[_SHEET1]
    return workbook.create_sheet(_SHEET1)


def _next_empty_col(sheet: Worksheet) -> int:
    return max(sheet.max_column + 2, 1)


def _create_missing_headers(sheet: Worksheet, missing: list[str]) -> dict[str, tuple[int, int]]:
    created: dict[str, tuple[int, int]] = {}
    row = 1
    col = _next_empty_col(sheet)
    for header in missing:
        sheet.cell(row=row, column=col, value=header)
        sheet.cell(row=row + 1, column=col, value=_ANCHOR_SENTINEL)
        created[header] = (row, col)
        col += 1
    return created


def _discover_headers(sheet: Worksheet) -> dict[str, tuple[int, int]]:
    found: dict[str, tuple[int, int]] = {}
    missing: list[str] = []
    for header in _MAPPING_HEADERS:
        cell = _find_header_cell(sheet, header)
        if cell is None:
            missing.append(header)
        else:
            found[header] = cell
    if missing:
        found.update(_create_missing_headers(sheet, missing))
    return found


_LEGACY_TABLE_SPECS: tuple[tuple[str, tuple[str, str], tuple[int, int]], ...] = (
    ("FX", ("Currency", "HKD per 1 unit"), (1, 2)),
    ("Contact/RM", ("Contact", "RM"), (8, 9)),
    ("Counter portfolio/Mandate", ("Counter portfolio", "Mandate"), (14, 15)),
)


def _sheet_has_legacy_table_data(sheet: Worksheet, start_col: int, end_col: int) -> bool:
    for col in range(start_col, end_col + 1):
        if _is_non_empty(sheet.cell(row=1, column=col).value):
            return True
    return False


def _shift_table_down(sheet: Worksheet, start_col: int, end_col: int) -> None:
    last_row = sheet.max_row
    for row in range(last_row, 0, -1):
        for col in range(start_col, end_col + 1):
            src = sheet.cell(row=row, column=col)
            dst = sheet.cell(row=row + 1, column=col)
            dst.value = src.value
            if src.has_style:
                dst._style = copy(src._style)
            if src.number_format:
                dst.number_format = src.number_format
            if src.font:
                dst.font = copy(src.font)
            if src.fill:
                dst.fill = copy(src.fill)
            if src.border:
                dst.border = copy(src.border)
            if src.alignment:
                dst.alignment = copy(src.alignment)
            if src.protection:
                dst.protection = copy(src.protection)
            if src.comment is not None:
                dst.comment = copy(src.comment)
            if src.hyperlink is not None:
                dst._hyperlink = copy(src.hyperlink)
            src.value = None
            src.comment = None
            src._hyperlink = None


def _bootstrap_legacy_table(
    sheet: Worksheet,
    *,
    table_name: str,
    headers: tuple[str, str],
    column_range: tuple[int, int],
) -> bool:
    header_cells = [_find_header_cell(sheet, header) for header in headers]
    if all(cell is not None for cell in header_cells):
        return False
    if any(cell is not None for cell in header_cells):
        raise ValueError(
            f"{table_name} table in Mapping.xlsx has a partial header row and cannot be safely bootstrapped."
        )
    if not _sheet_has_legacy_table_data(sheet, *column_range):
        return False

    _shift_table_down(sheet, *column_range)
    start_col = column_range[0]
    for offset, header in enumerate(headers):
        sheet.cell(row=1, column=start_col + offset, value=header)
    return True


def bootstrap_legacy_mapping_workbook(path: Path) -> list[LegacyTableBootstrap]:
    workbook = open_workbook(path)
    sheet = _find_or_create_sheet1(workbook)
    created: list[LegacyTableBootstrap] = []
    try:
        pending_changes = any(
            not all(_find_header_cell(sheet, header) is not None for header in headers)
            for _, headers, _ in _LEGACY_TABLE_SPECS
        )
        if pending_changes:
            backup_mapping(path)
        for table_name, headers, column_range in _LEGACY_TABLE_SPECS:
            if _bootstrap_legacy_table(sheet, table_name=table_name, headers=headers, column_range=column_range):
                created.append(LegacyTableBootstrap(table_name=table_name, headers=headers))
        if created:
            save_workbook(workbook, path)
        return created
    finally:
        workbook.close()


def _backup_name(path: Path, when: datetime | None = None) -> Path:
    when = when or datetime.now()
    backup_dir = backup_directory_for(path)
    backup_dir.mkdir(parents=True, exist_ok=True)
    return backup_dir / f"Mapping_{when.strftime('%Y%m%d_%H%M%S')}{XLSX_SUFFIX}"


def backup_mapping(path: Path, *, when: datetime | None = None) -> Path:
    destination = _backup_name(path, when=when)
    shutil.copy2(path, destination)
    return destination


def _next_append_row(sheet: Worksheet, key_col: int, value_col: int, header_row: int) -> int:
    last = header_row
    for row in range(header_row + 1, sheet.max_row + 1):
        if _is_non_empty(sheet.cell(row=row, column=key_col).value) or _is_non_empty(
            sheet.cell(row=row, column=value_col).value
        ):
            last = row
    return last + 1


def _read_pair_table(sheet: Worksheet, key_cell: tuple[int, int], value_col: int) -> dict[str, object]:
    row, key_col = key_cell
    data: dict[str, object] = {}
    for current in range(row + 1, sheet.max_row + 1):
        key = sheet.cell(row=current, column=key_col).value
        value = sheet.cell(row=current, column=value_col).value
        if not _is_non_empty(key) and not _is_non_empty(value):
            continue
        if not _is_non_empty(key):
            continue
        key_text = str(key).strip()
        if key_text == _ANCHOR_SENTINEL:
            continue
        data[key_text] = value
    return data


def _read_pair_rows(sheet: Worksheet, key_cell: tuple[int, int], value_col: int) -> list[tuple[str, object]]:
    row, key_col = key_cell
    data: list[tuple[str, object]] = []
    for current in range(row + 1, sheet.max_row + 1):
        key = sheet.cell(row=current, column=key_col).value
        value = sheet.cell(row=current, column=value_col).value
        if not _is_non_empty(key) and not _is_non_empty(value):
            continue
        if not _is_non_empty(key):
            continue
        key_text = str(key).strip()
        if key_text == _ANCHOR_SENTINEL:
            continue
        data.append((key_text, value))
    return data


def _normalize_rm_name(value: str) -> str:
    return " ".join(value.replace("\xa0", " ").split())


def _parse_rm_cell(value: object) -> list[str]:
    if value is None:
        return []
    text = _normalize_rm_name(str(value))
    if text == "":
        return []
    parts = re.split(r"[\/&,+;\n]", text)
    names: list[str] = []
    seen: set[str] = set()
    for part in parts:
        name = _normalize_rm_name(part)
        if not name:
            continue
        key = name.casefold()
        if key in seen:
            continue
        seen.add(key)
        names.append(name)
    return names


def _build_contact_rm_mapping(rows: list[tuple[str, object]]) -> dict[str, list[str]]:
    per_contact_row_sets: dict[str, list[list[str]]] = {}
    for contact, raw_rm in rows:
        names = _parse_rm_cell(raw_rm)
        per_contact_row_sets.setdefault(contact, []).append(names)

    result: dict[str, list[str]] = {}
    for contact, row_sets in per_contact_row_sets.items():
        if not row_sets:
            result[contact] = []
            continue
        last_non_blank = next((names for names in reversed(row_sets) if names), None)
        if last_non_blank is None:
            result[contact] = []
            continue
        result[contact] = list(last_non_blank)
    return result


def load_mapping_snapshot(path: Path) -> MappingSnapshot:
    workbook = open_workbook(path)
    sheet = _find_or_create_sheet1(workbook)
    headers = _discover_headers(sheet)

    fx = _read_pair_table(sheet, headers["Currency"], headers["HKD per 1 unit"][1])
    contacts = _read_pair_rows(sheet, headers["Contact"], headers["RM"][1])
    mandates = _read_pair_table(sheet, headers["Counter portfolio"], headers["Mandate"][1])

    workbook.close()
    return MappingSnapshot(
        fx_rates={k.upper(): (None if v is None else float(v)) for k, v in fx.items()},
        contact_to_rms=_build_contact_rm_mapping(contacts),
        portfolio_to_mandate={k: (None if v is None else str(v)) for k, v in mandates.items()},
    )


def append_missing_mapping_values(
    path: Path,
    *,
    currencies: list[str] | None = None,
    contacts: list[str] | None = None,
    contact_rms: dict[str, Sequence[str]] | None = None,
    portfolios: list[str] | None = None,
    portfolio_mandates: dict[str, str | None] | None = None,
    when: datetime | None = None,
) -> dict[str, list[str]]:
    workbook = open_workbook(path)
    sheet = _find_or_create_sheet1(workbook)
    headers = _discover_headers(sheet)

    currencies = currencies or []
    contacts = contacts or []
    contact_rms = contact_rms or {}
    portfolios = portfolios or []
    portfolio_mandates = portfolio_mandates or {}
    added = {"currencies": [], "contacts": [], "portfolios": []}
    fill = PatternFill(fill_type="solid", fgColor=styles.NEEDS_INPUT_FILL)

    existing_fx = {k.upper() for k in _read_pair_table(sheet, headers["Currency"], headers["HKD per 1 unit"][1]).keys()}
    existing_contacts = set(_read_pair_table(sheet, headers["Contact"], headers["RM"][1]).keys())
    existing_portfolios = set(_read_pair_table(sheet, headers["Counter portfolio"], headers["Mandate"][1]).keys())

    for currency in currencies:
        key = currency.strip().upper()
        if not key or key in existing_fx:
            continue
        row = _next_append_row(sheet, headers["Currency"][1], headers["HKD per 1 unit"][1], headers["Currency"][0])
        sheet.cell(row=row, column=headers["Currency"][1], value=key)
        value_cell = sheet.cell(row=row, column=headers["HKD per 1 unit"][1], value=None)
        value_cell.fill = fill
        existing_fx.add(key)
        added["currencies"].append(key)

    for contact in contacts:
        key = contact.strip()
        if not key or key in existing_contacts:
            continue
        row = _next_append_row(sheet, headers["Contact"][1], headers["RM"][1], headers["Contact"][0])
        sheet.cell(row=row, column=headers["Contact"][1], value=key)
        value_cell = sheet.cell(row=row, column=headers["RM"][1], value=None)
        value_cell.fill = fill
        existing_contacts.add(key)
        added["contacts"].append(key)

    for contact, rms in contact_rms.items():
        key = contact.strip()
        if not key or key in existing_contacts:
            continue
        row = _next_append_row(sheet, headers["Contact"][1], headers["RM"][1], headers["Contact"][0])
        sheet.cell(row=row, column=headers["Contact"][1], value=key)
        sheet.cell(row=row, column=headers["RM"][1], value=config.RM_GROUP_SEPARATOR.join(str(rm).strip() for rm in rms if str(rm).strip()))
        existing_contacts.add(key)
        added["contacts"].append(key)

    for portfolio in portfolios:
        key = portfolio.strip()
        if not key or key in existing_portfolios:
            continue
        row = _next_append_row(
            sheet,
            headers["Counter portfolio"][1],
            headers["Mandate"][1],
            headers["Counter portfolio"][0],
        )
        sheet.cell(row=row, column=headers["Counter portfolio"][1], value=key)
        mandate = portfolio_mandates.get(key)
        if mandate is None:
            value_cell = sheet.cell(row=row, column=headers["Mandate"][1], value=None)
            value_cell.fill = fill
        else:
            sheet.cell(row=row, column=headers["Mandate"][1], value=mandate)
        existing_portfolios.add(key)
        added["portfolios"].append(key)

    if path.exists():
        backup_mapping(path, when=when)
    save_workbook(workbook, path)
    workbook.close()
    return added
