from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

import config
from src.headers import FuzzyHeaderMatch, normalize_header, resolve_headers


@dataclass(frozen=True)
class HeaderResolution:
    row_index: int
    columns: dict[str, int]
    fuzzy_matches: tuple[FuzzyHeaderMatch, ...] = ()


def _normalize_sheet_name(name: str) -> str:
    return " ".join(str(name).split()).casefold()


def open_workbook(path: Path, *, read_only: bool = False) -> Workbook:
    return load_workbook(path, read_only=read_only, data_only=False)


def save_workbook(workbook: Workbook, path: Path) -> None:
    workbook.save(path)


def find_sheet(workbook: Workbook, expected_name: str) -> Worksheet:
    expected = _normalize_sheet_name(expected_name)
    for sheet in workbook.worksheets:
        if _normalize_sheet_name(sheet.title) == expected:
            return sheet
    available = ", ".join(workbook.sheetnames)
    raise ValueError(f"Sheet '{expected_name}' not found. Sheets present: {available}")


def _has_anchor_value(sheet: Worksheet, row: int, column: int, anchor_rows: int) -> bool:
    for offset in range(1, anchor_rows + 1):
        probe = sheet.cell(row=row + offset, column=column).value
        if probe is None:
            continue
        if isinstance(probe, str) and probe.strip() == "":
            continue
        return True
    return False


def _candidate_row_values(
    sheet: Worksheet,
    row_index: int,
    max_col: int,
    anchor_rows: int,
) -> list[object]:
    values: list[object] = []
    for col in range(1, max_col + 1):
        value = sheet.cell(row=row_index, column=col).value
        if not isinstance(value, str) or value.strip() == "":
            values.append(None)
            continue
        if _has_anchor_value(sheet, row_index, col, anchor_rows):
            values.append(value)
        else:
            values.append(None)
    return values


def resolve_header_row(
    sheet: Worksheet,
    *,
    required: list[str],
    optional: list[str] | None = None,
    scan_rows: int | None = None,
    scan_cols: int | None = None,
    anchor_rows: int | None = None,
) -> HeaderResolution:
    optional = optional or []
    scan_rows = scan_rows or config.HEADER_SCAN_ROWS
    anchor_rows = anchor_rows or config.HEADER_ANCHOR_ROWS
    scan_cols = scan_cols or max(sheet.max_column, 1)

    best_row: int | None = None
    best_score = -1
    best_values: list[object] | None = None
    known_headers = {normalize_header(name) for name in required + optional}

    for row_index in range(1, min(sheet.max_row, scan_rows) + 1):
        candidate = _candidate_row_values(sheet, row_index, scan_cols, anchor_rows)
        score = 0
        for value in candidate:
            if not isinstance(value, str):
                continue
            if normalize_header(value) in known_headers:
                score += 1
        if score > best_score:
            best_score = score
            best_row = row_index
            best_values = candidate

    if best_row is None or best_values is None:
        raise ValueError("Header row not found in scan window.")

    fuzzy_matches: list[FuzzyHeaderMatch] = []
    columns = resolve_headers(best_values, required=required, optional=optional, fuzzy_matches=fuzzy_matches)
    return HeaderResolution(row_index=best_row, columns=columns, fuzzy_matches=tuple(fuzzy_matches))
