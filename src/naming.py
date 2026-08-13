from __future__ import annotations

from pathlib import Path
import re

import config

XLSX_SUFFIX = ".xlsx"
MAPPING_WORKBOOK_NAME = "Mapping" + XLSX_SUFFIX
ISSUES_WORKBOOK_PREFIX = "Issues_"
MANUAL_INPUT_LOG_PREFIX = "Manual_Input_"
_INVALID_FILENAME_CHARS_RE = re.compile(r'[\\/:*?"<>|]')
BACKUP_FOLDER_NAME = "04_Backup"
_GOVERNED_FOLDERS = {"01_Input", "02_Reference", "03_Output"}


def _sanitize_component(value: str) -> str:
    return _INVALID_FILENAME_CHARS_RE.sub("_", value)


def output_workbook_name(period: object) -> str:
    year = int(getattr(period, "year"))
    month = int(getattr(period, "month"))
    raw_name = config.OUTPUT_NAME_TEMPLATE.format(yyyy=f"{year:04d}", mm=f"{month:02d}")
    return _sanitize_component(raw_name)


def issues_workbook_path(output_dir: Path, timestamp: str) -> Path:
    return output_dir / f"{ISSUES_WORKBOOK_PREFIX}{timestamp}{XLSX_SUFFIX}"


def manual_input_log_path(output_dir: Path, timestamp: str) -> Path:
    return output_dir / f"{MANUAL_INPUT_LOG_PREFIX}{timestamp}.txt"


def backup_directory_for(path: Path) -> Path:
    parent = path.parent
    if parent.name in _GOVERNED_FOLDERS:
        return parent.parent / BACKUP_FOLDER_NAME
    return parent / BACKUP_FOLDER_NAME
