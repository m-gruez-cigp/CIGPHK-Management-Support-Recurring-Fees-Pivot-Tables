from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from os.path import basename
import re
import unicodedata
from typing import Iterable

import config


MIN_YEAR = getattr(config, "MIN_YEAR", 2000)
MAX_YEAR = getattr(config, "MAX_YEAR", 2099)

_SEPARATOR = r"[-_. ]"
_MONTH_TABLE: dict[int, tuple[str, ...]] = {
    1: ("jan", "january", "janv", "janvier"),
    2: ("feb", "february", "fev", "fevr", "fevrier", "fevr", "fevrier"),
    3: ("mar", "march", "mars"),
    4: ("apr", "april", "avr", "avril"),
    5: ("may", "mai"),
    6: ("jun", "june", "juin"),
    7: ("jul", "july", "juil", "juillet"),
    8: ("aug", "august", "aout"),
    9: ("sep", "sept", "september", "septembre"),
    10: ("oct", "october"),
    11: ("nov", "november", "novembre"),
    12: ("dec", "december", "decembre"),
}
_MONTH_LOOKUP: dict[str, int] = {
    alias: month for month, aliases in _MONTH_TABLE.items() for alias in aliases
}
_MONTH_PATTERN = "|".join(sorted(_MONTH_LOOKUP.keys(), key=len, reverse=True))
_MONTH_TOKEN = rf"(?P<month>{_MONTH_PATTERN})"


@dataclass(frozen=True)
class PeriodResult:
    year: int
    month: int
    source: str
    warnings: list[str] = field(default_factory=list)
    filename_period: tuple[int, int] | None = None
    data_period_counts: dict[tuple[int, int], int] = field(default_factory=dict)


@dataclass(frozen=True)
class DroppedDateValue:
    row_ref: str
    raw_value: str
    reason: str
    possible_periods: tuple[tuple[int, int], ...] = ()


def _clean_date_text(token: object) -> str:
    return str(token).replace("\xa0", " ").strip()


def _strip_accents(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value)
    return "".join(ch for ch in normalized if not unicodedata.combining(ch))


def _norm(value: str) -> str:
    return _strip_accents(value).casefold()


def _expand_year(year_token: str) -> int:
    if len(year_token) == 2:
        year = int(year_token)
        return 2000 + year if year <= 79 else 1900 + year
    return int(year_token)


def _valid_year(year: int) -> bool:
    return MIN_YEAR <= year <= MAX_YEAR


def _safe_date(year: int, month: int, day: int) -> date | None:
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _format_period(period: tuple[int, int]) -> str:
    return f"{period[0]:04d}-{period[1]:02d}"


def _list_data_periods(counts: dict[tuple[int, int], int]) -> str:
    ordered = sorted(counts.items())
    return ", ".join(f"{_format_period(period)} ({count} rows)" for period, count in ordered)


def _resolve_day_month(
    year: int,
    first: int,
    second: int,
    token: str,
    data_period: tuple[int, int] | None,
) -> tuple[int, int]:
    candidate_a = _safe_date(year, second, first)
    candidate_b = _safe_date(year, first, second)
    if first > 12 and candidate_a is not None:
        return candidate_a.month, candidate_a.day
    if second > 12 and candidate_b is not None:
        return candidate_b.month, candidate_b.day
    if candidate_a is None and candidate_b is None:
        raise ValueError("non-date")
    if candidate_a is not None and candidate_b is None:
        return candidate_a.month, candidate_a.day
    if candidate_b is not None and candidate_a is None:
        return candidate_b.month, candidate_b.day
    assert candidate_a is not None and candidate_b is not None
    month_a = candidate_a.month
    month_b = candidate_b.month
    if month_a == month_b:
        return month_a, candidate_a.day
    if data_period and data_period[0] == year:
        if data_period[1] == month_a:
            return month_a, candidate_a.day
        if data_period[1] == month_b:
            return month_b, candidate_b.day
    raise ValueError(
        f"Filename date '{token}' is ambiguous (could be {first} {month_a:02d} {year} or {second} {month_b:02d} {year}). "
        "Rename the file using YYYY-MM or YYYY-MM-DD."
    )


def _add_month_period(periods: set[tuple[int, int]], year: int, month: int) -> None:
    if _valid_year(year) and 1 <= month <= 12:
        periods.add((year, month))


def _scan_filename_periods(filename: str, data_period: tuple[int, int] | None) -> set[tuple[int, int]]:
    periods: set[tuple[int, int]] = set()
    text = _norm(filename)
    month_text = re.sub(r"(?<![a-z0-9])\d{1,2}(st|nd|rd|th)(?:[-_. ]+[a-z]+){1,2}(?![a-z0-9])", " ", text)

    for match in re.finditer(rf"(?<![a-z0-9])(\d{{4}}){_SEPARATOR}+(\d{{1,2}}){_SEPARATOR}+(\d{{1,2}})(?![a-z0-9])", text):
        year = int(match.group(1))
        month = int(match.group(2))
        day = int(match.group(3))
        if _safe_date(year, month, day) and _valid_year(year):
            periods.add((year, month))

    for match in re.finditer(r"(?<!\d)(\d{8})(?!\d)", text):
        token = match.group(1)
        year = int(token[:4])
        if _valid_year(year):
            month = int(token[4:6])
            day = int(token[6:8])
            if _safe_date(year, month, day):
                periods.add((year, month))
                continue
        year_tail = int(token[4:8])
        if not _valid_year(year_tail):
            continue
        first = int(token[:2])
        second = int(token[2:4])
        try:
            month, _day = _resolve_day_month(year_tail, first, second, token, data_period)
        except ValueError as exc:
            if "ambiguous" in str(exc):
                raise
            continue
        periods.add((year_tail, month))

    for match in re.finditer(rf"(?<![a-z0-9])(\d{{1,2}}){_SEPARATOR}+(\d{{1,2}}){_SEPARATOR}+(\d{{4}}|\d{{2}})(?![a-z0-9])", text):
        token = match.group(0)
        first = int(match.group(1))
        second = int(match.group(2))
        year = _expand_year(match.group(3))
        if not _valid_year(year):
            continue
        try:
            month, _day = _resolve_day_month(year, first, second, token, data_period)
        except ValueError as exc:
            if "ambiguous" in str(exc):
                raise
            continue
        periods.add((year, month))

    for match in re.finditer(rf"(?<![a-z0-9])(\d{{4}}){_SEPARATOR}+(\d{{1,2}})(?![a-z0-9])", text):
        year = int(match.group(1))
        month = int(match.group(2))
        _add_month_period(periods, year, month)

    for match in re.finditer(rf"(?<![a-z0-9])(\d{{1,2}}){_SEPARATOR}+(\d{{4}})(?![a-z0-9])", text):
        month = int(match.group(1))
        year = int(match.group(2))
        _add_month_period(periods, year, month)

    for match in re.finditer(r"(?<!\d)(\d{6})(?!\d)", text):
        token = match.group(1)
        year_head = int(token[:4])
        month_head = int(token[4:6])
        if _valid_year(year_head) and 1 <= month_head <= 12:
            periods.add((year_head, month_head))
            continue
        month_tail = int(token[:2])
        year_tail = int(token[2:6])
        if _valid_year(year_tail) and 1 <= month_tail <= 12:
            periods.add((year_tail, month_tail))

    for match in re.finditer(rf"(?<![a-z]){_MONTH_TOKEN}(?:{_SEPARATOR}*)(\d{{4}}|\d{{2}})(?![a-z0-9])", month_text):
        year_token = match.group(2)
        if len(year_token) == 2 and re.search(
            rf"\d{{4}}(?:{_SEPARATOR}*)$",
            month_text[: match.start()],
        ):
            continue
        month = _MONTH_LOOKUP[match.group("month")]
        year = _expand_year(year_token)
        _add_month_period(periods, year, month)

    for match in re.finditer(rf"(?<![a-z0-9])(\d{{4}}|\d{{2}})(?:{_SEPARATOR}*){_MONTH_TOKEN}(?![a-z0-9])", month_text):
        year_token = match.group(1)
        if len(year_token) == 2 and re.match(rf"(?:{_SEPARATOR}*)\d{{4}}", month_text[match.end() :]):
            continue
        year = _expand_year(year_token)
        month = _MONTH_LOOKUP[match.group("month")]
        _add_month_period(periods, year, month)

    for match in re.finditer(
        rf"(?<![a-z0-9])(\d{{1,2}})(?:{_SEPARATOR}*){_MONTH_TOKEN}(?:{_SEPARATOR}*)(\d{{4}}|\d{{2}})(?![a-z0-9])",
        month_text,
    ):
        day = int(match.group(1))
        month = _MONTH_LOOKUP[match.group("month")]
        year = _expand_year(match.group(3))
        if _safe_date(year, month, day) and _valid_year(year):
            periods.add((year, month))

    for match in re.finditer(
        rf"(?<![a-z0-9])(\d{{4}}|\d{{2}})(?:{_SEPARATOR}*){_MONTH_TOKEN}(?:{_SEPARATOR}*)(\d{{1,2}})(?![a-z0-9])",
        month_text,
    ):
        year = _expand_year(match.group(1))
        month = _MONTH_LOOKUP[match.group("month")]
        day = int(match.group(3))
        if _safe_date(year, month, day) and _valid_year(year):
            periods.add((year, month))

    return periods


def parse_date_token(token: str) -> date:
    raw = _clean_date_text(token)
    if not raw:
        raise ValueError("Empty date token")
    text = _norm(raw)
    periods = _scan_filename_periods(text, data_period=None)
    if not periods:
        raise ValueError(f"Unparseable date token: {token}")
    if len(periods) > 1:
        values = ", ".join(_format_period(period) for period in sorted(periods))
        raise ValueError(f"Ambiguous date token: {token} ({values})")
    year, month = sorted(periods)[0]
    return date(year, month, 1)


def _collect_data_periods(
    transaction_dates: Iterable[object],
) -> tuple[dict[tuple[int, int], int], list[DroppedDateValue]]:
    counts: dict[tuple[int, int], int] = {}
    dropped: list[DroppedDateValue] = []
    for index, value in enumerate(transaction_dates, start=1):
        row_ref = f"row {index}"
        cell_value = value
        if isinstance(value, tuple) and len(value) == 2:
            row_ref = str(value[0])
            cell_value = value[1]

        value = cell_value
        if value is None or (isinstance(value, str) and value.strip() == ""):
            continue
        parsed: date
        if isinstance(value, datetime):
            parsed = value.date()
        elif isinstance(value, date):
            parsed = value
        else:
            raw_text = _clean_date_text(value)
            if not raw_text:
                continue
            try:
                parsed = parse_date_token(raw_text)
            except ValueError as exc:
                try:
                    token_periods = _scan_filename_periods(_norm(raw_text), data_period=None)
                except ValueError as scan_exc:
                    dropped.append(DroppedDateValue(row_ref=row_ref, raw_value=raw_text, reason=str(scan_exc)))
                    continue
                if len(token_periods) > 1:
                    dropped.append(
                        DroppedDateValue(
                            row_ref=row_ref,
                            raw_value=raw_text,
                            reason="ambiguous",
                            possible_periods=tuple(sorted(token_periods)),
                        )
                    )
                else:
                    dropped.append(DroppedDateValue(row_ref=row_ref, raw_value=raw_text, reason=str(exc)))
                continue
        key = (parsed.year, parsed.month)
        counts[key] = counts.get(key, 0) + 1
    return counts, dropped


def _dropped_dates_are_suspicious(
    data_period_counts: dict[tuple[int, int], int],
    dropped: list[DroppedDateValue],
) -> bool:
    if not dropped:
        return False
    if not data_period_counts:
        return True
    if len(data_period_counts) != 1:
        return False
    dominant_period = next(iter(data_period_counts.keys()))
    for item in dropped:
        if not item.possible_periods:
            return True
        if any(period != dominant_period for period in item.possible_periods):
            return True
    return False


def resolve_period(input_filename: str, transaction_dates: list) -> PeriodResult:
    data_period_counts, dropped_dates = _collect_data_periods(transaction_dates)
    data_period = None
    if len(data_period_counts) == 1:
        data_period = next(iter(data_period_counts.keys()))

    filename_base = basename(input_filename)
    filename_periods = _scan_filename_periods(filename_base, data_period)
    if len(filename_periods) > 1:
        raise ValueError(f"Filename contains multiple periods: {', '.join(sorted(_format_period(p) for p in filename_periods))}")
    filename_period = next(iter(filename_periods)) if filename_periods else None

    if dropped_dates and _dropped_dates_are_suspicious(data_period_counts, dropped_dates):
        refs = [item.row_ref for item in dropped_dates]
        shown = ", ".join(refs[: config.RECON_MAX_ROWS_LISTED])
        raise ValueError(
            "Dropped Transaction date text values changed period certainty. "
            f"Dropped {len(dropped_dates)} value(s): {shown}."
        )

    if not data_period_counts:
        raise ValueError("Transaction date column is empty or unparseable.")

    if filename_period and len(data_period_counts) > 1:
        raise ValueError(
            "Transaction date column contains multiple months: " + _list_data_periods(data_period_counts)
        )
    if filename_period and data_period and filename_period != data_period:
        raise ValueError(
            f"Filename says {_format_period(filename_period)} but Transaction date column contains only {_format_period(data_period)}. "
            "Check you dropped the right file."
        )
    if not filename_period and len(data_period_counts) > 1:
        raise ValueError(
            "Filename period not found and Transaction date column contains multiple months: "
            + _list_data_periods(data_period_counts)
        )

    assert data_period is not None
    warnings: list[str] = []
    source = "both"
    if dropped_dates:
        refs = [item.row_ref for item in dropped_dates]
        shown = ", ".join(refs[: config.RECON_MAX_ROWS_LISTED])
        warnings.append(
            f"Dropped {len(dropped_dates)} unparseable/ambiguous Transaction date value(s): {shown}."
        )
    if not filename_period:
        source = "data"
        warnings.append("Filename carried no recognised period; using Transaction date period.")
    elif filename_period == data_period:
        source = "both"
    else:
        source = "filename"
    return PeriodResult(
        year=data_period[0],
        month=data_period[1],
        source=source,
        warnings=warnings,
        filename_period=filename_period,
        data_period_counts=dict(data_period_counts),
    )
