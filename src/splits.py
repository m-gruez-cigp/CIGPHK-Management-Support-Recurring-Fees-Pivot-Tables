from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
import re
from typing import Mapping, Sequence

import config

_RM_LABEL_PRIORITY: dict[str, int] = {
    "nicolas staerkle (nicolas st.)": 0,
    "xuan-lam nguyen tang (xuan-lam nt)": 1,
    "philippe herminjard (philippe herminjard)": 2,
}


@dataclass(frozen=True)
class JointPortfolio:
    counter_portfolio: str
    contact: str
    rms: tuple[str, ...]


@dataclass(frozen=True)
class SplitRow:
    counter_portfolio: str
    contact: str
    rm: str
    split_pct: float
    status: str


def _normalize_text(value: object) -> str:
    return " ".join(str(value).replace("\xa0", " ").split())


def normalize_rm_name(value: str) -> str:
    return _normalize_text(value)


def normalize_key(value: object) -> str:
    return _normalize_text(value).casefold()


def _rm_sort_key(name: str) -> tuple[int, int, str]:
    priority = _RM_LABEL_PRIORITY.get(name.casefold(), 10_000)
    return (priority, 0 if priority < 10_000 else 1, name.casefold())


def _canonical_names(names: Sequence[str]) -> tuple[str, ...]:
    ordered: list[str] = []
    seen: set[str] = set()
    for name in sorted((normalize_rm_name(name) for name in names), key=_rm_sort_key):
        key = name.casefold()
        if not name or key in seen:
            continue
        seen.add(key)
        ordered.append(name)
    return tuple(ordered)


def canonical_group_label(names: Sequence[str]) -> str:
    return config.RM_GROUP_SEPARATOR.join(_canonical_names(names))


def split_group_label(label: str) -> tuple[str, ...]:
    text = normalize_rm_name(label)
    if text == "":
        return ()
    if config.RM_GROUP_SEPARATOR in text:
        parts = [normalize_rm_name(part) for part in text.split(config.RM_GROUP_SEPARATOR)]
    else:
        parts = [normalize_rm_name(part) for part in re.split(r"[\/&,+;\n]", text)]
    return _canonical_names(parts)


def build_split_rows(
    portfolios: Sequence[JointPortfolio],
    existing_rows: Sequence[SplitRow] = (),
) -> tuple[list[SplitRow], tuple[str, ...]]:
    existing_by_pair: dict[tuple[str, str], SplitRow] = {
        (normalize_key(row.counter_portfolio), normalize_key(row.rm)): row for row in existing_rows
    }
    seen_pairs: set[tuple[str, str]] = set()
    rows: list[SplitRow] = []
    ignored_singletons: list[str] = []

    for portfolio in portfolios:
        members = _canonical_names(portfolio.rms)
        if len(members) <= 1:
            ignored_singletons.append(portfolio.counter_portfolio)
            continue
        default_split = 100.0 / len(members)
        for member in members:
            pair = (normalize_key(portfolio.counter_portfolio), normalize_key(member))
            seen_pairs.add(pair)
            existing = existing_by_pair.get(pair)
            split_pct = default_split if existing is None else float(existing.split_pct)
            rows.append(
                SplitRow(
                    counter_portfolio=portfolio.counter_portfolio,
                    contact=portfolio.contact,
                    rm=member,
                    split_pct=split_pct,
                    status="Active",
                )
            )

    for row in existing_rows:
        pair = (normalize_key(row.counter_portfolio), normalize_key(row.rm))
        if pair in seen_pairs:
            continue
        rows.append(
            SplitRow(
                counter_portfolio=row.counter_portfolio,
                contact=row.contact,
                rm=row.rm,
                split_pct=float(row.split_pct),
                status="Obsolete",
            )
        )

    return rows, tuple(ignored_singletons)


def validate_split_rows(rows: Sequence[SplitRow]) -> None:
    errors: list[str] = []
    active_totals: dict[str, float] = defaultdict(float)
    active_pairs: set[tuple[str, str]] = set()

    for row in rows:
        if row.status.casefold() != "active":
            continue
        pair = (normalize_key(row.counter_portfolio), normalize_key(row.rm))
        if pair in active_pairs:
            errors.append(
                f"Duplicate split row for portfolio '{row.counter_portfolio}' and RM '{row.rm}'."
            )
            continue
        active_pairs.add(pair)

        value = row.split_pct
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            errors.append(
                f"Split % for portfolio '{row.counter_portfolio}' / RM '{row.rm}' must be numeric."
            )
            continue
        if value < 0 or value > 100:
            errors.append(
                f"Split % for portfolio '{row.counter_portfolio}' / RM '{row.rm}' must be between 0 and 100."
            )
            continue
        active_totals[normalize_key(row.counter_portfolio)] += float(value)

    if errors:
        raise ValueError(" ".join(errors))


def split_percentages_by_portfolio(rows: Sequence[SplitRow]) -> dict[str, dict[str, float]]:
    validate_split_rows(rows)
    split_index: dict[str, dict[str, float]] = {}
    for row in rows:
        if row.status.casefold() != "active":
            continue
        portfolio_key = normalize_key(row.counter_portfolio)
        rm_key = normalize_key(row.rm)
        split_index.setdefault(portfolio_key, {})
        if rm_key in split_index[portfolio_key]:
            raise ValueError(
                f"Duplicate split row for portfolio '{row.counter_portfolio}' and RM '{row.rm}'."
            )
        split_index[portfolio_key][rm_key] = float(row.split_pct)
    return split_index


def active_split_totals(rows: Sequence[SplitRow]) -> dict[str, tuple[str, float]]:
    totals: dict[str, tuple[str, float]] = {}
    for row in rows:
        if row.status.casefold() != "active":
            continue
        key = normalize_key(row.counter_portfolio)
        portfolio, current = totals.get(key, (row.counter_portfolio, 0.0))
        totals[key] = (portfolio, current + float(row.split_pct))
    return totals
