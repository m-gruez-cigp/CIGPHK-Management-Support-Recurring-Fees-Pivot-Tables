from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from typing import Mapping, Sequence

from src.enrich import EnrichedRow
from src.splits import normalize_key, split_group_label, split_percentages_by_portfolio

UNASSIGNED_LABEL = "UNASSIGNED"
_MANDATE_ORDER = ("Advisory", "Discretionary", "Execution Only")
_SEBASTIEN_LAST_LABEL = "Sebastien Waefler (Sebastien W.)"


@dataclass(frozen=True)
class PivotFeeRow:
    fee_type: str
    value_b: float | None
    value_c: float | None
    memo: bool = False


@dataclass(frozen=True)
class PivotSection:
    label: str
    members: tuple[str, ...]
    is_joint: bool
    total_b: float
    total_c: float
    fee_rows: tuple[PivotFeeRow, ...]


@dataclass(frozen=True)
class PivotMandateSection:
    label: str
    total_b: float
    total_c: float
    rm_sections: tuple[PivotSection, ...]


@dataclass(frozen=True)
class PivotReport:
    sections: tuple[PivotSection, ...]
    grand_total_b: float
    grand_total_c: float
    fee_types: tuple[str, ...]
    withdrawal_rows_excluded: int
    mandate_sections: tuple[PivotMandateSection, ...]
    mandate_grand_total_b: float
    mandate_grand_total_c: float
    mandate_vs_rm_grand_total_delta: float


def _normalize_text(value: object) -> str:
    return " ".join(str(value).replace("\xa0", " ").split())


def _display_name(value: object) -> str:
    if value is None:
        return ""
    return _normalize_text(value)


def _is_withdrawal_transaction_type(value: object) -> bool:
    return _normalize_text(value).casefold() == "withdrawal"


def _fee_type_sort_key(label: str) -> tuple[str, str]:
    normalized = _normalize_text(label)
    return (normalized.casefold(), normalized)


def _section_sort_key(label: str, members: Sequence[str]) -> tuple[int, int, int, str]:
    normalized = _normalize_text(label)
    is_special = 1 if any(_normalize_text(member).casefold() == _SEBASTIEN_LAST_LABEL.casefold() for member in members) else 0
    return (is_special, normalized.casefold(), "", "")


def _group_members(label: str) -> tuple[str, ...]:
    return split_group_label(label)


def _build_split_index(rows: Sequence[object] | None) -> dict[str, dict[str, float]]:
    if rows is None:
        return {}
    return split_percentages_by_portfolio(rows)


def _mandate_label(value: object) -> str:
    text = _display_name(value)
    if text == "":
        return UNASSIGNED_LABEL
    canonical = {label.casefold(): label for label in _MANDATE_ORDER}
    return canonical.get(text.casefold(), text)


def _allocated_amounts_for_row(
    amount: float,
    *,
    members: tuple[str, ...],
    portfolio: str,
    split_index: Mapping[str, Mapping[str, float]],
) -> dict[str, float]:
    if len(members) == 1:
        return {members[0]: amount}
    portfolio_splits = split_index.get(normalize_key(portfolio))
    if portfolio_splits is None:
        raise ValueError(f"Missing split percentages for portfolio '{portfolio}'.")
    allocated: dict[str, float] = {}
    for member in members:
        split_pct = portfolio_splits.get(normalize_key(member))
        if split_pct is None:
            raise ValueError(
                f"Missing split percentage for portfolio '{portfolio}' and RM '{member}'."
            )
        allocated[member] = amount * (split_pct / 100.0)
    return allocated


def build_pivot_report(rows: Sequence[EnrichedRow], split_rows: Sequence[object] | None = None) -> PivotReport:
    split_index = _build_split_index(split_rows)
    row_totals_b: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
    row_totals_c: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
    mandate_totals_b: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
    mandate_row_totals_b: dict[str, dict[str, dict[str, float]]] = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    mandate_row_totals_c: dict[str, dict[str, dict[str, float]]] = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    mandate_section_members: dict[str, tuple[str, ...]] = {}
    section_members: dict[str, tuple[str, ...]] = {}
    fee_display: dict[str, str] = {}
    fee_types_seen: set[str] = set()
    solo_members: set[str] = set()
    joint_labels: set[str] = set()
    grand_total_b = 0.0
    mandate_grand_total_b = 0.0
    mandate_grand_total_c = 0.0
    withdrawal_rows_excluded = 0

    for row in rows:
        amount = row.hkd_equivalent
        if amount is None or amount == 0:
            continue
        fee_type = _display_name(row.raw.get("Transaction type")) or UNASSIGNED_LABEL
        if _is_withdrawal_transaction_type(fee_type):
            withdrawal_rows_excluded += 1
            continue
        group_label = _display_name(row.rm) or UNASSIGNED_LABEL
        members = _group_members(group_label) if group_label != UNASSIGNED_LABEL else (UNASSIGNED_LABEL,)
        section_members[group_label] = members
        fee_key = normalize_key(fee_type)
        fee_types_seen.add(fee_key)
        fee_display.setdefault(fee_key, fee_type)
        grand_total_b += amount
        row_totals_b[group_label][fee_key] += amount
        mandate_label = _mandate_label(row.mandate)
        mandate_totals_b[mandate_label][fee_key] += amount
        mandate_grand_total_b += amount
        mandate_section_members[group_label] = members
        portfolio = _display_name(row.raw.get("Counter portfolio"))
        allocated_by_member = _allocated_amounts_for_row(
            amount,
            members=members,
            portfolio=portfolio,
            split_index=split_index,
        )
        if len(members) == 1:
            mandate_row_totals_b[mandate_label][group_label][fee_key] += amount
            mandate_row_totals_c[mandate_label][group_label][fee_key] += amount
        else:
            mandate_row_totals_b[mandate_label][group_label][fee_key] += amount
            for member, allocated in allocated_by_member.items():
                mandate_row_totals_c[mandate_label][member][fee_key] += allocated
        if len(members) == 1:
            solo_members.add(members[0])
            row_totals_c[group_label][fee_key] += amount
            continue

        joint_labels.add(group_label)
        for member, allocated in allocated_by_member.items():
            row_totals_c[member][fee_key] += allocated

    all_members = set(solo_members)
    for label, members in section_members.items():
        all_members.update(members)

    section_labels = set(all_members - joint_labels)
    section_labels.update(joint_labels)
    ordered_sections = tuple(
        sorted(
            section_labels,
            key=lambda label: _section_sort_key(label, section_members.get(label, (label,))),
        )
    )
    ordered_fee_types = tuple(sorted((fee_display[fee] for fee in fee_types_seen), key=_fee_type_sort_key))
    assert set(ordered_fee_types) == set(fee_display[k] for k in fee_types_seen)
    fee_keys_in_order = tuple(normalize_key(fee) for fee in ordered_fee_types)

    sections: list[PivotSection] = []
    grand_total_c = 0.0
    for label in ordered_sections:
        members = section_members.get(label, (label,))
        is_joint = len(members) > 1
        fee_rows: list[PivotFeeRow] = []
        total_b = 0.0
        total_c = 0.0
        for fee_key in fee_keys_in_order:
            value_b = row_totals_b[label].get(fee_key)
            value_c = row_totals_c[label].get(fee_key)
            if is_joint:
                value_c = value_b
            if value_b is None and value_c is None:
                continue
            if value_b is not None:
                total_b += value_b
            if value_c is not None:
                total_c += value_c
            fee_rows.append(
                PivotFeeRow(
                    fee_type=fee_display[fee_key],
                    value_b=None if value_b is None else value_b,
                    value_c=None if value_c is None else value_c,
                    memo=is_joint,
                )
            )
        sections.append(
            PivotSection(
                label=label,
                members=members,
                is_joint=is_joint,
                total_b=total_b,
                total_c=total_c,
                fee_rows=tuple(fee_rows),
            )
        )
        if not is_joint:
            grand_total_c += total_c

    mandate_labels_present = set(mandate_totals_b.keys())
    mandate_sections_ordered: list[str] = []
    for label in _MANDATE_ORDER:
        if label in mandate_labels_present:
            mandate_sections_ordered.append(label)
    for label in sorted(mandate_labels_present, key=str.casefold):
        if label in _MANDATE_ORDER or label == UNASSIGNED_LABEL:
            continue
        mandate_sections_ordered.append(label)
    if UNASSIGNED_LABEL in mandate_labels_present:
        mandate_sections_ordered.append(UNASSIGNED_LABEL)

    mandate_sections: list[PivotMandateSection] = []
    for label in mandate_sections_ordered:
        section_total_b = sum(mandate_totals_b[label].get(fee_key, 0.0) for fee_key in fee_keys_in_order)
        rm_sections: list[PivotSection] = []
        rm_labels = set(mandate_row_totals_b[label]) | set(mandate_row_totals_c[label])
        for rm_label in sorted(
            rm_labels,
            key=lambda item: _section_sort_key(item, mandate_section_members.get(item, (item,))),
        ):
            members = mandate_section_members.get(rm_label, (rm_label,))
            is_joint = len(members) > 1
            rm_b_map = mandate_row_totals_b[label].get(rm_label, {})
            rm_c_map = mandate_row_totals_c[label].get(rm_label, {})
            if not rm_b_map and not rm_c_map:
                continue
            fee_rows: list[PivotFeeRow] = []
            total_b = 0.0
            total_c = 0.0
            for fee_key in fee_keys_in_order:
                value_b = rm_b_map.get(fee_key)
                value_c = rm_c_map.get(fee_key)
                if is_joint:
                    value_c = value_b
                if value_b is None and value_c is None:
                    continue
                if value_b is not None:
                    total_b += value_b
                if value_c is not None:
                    total_c += value_c
                fee_rows.append(
                    PivotFeeRow(
                        fee_type=fee_display[fee_key],
                        value_b=None if value_b is None else value_b,
                        value_c=None if value_c is None else value_c,
                        memo=is_joint,
                    )
                )
            rm_sections.append(
                PivotSection(
                    label=rm_label,
                    members=members,
                    is_joint=is_joint,
                    total_b=total_b,
                    total_c=total_c,
                    fee_rows=tuple(fee_rows),
                )
            )
        mandate_sections.append(
            PivotMandateSection(
                label=label,
                total_b=section_total_b,
                total_c=section_total_b,
                rm_sections=tuple(rm_sections),
            )
        )
    mandate_grand_total_c = mandate_grand_total_b

    return PivotReport(
        sections=tuple(sections),
        grand_total_b=grand_total_b,
        grand_total_c=grand_total_c,
        fee_types=ordered_fee_types,
        withdrawal_rows_excluded=withdrawal_rows_excluded,
        mandate_sections=tuple(mandate_sections),
        mandate_grand_total_b=mandate_grand_total_b,
        mandate_grand_total_c=mandate_grand_total_c,
        mandate_vs_rm_grand_total_delta=mandate_grand_total_c - grand_total_c,
    )
