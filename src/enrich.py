from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Mapping, Sequence

import config
from src.counterparty import ParsedCP, parse_counter_portfolio
from src.numbers import parse_amount
from src.splits import canonical_group_label


@dataclass(frozen=True)
class ReviewRow:
    row_number: int
    counter_portfolio: str | None
    currency: str | None
    cashflow: float | None
    fx: float | None
    computed_hkd_equivalent: float | None
    export_hkd_equivalent: float | None
    delta: float


@dataclass(frozen=True)
class EnrichedRow:
    row_number: int
    raw: dict[str, object]
    parsed_counter_portfolio: ParsedCP | None
    fx: float | None
    fx_source: str | None = None
    cashflow: float | None = None
    local_amount: float | None = None
    export_fx: float | None = None
    export_hkd_equivalent: float | None = None
    trade_amount_pf: float | None = None
    hkd_equivalent: float | None = None
    rm: str | None = None
    mandate: str | None = None
    dropped_headers: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()
    errors: tuple[str, ...] = ()
    review_flag: ReviewRow | None = None
    review_reasons: tuple[str, ...] = ()


def strip_preexisting_enrichment_headers(headers: Sequence[str]) -> tuple[list[str], list[str]]:
    kept: list[str] = []
    dropped: list[str] = []
    for header in headers:
        text = str(header).replace("\xa0", " ").strip()
        if text in config.PREEXISTING_ENRICHMENT_HEADERS:
            dropped.append(text)
            continue
        kept.append(text)
    return kept, dropped


def _lookup_key(value: object) -> str:
    return " ".join(str(value).replace("\xa0", " ").split()).casefold()


def _normalize_name(value: str) -> str:
    return " ".join(value.replace("\xa0", " ").split())


def _parse_amount_cell(row: Mapping[str, object], key: str, row_number: int, errors: list[str]) -> float | None:
    value = row.get(key)
    if value is None or (isinstance(value, str) and value.replace("\xa0", " ").strip() == ""):
        return None
    try:
        return parse_amount(value, cell_ref=f"row {row_number} / {key}")
    except ValueError as exc:
        errors.append(str(exc))
        return None


def _lookup_mapping(mapping: Mapping[str, object], value: object) -> object | None:
    return mapping.get(_lookup_key(value))


def _short_contact_code(value: str) -> str:
    match = re.match(r"^(.*\D)(\d+)$", value)
    if match is None:
        return value
    return match.group(1)


def _lookup_contact_rms(mapping: Mapping[str, object], contact: str) -> object | None:
    direct = mapping.get(_lookup_key(contact))
    if direct is not None:
        return direct
    short = _short_contact_code(contact)
    if short == contact:
        return None
    return mapping.get(_lookup_key(short))


_ISO_CURRENCY_TOKEN = re.compile(r"(?<![A-Za-z])([A-Za-z]{3})(?![A-Za-z])")


def resolve_row_currency(row: Mapping[str, object]) -> tuple[object | None, str | None]:
    currency = row.get("Currency (price)")
    if currency is not None and str(currency).replace("\xa0", " ").strip() != "":
        return currency, "Currency (price)"
    account = row.get("Account")
    if account is None:
        return None, None
    match = _ISO_CURRENCY_TOKEN.search(str(account).replace("\xa0", " ").strip())
    if match is None:
        return None, None
    return match.group(1).upper(), "Account"


_MANDATE_CODES = frozenset({"EX", "AD", "DI"})
_PARENTHETICAL_CONTENT_RE = re.compile(r"\([^()]*\)")


def _reconstruct_counter_portfolio(value: object, *, delimiter: str) -> str | None:
    if value is None:
        return None
    for segment in str(value).replace("\xa0", " ").split(","):
        without_parentheticals = _PARENTHETICAL_CONTENT_RE.sub("", segment).strip()
        if without_parentheticals.casefold() == "feecalculation-manual":
            continue
        tokens = (
            [token.strip() for token in without_parentheticals.split(delimiter) if token.strip()]
            if delimiter == "-"
            else without_parentheticals.split()
        )
        for index, token in enumerate(tokens):
            mandate_code = token.upper()
            if mandate_code in _MANDATE_CODES and index > 0:
                return f"{tokens[index - 1]} ({mandate_code})"
    return None


def resolve_counter_portfolio(row: Mapping[str, object]) -> tuple[str | None, str | None]:
    raw_value = row.get("Counter portfolio")
    if raw_value is not None:
        direct = str(raw_value).replace("\xa0", " ").strip()
        if direct:
            return direct, "Counter portfolio"
    from_tags = _reconstruct_counter_portfolio(row.get("Tags"), delimiter=" ")
    if from_tags is not None:
        return from_tags, "Tags"
    from_portfolio_name = _reconstruct_counter_portfolio(row.get("Portfolio name"), delimiter="-")
    if from_portfolio_name is not None:
        return from_portfolio_name, "Portfolio name"
    return None, None


def is_reversal_description(value: object) -> bool:
    return "reversal" in str(value or "").casefold()


def build_enriched_row(
    row_number: int,
    row: Mapping[str, object],
    mapping: Mapping[str, object],
    *,
    amount_source: str | None = None,
    known_contacts: set[str] | None = None,
) -> EnrichedRow:
    errors: list[str] = []
    warnings: list[str] = []

    raw_counter_portfolio = row.get("Counter portfolio")
    resolved_counter_portfolio, _counter_portfolio_source = resolve_counter_portfolio(row)
    parsed_counter_portfolio: ParsedCP | None = None
    counter_portfolio_text = resolved_counter_portfolio or ""
    if counter_portfolio_text:
        try:
            parsed_counter_portfolio = parse_counter_portfolio(
                counter_portfolio_text,
                known_contacts=known_contacts or set(),
            )
        except ValueError as exc:
            errors.append(str(exc))

    cashflow = _parse_amount_cell(row, "Cashflow", row_number, errors)
    export_fx = _parse_amount_cell(row, "FX", row_number, errors)
    export_hkd_equivalent = _parse_amount_cell(row, "HKD Equivalent", row_number, errors)
    trade_amount_pf = _parse_amount_cell(row, "Trade Amount (PF)", row_number, errors)
    trade_amount = _parse_amount_cell(row, "Trade Amount", row_number, errors)
    amount = _parse_amount_cell(row, "Amount", row_number, errors)
    unit_price = _parse_amount_cell(row, "Unit price", row_number, errors)

    fx: float | None = None
    fx_source: str | None = None
    currency, currency_source = resolve_row_currency(row)
    if currency is not None and str(currency).replace("\xa0", " ").strip() != "":
        currency_key = _lookup_key(currency)
        if currency_key == config.BASE_CURRENCY.casefold():
            fx = 1.0
            fx_source = "mapping"
        else:
            value = _lookup_mapping(mapping["fx_rates"], currency)
            if value is not None:
                try:
                    fx = float(value)
                    fx_source = "mapping"
                except (TypeError, ValueError):
                    fx = None

    local_amount: float | None = trade_amount
    if local_amount is None and amount is not None and unit_price is not None:
        local_amount = amount * unit_price
        warnings.append("Used Amount × Unit price fallback.")

    hkd_equivalent: float | None = None
    if local_amount is not None and fx is not None:
        hkd_equivalent = local_amount * fx
        if is_reversal_description(row.get("Description")):
            hkd_equivalent = -abs(hkd_equivalent)

    review_flag: ReviewRow | None = None
    review_reasons: list[str] = []
    if export_hkd_equivalent is not None and hkd_equivalent is not None:
        delta = hkd_equivalent - export_hkd_equivalent
        limit = max(config.RECON_ABS_TOL, config.RECON_REL_TOL * abs(export_hkd_equivalent))
        if abs(delta) > limit:
            review_flag = ReviewRow(
                row_number=row_number,
                counter_portfolio=None if raw_counter_portfolio is None else str(raw_counter_portfolio),
                currency=None if currency is None else str(currency),
                cashflow=local_amount,
                fx=fx,
                computed_hkd_equivalent=hkd_equivalent,
                export_hkd_equivalent=export_hkd_equivalent,
                delta=delta,
            )
            review_reasons.append("HKD Equivalent")

    rm: str | None = None
    mandate: str | None = None
    existing_rm = row.get("RM")
    if parsed_counter_portfolio is not None and existing_rm is not None and str(existing_rm).replace("\xa0", " ").strip() != "":
        rm = str(existing_rm).replace("\xa0", " ").strip()
    if parsed_counter_portfolio is not None:
        contact = parsed_counter_portfolio.contact
        if contact is not None:
            contact_rms = _lookup_contact_rms(mapping["contact_to_rms"], contact)
            if contact_rms:
                rm = canonical_group_label(contact_rms)
            elif rm is None:
                review_reasons.append("RM")
        elif rm is None:
            review_reasons.append("RM")
        existing_mandate = row.get("Mandate")
        if existing_mandate is not None and str(existing_mandate).replace("\xa0", " ").strip() != "":
            mandate = str(existing_mandate).replace("\xa0", " ").strip()
        else:
            mandate = _lookup_mapping(mapping["portfolio_to_mandate"], counter_portfolio_text)
            if mandate is not None:
                mandate = str(mandate)
            else:
                review_reasons.append("Mandate")
    elif counter_portfolio_text:
        if rm is None:
            review_reasons.extend(["RM", "Mandate"])
    if fx is None:
        review_reasons.append("FX")
    if (
        (resolved_counter_portfolio is None)
        or ("Transaction date" in row and str(row.get("Transaction date") or "").replace("\xa0", " ").strip() == "")
        or ("Transaction type" in row and str(row.get("Transaction type") or "").replace("\xa0", " ").strip() == "")
        or (("Currency (price)" in row or "Account" in row) and currency is None)
        or (
            any(key in row for key in ("Trade Amount", "Amount", "Unit price"))
            and trade_amount is None
            and not (amount is not None and unit_price is not None)
        )
    ):
        rm = None
        mandate = None

    return EnrichedRow(
        row_number=row_number,
        raw={**row, **({"Counter portfolio": resolved_counter_portfolio} if resolved_counter_portfolio is not None else {})},
        parsed_counter_portfolio=parsed_counter_portfolio,
        fx=fx,
        fx_source=fx_source,
        cashflow=cashflow,
        local_amount=local_amount,
        export_fx=export_fx,
        export_hkd_equivalent=export_hkd_equivalent,
        trade_amount_pf=trade_amount_pf,
        hkd_equivalent=hkd_equivalent,
        rm=rm,
        mandate=mandate,
        warnings=tuple(warnings),
        errors=tuple(errors),
        review_flag=review_flag,
        review_reasons=tuple(dict.fromkeys(review_reasons)),
    )
