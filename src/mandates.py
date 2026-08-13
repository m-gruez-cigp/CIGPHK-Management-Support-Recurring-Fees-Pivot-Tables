from __future__ import annotations

import re

import config


_PAREN_MANDATE_RE = re.compile(r"\(\s*(EX|AD|DI)\s*\)$", re.IGNORECASE)
_LONG_CODE_MANDATE_RE = re.compile(r"(?<![A-Z0-9])(EX|AD|DI)(?![A-Z0-9])", re.IGNORECASE)


def mandate_label_from_code(code: str | None) -> str | None:
    if code is None:
        return None
    return config.MANDATE_CODES.get(code.strip().upper())


def mandate_code_from_counter_portfolio(counter_portfolio: object) -> str | None:
    text = str(counter_portfolio or "").replace("\xa0", " ").strip()
    if not text:
        return None
    match = _PAREN_MANDATE_RE.search(text)
    if match is None:
        return None
    return match.group(1).upper()


def mandate_code_from_long_code(long_code: object) -> str | None:
    text = str(long_code or "").replace("\xa0", " ").upper()
    if not text:
        return None
    match = _LONG_CODE_MANDATE_RE.search(text)
    if match is None:
        return None
    return match.group(1).upper()


def infer_mandate_label(counter_portfolio: object, long_code: object) -> str | None:
    direct = mandate_label_from_code(mandate_code_from_counter_portfolio(counter_portfolio))
    if direct is not None:
        return direct
    return mandate_label_from_code(mandate_code_from_long_code(long_code))
