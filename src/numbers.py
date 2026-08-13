from __future__ import annotations

import math
import re
from typing import Any


_NUMERIC_RE = re.compile(r"^\d+(?:\.\d+)?$")


def _error(message: str, cell_ref: str | None) -> ValueError:
    if cell_ref:
        return ValueError(f"{message} at {cell_ref}")
    return ValueError(message)


def parse_amount(value: Any, *, cell_ref: str | None = None) -> float | None:
    if value is None:
        return None

    if isinstance(value, bool):
        raise _error("Boolean is not a valid numeric amount", cell_ref)

    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            raise _error("Non-finite numeric amount", cell_ref)
        return float(value)

    raw = str(value).replace("\xa0", " ").strip()
    if raw == "":
        return None

    if "," in raw and "." in raw and raw.rfind(",") > raw.rfind("."):
        raise _error("European numeric format is not accepted", cell_ref)

    negative = False
    if raw.startswith("(") and raw.endswith(")"):
        negative = True
        raw = raw[1:-1].strip()
    elif raw.endswith("-"):
        negative = True
        raw = raw[:-1].strip()

    if raw.startswith("+"):
        raw = raw[1:].strip()
    elif raw.startswith("-"):
        negative = True
        raw = raw[1:].strip()

    integer_part = raw.split(".", 1)[0]
    if "," in integer_part:
        groups = integer_part.split(",")
        first_group = groups[0]
        if (
            not first_group.isdigit()
            or len(first_group) < 1
            or len(first_group) > 3
            or any((not g.isdigit()) or len(g) != 3 for g in groups[1:])
        ):
            raise _error("Invalid numeric amount", cell_ref)

    normalized = raw.replace(",", "")
    if not _NUMERIC_RE.match(normalized):
        raise _error("Invalid numeric amount", cell_ref)

    parsed = float(normalized)
    return -parsed if negative else parsed
