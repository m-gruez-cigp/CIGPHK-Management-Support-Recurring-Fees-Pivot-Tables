from __future__ import annotations

from dataclasses import dataclass
import re


_PAREN_MARKER_RE = re.compile(
    r"\(\s*(?P<code>EX|AD|DI)(?P<client>\s*[-\s]\s*CLIENT)?\s*\)$",
    re.IGNORECASE,
)
_UNDERSCORE_MARKER_RE = re.compile(r"_(?P<code>EX|AD|DI)$", re.IGNORECASE)
_CONTACT_RE = re.compile(r"^(?=.{2,5}$)(?=.*[A-Z])[A-Z&]+[0-9]?$")


@dataclass(frozen=True)
class ParsedCP:
    raw: str
    contact: str | None
    mandate_code: str | None
    is_client_flag: bool


def _normalize(raw: str) -> str:
    value = raw.replace("\xa0", " ").strip()
    return " ".join(value.split()).upper()


def parse_counter_portfolio(raw: str, known_contacts: set[str] | None = None) -> ParsedCP:
    if raw is None:
        raise ValueError(
            "Cannot parse Counter portfolio 'None'. Expected forms: ABC, ABC (EX), ABC (EX-Client), ABC_EX."
        )
    normalized = _normalize(str(raw))
    if not normalized:
        raise ValueError(
            "Cannot parse Counter portfolio ''. Expected forms: ABC, ABC (EX), ABC (EX-Client), ABC_EX."
        )

    contact_candidate = normalized
    mandate_code: str | None = None
    is_client_flag = False

    paren_match = _PAREN_MARKER_RE.search(normalized)
    if paren_match:
        mandate_code = paren_match.group("code").upper()
        is_client_flag = bool(paren_match.group("client")) and mandate_code == "EX"
        contact_candidate = normalized[: paren_match.start()].rstrip()
    else:
        underscore_match = _UNDERSCORE_MARKER_RE.search(normalized)
        if underscore_match:
            mandate_code = underscore_match.group("code").upper()
            contact_candidate = normalized[: underscore_match.start()].rstrip()

    if known_contacts:
        normalized_known = {_normalize(contact) for contact in known_contacts}
        if not _CONTACT_RE.match(contact_candidate):
            for known in normalized_known:
                if normalized.startswith(known):
                    raise ValueError(
                        f"Counter portfolio '{raw}' could not be parsed as a valid contact, but known contact '{known}' is a prefix. "
                        "Review contact parsing or mapping."
                    )

    if not _CONTACT_RE.match(contact_candidate):
        raise ValueError(
            f"Cannot parse Counter portfolio '{raw}'. Expected forms: ABC, ABC (EX), ABC (EX-Client), ABC_EX."
        )

    return ParsedCP(
        raw=str(raw),
        contact=contact_candidate,
        mandate_code=mandate_code,
        is_client_flag=is_client_flag,
    )
