from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass

from config import HEADER_SYNONYMS


def normalize_header(value: object) -> str:
    text = str(value).replace("\xa0", " ").strip()
    text = " ".join(text.split())
    if text.endswith(":"):
        text = text[:-1].rstrip()
    return text.casefold()


def _column_letter(index_1_based: int) -> str:
    n = index_1_based
    letters: list[str] = []
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        letters.append(chr(ord("A") + remainder))
    return "".join(reversed(letters))


def _build_alias_lookup(names: Iterable[str]) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for canonical in names:
        key = normalize_header(canonical)
        mapping[key] = canonical
        for variant in HEADER_SYNONYMS.get(canonical, []):
            mapping[normalize_header(variant)] = canonical
    return mapping


@dataclass(frozen=True)
class FuzzyHeaderMatch:
    expected: str
    actual: str
    column_index: int
    distance: int
    mandatory: bool


def _normalize_for_distance(value: str) -> str:
    return normalize_header(value).replace(" ", "")


def _damerau_levenshtein(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    d: dict[tuple[int, int], int] = {}
    maxdist = len(a) + len(b)
    d[(-1, -1)] = maxdist
    for i in range(len(a) + 1):
        d[(i, -1)] = maxdist
        d[(i, 0)] = i
    for j in range(len(b) + 1):
        d[(-1, j)] = maxdist
        d[(0, j)] = j
    da: dict[str, int] = {}
    for i in range(1, len(a) + 1):
        db = 0
        for j in range(1, len(b) + 1):
            i1 = da.get(b[j - 1], 0)
            j1 = db
            cost = 0 if a[i - 1] == b[j - 1] else 1
            if cost == 0:
                db = j
            d[(i, j)] = min(
                d[(i - 1, j - 1)] + cost,
                d[(i, j - 1)] + 1,
                d[(i - 1, j)] + 1,
                d[(i1 - 1, j1 - 1)] + (i - i1 - 1) + 1 + (j - j1 - 1),
            )
        da[a[i - 1]] = i
    return d[(len(a), len(b))]


def resolve_headers(
    header_cells: Iterable[object],
    required: Iterable[str],
    optional: Iterable[str] | None = None,
    *,
    fuzzy_matches: list[FuzzyHeaderMatch] | None = None,
    fuzzy_distance_threshold: int = 1,
) -> dict[str, int]:
    required_list = list(required)
    optional_list = list(optional or [])
    all_names = required_list + optional_list
    alias_lookup = _build_alias_lookup(all_names)

    resolved: dict[str, int] = {}
    seen_by_canonical: dict[str, list[int]] = {}
    found_raw: list[str] = []
    raw_by_index: dict[int, str] = {}

    for index, cell in enumerate(header_cells):
        if cell is None:
            continue
        text = str(cell).replace("\xa0", " ").strip()
        if not text:
            continue
        found_raw.append(text)
        raw_by_index[index] = text
        normalized = normalize_header(text)
        canonical = alias_lookup.get(normalized)
        if canonical is None:
            continue
        seen_by_canonical.setdefault(canonical, []).append(index)

    duplicates = {name: cols for name, cols in seen_by_canonical.items() if len(cols) > 1}
    if duplicates:
        name, cols = next(iter(duplicates.items()))
        left = _column_letter(cols[0] + 1)
        right = _column_letter(cols[1] + 1)
        raise ValueError(f"Duplicate column '{name}' found at columns {left} and {right}")

    for canonical, cols in seen_by_canonical.items():
        resolved[canonical] = cols[0]

    unresolved = [name for name in required_list + optional_list if name not in resolved]
    taken_columns = set(resolved.values())
    unmatched_columns = [index for index in raw_by_index if index not in taken_columns]
    if unresolved:
        unresolved_norm = {name: _normalize_for_distance(name) for name in unresolved}
        unmatched_norm = {index: _normalize_for_distance(raw_by_index[index]) for index in unmatched_columns}
        ambiguous_errors: list[str] = []
        for expected in unresolved:
            expected_norm = unresolved_norm[expected]
            candidates: list[tuple[int, int, str]] = []
            for index in unmatched_columns:
                actual = raw_by_index[index]
                distance = _damerau_levenshtein(expected_norm, unmatched_norm[index])
                if distance <= fuzzy_distance_threshold:
                    candidates.append((distance, index, actual))
            if not candidates:
                continue
            candidates.sort(key=lambda item: (item[0], item[1]))
            best_distance = candidates[0][0]
            best = [item for item in candidates if item[0] == best_distance]
            if len(best) > 1:
                candidate_labels = ", ".join(f"{actual} ({_column_letter(index + 1)})" for _, index, actual in best)
                ambiguous_errors.append(
                    f"Ambiguous fuzzy match for '{expected}': candidates {candidate_labels}."
                )
                continue
            _, match_index, match_actual = best[0]
            if match_index in taken_columns:
                continue
            resolved[expected] = match_index
            taken_columns.add(match_index)
            unmatched_columns.remove(match_index)
            if fuzzy_matches is not None:
                fuzzy_matches.append(
                    FuzzyHeaderMatch(
                        expected=expected,
                        actual=match_actual,
                        column_index=match_index,
                        distance=best_distance,
                        mandatory=expected in required_list,
                    )
                )
        if ambiguous_errors:
            raise ValueError(" ".join(ambiguous_errors))

    missing = [name for name in required_list if name not in resolved]
    if missing:
        found_display = ", ".join(found_raw) if found_raw else "(none)"
        raise ValueError(
            "Missing mandatory headers: "
            + ", ".join(missing)
            + f". Headers found: {found_display}"
        )

    return resolved
