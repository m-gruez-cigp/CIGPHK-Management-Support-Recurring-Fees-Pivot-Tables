from __future__ import annotations

HEADER_SCAN_ROWS = 15
HEADER_ANCHOR_ROWS = 5

FX_RATE_HEADER = "HKD per 1 unit"

HEADER_SYNONYMS: dict[str, list[str]] = {
    "Last modified": ["Last modifies"],
    "Currency (price)": ["Currency (Price)"],
    "Transaction date": ["Transaction Date"],
    "HKD Equivalent": ["HKD Equiv"],
}

PREEXISTING_ENRICHMENT_HEADERS: set[str] = {
    "FX",
    "HKD Equiv",
    "HKD Equivalent",
    "RM",
    "Mandate",
}

OUTPUT_NAME_TEMPLATE = "Recurring_Fees_{yyyy}-{mm}.xlsx"
BASE_CURRENCY = "HKD"
RM_GROUP_SEPARATOR = " & "
AMOUNT_SOURCE = "TRADE_AMOUNT"

MIN_YEAR = 2000
MAX_YEAR = 2099
RECON_MAX_ROWS_LISTED = 50
RECON_ABS_TOL = 0.01
RECON_REL_TOL = 0.02
RECON_BLOCK_PCT = 0.25
SPLIT_TOL = 0.01
FX_SANITY_BANDS: dict[str, tuple[float, float]] = {
    "USD": (7.5, 8.1),
}

MANDATE_CODES: dict[str, str] = {
    "EX": "Execution Only",
    "AD": "Advisory",
    "DI": "Discretionary",
}
