# PROJECT SPEC — Recurring Fees Monthly Automation

> **How to use this file with GitHub Copilot (VS Code)**
> Put this file at the repo root as `PROJECT_SPEC.md`. In Copilot Chat (Agent mode), start with:
> `#file:PROJECT_SPEC.md Read this spec fully, then answer only §0.4 (Open questions). Do not write code yet.`
> After that, drive the build phase by phase with: `#file:PROJECT_SPEC.md Do Phase N only.`
> Never paste the spec into chat — always reference it with `#file:` so it is retrieved once, not re-tokenised.

---

## 0. ROLE, OPERATING RULES, BUDGET

### 0.1 Your role
You are the sole engineer on a small, production-grade Python automation used monthly by a bank's finance team in Hong Kong. The users are **not** developers. The tool must be a one-click, end-to-end pipeline: *drop the raw export in a folder → click → get a formatted Excel output*, with hard validation gates that refuse to produce wrong numbers.

### 0.2 Non-negotiable engineering principles
1. **Nothing is positional.** Every column in every input sheet is located **by header name**, never by index. Column order may change between months without breaking anything.
2. **No hardcoded month, year, currency, RM, contact, or fee type.** Anywhere. All of it is data, discovered at runtime.
3. **Fail loudly, never silently.** If an input is missing, ambiguous, or unparseable, the pipeline **blocks** with an explicit, actionable message naming the sheet, the cell, and what the user must do. Never substitute a default, never `except: pass`, never coerce a bad value to 0.
4. **Raw inputs are never mutated.** The monthly export file is read-only. Enrichment is written to a *copy* in the output workbook. Only the persistent mapping workbook is written back to (and always with a timestamped backup first).
5. **One function per concern, one entry point per parsing rule.** In particular: exactly **one** date-parsing entry point, exactly **one** header-resolution function, exactly **one** number-parsing function, exactly **one** counter-portfolio parser. Duplicated parsing logic in two places is a defect.
6. **Every rule in this spec has a test.** No rule is "obvious enough" to skip.

### 0.3 Token / credit economy — follow strictly
- Read `PROJECT_SPEC.md` **once**. Do not re-read it, do not re-summarise it back to me, do not restate requirements you are about to implement.
- Work **one phase at a time** (§14). After each phase output **at most 5 lines**: files touched, tests added, tests passing, anything I must decide. No code dumps in chat, no prose walkthroughs of code you just wrote.
- Use **targeted edits**. Never rewrite a whole file to change a few lines. Never regenerate a file that already passes its tests.
- **Do not** generate sample data or fixture content in chat — write it directly to files under `tests/fixtures/`.
- **Do not** create alternative READMEs, CHANGELOGs, architecture essays, or `.md` files not listed in §13.
- Dependencies: `openpyxl` and `pytest` only. Standard library for everything else. Grouping logic uses `collections.defaultdict`. No YAML/TOML libs — config is a plain Python module. No CLI framework — `argparse` if needed.
- Keep every source file under ~300 lines. Split by concern, not by line count.
- Ask questions **only** in one batched message, only from §0.5, only before Phase 1.

### 0.4 Decisions already made — do NOT re-ask these
1. **FX rate direction: `1 <CCY> = <rate> HKD`.** The rate stored in the mapping is **HKD per 1 unit of the foreign currency** (USD → `7.8362`, i.e. 1 USD = 7.8362 HKD; same convention for GBP, EUR and every other row). Therefore `HKD Equivalent = local amount × rate`, and the `HKD` row must be exactly `1.0`.
2. **`Trade Amount (PF)` is already in HKD** (portfolio currency = HKD). It is therefore **never** multiplied by an FX rate. It is used as a reconciliation cross-check only — see §7.3.
3. **Output columns B and C** are fully specified in §11.2–§11.5. Read that section carefully: column B is **not** a split, it is a group-by on the RM *team*. Implement exactly what §11 says.

### 0.5 Open questions — answer these BEFORE writing any code
Ask in a single message, with a recommended default for each so I can reply "all defaults" in one word.
1. **Python availability.** Confirm Python 3.11+ can be installed on the target machine. If not, say so before Phase 1 — the fallback is VBA and the whole architecture changes.
2. **Joint-block presentation in column C** (§11.5): default is *memo* (value shown, greyed/italic, excluded from the Grand Total). Confirm, or propose leaving it blank.
3. Anything in this spec you believe is genuinely contradictory. Do not invent questions to fill the list; if there are none beyond the above, say so.

### 0.6 DATA CONFIDENTIALITY — hard constraint, read twice

This project handles **confidential bank and client data**: client short codes, Relation Manager names, portfolio identifiers, fee amounts. You are running on the bank's enterprise Copilot instance, so you **are** allowed to see it — real files may be placed in the workspace and you may open and use them.

The constraint is **not** access. The constraint is that **the data must never leave this workspace, in any form, by any route**. Being able to read it is exactly why the rules below are strict.

**Allowed**
- Read files under `01_Input/`, `02_Reference/`, `03_Output/` to verify structure: sheet names, header strings, column layout, data types, value *formats* (e.g. "amounts are written `2,917.8745`").
- If a real export is present, **compare its actual header strings against §3.1 and §5, and report only the differences** — a missing header, an extra one, a different spelling. Header names are structure, not client data. Fix any divergence by adding the real spelling to `config.HEADER_SYNONYMS`, not by rewriting code.
- Quote a *single* cell value in chat when it is strictly necessary to diagnose a parsing bug (e.g. one malformed `Counter portfolio` string).

**Forbidden — no exceptions, no "just this once"**
- **Never copy real data into anything that persists or travels**: no test fixture, no golden file, no code comment, no docstring, no `config.py` default, no documentation, no commit message, no example in `USER_GUIDE.md`, no sample output pasted in chat.
- **Never dump bulk data into chat.** Printing a dataframe, a sheet, a column of values, or "the first 20 rows so I can check" is prohibited. Read the file in code, print *counts and cell addresses*, never contents. (This also happens to be the single biggest token sink — §0.3.)
- **Never write data outside the three data folders.** No temp copies in `%TEMP%`, no scratch `.csv` at the repo root, no debug dumps next to the source. Intermediate files, if you truly need them, go under `03_Output/` and are cleaned up.
- **The code makes zero network calls.** No telemetry, no update check, no external API, no cloud storage, no analytics, no dependency that phones home. `openpyxl`, `pytest`, standard library — nothing else. If you ever think a network call is needed, stop and ask.
- **`.gitignore` (create it in Phase 1)** must exclude `01_Input/*`, `02_Reference/*`, `03_Output/*` (keeping `.gitkeep`), every `backup/` and `logs/` folder, `*.xlsx`, `*.xlsm`, `*.xls`, `*.csv`, and `~$*`. Whitelist only `tests/fixtures/*.xlsx`. Data must never reach version control — that is the one leak that is permanent and impossible to walk back.
- **Run logs** under `03_Output/logs/` contain counts, cell addresses, issue categories and severities — **never** row dumps or cell values.

**All test fixtures are invented.** Even though you can see the real file, tests are built from obviously fake values: RM names `Alain Martin` / `Benoit Roy` / `Chloe Wu`, short codes `AAA`, `BB1`, `C&D`, `TD4`, currencies `USD`/`EUR`/`GBP`/`HKD`, round amounts. Never real ones, never "realistic-looking" ones derived from what you saw, never a real file with the names swapped — a fixture is committed forever and cannot be un-committed. The same applies to every example in `USER_GUIDE.md` and `DATE_FORMATS.md`, and to every error message template.

---

## 1. WHAT THE TOOL DOES (one paragraph)

Each month, the user drops a raw transaction export (Excel) into an input folder. The tool reads the `Table Export` sheet, resolves each transaction's currency to an FX rate, computes an HKD equivalent, maps each portfolio to its Relation Manager (RM) and its mandate type, then produces an output workbook containing (a) an enriched copy of the raw table with 4 appended columns and (b) a formatted pivot table of HKD amounts by RM and by fee type, with blue separators between RMs and a Grand Total. Before producing anything, a validation gate checks that every currency, every short code, every counter portfolio, every mandate and every RM split percentage is known and valid — and blocks with a precise to-do list if not.

---

## 2. REPOSITORY LAYOUT

```
recurring-fees/
├─ RUN.bat                      # double-click entry point (Windows)
├─ PROJECT_SPEC.md              # this file
├─ .gitignore                   # data must never be committed — see §0.6
├─ requirements.txt
├─ config.py                    # ALL tunables; no magic values elsewhere
├─ 01_Input/                    # user drops the monthly raw export here (.xlsx/.xlsm)
│   └─ .gitkeep
├─ 02_Reference/
│   └─ Mapping.xlsx             # PERSISTENT across months — see §5
├─ 03_Output/                   # generated workbooks + backups
│   └─ .gitkeep
├─ src/
│   ├─ __init__.py
│   ├─ app.py                   # tkinter 2-button UI + orchestration
│   ├─ pipeline.py              # check() and generate() orchestration
│   ├─ io_excel.py              # workbook open/save, header-based table reader
│   ├─ headers.py               # header normalisation + resolution (§4)
│   ├─ numbers.py               # American number parsing/formatting (§7.1)
│   ├─ period.py                # THE single date/period entry point (§6)
│   ├─ counterparty.py          # Counter portfolio parser (§8)
│   ├─ mapping.py               # Mapping.xlsx read/write/append (§5)
│   ├─ enrich.py                # FX, HKD Equivalent, RM, Mandate (§7, §9)
│   ├─ splits.py                # RM split allocation (§10)
│   ├─ validate.py              # ALL validation rules + Issue model (§12)
│   ├─ pivot.py                 # pivot construction (§11)
│   ├─ writer.py                # Excel output writing
│   └─ styles.py                # every colour/border/format constant
├─ tests/
│   ├─ fixtures/                # small synthetic .xlsx files built by a helper
│   ├─ test_*.py
│   └─ conftest.py
└─ docs/
    ├─ USER_GUIDE.md            # written LAST (§13)
    └─ DATE_FORMATS.md          # required deliverable (§6.5)
```

### 2.1 Why two input folders
`Table Export` is **volatile** (new file every month). `Sheet1` is **persistent reference state** (FX rates, Contact→RM, CounterPortfolio→Mandate, RM splits) that must survive and accumulate across months. Mixing them in one file means the reference data is re-entered or lost every month.

Therefore: **`01_Input/` holds the monthly export only. `02_Reference/Mapping.xlsx` holds the persistent state.**

**Workspace migration (one-time, Phase 1):** if the workspace currently has `Input/` and `Reference/`, rename them to `01_Input/` and `02_Reference/` respectively (rename only: never copy, never delete), and create `03_Output/` if absent.

**Header migration safety rule:** missing headers are never inserted into the source monthly export workbook. Any one-time creation of missing mapping headers (`Currency`, `HKD per 1 unit`, `Counter portfolio`) is done in `02_Reference/Mapping.xlsx` only, preserving the source export byte-identical (§16).

**Backward compatibility (required):** if the monthly export workbook *also* contains a `Sheet1`, the tool reads it and **merges** it into `02_Reference/Mapping.xlsx` (union of rows; on conflict for the same key, the value already in `Mapping.xlsx` wins and the difference is reported as a warning). This lets the user keep working exactly as today while the reference data accumulates centrally.

### 2.2 Input file discovery
- Scan `01_Input/` for `*.xlsx` / `*.xlsm`, ignoring files starting with `~$` (Excel lock files).
- **0 files →** block: "No input file found in 01_Input/. Drop the monthly export there."
- **2+ files →** block, listing the filenames: "Multiple input files found. Keep exactly one." Do **not** pick the newest.
- **`.xls` found →** block: "Legacy .xls is not supported. Open it in Excel and Save As .xlsx."
- Sheet name lookup is **case-insensitive and whitespace-tolerant** (`table export`, `Table  Export`, `TABLE EXPORT` all match). If not found, block and list the sheet names actually present.
- If the workbook contains a `Run Report` sheet, block with: **"This file is a generated output, not a raw export."**

---

## 3. INPUT CONTRACT — `Table Export` sheet

The header row is **not assumed to be row 1**. Scan the first `config.HEADER_SCAN_ROWS` (default 15) rows and pick the row that matches the most known headers; require at least all *mandatory* headers to be present. A string only qualifies as a header candidate if at least one non-empty cell exists in the same column within the next `config.HEADER_ANCHOR_ROWS` rows (default 5). If no such row exists, block and print the first 15 rows' first cells so the user can see what the tool saw.

### 3.1 Columns present in the export (typical order, **must not be relied upon**)

| Header (as written) | Mandatory | Notes |
|---|---|---|
| `Created` | no | date |
| `Last modified` | no | date |
| `Portfolio ID` | no | typically `CIGP HK Receivables_D` |
| `Portfolio name` | no | idem |
| `Counter portfolio` | **YES** | short code + optional mandate marker — see §8 |
| `Security ISIN code` | no | usually empty |
| `Transaction date` | **YES** | drives the reporting period — see §6 |
| `Settlement date` | no | |
| `Transaction type` | **YES** | the fee type: `Admin Fee`, `Advisory Fee`, `Custody Fee`, `Management Fee`, `Mandate Fee`, `Performance Fee`, `Late Fee`, `Withdrawal`, … **never hardcode this list** — it is discovered from the data |
| `Portfolio custody` | no | |
| `Cashflow` | no | not used as the HKD driver; kept as source metadata only |
| `FX` | **YES** | export FX; if blank, the Mapping.xlsx FX table is used as a fallback |
| `HKD Equivalent` | **YES** | export-reported HKD amount; used for row-by-row reconciliation |
| `Amount` | no | legacy / ignored |
| `Account` | no | local currency code |
| `Currency (price)` | **YES** | the currency used for FX lookup |
| `Portfolio Currency` | no | expected `HKD` |
| `Unit price` | no | usually `1`, not always |
| `Description` | no | e.g. `2026 Mar Mandate Fee`, `2026 Q1 Advisory Fee`, `Reversal: 2026 Feb Custody Fee` |
| `ID` | no | |
| `Trade Amount` | **YES** | primary amount driver; `HKD Equivalent = Trade Amount × FX (Mapping.xlsx)` |
| `Trade Amount (PF)` | no | legacy / ignored |
| `Trade Amount (PF, ef.)` | no | |
| `Cashflow`, `Cost 1 (ef.)`, `Cost 2 (ef.)`, `Reference`, `Booked trade amount`, `Security code` | no | |
| `Tags` | no | e.g. `3 M HCA DI 408 21 LD,FeeCalculation-Manual,` |
| `Hidden`, `Security type`, `No.`, `Ratio`, `Payment date` | no | ignored |

### 3.2 Row filtering
- Skip fully blank rows.
- Skip one trailing totals row only when `Counter portfolio`, `Transaction date`, and `Transaction type` are all blank, at least one amount column is populated, and no populated data row follows it. Emit one Info with the row number and use it only for reconciliation.
- Skip rows where `Counter portfolio` **and** all amount columns are blank.
- A row with a `Counter portfolio` but a blank/zero amount is **kept** and reported as an informational warning (count only, not per-row spam).
- **Reversals are ordinary rows.** Do not special-case them, do not flip signs, do not exclude them. Their `Transaction type` gives the fee bucket and their amount is already negative. Report the count of rows whose `Description` starts with a reversal marker (`Reversal`, case-insensitive, with or without `:`) in the run report, purely for the user's awareness.

### 3.3 Defensive de-duplication of enrichment columns
This is a robustness guard against users accidentally feeding a generated workbook back into `01_Input/`.

1. Before enrichment, detect and drop any input column whose normalised header matches `config.PREEXISTING_ENRICHMENT_HEADERS = {FX, HKD Equiv, HKD Equivalent, RM, Mandate}`.
2. Dropped columns are never read, never trusted, never used as fallback, and never used for comparisons; they are recomputed from source data and mapping only.
3. Emit an **Info** issue naming the dropped columns.
4. Guarantee: the enriched table produced by this tool contains exactly one column each for `FX`, `HKD Equivalent`, `RM`, and `Mandate`, regardless of reruns.
5. Required test: enrichment applied twice to its own output yields identical column count and identical values.

---

## 4. HEADER RESOLUTION (`src/headers.py`)

One function: `resolve_headers(header_cells, required, optional) -> dict[str, int]`.

Normalisation applied to both the spec name and the sheet cell before comparing:
1. `str()`, strip leading/trailing whitespace, including non-breaking spaces (`\xa0`).
2. Collapse internal whitespace runs to a single space.
3. Casefold.
4. Strip a trailing colon.
5. Keep parentheses and dots (they distinguish `Trade Amount` from `Trade Amount (PF)` and `(PF, ef.)`) — do **not** strip punctuation blindly.

A **synonyms table lives in `config.py`** (`HEADER_SYNONYMS: dict[canonical, list[variant]]`) so a renamed column in a future export is a one-line config change, not a code change. Seed it with plausible variants (`Last modifies` ↔ `Last modified`, `Currency (Price)` ↔ `Currency (price)`, `Transaction Date` ↔ `Transaction date`).

Header-candidate rule: a cell string is considered a header only if at least one non-empty cell exists in the same column within the next `config.HEADER_ANCHOR_ROWS` rows. A standalone string in an otherwise empty column is treated as data, not a header.

Failure behaviour: raise a single error listing **all** missing mandatory headers at once, plus the full list of headers actually found. Never fail one at a time.

Duplicate headers on the same row → block ("Duplicate column 'X' found at columns E and Q"). Never silently take the first.

---

## 5. INPUT CONTRACT — `Sheet1` / `02_Reference/Mapping.xlsx`

Today `Sheet1` has three logical tables side by side, some without headers. In the persistent reference workbook (`02_Reference/Mapping.xlsx`), **all of them get headers**. The tool locates each table **by its header cell anywhere on the sheet** (scan a bounding box of the first `config.HEADER_SCAN_ROWS` rows and first 40 columns), not by column letter, and applies the same header-candidate rule as §4 (`config.HEADER_ANCHOR_ROWS`). Adding a column in the middle of the sheet must not break anything.

### 5.1 Table A — FX rates (currently columns A/B, **no headers today**)
Headers to create: **`Currency`** and **`HKD per 1 unit`**.
- `Currency`: ISO code, uppercased and stripped on read.
- `HKD per 1 unit`: the rate such that **`1 <Currency> = <rate> HKD`** (USD → `7.8362`, i.e. 1 USD = 7.8362 HKD; GBP, EUR and every other row follow the same convention). Consequently `HKD Equivalent = local amount × rate`. The header text is deliberately self-documenting so the direction can never be misread by a user; keep it in `config.py` as `FX_RATE_HEADER` and write a one-line note in the cell comment of the header when creating it.
- The tool **must** ensure a `HKD = 1.0` row exists; if missing it appends it automatically and reports it as an info item (not a block).
- Written by the user before each run; the user must re-verify rates each month (say this in the User Guide).

### 5.2 Table B — Contact → RM (`Contact` header exists today; `RM` is to its right)
Headers: **`Contact`**, **`RM`**.
- `Contact` = the short code (2–5 chars: letters, digits, `&`) — e.g. `EFD`, `TD4`, `A&G`, `P&C1`, `VDA2`.
- `RM` = free-text Relation Manager name, filled by the user.
- **Multiple RMs per contact** must be supported in **both** shapes, normalised to a list:
  - (a) the same `Contact` appearing on several rows with different `RM` values;
  - (b) one `RM` cell containing several names separated by `/`, `&`, `,`, `+`, `;`, or a line break.
  Trim each name, collapse internal whitespace, and de-duplicate **case-insensitively while preserving the first-seen casing** for display.
- RM resolution is **last non-blank wins** per `Contact`: a later blank RM cell never overwrites an already known RM from an earlier row.
- A `Contact` is considered blank-RM only when **all** its rows have blank RM values.
- Two rows with the same `Contact` and the same resolved RM set → deduplicate silently.

### 5.3 Table C — Counter portfolio → Mandate (currently columns K/L, **headers to create**)
Headers: **`Counter portfolio`** and **`Mandate`**.
- `Counter portfolio` = the **full** string as it appears in `Table Export` column E (e.g. `VDA2 (EX)`, `RLS_EX`, `EFD`).
- `Mandate` ∈ exactly `{Discretionary, Advisory, Execution Only}` — matched case-insensitively and whitespace-tolerantly, then **normalised to the canonical casing on write-back**. Anything else (a number, a blank, `EO`, `Disc`, free text) → **block** with the offending cell address and the three allowed values.
- Cross-check: the mandate marker parsed from the string (§8) should agree with the `Mandate` column: `EX`/`EX-Client` ↔ `Execution Only`, `AD` ↔ `Advisory`, `DI` ↔ `Discretionary`. A mismatch is a **warning** (the user's column L is authoritative), listed in the Issues sheet.

### 5.4 Table D — RM Splits (new sheet `RM Splits` in `Mapping.xlsx`)
See §10.

### 5.5 Write-back rules
- Always write a backup copy `02_Reference/backup/Mapping_<YYYYMMDD_HHMMSS>.xlsx` before modifying.
- Append-only for keys: new contacts / counter portfolios are **appended at the bottom** of their table with the user-fillable cell left **blank and highlighted** (`styles.NEEDS_INPUT_FILL`, amber). Never reorder, never delete, never overwrite a user-entered value.
- Never delete a row that no longer appears in the current month's export — historical mappings must survive.
- Missing headers are never inserted into the source monthly export workbook; source input remains read-only and byte-identical.

---

## 6. PERIOD / DATE RESOLUTION — `src/period.py` (SINGLE ENTRY POINT)

There is **exactly one** public function:

```python
def resolve_period(input_filename: str, transaction_dates: list) -> PeriodResult
```

It returns the reporting period as `(year, month)` plus the evidence used and any issues. **No other module in the project may parse a date string.** Excel-native `datetime` values coming from cells are used as-is (they are not strings and need no parsing); anything that arrives as text goes through `period.parse_date_token()`.

### 6.1 Two independent sources, then reconciliation (required)
1. **From the filename** — scan the file's base name for date-like tokens (§6.3).
2. **From the data** — take the distinct `(year, month)` values of the `Transaction date` column.

Reconciliation rules:
| Filename period | Data period(s) | Behaviour |
|---|---|---|
| found | single, equal | ✅ proceed |
| found | single, different | ❌ **block**: "Filename says 2026-03 but Transaction date column contains only 2026-02. Check you dropped the right file." |
| found | multiple months | ❌ **block**, listing each month with its row count |
| not found | single | ⚠️ **warning**, proceed using the data period |
| not found | multiple | ❌ **block**, listing each month with its row count |
| found | column empty/unparseable | ❌ **block** |

Rationale: the filename alone is a naming convention (fallible); the data alone can silently include a stray row from another month. Requiring agreement catches both failure modes.

### 6.2 Ambiguity resolution — never guess silently
When a numeric token could be either `DDMMYYYY` or `MMDDYYYY`:
- If one of the two 2-digit groups is `> 12`, it is the **day**; resolved.
- If both are `≤ 12` and the data period is available, pick the interpretation whose month matches the data period.
- If both are `≤ 12` and the data period is unavailable or matches neither, **block** with: "Filename date '03042026' is ambiguous (could be 3 Apr 2026 or 4 Mar 2026). Rename the file using YYYY-MM or YYYY-MM-DD."

If **two different** periods are found in the filename (e.g. a range `20260301-20260331`): if both resolve to the same `(year, month)`, accept; otherwise block.

### 6.3 Formats the filename scanner MUST accept
Position-independent: the token may be a prefix, a suffix, or embedded anywhere; surrounding text is ignored. Matching is case-insensitive. Accepted separators: `-`, `_`, `.`, space, or none.

**Numeric, full date**
- `YYYYMMDD` (`20260315`)
- `YYYY-MM-DD`, `YYYY_MM_DD`, `YYYY.MM.DD`, `YYYY MM DD`
- `DDMMYYYY`, `DD-MM-YYYY`, `DD_MM_YYYY`, `DD.MM.YYYY`, `DD MM YYYY`
- `MMDDYYYY`, `MM-DD-YYYY`, `MM_DD_YYYY`, `MM.DD.YYYY` (US) — subject to §6.2
- `DD-MM-YY`, `DD.MM.YY`, `MM-DD-YY` (2-digit year, separators mandatory)

**Numeric, month only**
- `YYYYMM` (`202603`), `YYYY-MM`, `YYYY_MM`, `YYYY.MM`, `YYYY MM`
- `MMYYYY`, `MM-YYYY`, `MM_YYYY`, `MM.YYYY`, `MM YYYY`

**Month names (English + French, accented or not, abbreviated or not, any case)**
- EN: `jan|january`, `feb|february`, `mar|march`, `apr|april`, `may`, `jun|june`, `jul|july`, `aug|august`, `sep|sept|september`, `oct|october`, `nov|november`, `dec|december`
- FR: `janv|janvier`, `fev|fév|fevr|févr|fevrier|février`, `mars`, `avr|avril`, `mai`, `juin`, `juil|juillet`, `aout|août`, `sept|septembre`, `oct|octobre`, `nov|novembre`, `dec|déc|decembre|décembre`
- Combined with a 4- or 2-digit year in either order and with any separator or none: `Mar 2026`, `2026 Mar`, `mars-2026`, `MARS2026`, `2026_March`, `march26`, `15 mars 2026`, `2026 Mar 15`
- Accent-insensitive matching (normalise via NFKD and drop combining marks before comparing).

**Year handling**
- 4-digit years accepted in `config.MIN_YEAR..MAX_YEAR` (default `2000..2099`); outside → token rejected, not an error by itself.
- 2-digit years: `00–79 → 2000–2079`, `80–99 → 1980–1999`. Accepted **only** when adjacent to a month name or when separators disambiguate the token; never inside an unseparated numeric run.

**Zero-padding**
- Optional (`2026-3-5` accepted) **when separators are present**.
- Mandatory for compact unseparated forms (`20260305`) — `2026305` is rejected as ambiguous.

**Scanner behaviour**
- Collect **all** candidate tokens, resolve each, then de-duplicate to distinct `(year, month)`. This is what makes §6.2's "two periods" rule possible.
- A token that resolves to an invalid calendar date (`2026-02-30`, month `13`, day `00`) is discarded as a non-date, not raised as an error — it may just be an account number.

### 6.4 Formats explicitly NOT recognised
Document these in `docs/DATE_FORMATS.md`; each must produce the "no filename period found" path (warning + fall back to data), **never** a wrong parse:
- Quarter / fiscal notations: `Q1 2026`, `2026Q1`, `FY26`, `H1-2026`
- ISO week / ordinal dates: `2026-W12`, `2026-074`
- Roman-numeral months: `2026-III`
- Excel serial numbers: `45678`
- Ordinal English days: `15th March 2026`
- Month names in languages other than EN/FR
- A date carried by the **parent folder name** rather than the file name
- Bare 4-digit year with no month (`2026`) — insufficient to define a period

### 6.5 Required deliverable: `docs/DATE_FORMATS.md`
A short document, generated from the same constants the code uses (single source of truth in `period.py`), containing:
1. A table **"Formats currently accepted"** with one real example per row.
2. A table **"Formats NOT recognised"** (the §6.4 list) with, for each, the exact behaviour the user will see.
3. The century rule for 2-digit years.
4. The DD/MM ambiguity rule.
5. One sentence confirming `period.resolve_period()` is the only date parsing entry point in the codebase.

---

## 7. NUMBERS, FX, AND THE ENRICHED TABLE

### 7.1 Number parsing/formatting — `src/numbers.py` (single entry point)
American convention **everywhere**, in and out.
- `parse_amount(value)` accepts: `float`/`int` as-is; `"2,917.8745"`; `"2917.8745"`; `"(1,234.56)"` → `-1234.56`; `"1,234.56-"` → `-1234.56`; leading `+`; surrounding whitespace incl. `\xa0`; empty/`None` → `None` (**not** `0`).
- Explicitly **reject** European format (`2.917,8745`) with a clear error rather than misparsing it. Detection rule: a comma appearing after the last dot.
- Reject any non-numeric residue → error naming the cell.
- Excel output number format: `#,##0.00` for HKD amounts, `#,##0.0000` for FX rates. Constants in `styles.py`.

### 7.2 The 4 appended columns
Appended immediately after the **last** column of `Table Export`, in this order, in the **enriched copy** (never in the source file):

| # | Header | Content |
|---|---|---|
| 1 | `FX` | The `HKD per 1 unit` rate from Mapping table A, looked up on `Currency (price)` (uppercased, stripped). `HKD → 1.0`. |
| 2 | `HKD Equivalent` | `local_amount × FX` — see §7.3. Canonical output name is `HKD Equivalent`; `HKD Equiv` is accepted only as an input/header alias via `config.HEADER_SYNONYMS`. |
| 3 | `RM` | The RM(s) for the row's contact. If several, the canonical group label (§11.1), e.g. `Alain Martin & Benoit Roy`. |
| 4 | `Mandate` | From Mapping table C (`Mandate` column), looked up on the **full** `Counter portfolio` string. Located by header, **not** by column letter L. |

### 7.3 Amount source
`Trade Amount (PF)` is **already expressed in HKD** (`Portfolio Currency` = HKD). It must therefore **never** be multiplied by an FX rate. `Trade Amount` is the local-currency amount, denominated in `Currency (price)`.

Implement with the choice exposed as `config.AMOUNT_SOURCE`:
- **Primary (supersedes earlier Cashflow-based formula):** `local_amount = Trade Amount`, and `HKD Equivalent = local_amount × FX`, where `FX` is the Mapping.xlsx Sheet1 `HKD per 1 unit` rate for `Currency (price)`.
- **Fallback** if `Trade Amount` is blank: `Amount × Unit price`, reported as an info item with the row count.
- Setting `config.AMOUNT_SOURCE = "TRADE_AMOUNT_PF"` makes `HKD Equivalent = Trade Amount (PF)` taken as-is, with **no** FX multiplication (the `FX` column is still populated, for information). One constant, no code change.

**Reconciliation (always on, warning-only).** Compare `HKD Equivalent` against `Trade Amount (PF)` per row. A difference is *expected and normal*: `Trade Amount (PF)` was converted by the source system at the booking-date rate, whereas the mapping holds a single month-end rate entered by the user. So:
- Record a **warning** per row when `abs(diff) > max(config.RECON_ABS_TOL, config.RECON_REL_TOL × abs(Trade Amount (PF)))` (defaults `0.01` and `0.02`), capped at `config.RECON_MAX_ROWS_LISTED` (default 50) individual rows in the Issues sheet so it cannot flood.
- Always report in `Run Report`: the number of mismatching rows, the aggregate `Σ HKD Equivalent` vs `Σ Trade Amount (PF)`, and the absolute and % delta between the two totals. **This aggregate delta is the single most useful sanity figure in the whole run** — a few percent is normal FX drift, an order-of-magnitude gap means a rate has a misplaced decimal point.
- Escalate to **blocking** only when the aggregate delta exceeds `config.RECON_BLOCK_PCT` (default 25%) — that magnitude cannot be explained by rate drift and means a rate is wrong or inverted.

Rounding: **never round intermediate values.** Carry full float precision through the pivot; round only for display via Excel number formats. State this in the User Guide.

---

## 8. `Counter portfolio` PARSING — `src/counterparty.py` (single entry point)

```python
def parse_counter_portfolio(raw: str) -> ParsedCP  # .raw, .contact, .mandate_code, .is_client_flag
```

The string is a short code optionally followed by a mandate marker. **All** of these writing styles must be handled:

| Raw | contact | mandate_code | notes |
|---|---|---|---|
| `EFD` | `EFD` | `None` | no marker |
| `VDA2 (EX)` | `VDA2` | `EX` | parenthesised |
| `ADH (DI)` | `ADH` | `DI` | |
| `XYZ (AD)` | `XYZ` | `AD` | |
| `ADF (EX-Client)` | `ADF` | `EX` | `-Client` suffix, `is_client_flag=True` |
| `ADF (EX Client)` | `ADF` | `EX` | space instead of hyphen |
| `RLS_EX` | `RLS` | `EX` | underscore style |
| `RLS_DI`, `RLS_AD` | `RLS` | `DI` / `AD` | |
| `TD4` | `TD4` | `None` | 2 letters + digit |
| `A&G` | `A&G` | `None` | ampersand |
| `P&C1` | `P&C1` | `None` | ampersand + digit |
| `P&C1 (AD)` | `P&C1` | `AD` | combination |
| `  vda2 (ex)  ` | `VDA2` | `EX` | whitespace + lowercase tolerant |
| `VDA2  (EX)` | `VDA2` | `EX` | multiple spaces |
| `VDA2(EX)` | `VDA2` | `EX` | no space before paren |

Rules:
1. Normalise: strip, replace `\xa0` with space, collapse whitespace runs, uppercase.
2. Strip a trailing marker matching, case-insensitively: `\(\s*(EX|AD|DI)(\s*[-\s]\s*CLIENT)?\s*\)$` **or** `_(EX|AD|DI)$`.
3. What remains is the `contact`. Validate it against `^[A-Z0-9&]{2,5}$`.
4. **Cross-check against the known contacts** in Mapping table B: if `contact` is not in the known set but a known contact is a prefix of the raw string, report the discrepancy rather than silently accepting the regex result. This catches short codes with characters the regex didn't anticipate.
5. If step 3 fails, do **not** guess — return `contact=None` and raise a blocking issue: "Cannot parse Counter portfolio 'XXX' at row N. Expected forms: ABC, ABC (EX), ABC (EX-Client), ABC_EX." A new unhandled writing style must reach the user, not be swallowed.

`config.MANDATE_CODES` maps `EX → Execution Only`, `AD → Advisory`, `DI → Discretionary`. Never hardcode these strings in more than that one place.

---

## 9. RM AND MANDATE RESOLUTION

- **RM** is looked up on `contact` (the parsed short code), from Mapping table B.
- **Mandate** is looked up on the **full raw `Counter portfolio` string**, from Mapping table C. (Same contact can hold different mandates — `RLS_EX` and `RLS (DI)` are distinct portfolios.)
- Lookups are case-insensitive and whitespace-normalised on both sides, but the **display value** written to the output is the user's original casing from `Mapping.xlsx`.
- Unknown contact → the contact is appended to Mapping table B with a blank, highlighted `RM` cell, and a **blocking** issue is raised.
- Unknown counter portfolio → the full raw string is appended to Mapping table C with a blank, highlighted `Mandate` cell, and a **blocking** issue is raised.
- Unknown currency → appended to Mapping table A with a blank, highlighted `HKD per 1 unit` cell, and a **blocking** issue is raised.

In all three cases the append happens **during the Check step** so the user gets a pre-filled to-do list in `Mapping.xlsx` rather than a bare error message. This is the central UX idea of the tool: *the error message and the place to fix it are the same place.*

---

## 10. RM SPLITS — `RM Splits` sheet + `src/splits.py`

### 10.1 Sheet shape (in `02_Reference/Mapping.xlsx`)
Headers: **`Counter portfolio`**, **`Contact`**, **`RM`**, **`Split %`**, **`Status`**.

- One row per (`Counter portfolio`, `RM`) pair, **generated only for portfolios whose contact has 2+ RMs.**
- `Split %` is a number in `0..100`. Default when a row is first created: `100 / n` (a 2-RM portfolio defaults to 50/50).
- `Status`: `Active` for combinations present in the current run; `Obsolete` for rows that no longer appear. **Never delete rows** — the user's historical percentages must survive a month where a portfolio has no transactions.
- Refresh logic on each Check: match existing rows on (`Counter portfolio`, `RM`); **preserve the user's `Split %` value**; add new combinations with the default; flip `Status`.

### 10.2 Validation (blocking)
- Every `Split %` must be numeric, `>= 0`, `<= 100`. Text or blank → block, naming the cell.
- Per `Counter portfolio`, the sum of `Split %` over `Active` rows must equal `100` within `config.SPLIT_TOL` (default `0.01`). Otherwise block with the actual sum: "Splits for 'VDA2 (EX)' sum to 90.00%, must be 100%."
- A portfolio with a single RM must **not** appear in this sheet; if the user added one anyway, ignore it and report an info item.

### 10.3 Allocation
Splits are **per portfolio**, not per RM pair: the same two RMs may share portfolio `AAA (EX)` 70/30 and portfolio `BB1 (DI)` 50/50. The `RM Splits` key is therefore `(Counter portfolio, RM)`, which already supports this.

The splits feed **column C only**. Column B never applies a split (§11.3). For each transaction row belonging to a joint group, produce one allocation record per RM: `hkd × (Split % / 100)`.

**Invariant, asserted in code and tested:** for every joint portfolio, `Σ over its RMs of allocated = hkd` within `1e-6`. Combined with §11.5 this guarantees `Grand Total C == Grand Total B == Σ HKD Equivalent`.

---

## 11. OUTPUT WORKBOOK

File naming is centralised in `src/naming.py` (§17). Default output workbook pattern remains `Recurring_Fees_<YYYY-MM>.xlsx`. If it exists, move the old one to `03_Output/backup/` with a timestamped backup name before writing. Never silently overwrite.

Sheets, in order:
1. **`Output`** — the pivot (§11.2). This is the deliverable.
2. **`Table Export (enriched)`** — the full enriched copy of the input rows + the 4 appended columns (§7.2), with a frozen header row and an autofilter.
3. **`Review`** — read-only informational rows where `HKD Equivalent` differs from `Trade Amount (PF)`; includes a note that the rows were included in the pivot as-is and need a human check.
4. **`Issues`** — every validation item: `Severity` (Blocking / Warning / Info), `Category`, `Sheet`, `Row/Cell`, `Message`, `Action required`. Sorted Blocking → Warning → Info.
5. **`Run Report`** — one key/value block: input filename, resolved period + how it was resolved (filename / data / both), row counts (read, kept, skipped, reversals), number of RM groups (solo / joint), number of fee types, FX rates used (currency → rate), the §7.3 reconciliation totals and delta, `Grand Total B`, `Grand Total C`, tool version, run timestamp.

### 11.1 The central concept: RM **groups**, not RMs

A portfolio is owned by a **set** of RMs — usually one, sometimes two. That set is the pivot's grouping key, and it is what appears as a section header in column A.

- **Solo group** — label is the RM's name: `Alain Martin`.
- **Joint group** — label is all its members, canonicalised: individual names sorted case-insensitively and joined by `config.RM_GROUP_SEPARATOR` (default `" & "`) → `Alain Martin & Benoit Roy`. The canonical form is what makes `Benoit / Alain` in one Sheet1 row and `Alain & Benoit` in another resolve to the *same* group instead of two phantom sections. Display uses each name's first-seen casing.
- A joint group is its **own** section — it is never merged into its members' sections in column B.

### 11.2 `Output` sheet layout — worked example

Data: `AAA` → Alain, Management Fee 100 · `BB1` → Benoit, Custody Fee 200 · `C&D` → Alain **and** Benoit, Advisory Fee 300, split 70/30.

```
      A                              B                   C
1     Row Labels                     Sum of HKD Equiv    Sum of HKD Equiv (RM Split)
2     Alain Martin                            100.00               310.00     ← group row: bold
3       Advisory Fee                                                210.00     ← B blank: solo has no advisory
4       Management Fee                        100.00               100.00
5                                                                              ← blue separator row
6     Benoit Roy                              200.00               290.00
7       Advisory Fee                                                 90.00
8       Custody Fee                           200.00               200.00
9                                                                              ← blue separator row
10    Alain Martin & Benoit Roy               300.00               300.00      ← C greyed italic (memo)
11      Advisory Fee                          300.00               300.00      ← C greyed italic (memo)
12                                                                             ← blue separator row
13    Grand Total                             600.00               600.00      ← bold, double top border
```

- **A1** = `Row Labels`, **B1** = `Sum of HKD Equiv`, **C1** = `Sum of HKD Equiv (RM Split)` (header text configurable).
- Group rows: label in A, the group's **total** in B and C — the total sits on the group's own row, to the right of the name, with the per-fee-type breakdown underneath. Bold.
- Fee-type rows: `alignment=Alignment(indent=1)`, not leading spaces.
- A fee-type row exists if it has a value in **either** column. A cell with no contribution is left **blank**, never `0.00` — a blank means "not applicable", a zero would mean "netted to nothing", and those are different facts.
- **Blue separator:** after each group block, one empty row whose cells `A:C` carry a `Side(style="medium", color=styles.RM_SEPARATOR_BLUE)` **bottom** border (default `4472C4`). Every colour, border style and width lives in `styles.py` — one constant per visual decision, zero literals in `writer.py`.
- **`Grand Total`** in A on the last row, totals in B and C, bold, double top border.
- Number format `#,##0.00` on B and C. Negative values (reversals) shown with a leading minus, not red, not parentheses, unless `config.NEGATIVE_STYLE` says otherwise.
- Freeze panes at `A2`; column widths auto-fitted from content length, clamped to `config.MIN_COL_WIDTH..MAX_COL_WIDTH`.

### 11.3 Column B — `Sum of HKD Equiv`
A plain group-by, **no split whatsoever**:

> `B[group, fee type] = Σ HKD Equivalent of all rows whose portfolio belongs to that group and whose Transaction type is that fee type`

Every group — solo and joint alike — appears exactly once, and the joint group carries the **full** shared amount (not each member's share). Nothing is counted twice, so:

> **`Grand Total B = Σ HKD Equivalent over all kept rows`** — asserted in code, tested.

Rows with a group but no fee-type contribution simply do not exist; do not emit empty groups.

### 11.4 Column C — `Sum of HKD Equiv (RM Split)`
Column C answers a different question: *what does each RM individually book?*

- **Solo group `X`:** `C[X, fee] = B[X, fee] + Σ over every joint group J containing X, over every shared portfolio p in J: split%(X, p)/100 × HKD(p, fee)`
  In the example: Alain's `Advisory Fee` in C is `0 + 70% × 300 = 210`, and his group total becomes `100 + 210 = 310`.
- **Joint group:** column C repeats column B unchanged, rendered as a **memo** — `styles.MEMO_FONT` (grey, italic) — and **excluded from the Grand Total**. It is shown so the user can trace where the solo uplifts came from, not to be added.
- **An RM who appears only in joint groups still gets a solo section**, created for column C's sake, with column B left blank throughout. It is ordered among the solo groups as usual.

> **`Grand Total C = Σ over solo groups only`** — which, by the §10.3 conservation invariant, equals `Grand Total B`. Assert `abs(GT_B - GT_C) < 1e-6` before writing the file and raise a blocking internal error if it fails. A pivot whose two totals disagree must never reach the user.

Because splits default to an equal share, C differs from B on the first run purely by construction (the uplift), and changing a percentage in `RM Splits` moves value between solo sections without ever changing either grand total.

### 11.5 Ordering
- Sections: **all solo groups first**, alphabetically (case-insensitive), **then all joint groups**, alphabetically by canonical label. `config.RM_ORDER` may hold an explicit list of solo names; names not in it follow alphabetically.
- Fee types within a section: `config.FEE_TYPE_ORDER` if provided, otherwise alphabetical. **The list is a display preference only** — a fee type absent from it must still appear, never be dropped. Assert that the set of fee types written equals the set present in the data.

---

## 12. VALIDATION GATE — `src/validate.py`

One `Issue` dataclass: `severity`, `category`, `location`, `message`, `action`. One collector that gathers **all** issues in a run — never stop at the first.

Severity classes:
- **Fatal** → generation aborts.
- **Reviewable** → generation proceeds, unresolved rows flow into `UNASSIGNED` (never dropped).

**Fatal** (generation is blocked):
- Wrong workbook cardinality in `01_Input/` or `02_Reference/` (0 or 2+ workbook files), unsupported `.xls`.
- Unreadable/invalid workbook, missing required sheet, missing/duplicate/undetected required headers.
- Input workbook contains a `Run Report` sheet (generated output fed back as input).
- Currency in `Currency (price)` absent from the FX table.
- FX rate blank, non-numeric, `<= 0`, or `HKD != 1.0`.
- `Split %` non-numeric / out of range / not summing to 100 per portfolio.
- Amount cell present but non-numeric, or European numeric format.
- Period reconciliation failures per §6.1.
- Aggregate `HKD Equivalent` vs `Trade Amount (PF)` delta above `config.RECON_BLOCK_PCT` (§7.3).
- Internal consistency failure: `Grand Total B != Grand Total C`, or a joint portfolio whose allocations do not sum back to its amount (§11.4).

**Reviewable** (generation continues):
- Contact absent from Mapping table B (auto-appended for manual RM completion).
- Contact present but RM unresolved (all rows blank).
- Counter portfolio absent from Mapping table C and mandate could not be inferred.
- Counter portfolio present with blank mandate.
- `Mandate` value not one of the three allowed labels.
- Counter-portfolio parsing problems that prevent RM attribution.

**Warning** (output IS produced, issues listed):
- FX rate outside a plausible band (`config.FX_SANITY_BANDS`, seeded with `USD: 7.5–8.1`; unknown currencies are not band-checked). This catches a decimal-point slip, which is the single most damaging silent error possible here.
- Parsed mandate code disagreeing with the `Mandate` column.
- Per-row `HKD Equivalent` reconciliation mismatch against the export HKD Equivalent column.
- `FX` came from the export when present; the Mapping.xlsx FX table is only a fallback when export FX is blank.
- Trailing totals-row reconciliation mismatch for any consumed amount column (warning only; the row is still skipped from processing).
- Rows with a counter portfolio but a blank/zero amount.
- `Portfolio Currency` ≠ `HKD` on some row.
- `Account` ≠ `Currency (price)` on some row.
- Filename carried no recognised period (fell back to the data).

**Info:** reversal row count, rows using the `Amount × Unit price` fallback, `HKD = 1.0` row auto-added, new `RM Splits` rows created, trailing totals row skipped, totals row reconciles, Mapping FX fallback rows used.

Every Fatal/Reviewable message must name **where** (sheet + cell/row) and **what to do**, in plain English a non-developer can act on. Write them as if the reader has never opened the code.

---

## 13. ONE-CLICK UX AND DOCUMENTATION

### 13.1 `RUN.bat`
Double-click → launches `python -m src.app` from the repo root, with a clear message if Python is missing. No console flags for the user to remember.

### 13.2 `src/app.py` — minimal tkinter window
Two buttons and a scrollable log pane. Nothing else. No settings UI, no file pickers, no wizard.
- **① Check inputs** — runs discovery, parsing, and the full validation gate; updates `Mapping.xlsx` with pre-filled to-do rows; writes the Issues workbook; shows Fatal/Reviewable counts, contacts needing RM input, and the full Issues workbook path.
- **② Generate output** — re-runs the check (never trust a stale check), aborts only on Fatal issues, and otherwise generates output while retaining Reviewable issues under `UNASSIGNED`.
- The log pane shows one line per stage with a ✅/⚠️/❌ marker. Also write the same log to `03_Output/logs/run_<timestamp>.log`.
- All heavy work runs off the UI thread so the window never freezes; the buttons disable during a run.

### 13.3 `docs/USER_GUIDE.md` — write it LAST, in Phase 8
Audience: a finance user who has never seen a terminal. Required sections:
1. **What this tool does** (5 lines).
2. **First-time setup** (install Python, `pip install -r requirements.txt`) with the exact commands.
3. **The monthly routine** — numbered, with the folder to drop the file in, the two buttons, and what "green" looks like.
4. **Before every run: verify the FX rates** — where they live, the direction convention stated as plainly as possible (*"1 USD = 7.8362 HKD"*, i.e. the number of HKD you get for one unit), and why a misplaced decimal point is the most dangerous error the tool cannot fully catch.
5. **When the tool blocks you** — a table: *message you see → what to fix → where to fix it*. One row per blocking category in §12.
6. **Adding a new RM / short code / counter portfolio / currency** — step by step with the highlighted-cell convention.
7. **Changing RM split percentages** — the `RM Splits` sheet, the 100%-per-portfolio rule, that percentages are per *portfolio* (the same pair can split differently on different accounts), and that editing one moves value between the solo sections of column C without ever changing the Grand Total.
8. **Understanding the output** — reproduce the §11.2 worked example verbatim, then explain in plain words:
   *Column B = "who is on the account": a shared account appears once, in its own joint section, at full value.*
   *Column C = "what each RM books individually": each RM's own section, plus their agreed share of every account they share. The joint sections are repeated in grey italic as a reminder only and are not added into the total — which is why both totals are the same number.*
9. **File naming** — link to `docs/DATE_FORMATS.md`, with the recommended convention (`RecurringFees_YYYY-MM.xlsx`) stated as the *easiest* option, not the only one.
10. **Troubleshooting / FAQ** — at minimum: Excel file locked, wrong month detected, output looks empty, totals don't match last month.

Keep it under ~4 pages. Screenshots are not required; describe what the user sees.

---

## 14. BUILD PHASES

Do **one phase per request**. After each, report in ≤5 lines and stop. Do not start the next phase unprompted.

| Phase | Deliverable | Done when |
|---|---|---|
| **0** | Answer §0.5 open questions. If a real export is present in the workspace, also **verify its actual header strings against §3.1 / §5 and list only the divergences** (names only — no values, per §0.6). **No code.** | I have replied |
| **1** | Skeleton: layout §2, `.gitignore` (§0.6), `config.py`, `styles.py`, `numbers.py`, `headers.py`, `requirements.txt`, pytest running | `pytest` green on numbers + headers tests |
| **2** | `period.py` + exhaustive table-driven tests for **every** format in §6.3 and every rejection in §6.4 | all format tests green |
| **3** | `counterparty.py` + table-driven tests covering **every row** of the §8 table plus 5 malformed inputs | all green |
| **4** | `io_excel.py`, `mapping.py`: read/write `Mapping.xlsx`, header-anywhere discovery, append + backup logic | round-trip tests green |
| **5** | `enrich.py`, `validate.py`: FX, HKD equivalent, RM, Mandate, full validation gate + Issue model | validation tests green, incl. one test per blocking rule |
| **6** | `splits.py`, `pivot.py`: RM group canonicalisation (§11.1), column B group-by (§11.3), column C uplift + memo (§11.4), invariant assertions | the §11.2 worked-example test green, plus invariant + ordering tests |
| **7** | `writer.py`: the 4 output sheets, all formatting, blue separators, Grand Total | golden-file test green |
| **8** | `app.py` + `RUN.bat` + `docs/USER_GUIDE.md` + `docs/DATE_FORMATS.md` | end-to-end run on the fixture works from the UI |

---

## 15. TESTS (`pytest`)

Build fixture workbooks **programmatically** in `tests/conftest.py` (a helper that writes a small `.xlsx` from a dict) — do not commit large binaries, do not paste sample rows into chat.

Mandatory coverage:
1. **Header resolution** — shuffled column order, extra unknown columns, renamed via synonyms, case/whitespace/NBSP variants, missing mandatory header (lists *all* missing at once), duplicate header.
2. **Date parsing** — one parametrised case per format in §6.3; one per rejection in §6.4; the DD/MM ambiguity paths (both resolvable and blocking); the full §6.1 reconciliation matrix.
3. **Counter portfolio** — every row of the §8 table, plus `""`, `None`, `"(EX)"`, `"ABCDEFG"`, `"12"`.
4. **Numbers** — `"2,917.8745"`, `"(1,234.56)"`, `"1,234.56-"`, `2917.8745`, `""`, `None`, `"abc"`, and the European-format rejection.
5. **FX validation** — missing currency, blank rate, text rate, zero, negative, `HKD != 1`, out-of-band USD warning.
6. **Mapping write-back** — new contact appended with blank highlighted RM; existing user values never overwritten; backup file created; rows never reordered or deleted.
7. **Splits** — default 50/50; custom 70/30; sum ≠ 100 blocks; negative blocks; text blocks; single-RM portfolio not required in the sheet; two RMs sharing two portfolios with *different* percentages each; the §10.3 conservation invariant on a randomised dataset.
8. **Group resolution** — `Benoit / Alain` and `Alain & Benoit` collapse to one canonical group; a three-RM group; casing preserved from first sighting.
9. **Pivot — the §11.2 worked example is a mandatory test**, asserted cell by cell: Alain `100 / 310`, Benoit `200 / 290`, joint `300 / 300` as memo, Grand Total `600 / 600`, Alain's Advisory row blank in B and `210.00` in C.
   Plus: section ordering (solos then joints), fee-type ordering, a fee type absent from `FEE_TYPE_ORDER` still appearing, an RM existing *only* in a joint group getting a solo section with a blank column B, changing a percentage 70/30 → 90/10 moving value between solo sections while both grand totals stay at 600, negative (reversal) amounts reducing the right bucket, and `Grand Total B == Grand Total C == Σ HKD Equivalent`.
10. **End-to-end golden file** — a fixture input → generated output compared cell-by-cell (values + key styles: bold, indent, number format, memo font, separator border colour) against a committed expected workbook built from invented data only (§0.6).
11. **Blocking gate** — for each blocking rule in §12, one test asserting no output workbook is produced and the Issue is raised with the right severity and a non-empty `action`.

---

## 16. DEFINITION OF DONE

- `pytest` fully green; every rule in §12 has at least one test.
- A fresh clone + `pip install -r requirements.txt` + double-click `RUN.bat` produces the output from the fixture input, with no manual steps.
- `grep` for hardcoded values finds none: no month name, year, currency code, RM name, short code, fee type, colour hex, or column letter outside `config.py` / `styles.py` / the `period.py` month-name table.
- Only one date-parsing entry point exists (`period.resolve_period` / `period.parse_date_token`) — verifiable by searching for `strptime`, `dateutil`, and manual `split("-")` on dates elsewhere.
- `docs/USER_GUIDE.md` and `docs/DATE_FORMATS.md` exist and match the shipped behaviour.
- The source input file in `01_Input/` is byte-identical after a run.
- **Confidentiality (§0.6) holds**, verified by these four checks:
  1. `git status --ignored` shows every file under `01_Input/`, `02_Reference/`, `03_Output/` as ignored; `git log --stat` contains no `.xlsx` outside `tests/fixtures/`.
  2. No fixture, test, doc, comment, docstring or error-message template contains anything but invented names and amounts.
  3. `grep -rniE "requests|urllib|http|socket|boto|azure|gspread" src/` returns nothing.
  4. The tool writes no file outside `01_Input/`, `02_Reference/`, `03_Output/` and the repo's own source tree.

---

## 17. FILE NAMING — SINGLE ENTRY POINT (`src/naming.py`)

`src/naming.py` is the **only** place in the codebase where generated file/folder names are built. No filename-producing f-string is allowed elsewhere.

Public API:
- `output_workbook_name(period)` → from `config.OUTPUT_NAME_TEMPLATE` (default `"Recurring_Fees_{yyyy}-{mm}.xlsx"`)
- `issues_workbook_name(period)`
- `mapping_workbook_name()`
- `backup_name(original_name, when)`
- `log_name(when)`
- `suggested_input_name(period)`

Placeholders resolved from `period.resolve_period()` result:
- `{yyyy}` `{yy}` `{mm}` `{m}` `{mon}` `{month}` `{MON}` `{MONTH}`
- `{mon}=Mar`, `{month}=March`

Rules:
1. Period is never hardcoded and never taken from system clock; it always comes from `resolve_period()`.
2. Changing `config.OUTPUT_NAME_TEMPLATE` propagates to generated names with no code edit.
3. On collision, move existing file to backup (§11); never append `(1)`, `(2)`.
4. Strip Windows-invalid filename characters `\ / : * ? " < > |` from any interpolated value.
5. Input file is never renamed. If input filename carries no recognised period, emit an Info issue: `Tip: rename your input file to <suggested_input_name> so the tool can cross-check the period (§6.1).`
6. Month-name placeholders must come from the same month-name table used by `period.py` parsing (single source of truth, no duplicate list).

Required tests:
- One test per placeholder.
- One test asserting a changed template propagates everywhere.
- One test asserting no module other than `naming.py`, `config.py`, and `tests/` contains the literal `.xlsx`.

---

## 18. MONTH-AGNOSTIC PIPELINE GUARANTEE

- Outside `src/period.py`, no module may hardcode month names, calendar labels, fixed years, or fixed date strings.
- Any period-sensitive behaviour must derive from the resolved period and/or row data, never from constants tied to one month.
- Required tests include:
  - a year-boundary scenario (`Dec -> Jan`) proving period logic blocks mixed-month data;
  - a month/day-count scenario proving invalid dates are rejected and valid dates from shorter months remain accepted.

## 19. OUTPUT DIRECTORY SINGLE-FILE RULE

- Every **Generate output** run must leave exactly one workbook in `03_Output/`: the generated output workbook.
- Before writing the new output workbook, delete any pre-existing `*.xlsx` in the `03_Output/` root.
- Never version output filenames in `03_Output/` (no `(1)`, timestamp suffixes, or backups in the root output folder).
- `03_Output/logs/` is excluded from this cleanup rule.

## 20. STRICT INPUT FOLDER CARDINALITY

- `01_Input/` must contain exactly one Excel workbook (`.xlsx` or `.xlsm`) for the monthly export.
- `02_Reference/` must contain exactly one Excel workbook for mapping/reference data.
- In both folders, ignore files starting with `~$` and ignore non-Excel files when counting.
- Validation behaviour:
  - `0` workbook files: block and name the folder + expected content.
  - `2+` workbook files: block and name the folder + list the workbook filenames found.
- Never silently choose one file (including "newest" heuristics).

## 21. NO-INSTALL EXECUTABLE DELIVERY

- A packaged Windows `.exe` build must include the full pipeline:
  - GUI startup,
  - **Check inputs**,
  - **Generate output**,
  - all Python/runtime dependencies bundled.
- Build documentation must state:
  - the exact build command/script used to produce the executable;
  - the exact files/folders that must be shipped next to the executable for portable use.

## 22. CONTACT/RM TABLE WRITE-BACK RULES

- New contacts discovered during validation are written to Mapping `Sheet1` `Contact/RM` as **short code only**.
- Numbered variants (e.g. `AAA2`) are not persisted as separate contacts if the base short code (`AAA`) already exists.
- For genuinely new contacts, the `RM` cell is left blank for manual completion (never guessed).
- End-of-run notification is mandatory:
  - explicitly list contacts added in this run with no RM yet;
  - show this list in the GUI;
  - write the same list to `03_Output/logs/`.

## 23. COUNTER PORTFOLIO / MANDATE AUTO-FILL (SHEET1 K/L)

- Source of truth is `Table Export` column E (`Counter portfolio`): every distinct value must exist in Mapping `Sheet1` column K.
- Bare and parenthesised variants are distinct entries (e.g. `AAA` and `AAA (EX)` are both valid and separate).
- Mandate auto-fill for new column-K entries follows this strict priority:
  1. parenthesised tag on the counter portfolio itself:
     - `(EX) -> Execution Only`
     - `(AD) -> Advisory`
     - `(DI) -> Discretionary`
  2. if no tag is present, parse the long code token from the export row and map `EX/AD/DI` with the same table;
  3. if no mandate token can be derived, leave column L blank and include the portfolio in the end-of-run manual-input notification.
- The tag-to-label mapping must live in exactly one reusable public function (single source of truth).
