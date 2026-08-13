# Recurring Fees User Guide

## What this tool does
- Drop one monthly export into `01_Input/`.
- Click **Check inputs** to validate the file and update `02_Reference/Mapping.xlsx`.
- Fix any blocking items in the highlighted cells.
- Click **Generate output** to create the formatted workbook in `03_Output/`.
- The source export is never modified.

## First-time setup
### End user
1. Copy the whole folder to the target machine.
2. Double-click `RecurringFeesAutomation.exe`.

If Windows SmartScreen warns that the app is unsigned, click **More info** then **Run anyway**.

### Developer setup
1. Install Python 3.11+.
2. Open a terminal in the project folder.
3. Run:

```bat
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## The monthly routine
1. Put exactly one `.xlsx` or `.xlsm` export in `01_Input/`.
2. Open the app with `RUN.bat`.
3. Click **Check inputs**.
4. Fix any blocking items in `Mapping.xlsx` or the export.
5. Click **Generate output** when the log turns green.

## Before every run: verify the FX rates
The FX table lives in `02_Reference/Mapping.xlsx`. The number means `1 USD = 7.8362 HKD` — the HKD you get for one unit of currency. A misplaced decimal point is the most dangerous error because it changes every converted amount.

## When the tool blocks you
| Message you see | What to fix | Where to fix it |
|---|---|---|
| Missing input file | Add one monthly export | `01_Input/` |
| Multiple input files | Keep only one export | `01_Input/` |
| Header problem | Fix the export headers | Source workbook |
| Blank FX / RM / Mandate | Fill the highlighted cell | `02_Reference/Mapping.xlsx` |
| Unknown contact / currency / portfolio | Add the missing key | `02_Reference/Mapping.xlsx` |

## Adding a new RM / short code / counter portfolio / currency
Open `02_Reference/Mapping.xlsx`, add the missing key in the correct table, and fill the highlighted blank cell. Then run **Check inputs** again.

## Changing RM split percentages
Use the `RM Splits` sheet in `02_Reference/Mapping.xlsx`. Percentages are per portfolio, not per RM pair. Editing one row moves value between the solo sections of column C without changing the Grand Total.

## Understanding the output
Column B shows who is on the account: shared accounts appear once, in their own joint section, at full value. Column C shows what each RM books individually: each RM’s own section plus their agreed share of shared accounts. Joint sections repeat in grey italic as a memo only.

## File naming
See [DATE_FORMATS.md](<C:/Users/MaximeGruez/Documents/Recurring Fee Project/docs/DATE_FORMATS.md>) for accepted names. The easiest convention is `RecurringFees_YYYY-MM.xlsx`.

## Troubleshooting / FAQ
- Excel file locked: close the workbook and rerun.
- Wrong month detected: rename the file with the correct month.
- Output looks empty: check the RM mapping and split rows.
- Totals do not match last month: recheck the FX table and split percentages.
