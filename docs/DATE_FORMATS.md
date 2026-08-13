# Accepted date formats

## Formats currently accepted
| Example | Meaning |
|---|---|
| `2026-03` | Year-month |
| `202603` | Compact year-month |
| `2026-03-15` | ISO date |
| `15-03-2026` | Day-month-year |
| `03-15-2026` | Month-day-year |
| `Mar 2026` | Month name + year |
| `2026 Mar` | Year + month name |
| `15 mars 2026` | Day + French month + year |

## Formats NOT recognised
| Example | What the user sees |
|---|---|
| `Q1 2026` | Fallback to the data period |
| `2026-W12` | Fallback to the data period |
| `2026-074` | Fallback to the data period |
| `2026-III` | Fallback to the data period |
| `45678` | Fallback to the data period |
| `15th March 2026` | Fallback to the data period |
| `2026 март` | Fallback to the data period |
| `2026` | Fallback to the data period |

## Two-digit years
`00`–`79` map to `2000`–`2079`. `80`–`99` map to `1980`–`1999`.

## DD/MM ambiguity rule
If both interpretations are possible, the tool uses the data period when it can. Otherwise it blocks and asks for an unambiguous filename such as `YYYY-MM` or `YYYY-MM-DD`.

## Single entry point
`period.resolve_period()` is the only date parsing entry point in the codebase.
