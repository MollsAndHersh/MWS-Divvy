# Divvy reconciliation skill

A Claude **Agent Skill** (`/divvy`) that reconciles a [Divvy](https://getdivvy.com)
card-spend export against the corresponding **NetSuite** balance-sheet detail.

## What it does
Give it an `.xlsx` whose first sheet holds two side-by-side tables:

- **Columns A–G — NetSuite's balance sheet for Divvy**
  `Account · Type · Date · Document Number · Name · Clr (F) · Amount`
- **Columns K–P — Divvy's spend**
  `Date(UTC) · Cleared Time(MT) · First · Last · Clean Merchant · Amount (P)`

It reconciles **column F (Clr)** against **column P (Amount)** by absolute value,
1:1. The two tables are independent lists, so values are matched (not rows); when
amounts tie, the best **merchant** match breaks the tie, then the nearest **date**.
The result is a workbook with four sheets:

- **Matched** — paired NetSuite ↔ Divvy rows, with a match-quality label
- **NetSuite Only** — cleared entries with no Divvy spend
- **Divvy Only** — Divvy spend NetSuite hasn't cleared
- **Summary** — totals and the reconciliation gap (`Sum F + Sum P`)

## Two engines (same preference mechanism as the landed-cost skill)
- **`divvy.py`** (preferred) — Python + `openpyxl`; reads and writes a real
  `.xlsx`. Used in the Claude cloud sandbox / any machine with Python.
- **`divvy.js`** (fallback) — dependency-free Node; reads the real `.xlsx` via a
  built-in zip reader and writes a SpreadsheetML `.xls` that Excel opens.

`SKILL.md` instructs Claude to prefer Python and fall back to Node.

## Usage
Run `/divvy` and provide the spreadsheet, or run an engine directly:
```
python .claude/skills/divvy/divvy.py "June 2026 Divvy.xlsx"
node   .claude/skills/divvy/divvy.js "June 2026 Divvy.xlsx"
```

> This repo contains **only the skill code** — no spreadsheets or data are
> committed (see `.gitignore`).
