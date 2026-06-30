---
name: divvy
description: Reconcile a Divvy spend export against the NetSuite balance sheet. Use when the user runs /divvy and provides (drags in) an .xlsx that holds two side-by-side tables — NetSuite's balance sheet for Divvy in columns A-G and Divvy's spend in columns K-P. Matches column F (Clr) against column P (Amount) by absolute value 1:1, breaking ties by merchant then date, and writes an annotated workbook (Matched / NetSuite Only / Divvy Only / Summary) that surfaces the discrepancies between the two systems.
---

# Divvy — reconcile NetSuite vs Divvy spend

## What this does
Takes an `.xlsx` with two side-by-side tables on one sheet and reconciles them:

- **Columns A-G = "NetSuite's balance sheet for Divvy"**
  `A Account | B Type | C Date | D Document Number | E Name | F Clr | G Amount`
  (column **F / Clr** is positive)
- **Columns K-P = "Divvy's spend"**
  `K Date(UTC) | L Cleared Time (MT) | M First | N Last | O Clean Merchant | P Amount`
  (column **P / Amount** is negative)

**Reconcile = match F against P by ABSOLUTE value, 1:1.** The two tables are
independent lists of different lengths, so values are matched, not rows. When
several entries share an amount, the tie is broken by best **merchant** match
(E vs O), then by **nearest date** (C vs K). A match = a pair sharing a Match ID.
Anything unmatched on either side is a **discrepancy** between the two systems.

Tie-out: matched pairs net to zero (F + P = 0 each), so the total of all
unmatched items equals `Sum F + Sum P` — the reconciliation gap. The engine
prints this; confirm it agrees before trusting the result.

## How to run it — pick the engine that fits the environment
Find the input file (the spreadsheet the user dragged in or named this turn) and
run ONE engine. **Prefer Python** when it is available with `openpyxl` (the
mobile / cloud sandbox, most Linux/Mac setups) — it reads and writes a real
`.xlsx`. Fall back to Node only where Python/openpyxl is missing (e.g. a bare
Windows desktop); the Node engine reads the real `.xlsx` too (it has a built-in
zip reader) and writes a SpreadsheetML `.xls` that Excel opens natively.

1. **Python (preferred — real .xlsx in and out):**
   ```
   python "<SKILL_DIR>/divvy.py" "<INPUT FILE PATH>"
   ```
   Output defaults to `<name>_Reconciled.xlsx` next to the input.
   - If `python` is missing try `python3`. If `openpyxl` is missing, install it
     (`pip install openpyxl`) or use the Node engine.

2. **Node (fallback — reads .xlsx, writes SpreadsheetML .xls):**
   ```
   node "<SKILL_DIR>/divvy.js" "<INPUT FILE PATH>"
   ```
   Output defaults to `<name>_Reconciled.xls`.

Replace `<SKILL_DIR>` with this file's folder. Pass a second argument to choose
the output path.

After running, **report the console summary**, leading with the tie-out:
matched pairs, NetSuite-only count + total, Divvy-only count + total, and the
`Difference (F+P)` which must equal the total of the unmatched items. Point the
user at the NetSuite-only and Divvy-only sheets — those are the items to chase.

## Output file
Four worksheets:
- **Matched** — one row per pair: Match ID, Match Quality (Exact / Strong /
  Partial merchant / Amount only), the NetSuite side (Name, Date, Type, Clr) and
  the Divvy side (Merchant, Date, Cardholder, Amount). Shaded green.
- **NetSuite Only** — NetSuite (A-G) entries with no matching Divvy spend.
  Shaded orange.
- **Divvy Only** — Divvy (K-P) spend with no matching NetSuite entry. Shaded
  yellow.
- **Summary** — counts, sums of F and P, matched totals, both unmatched totals,
  and the `Sum F + Sum P` gap.

Excel date serials (e.g. `46184.18`) are rendered as readable dates; Divvy
date/time columns include the time.

## Input assumptions & limits
- Expects the fixed column layout above (NetSuite A-G, Divvy K-P) with a header
  in row 1 and data from row 2. Reads the first worksheet.
- Matching is **by absolute amount**, with merchant + date only used to break
  ties between equal amounts — by design. It is a heuristic reconciliation, not
  a keyed one; unmatched items on both sides are surfaced rather than forced.
