#!/usr/bin/env python3
"""
Divvy reconciliation engine (Python / real-.xlsx version).

Mirror of divvy.js, for environments that HAVE Python + openpyxl (e.g. the
Claude mobile/cloud sandbox). Reads the real .xlsx natively and writes a real
.xlsx.

Input: an .xlsx whose first sheet holds two side-by-side tables:
  Columns A-G = "NetSuite's balance sheet for Divvy"
      A Account | B Type | C Date | D Document Number | E Name | F Clr | G Amount
  Columns K-P = "Divvy's spend"
      K Date(UTC) | L Cleared Time (MT) | M First | N Last | O Clean Merchant | P Amount

Reconcile: column F (Clr, positive) vs column P (Amount, negative) by ABSOLUTE
value, 1:1. The two tables are independent lists, so values are matched, not
rows. Ties (equal amounts) are broken by best MERCHANT match (E vs O), then by
nearest date (C vs K). Matched -> a pair sharing a Match ID; unmatched on either
side = a discrepancy between the two systems.

Output: a real .xlsx with sheets Matched | NetSuite Only | Divvy Only | Summary.
Excel date serials are rendered as readable dates.

Usage: python divvy.py "<input.xlsx>" ["<output.xlsx>"]
"""
import sys, os, re
from datetime import datetime, date, timedelta

EXCEL_EPOCH = datetime(1899, 12, 30)
COL = {"account":0,"type":1,"date":2,"doc":3,"name":4,"clr":5,"amount":6,
       "dUTC":10,"dMT":11,"first":12,"last":13,"merch":14,"pamt":15}

# --------------------------------------------------------------------------- #
def load_grid(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = []
    for r in ws.iter_rows(values_only=True):
        rows.append(list(r))
    return rows

def to_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").replace("$", "").strip())
    except Exception:
        return None

def to_serial(v):
    """Comparable day number for date-proximity, from a serial or a datetime."""
    if isinstance(v, (datetime, date)):
        dt = v if isinstance(v, datetime) else datetime(v.year, v.month, v.day)
        return (dt - EXCEL_EPOCH).total_seconds() / 86400.0
    return to_num(v)

def excel_date(v, with_time=False):
    if v is None or v == "":
        return ""
    if isinstance(v, (datetime, date)):
        dt = v if isinstance(v, datetime) else datetime(v.year, v.month, v.day)
    else:
        s = to_num(v)
        if s is None:
            return str(v)
        dt = EXCEL_EPOCH + timedelta(days=s)
    if with_time and not (dt.hour == 0 and dt.minute == 0):
        return dt.strftime("%Y-%m-%d %H:%M")
    return dt.strftime("%Y-%m-%d")

def cellv(row, idx):
    return row[idx] if idx < len(row) else None

def norm_merch(s):
    s = (s or "")
    s = re.sub(r"[^a-z0-9 ]", " ", str(s).lower())
    s = re.sub(r"\b(inc|llc|co|company|corp|com|the)\b", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def merch_score(a, b):
    x, y = norm_merch(a), norm_merch(b)
    if not x or not y:
        return 0
    if x == y:
        return 100
    if x in y or y in x:
        return 80
    xs, ys = set(x.split(" ")), set(y.split(" "))
    inter = len(xs & ys)
    uni = len(xs | ys)
    return round(60 * inter / uni) if uni else 0

def quality(sc):
    return ("Exact merchant" if sc >= 100 else "Strong merchant" if sc >= 60
            else "Partial merchant" if sc > 0 else "Amount only")

# --------------------------------------------------------------------------- #
def reconcile(path):
    rows = load_grid(path)
    netsuite, divvy = [], []
    for rn in range(1, len(rows)):  # skip header row 0
        r = rows[rn]
        f = to_num(cellv(r, COL["clr"]))
        if f is not None:
            netsuite.append({"amt": f, "name": cellv(r, COL["name"]) or "", "date": cellv(r, COL["date"]),
                             "type": cellv(r, COL["type"]) or "", "account": cellv(r, COL["account"]) or "",
                             "doc": cellv(r, COL["doc"]) or "", "gamt": cellv(r, COL["amount"]),
                             "match": "Open", "matchId": "", "partner": None, "score": 0})
        p = to_num(cellv(r, COL["pamt"]))
        if p is not None:
            divvy.append({"amt": p, "merch": cellv(r, COL["merch"]) or "", "dUTC": cellv(r, COL["dUTC"]),
                          "dMT": cellv(r, COL["dMT"]), "first": cellv(r, COL["first"]) or "",
                          "last": cellv(r, COL["last"]) or "", "match": "Open", "matchId": "",
                          "partner": None, "score": 0})

    def key(v):
        return round(abs(v), 2)
    pool = {}
    for i, d in enumerate(divvy):
        pool.setdefault(key(d["amt"]), []).append(i)

    seq = 0
    for n in sorted(netsuite, key=lambda n: -abs(n["amt"])):
        cands = [i for i in pool.get(key(n["amt"]), []) if divvy[i]["match"] == "Open"]
        if not cands:
            continue
        nd = to_serial(n["date"]) or 0
        cands.sort(key=lambda i: (-merch_score(n["name"], divvy[i]["merch"]),
                                  abs((to_serial(divvy[i]["dUTC"]) or 0) - nd)))
        j = cands[0]
        seq += 1
        mid = "M%03d" % seq
        sc = merch_score(n["name"], divvy[j]["merch"])
        n["match"], n["matchId"], n["partner"], n["score"] = "Matched", mid, j, sc
        divvy[j]["match"], divvy[j]["matchId"], divvy[j]["partner"], divvy[j]["score"] = "Matched", mid, netsuite.index(n), sc

    return netsuite, divvy, seq

# --------------------------------------------------------------------------- #
def write_xlsx(path, netsuite, divvy, seq, out_path):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font
    from openpyxl.utils import get_column_letter

    GREEN = PatternFill("solid", fgColor="E2EFDA")
    ORANGE = PatternFill("solid", fgColor="FCE4D6")
    YELLOW = PatternFill("solid", fgColor="FFF2CC")
    HDR = PatternFill("solid", fgColor="DDEBF7")
    bold = Font(bold=True)
    NUMFMT = "#,##0.00;(#,##0.00)"

    def style_header(ws, ncols):
        for c in range(1, ncols + 1):
            ws.cell(1, c).fill = HDR
            ws.cell(1, c).font = bold

    def fill_row(ws, r, ncols, fill, numcols):
        for c in range(1, ncols + 1):
            ws.cell(r, c).fill = fill
        for c in numcols:
            ws.cell(r, c).number_format = NUMFMT

    matched = [n for n in netsuite if n["match"] == "Matched"]
    open_n = [n for n in netsuite if n["match"] == "Open"]
    open_d = [d for d in divvy if d["match"] == "Open"]
    s = lambda a: round(sum(x["amt"] for x in a), 2)

    wb = Workbook()

    ws = wb.active
    ws.title = "Matched"
    ws.append(["Match ID","Match Quality","NetSuite Name","NetSuite Date","Type","Clr (F)",
               "Divvy Merchant","Divvy Date (UTC)","Cardholder","Amount (P)"])
    style_header(ws, 10)
    for n in matched:
        d = divvy[n["partner"]]
        ws.append([n["matchId"], quality(n["score"]), n["name"], excel_date(n["date"]), n["type"], n["amt"],
                   d["merch"], excel_date(d["dUTC"], True), (str(d["first"]) + " " + str(d["last"])).strip(), d["amt"]])
        fill_row(ws, ws.max_row, 10, GREEN, [6, 10])
    for i, w in enumerate([10, 16, 24, 14, 14, 13, 22, 18, 18, 13], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    ns = wb.create_sheet("NetSuite Only")
    ns.append(["Account", "Type", "Date", "Document Number", "Name", "Clr (F)", "Amount (G)"])
    style_header(ns, 7)
    for n in open_n:
        ns.append([n["account"], n["type"], excel_date(n["date"]), n["doc"], n["name"],
                   n["amt"], to_num(n["gamt"])])
        fill_row(ns, ns.max_row, 7, ORANGE, [6, 7])
        ns.cell(ns.max_row, 5).font = bold
    for i, w in enumerate([16, 16, 12, 18, 22, 13, 13], start=1):
        ns.column_dimensions[get_column_letter(i)].width = w
    ns.freeze_panes = "A2"

    dv = wb.create_sheet("Divvy Only")
    dv.append(["Date (UTC)", "Cleared Time (MT)", "First Name", "Last Name", "Clean Merchant", "Amount (P)"])
    style_header(dv, 6)
    for d in open_d:
        dv.append([excel_date(d["dUTC"], True), excel_date(d["dMT"], True), d["first"], d["last"],
                   d["merch"], d["amt"]])
        fill_row(dv, dv.max_row, 6, YELLOW, [6])
    for i, w in enumerate([18, 18, 14, 14, 24, 13], start=1):
        dv.column_dimensions[get_column_letter(i)].width = w
    dv.freeze_panes = "A2"

    sm = wb.create_sheet("Summary")
    sum_rows = [
        ("Divvy Reconciliation", ""),
        ("Source file", os.path.basename(path)),
        ("Reconciled", "column F (Clr, NetSuite) vs column P (Amount, Divvy), by absolute value"),
        ("", ""),
        ("NetSuite (A-G) entries", len(netsuite)),
        ("  Sum of Clr (F)", s(netsuite)),
        ("Divvy (K-P) entries", len(divvy)),
        ("  Sum of Amount (P)", s(divvy)),
        ("", ""),
        ("Matched pairs", seq),
        ("  Matched Clr total (F)", s(matched)),
        ("  Matched Amount total (P)", round(sum(divvy[n["partner"]]["amt"] for n in matched), 2)),
        ("", ""),
        ("NetSuite-only (unmatched F)", len(open_n)),
        ("  total", s(open_n)),
        ("Divvy-only (unmatched P)", len(open_d)),
        ("  total", s(open_d)),
        ("", ""),
        ("Difference (Sum F + Sum P)", round(s(netsuite) + s(divvy), 2)),
        ("  (= total of unmatched items; the reconciliation gap)", ""),
    ]
    for i, (k, v) in enumerate(sum_rows):
        sm.append([k, v])
        sm.cell(sm.max_row, 1).font = Font(bold=True, size=13) if i == 0 else bold
        if isinstance(v, (int, float)):
            sm.cell(sm.max_row, 2).number_format = NUMFMT
    sm.column_dimensions["A"].width = 40
    sm.column_dimensions["B"].width = 30

    wb.save(out_path)
    return matched, open_n, open_d

# --------------------------------------------------------------------------- #
def main():
    if len(sys.argv) < 2:
        print("Usage: python divvy.py <input.xlsx> [output.xlsx]")
        sys.exit(1)
    in_path = sys.argv[1]
    netsuite, divvy, seq = reconcile(in_path)
    out_path = sys.argv[2] if len(sys.argv) > 2 else \
        os.path.join(os.path.dirname(in_path), re.sub(r"\.[^.]+$", "", os.path.basename(in_path)) + "_Reconciled.xlsx")
    matched, open_n, open_d = write_xlsx(in_path, netsuite, divvy, seq, out_path)
    f = lambda n: "%0.2f" % n
    sF = sum(n["amt"] for n in netsuite)
    sP = sum(d["amt"] for d in divvy)
    print("NetSuite (A-G)     :", len(netsuite), "entries, sum F", f(sF))
    print("Divvy (K-P)        :", len(divvy), "entries, sum P", f(sP))
    print("Matched pairs      :", seq)
    print("NetSuite-only      :", len(open_n), " total", f(sum(n["amt"] for n in open_n)))
    print("Divvy-only         :", len(open_d), " total", f(sum(d["amt"] for d in open_d)))
    print("Difference (F+P)   :", f(sF + sP), "  <- equals total of unmatched items")
    print("Output written     :", out_path)

if __name__ == "__main__":
    main()
