#!/usr/bin/env node
/*
 * Divvy reconciliation engine (Node fallback — no Python needed).
 *
 * Input : an .xlsx where ONE sheet holds two side-by-side tables:
 *   Columns A-G  = "NetSuite's balance sheet for Divvy"
 *       A Account | B Type | C Date | D Document Number | E Name | F Clr | G Amount
 *   Columns K-P  = "Divvy's spend"
 *       K Date(UTC) | L Cleared Time (MT) | M First | N Last | O Clean Merchant | P Amount
 *
 * Reconcile: column F (Clr, positive) against column P (Amount, negative) by
 *   ABSOLUTE value, 1:1. The two tables are independent lists (different
 *   lengths), so we match values, not rows. When several entries share an
 *   amount, the tie is broken by best MERCHANT match (E vs O), then nearest
 *   date (C vs K). Matched -> a pair sharing a Match ID. Unmatched on either
 *   side = a discrepancy between the two systems.
 *
 * Output: a SpreadsheetML workbook (opens in Excel) with sheets:
 *   Matched | NetSuite Only | Divvy Only | Summary
 *   (Date serials rendered as readable dates.) The Python engine (divvy.py)
 *   writes a real .xlsx; this Node fallback writes SpreadsheetML .xls.
 *
 * Usage: node divvy.js "<input.xlsx>" ["<output.xls>"]
 */
"use strict";
const fs = require("fs");
const path = require("path");
const zlib = require("zlib");

const inPath = process.argv[2];
if (!inPath) { console.error("Usage: node divvy.js <input.xlsx> [output.xls]"); process.exit(1); }

// ---- minimal ZIP reader (central-directory based) --------------------------
function readZip(buf){
  let eocd = -1;
  for (let i = buf.length - 22; i >= 0; i--) { if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) throw new Error("Not a .xlsx (zip) file");
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  const files = {};
  for (let n = 0; n < count; n++) {
    if (buf.readUInt32LE(off) !== 0x02014b50) break;
    const method = buf.readUInt16LE(off + 10);
    const compSize = buf.readUInt32LE(off + 20);
    const nameLen = buf.readUInt16LE(off + 28);
    const extraLen = buf.readUInt16LE(off + 30);
    const commentLen = buf.readUInt16LE(off + 32);
    const lho = buf.readUInt32LE(off + 42);
    const name = buf.toString("utf8", off + 46, off + 46 + nameLen);
    const lNameLen = buf.readUInt16LE(lho + 26);
    const lExtraLen = buf.readUInt16LE(lho + 28);
    const dataStart = lho + 30 + lNameLen + lExtraLen;
    const comp = buf.subarray(dataStart, dataStart + compSize);
    let data;
    if (method === 0) data = comp;
    else if (method === 8) data = zlib.inflateRawSync(comp);
    else throw new Error("Unsupported zip compression method " + method);
    files[name] = data.toString("utf8");
    off += 46 + nameLen + extraLen + commentLen;
  }
  return files;
}

// ---- read first worksheet into a grid[row][col] ----------------------------
function unesc(s){return s.replace(/&amp;/g,"&").replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&quot;/g,'"').replace(/&#39;/g,"'").replace(/&apos;/g,"'");}
function colToIdx(c){let n=0;for(const ch of c)n=n*26+(ch.charCodeAt(0)-64);return n-1;}
function loadGrid(xlsxPath){
  const files = readZip(fs.readFileSync(xlsxPath));
  const ssXml = files["xl/sharedStrings.xml"] || "";
  const strings = [...ssXml.matchAll(/<si>([\s\S]*?)<\/si>/g)]
    .map(m => [...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(t => unesc(t[1])).join(""));
  // first worksheet by sheet1.xml (workbook order); fall back to any worksheet
  const sheetName = files["xl/worksheets/sheet1.xml"] ? "xl/worksheets/sheet1.xml"
    : Object.keys(files).find(k => /^xl\/worksheets\/sheet\d+\.xml$/.test(k));
  const sheet = files[sheetName];
  const grid = {}; let maxRow = 0;
  for (const r of sheet.matchAll(/<row[^>]*r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g)) {
    const rn = parseInt(r[1]);
    for (const c of r[2].matchAll(/<c r="([A-Z]+)\d+"(?:[^>]*t="([^"]*)")?[^>]*>(?:<v>([\s\S]*?)<\/v>|<is>([\s\S]*?)<\/is>)?<\/c>/g)) {
      const ci = colToIdx(c[1]); let val = "";
      if (c[3] !== undefined) val = (c[2] === "s") ? (strings[parseInt(c[3])] || "") : unesc(c[3]);
      else if (c[4] !== undefined) val = [...c[4].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(t => unesc(t[1])).join("");
      (grid[rn] = grid[rn] || {})[ci] = val;
      if (rn > maxRow) maxRow = rn;
    }
  }
  return { grid, maxRow };
}

// ---- helpers ---------------------------------------------------------------
const COL = { account:0, type:1, date:2, doc:3, name:4, clr:5, amount:6,    // A-G
              dUTC:10, dMT:11, first:12, last:13, merch:14, pamt:15 };       // K-P
const num = v => (v === "" || v == null || isNaN(parseFloat(v))) ? null : parseFloat(v);
function excelDate(serial, withTime){
  const s = num(serial); if (s == null) return (serial == null ? "" : String(serial));
  const d = new Date(Math.round((s - 25569) * 86400000));
  const p = n => String(n).padStart(2, "0");
  const base = d.getUTCFullYear() + "-" + p(d.getUTCMonth()+1) + "-" + p(d.getUTCDate());
  if (!withTime || (s % 1 === 0)) return base;
  return base + " " + p(d.getUTCHours()) + ":" + p(d.getUTCMinutes());
}
function normMerch(s){ return (s || "").toLowerCase().replace(/[^a-z0-9 ]/g, " ").replace(/\b(inc|llc|co|company|corp|com|the)\b/g, " ").replace(/\s+/g, " ").trim(); }
function merchScore(a, b){
  const x = normMerch(a), y = normMerch(b);
  if (!x || !y) return 0;
  if (x === y) return 100;
  if (x.includes(y) || y.includes(x)) return 80;
  const xs = new Set(x.split(" ")), ys = new Set(y.split(" "));
  let inter = 0; for (const t of xs) if (ys.has(t)) inter++;
  const uni = new Set([...xs, ...ys]).size;
  return uni ? Math.round(60 * inter / uni) : 0;
}
const quality = sc => sc >= 100 ? "Exact merchant" : sc >= 60 ? "Strong merchant" : sc > 0 ? "Partial merchant" : "Amount only";

// ---- extract the two tables ------------------------------------------------
const { grid, maxRow } = loadGrid(inPath);
const netsuite = [], divvy = [];
for (let rn = 2; rn <= maxRow; rn++) {
  const g = grid[rn] || {};
  const f = num(g[COL.clr]);
  if (f != null) netsuite.push({ rn, amt: f, name: g[COL.name]||"", date: g[COL.date]||"",
    type: g[COL.type]||"", account: g[COL.account]||"", doc: g[COL.doc]||"", gamt: g[COL.amount]||"" });
  const p = num(g[COL.pamt]);
  if (p != null) divvy.push({ rn, amt: p, merch: g[COL.merch]||"", dUTC: g[COL.dUTC]||"",
    dMT: g[COL.dMT]||"", first: g[COL.first]||"", last: g[COL.last]||"" });
}

// ---- reconcile: |F| == |P|, tie-break by merchant then nearest date --------
const key = v => Math.abs(v).toFixed(2);
const pool = {}; divvy.forEach((d, i) => { (pool[key(d.amt)] = pool[key(d.amt)] || []).push(i); });
netsuite.forEach(n => { n.match = "Open"; }); divvy.forEach(d => { d.match = "Open"; });
let seq = 0;
const order = [...netsuite].sort((a, b) => Math.abs(b.amt) - Math.abs(a.amt));
for (const n of order) {
  const q = (pool[key(n.amt)] || []).filter(i => divvy[i].match === "Open");
  if (!q.length) continue;
  q.sort((ia, ib) => {
    const sa = merchScore(n.name, divvy[ia].merch), sb = merchScore(n.name, divvy[ib].merch);
    if (sb !== sa) return sb - sa;
    const da = Math.abs((num(divvy[ia].dUTC) || 0) - (num(n.date) || 0));
    const db = Math.abs((num(divvy[ib].dUTC) || 0) - (num(n.date) || 0));
    return da - db;
  });
  const j = q[0], d = divvy[j];
  const id = "M" + String(++seq).padStart(3, "0");
  const sc = merchScore(n.name, d.merch);
  n.match = "Matched"; n.matchId = id; n.partner = j; n.score = sc;
  d.match = "Matched"; d.matchId = id; d.partner = netsuite.indexOf(n); d.score = sc;
}

// ---- tallies ---------------------------------------------------------------
const sum = a => a.reduce((s, x) => s + x.amt, 0);
const matchedN = netsuite.filter(n => n.match === "Matched");
const openN = netsuite.filter(n => n.match === "Open");
const openD = divvy.filter(d => d.match === "Open");
const fmt = n => n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

// ---- write SpreadsheetML ---------------------------------------------------
function esc(s){return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");}
function cell(v, style){
  const s = style ? ` ss:StyleID="${style}"` : "";
  if (typeof v === "number" && isFinite(v)) return `<Cell${s}><Data ss:Type="Number">${v}</Data></Cell>`;
  if (v === "" || v == null) return `<Cell${s}/>`;
  return `<Cell${s}><Data ss:Type="String">${esc(v)}</Data></Cell>`;
}
const row = cs => `<Row>${cs.join("")}</Row>`;
function sheet(name, headerCells, dataRows){
  return ` <Worksheet ss:Name="${name}">\n  <Table>\n   ${row(headerCells)}\n   ${dataRows.join("\n   ")}\n  </Table>\n </Worksheet>`;
}

const H = h => cell(h, "hdr");
const matchedRows = matchedN.map(n => {
  const d = divvy[n.partner];
  return row([
    cell(n.matchId, "ok"), cell(quality(n.score), "ok"),
    cell(n.name, "ok"), cell(excelDate(n.date), "ok"), cell(n.type, "ok"), cell(n.amt, "okn"),
    cell(d.merch, "ok"), cell(excelDate(d.dUTC, true), "ok"), cell((d.first+" "+d.last).trim(), "ok"), cell(d.amt, "okn"),
  ]);
});
const nsOnlyRows = openN.map(n => row([
  cell(n.account, "warn"), cell(n.type, "warn"), cell(excelDate(n.date), "warn"),
  cell(n.doc, "warn"), cell(n.name, "warn"), cell(n.amt, "warnn"), cell(num(n.gamt) ?? n.gamt, "warnn"),
]));
const dvOnlyRows = openD.map(d => row([
  cell(excelDate(d.dUTC, true), "info"), cell(excelDate(d.dMT, true), "info"),
  cell(d.first, "info"), cell(d.last, "info"), cell(d.merch, "info"), cell(d.amt, "infon"),
]));

const sumRows = [
  ["Divvy Reconciliation", ""],
  ["Source file", path.basename(inPath)],
  ["Reconciled", "column F (Clr, NetSuite) vs column P (Amount, Divvy), by absolute value"],
  ["", ""],
  ["NetSuite (A-G) entries", netsuite.length],
  ["  Sum of Clr (F)", sum(netsuite)],
  ["Divvy (K-P) entries", divvy.length],
  ["  Sum of Amount (P)", sum(divvy)],
  ["", ""],
  ["Matched pairs", seq],
  ["  Matched Clr total (F)", sum(matchedN)],
  ["  Matched Amount total (P)", sum(matchedN.map(n => divvy[n.partner]))],
  ["", ""],
  ["NetSuite-only (unmatched F)", openN.length],
  ["  total", sum(openN)],
  ["Divvy-only (unmatched P)", openD.length],
  ["  total", sum(openD)],
  ["", ""],
  ["Difference (Sum F + Sum P)", sum(netsuite) + sum(divvy)],
  ["  (= total of unmatched items; the reconciliation gap)", ""],
].map((r, i) => row([cell(r[0], i === 0 ? "title" : "lbl"), cell(typeof r[1] === "number" ? r[1] : r[1], typeof r[1] === "number" ? "num" : undefined)]));

const styles = `<Styles>
 <Style ss:ID="Default"><Alignment ss:Vertical="Bottom"/></Style>
 <Style ss:ID="hdr"><Font ss:Bold="1"/><Interior ss:Color="#DDEBF7" ss:Pattern="Solid"/><Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
 <Style ss:ID="num"><NumberFormat ss:Format="#,##0.00;(#,##0.00)"/></Style>
 <Style ss:ID="ok"><Interior ss:Color="#E2EFDA" ss:Pattern="Solid"/></Style>
 <Style ss:ID="okn"><Interior ss:Color="#E2EFDA" ss:Pattern="Solid"/><NumberFormat ss:Format="#,##0.00;(#,##0.00)"/></Style>
 <Style ss:ID="warn"><Interior ss:Color="#FCE4D6" ss:Pattern="Solid"/><Font ss:Bold="1"/></Style>
 <Style ss:ID="warnn"><Interior ss:Color="#FCE4D6" ss:Pattern="Solid"/><Font ss:Bold="1"/><NumberFormat ss:Format="#,##0.00;(#,##0.00)"/></Style>
 <Style ss:ID="info"><Interior ss:Color="#FFF2CC" ss:Pattern="Solid"/></Style>
 <Style ss:ID="infon"><Interior ss:Color="#FFF2CC" ss:Pattern="Solid"/><NumberFormat ss:Format="#,##0.00;(#,##0.00)"/></Style>
 <Style ss:ID="title"><Font ss:Bold="1" ss:Size="13"/></Style>
 <Style ss:ID="lbl"><Font ss:Bold="1"/></Style>
</Styles>`;

const out = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
${styles}
${sheet("Matched",
  ["Match ID","Match Quality","NetSuite Name","NetSuite Date","Type","Clr (F)","Divvy Merchant","Divvy Date (UTC)","Cardholder","Amount (P)"].map(H),
  matchedRows)}
${sheet("NetSuite Only",
  ["Account","Type","Date","Document Number","Name","Clr (F)","Amount (G)"].map(H),
  nsOnlyRows)}
${sheet("Divvy Only",
  ["Date (UTC)","Cleared Time (MT)","First Name","Last Name","Clean Merchant","Amount (P)"].map(H),
  dvOnlyRows)}
 <Worksheet ss:Name="Summary"><Table>
   ${sumRows.join("\n   ")}
  </Table></Worksheet>
</Workbook>`;

const outPath = process.argv[3] || path.join(path.dirname(inPath), path.basename(inPath).replace(/\.[^.]+$/, "") + "_Reconciled.xls");
fs.writeFileSync(outPath, out, "utf8");

// ---- console report --------------------------------------------------------
console.log("NetSuite (A-G)     :", netsuite.length, "entries, sum F", fmt(sum(netsuite)));
console.log("Divvy (K-P)        :", divvy.length, "entries, sum P", fmt(sum(divvy)));
console.log("Matched pairs      :", seq);
console.log("NetSuite-only      :", openN.length, " total", fmt(sum(openN)));
console.log("Divvy-only         :", openD.length, " total", fmt(sum(openD)));
console.log("Difference (F+P)   :", fmt(sum(netsuite) + sum(divvy)), "  <- equals total of unmatched items");
console.log("Output written     :", outPath);
