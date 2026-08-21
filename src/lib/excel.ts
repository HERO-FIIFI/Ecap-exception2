import * as XLSX from "xlsx";

export type Row = Record<string, unknown>;

export interface SheetData {
  fileName: string;
  sheetName: string;
  headers: string[];
  rows: Row[];
}

export interface CompareResult {
  source: "local" | "server";
  missing: Row[];
  matched: number;
  filteredTotal: number;
  baselineTotal?: number;
  comparisonTotal?: number;
  skippedDates?: number;
  duplicateKeys?: number;
  headers: string[];
  keyCol?: string;
  dateCol?: string;
  thresholdLabel: string;
  matchRate: number;
}

/* ------------------------------------------------ parsing */

export function parseWorkbookBuffer(data: ArrayBuffer | Uint8Array, fileName: string): SheetData {
  const wb = XLSX.read(data, { type: "array", cellDates: true });
  const sheetName = wb.SheetNames[0];
  if (!sheetName) throw new Error(`No worksheet found inside "${fileName}".`);
  const ws = wb.Sheets[sheetName];

  const rawHead = (XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }) as unknown[][])[0] ?? [];
  const headers = rawHead.map((h, i) => {
    const s = String(h ?? "").trim();
    return s.length > 0 ? s : `Column ${String.fromCharCode(65 + (i % 26))}${Math.floor(i / 26) || ""}`;
  });
  if (headers.length === 0) throw new Error(`"${fileName}" has no header row.`);

  const rows = XLSX.utils.sheet_to_json<Row>(ws, { defval: "" });
  if (rows.length === 0) throw new Error(`"${fileName}" has a header but no data rows.`);

  return { fileName, sheetName, headers, rows };
}

export async function parseWorkbookFile(file: File): Promise<SheetData> {
  const buf = await file.arrayBuffer();
  return parseWorkbookBuffer(buf, file.name);
}

export function isValidWorkbook(file: File): boolean {
  return /\.(xlsx|xls|xlsm|csv)$/i.test(file.name);
}

/* ------------------------------------------------ date coercion */

export function toDate(v: unknown): Date | null {
  if (v == null || v === "") return null;
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === "number") {
    // Excel serial date window (~1955 → ~2064)
    if (v > 20000 && v < 60000) return new Date(Math.round((v - 25569) * 86400000));
    return null;
  }
  const s = String(v).trim();
  if (!s) return null;
  const t = Date.parse(s);
  if (!isNaN(t)) return new Date(t);
  const m = s.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$/);
  if (m) {
    const year = m[3].length === 2 ? 2000 + parseInt(m[3], 10) : parseInt(m[3], 10);
    const d = new Date(year, parseInt(m[2], 10) - 1, parseInt(m[1], 10));
    return isNaN(d.getTime()) ? null : d;
  }
  return null;
}

export function parseThreshold(iso: string): Date {
  const [y, m, d] = iso.split("-").map(Number);
  return new Date(y, (m || 1) - 1, d || 1);
}

export function fmtDate(v: unknown): string {
  const d = toDate(v);
  return d ? d.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" }) : String(v ?? "");
}

export function fmtCell(v: unknown): string {
  if (v == null) return "";
  if (v instanceof Date) return fmtDate(v);
  if (typeof v === "number")
    return Number.isInteger(v) ? v.toLocaleString("en-US") : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
  return String(v);
}

/* ------------------------------------------------ column guessing */

const KEY_RX = /(^|[^a-z])(id|ref|reference|key|number|no|code|ticket|case)([^a-z]|$)/i;
const DATE_RX = /(date|opened|created|raised|logged|day)/i;

export function guessKeyColumn(data: SheetData): string {
  return data.headers.find((h) => KEY_RX.test(h)) ?? data.headers[0];
}

export function guessDateColumn(data: SheetData): string {
  let best = "";
  let bestScore = -1;
  for (const h of data.headers) {
    const sample = data.rows.slice(0, 60);
    const score = sample.reduce((n, r) => (toDate(r[h]) ? n + 1 : n), 0) + (DATE_RX.test(h) ? 8 : 0);
    if (score > bestScore) {
      bestScore = score;
      best = h;
    }
  }
  return best || data.headers[0];
}

export function guessComparisonKey(comp: SheetData, baselineKey: string): string {
  const exact = comp.headers.find((h) => h.trim().toLowerCase() === baselineKey.trim().toLowerCase());
  if (exact) return exact;
  const fuzzy = comp.headers.find((h) => KEY_RX.test(h));
  return fuzzy ?? comp.headers[0];
}

/* ------------------------------------------------ the diff */

export function normKey(v: unknown): string {
  return String(v ?? "").trim().toLowerCase().replace(/\s+/g, " ");
}

export function compareSheets(
  baseline: SheetData,
  comparison: SheetData,
  keyCol: string,
  dateCol: string,
  compKeyCol: string,
  thresholdIso: string
): CompareResult {
  const threshold = parseThreshold(thresholdIso);

  const compKeys = new Set<string>();
  for (const r of comparison.rows) {
    const k = normKey(r[compKeyCol]);
    if (k) compKeys.add(k);
  }

  const filtered: Row[] = [];
  let skippedDates = 0;
  const seen = new Set<string>();
  let duplicateKeys = 0;

  for (const r of baseline.rows) {
    const d = toDate(r[dateCol]);
    if (!d) {
      skippedDates++;
      continue;
    }
    if (d >= threshold) continue;
    filtered.push(r);
    const k = normKey(r[keyCol]);
    if (seen.has(k)) duplicateKeys++;
    else seen.add(k);
  }

  const missing = filtered.filter((r) => !compKeys.has(normKey(r[keyCol])));
  missing.sort((a, b) => (toDate(a[dateCol])?.getTime() ?? 0) - (toDate(b[dateCol])?.getTime() ?? 0));

  const matched = filtered.length - missing.length;
  return {
    source: "local",
    missing,
    matched,
    filteredTotal: filtered.length,
    baselineTotal: baseline.rows.length,
    comparisonTotal: comparison.rows.length,
    skippedDates,
    duplicateKeys,
    headers: baseline.headers,
    keyCol,
    dateCol,
    thresholdLabel: fmtDate(threshold),
    matchRate: filtered.length === 0 ? 1 : matched / filtered.length,
  };
}

/* ------------------------------------------------ demo workbooks */

const OWNERS = ["M. Okafor", "J. Reyes", "T. Lindqvist", "A. Sharma", "K. Donnelly", "S. Beaumont"];
const DESCS = [
  "Unreconciled wire transfer",
  "Missing invoice reference",
  "Duplicate payment hold",
  "FX revaluation mismatch",
  "Uncleared bank charge",
  "Suspense balance ageing",
  "Late settlement item",
  "Orphaned credit entry",
  "Stale cheque outstanding",
  "Intercompany out of balance",
];

function seeded(n: number) {
  let s = n;
  return () => {
    s = (s * 1664525 + 1013904223) % 4294967296;
    return s / 4294967296;
  };
}

function randomDate(rand: () => number): Date {
  const start = new Date(2025, 6, 1).getTime();
  const end = new Date(2026, 5, 15).getTime();
  return new Date(start + rand() * (end - start));
}

export function buildDemoWorkbooks(): { baseline: Uint8Array; comparison: Uint8Array } {
  const rand = seeded(20260401);
  const baseRows: Row[] = [];
  for (let i = 0; i < 48; i++) {
    baseRows.push({
      ID: `EXC-${1001 + i}`,
      Account: `ACCT-${1000 + Math.floor(rand() * 9000)}`,
      Description: DESCS[Math.floor(rand() * DESCS.length)],
      Amount: Math.round((rand() * 96000 + 120) * 100) / 100,
      "Open Date": randomDate(rand),
      Owner: OWNERS[Math.floor(rand() * OWNERS.length)],
      Status: rand() > 0.82 ? "Pending review" : "Open",
    });
  }

  // comparison keeps most items, drops 9 pre-cutoff ones, adds 3 brand-new items
  const dropIdx = new Set([2, 5, 9, 14, 17, 23, 28, 36, 41]);
  const compRows: Row[] = baseRows
    .filter((_, i) => !dropIdx.has(i))
    .map((r) => ({
      ID: r.ID,
      Account: r.Account,
      Description: r.Description,
      Amount: r.Amount,
      "Open Date": r["Open Date"],
      Owner: r.Owner,
      Status: "Cleared",
    }));
  for (let i = 0; i < 3; i++) {
    compRows.push({
      ID: `EXC-${1060 + i}`,
      Account: `ACCT-${1000 + Math.floor(rand() * 9000)}`,
      Description: DESCS[Math.floor(rand() * DESCS.length)],
      Amount: Math.round((rand() * 40000 + 500) * 100) / 100,
      "Open Date": randomDate(rand),
      Owner: OWNERS[Math.floor(rand() * OWNERS.length)],
      Status: "Cleared",
    });
  }

  const mk = (rows: Row[], sheet: string): Uint8Array => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), sheet);
    return XLSX.write(wb, { type: "array", bookType: "xlsx" }) as Uint8Array;
  };

  return { baseline: mk(baseRows, "Ecap Exceptions"), comparison: mk(compRows, "Cleared Items") };
}

/* ------------------------------------------------ exports */

function downloadBlob(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export function exportMissingXlsx(result: CompareResult) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(result.missing, { header: result.headers });
  XLSX.utils.book_append_sheet(wb, ws, "Missing Exceptions");
  XLSX.writeFile(wb, `missing_exceptions_before_${result.thresholdLabel.replace(/\s/g, "-")}.xlsx`);
}

export function exportMissingCsv(result: CompareResult) {
  const esc = (v: unknown) => {
    const s = fmtCell(v).replace(/"/g, '""');
    return /[",\n]/.test(s) ? `"${s}"` : s;
  };
  const lines = [result.headers.map(esc).join(",")];
  for (const row of result.missing) lines.push(result.headers.map((h) => esc(row[h])).join(","));
  downloadBlob(
    new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8" }),
    `missing_exceptions_before_${result.thresholdLabel.replace(/\s/g, "-")}.csv`
  );
}
