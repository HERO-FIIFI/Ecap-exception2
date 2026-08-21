import { useMemo, useState } from "react";
import { fmtCell, toDate, type CompareResult, type Row } from "../lib/excel";

const PAGE = 150;

function cmp(a: unknown, b: unknown): number {
  const na = typeof a === "number" ? a : NaN;
  const nb = typeof b === "number" ? b : NaN;
  if (!isNaN(na) && !isNaN(nb)) return na - nb;
  const da = toDate(a)?.getTime() ?? NaN;
  const db = toDate(b)?.getTime() ?? NaN;
  if (!isNaN(da) && !isNaN(db)) return da - db;
  return String(a ?? "").localeCompare(String(b ?? ""));
}

export default function ResultsTable({ result }: { result: CompareResult }) {
  const [query, setQuery] = useState("");
  const [sortCol, setSortCol] = useState<string>(result.dateCol ?? result.headers[0] ?? "");
  const [sortDir, setSortDir] = useState<1 | -1>(1);

  const rows = useMemo(() => {
    const q = query.trim().toLowerCase();
    let out: Row[] = result.missing;
    if (q) out = out.filter((r) => result.headers.some((h) => fmtCell(r[h]).toLowerCase().includes(q)));
    out = [...out].sort((a, b) => cmp(a[sortCol], b[sortCol]) * sortDir);
    return out;
  }, [result, query, sortCol, sortDir]);

  const toggleSort = (h: string) => {
    if (sortCol === h) setSortDir((d) => (d === 1 ? -1 : 1));
    else {
      setSortCol(h);
      setSortDir(1);
    }
  };

  const shown = rows.slice(0, PAGE);

  return (
    <div className="border border-line-soft bg-ink-850/80">
      {/* toolbar */}
      <div className="flex flex-col gap-3 border-b border-line-soft px-4 py-3 sm:flex-row sm:items-center sm:justify-between">
        <div className="flex items-center gap-3">
          <span className="font-mono text-[10px] font-semibold tracking-[0.22em] text-fog">EXCEPTION LEDGER</span>
          <span className="border border-flare/40 bg-flare-dim px-2 py-0.5 font-mono text-[11px] font-semibold text-flare tnum">
            {rows.length.toLocaleString("en-US")} rows
          </span>
        </div>
        <div className="relative w-full sm:w-72">
          <svg viewBox="0 0 20 20" fill="none" className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-moss" aria-hidden>
            <circle cx="9" cy="9" r="6" stroke="currentColor" strokeWidth="1.8" />
            <path d="M13.5 13.5L17 17" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
          </svg>
          <input
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Filter exceptions…"
            className="w-full border border-line bg-ink-900 py-2 pl-9 pr-3 font-mono text-xs text-mist placeholder:text-moss outline-none transition-colors focus:border-leaf"
          />
        </div>
      </div>

      {/* grid */}
      <div className="grid-scroll max-h-[520px] overflow-auto">
        <table className="w-full border-collapse text-left">
          <thead className="sticky top-0 z-10">
            <tr className="bg-ink-800 shadow-[0_1px_0_#22392c]">
              <th className="w-12 border-b border-r border-line px-3 py-2.5 font-mono text-[10px] font-semibold tracking-widest text-moss">#</th>
              {result.headers.map((h) => (
                <th key={h} className="border-b border-r border-line px-3 py-2.5 last:border-r-0">
                  <button
                    onClick={() => toggleSort(h)}
                    className="group flex items-center gap-1.5 font-mono text-[10px] font-semibold tracking-[0.14em] text-fog transition-colors hover:text-leaf"
                  >
                    {h.toUpperCase()}
                    <span className={`text-leaf transition-opacity ${sortCol === h ? "opacity-100" : "opacity-0 group-hover:opacity-40"}`}>
                      {sortCol === h && sortDir === -1 ? "▼" : "▲"}
                    </span>
                    {h === result.keyCol && <span className="ml-1 border border-leaf/40 px-1 text-[9px] text-leaf">KEY</span>}
                  </button>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {shown.length === 0 ? (
              <tr>
                <td colSpan={result.headers.length + 1} className="px-4 py-10 text-center font-mono text-xs text-moss">
                  No rows match “{query}”.
                </td>
              </tr>
            ) : (
              shown.map((r, i) => (
                <tr key={i} className="group transition-colors odd:bg-ink-850 even:bg-ink-800/50 hover:bg-leaf-dim/40">
                  <td className="border-b border-r border-line-soft px-3 py-2 font-mono text-[11px] text-moss tnum group-hover:text-leaf">
                    {i + 1}
                  </td>
                  {result.headers.map((h) => (
                    <td
                      key={h}
                      title={fmtCell(r[h])}
                      className={`max-w-[260px] truncate border-b border-r border-line-soft px-3 py-2 text-[13px] last:border-r-0 ${
                        h === result.keyCol ? "font-mono font-semibold text-leaf" : "text-mist/90"
                      }`}
                    >
                      {fmtCell(r[h])}
                    </td>
                  ))}
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>

      {rows.length > PAGE && (
        <p className="border-t border-line-soft px-4 py-2.5 font-mono text-[11px] text-moss">
          Showing first {PAGE} of {rows.length.toLocaleString("en-US")} rows — export for the full ledger.
        </p>
      )}
    </div>
  );
}
