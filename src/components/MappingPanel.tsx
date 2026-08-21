import type { ReactNode } from "react";
import type { SheetData } from "../lib/excel";
import type { Engine } from "../lib/server";

export type Phase = "idle" | "ready" | "running" | "done";

interface Props {
  baseline: SheetData | null;
  comparison: SheetData | null;
  keyCol: string;
  dateCol: string;
  compKeyCol: string;
  setKeyCol: (v: string) => void;
  setDateCol: (v: string) => void;
  setCompKeyCol: (v: string) => void;
  threshold: string;
  setThreshold: (v: string) => void;
  phase: Phase;
  canRun: boolean;
  onRun: () => void;
  engine: Engine;
  serverOnline: boolean | null;
  onEngineChange: (e: Engine) => void;
}

function Field({
  label,
  note,
  children,
  disabled,
}: {
  label: string;
  note?: string;
  children: ReactNode;
  disabled?: boolean;
}) {
  return (
    <label className={`block ${disabled ? "opacity-45 saturate-50" : ""}`}>
      <span className="mb-1.5 flex items-baseline justify-between gap-2">
        <span className="font-mono text-[11px] font-semibold tracking-[0.18em] text-fog">{label}</span>
        {note && <span className="font-mono text-[10px] text-moss">{note}</span>}
      </span>
      {children}
    </label>
  );
}

const selectCls =
  "w-full appearance-none border border-line bg-ink-950 px-3 py-2.5 pr-8 font-mono text-xs text-mist outline-none transition-colors focus:border-leaf disabled:cursor-not-allowed";

export default function MappingPanel(p: Props) {
  const running = p.phase === "running";
  const server = p.engine === "server";

  return (
    <div className="border-t border-line-soft bg-ink-850/70">
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-line-soft px-5 py-3">
        <h3 className="font-mono text-[11px] font-semibold tracking-[0.24em] text-fog">DIFF CONFIG</h3>
        <div className="flex items-center gap-1 border border-line bg-ink-950 p-1" role="tablist" aria-label="Diff engine">
          <button
            role="tab"
            aria-selected={!server}
            onClick={() => p.onEngineChange("local")}
            disabled={running}
            className={`px-3 py-1 font-mono text-[10.5px] font-semibold tracking-[0.14em] transition-all disabled:cursor-not-allowed ${
              !server ? "bg-leaf-dim text-leaf shadow-[inset_0_0_0_1px_rgba(62,207,142,0.4)]" : "text-moss hover:text-fog"
            }`}
          >
            LOCAL · BROWSER
          </button>
          <button
            role="tab"
            aria-selected={server}
            onClick={() => p.onEngineChange("server")}
            disabled={running || p.serverOnline !== true}
            title={p.serverOnline === true ? "Flask backend detected at /compare" : "Start the Flask backend to enable"}
            className={`flex items-center gap-2 px-3 py-1 font-mono text-[10.5px] font-semibold tracking-[0.14em] transition-all disabled:cursor-not-allowed ${
              server ? "bg-leaf-dim text-leaf shadow-[inset_0_0_0_1px_rgba(62,207,142,0.4)]" : "text-moss hover:text-fog"
            }`}
          >
            <i
              className={`h-1.5 w-1.5 rounded-full ${
                p.serverOnline === null ? "bg-gold led-on" : p.serverOnline ? "bg-leaf" : "bg-moss"
              }`}
            />
            FLASK · /COMPARE
          </button>
        </div>
      </div>

      <div className="grid gap-4 px-5 py-4 sm:grid-cols-2 lg:grid-cols-4">
        <Field label="DATE THRESHOLD" note="rows before this date">
          <input
            type="date"
            value={p.threshold}
            onChange={(e) => p.setThreshold(e.target.value)}
            disabled={running}
            className="w-full border border-line bg-ink-950 px-3 py-2 font-mono text-xs text-mist outline-none transition-colors focus:border-leaf [color-scheme:dark]"
          />
        </Field>
        <Field
          label="BASELINE KEY"
          note={server ? undefined : p.keyCol ? "auto-detected" : undefined}
          disabled={server}
        >
          <select
            value={p.keyCol}
            onChange={(e) => p.setKeyCol(e.target.value)}
            disabled={running || server || !p.baseline}
            className={selectCls}
          >
            {!p.baseline && <option value="">— load baseline —</option>}
            {p.baseline?.headers.map((h) => (
              <option key={h} value={h}>
                {h}
              </option>
            ))}
          </select>
        </Field>
        <Field
          label="BASELINE DATE COLUMN"
          note={server ? undefined : p.dateCol ? "auto-detected" : undefined}
          disabled={server}
        >
          <select
            value={p.dateCol}
            onChange={(e) => p.setDateCol(e.target.value)}
            disabled={running || server || !p.baseline}
            className={selectCls}
          >
            {!p.baseline && <option value="">— load baseline —</option>}
            {p.baseline?.headers.map((h) => (
              <option key={h} value={h}>
                {h}
              </option>
            ))}
          </select>
        </Field>
        <Field
          label="COMPARISON KEY"
          note={server ? undefined : p.compKeyCol ? "matched" : undefined}
          disabled={server}
        >
          <select
            value={p.compKeyCol}
            onChange={(e) => p.setCompKeyCol(e.target.value)}
            disabled={running || server || !p.comparison}
            className={selectCls}
          >
            {!p.comparison && <option value="">— load comparison —</option>}
            {p.comparison?.headers.map((h) => (
              <option key={h} value={h}>
                {h}
              </option>
            ))}
          </select>
        </Field>
      </div>

      <div className="flex flex-wrap items-center justify-between gap-3 border-t border-line-soft px-5 py-4">
        <p className="max-w-xl font-mono text-[10.5px] leading-relaxed text-moss">
          {server ? (
            <>
              SERVER engine posts both files to Flask and applies the backend column config —{" "}
              <span className="text-fog">ID · Status = "open" · Date &lt; cutoff</span>. Edit{" "}
              <span className="text-fog">backend/app.py</span> to change it.
            </>
          ) : (
            <>
              LOCAL engine diffs entirely in your browser — nothing is uploaded. Only baseline rows dated before the
              threshold are checked against the comparison keys.
            </>
          )}
        </p>
        <button
          onClick={p.onRun}
          disabled={!p.canRun}
          className="group relative flex items-center gap-3 border border-leaf/60 bg-leaf-dim px-6 py-3 font-mono text-xs font-bold tracking-[0.2em] text-leaf transition-all duration-200 hover:-translate-y-0.5 hover:bg-leaf hover:text-ink-950 hover:shadow-[0_12px_30px_-10px_rgba(62,207,142,0.5)] disabled:cursor-not-allowed disabled:opacity-40 disabled:hover:translate-y-0"
        >
          {running ? (
            <>
              <svg viewBox="0 0 16 16" className="h-3.5 w-3.5 animate-spin" fill="none" aria-hidden>
                <circle cx="8" cy="8" r="6" stroke="currentColor" strokeWidth="2" opacity="0.25" />
                <path d="M14 8a6 6 0 0 0-6-6" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
              </svg>
              {server ? "SERVER DIFFING…" : "DIFFING…"}
            </>
          ) : (
            <>
              <svg viewBox="0 0 16 16" className="h-3.5 w-3.5 transition-transform group-hover:translate-x-0.5" fill="none" aria-hidden>
                <path d="M2 8h10M9 4.5L12.5 8 9 11.5" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
              {server ? "RUN SERVER DIFF" : "RUN EXCEPTION DIFF"}
            </>
          )}
        </button>
      </div>
    </div>
  );
}
