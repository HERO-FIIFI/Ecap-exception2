import type { ReactNode } from "react";
import type { SheetData } from "../lib/excel";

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
    <label className={`block ${disabled ? "opacity-40" : ""}`}>
      <span className="mb-1.5 block font-mono text-[10px] font-semibold tracking-[0.22em] text-fog">{label}</span>
      {children}
      {note && <span className="mt-1.5 block font-mono text-[10px] text-moss">{note}</span>}
    </label>
  );
}

const selectCls =
  "w-full appearance-none border border-line bg-ink-800 px-3 py-2.5 pr-9 font-mono text-[13px] text-mist transition-colors hover:border-moss focus:border-leaf outline-none " +
  "bg-[url('data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A//www.w3.org/2000/svg%22%20viewBox%3D%220%200%2012%208%22%3E%3Cpath%20d%3D%22M1%201l5%205%205-5%22%20stroke%3D%22%238aa394%22%20stroke-width%3D%221.6%22%20fill%3D%22none%22/%3E%3C/svg%3E')] bg-no-repeat bg-[right_12px_center] bg-[length:12px]";

export default function MappingPanel(p: Props) {
  const { baseline, comparison } = p;
  const running = p.phase === "running";

  return (
    <div className="border-t border-line-soft">
      <div className="grid gap-5 px-5 py-5 sm:grid-cols-2 xl:grid-cols-4">
        <Field label="Match key · baseline" note={baseline ? "auto-detected — override if needed" : "load baseline first"} disabled={!baseline}>
          <select className={selectCls} value={p.keyCol} onChange={(e) => p.setKeyCol(e.target.value)} disabled={!baseline}>
            {(baseline?.headers ?? []).map((h) => (
              <option key={h} value={h}>{h}</option>
            ))}
          </select>
        </Field>

        <Field label="Date column · baseline" note={baseline ? "rows on/after cutoff are ignored" : "load baseline first"} disabled={!baseline}>
          <select className={selectCls} value={p.dateCol} onChange={(e) => p.setDateCol(e.target.value)} disabled={!baseline}>
            {(baseline?.headers ?? []).map((h) => (
              <option key={h} value={h}>{h}</option>
            ))}
          </select>
        </Field>

        <Field label="Match key · comparison" note={comparison ? "matched to baseline key by header" : "load comparison first"} disabled={!comparison}>
          <select className={selectCls} value={p.compKeyCol} onChange={(e) => p.setCompKeyCol(e.target.value)} disabled={!comparison}>
            {(comparison?.headers ?? []).map((h) => (
              <option key={h} value={h}>{h}</option>
            ))}
          </select>
        </Field>

        <Field label="Date threshold" note="open items strictly before this date">
          <input
            type="date"
            value={p.threshold}
            onChange={(e) => p.setThreshold(e.target.value)}
            className="w-full border border-line bg-ink-800 px-3 py-2.5 font-mono text-[13px] text-mist transition-colors hover:border-moss focus:border-leaf outline-none tnum"
          />
        </Field>
      </div>

      <div className="flex flex-col gap-3 border-t border-line-soft bg-ink-850/60 px-5 py-4 sm:flex-row sm:items-center sm:justify-between">
        <p className="font-mono text-[11px] leading-relaxed text-moss">
          {baseline && comparison ? (
            <>
              <span className="text-leaf">▸ armed</span> — diff{" "}
              <span className="tnum text-fog">{baseline.rows.length.toLocaleString()}</span> baseline rows against{" "}
              <span className="tnum text-fog">{comparison.rows.length.toLocaleString()}</span> comparison rows
            </>
          ) : (
            <>load both workbooks to arm the diff</>
          )}
        </p>
        <button
          onClick={p.onRun}
          disabled={!p.canRun || running}
          className={`
            group relative overflow-hidden px-8 py-3.5 font-display text-sm font-bold tracking-[0.14em] transition-all duration-200
            ${running
              ? "stripes cursor-wait bg-leaf-deep text-ink-950"
              : p.canRun
                ? "bg-leaf text-ink-950 hover:-translate-y-0.5 hover:shadow-[0_10px_30px_-8px_rgba(62,207,142,0.5)] active:translate-y-0"
                : "cursor-not-allowed bg-ink-700 text-moss"}
          `}
        >
          {running ? "DIFFING WORKBOOKS…" : p.phase === "done" ? "RE-RUN DIFF ▸" : "RUN EXCEPTION DIFF ▸"}
        </button>
      </div>
    </div>
  );
}
