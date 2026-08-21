import { useRef, useState, type CSSProperties, type DragEvent } from "react";
import type { SheetData } from "../lib/excel";

interface Props {
  slot: "A" | "B";
  title: string;
  hint: string;
  accent: "leaf" | "gold";
  file: File | null;
  data: SheetData | null;
  busy: boolean;
  error: string | null;
  onFile: (f: File) => void;
  onClear: () => void;
}

const accentMap = {
  leaf: { ant: "#3ecf8e", text: "text-leaf", chip: "border-leaf/40 bg-leaf/10 text-leaf", tag: "bg-leaf text-ink-950" },
  gold: { ant: "#e8b34b", text: "text-gold", chip: "border-gold/40 bg-gold/10 text-gold", tag: "bg-gold text-ink-950" },
};

function SheetIcon({ className }: { className?: string }) {
  return (
    <svg viewBox="0 0 48 48" fill="none" className={className} aria-hidden>
      <rect x="7" y="5" width="34" height="38" rx="3" stroke="currentColor" strokeWidth="2.4" />
      <path d="M7 15h34M7 25h34M7 35h34M20 15v28M31 15v28" stroke="currentColor" strokeWidth="1.6" opacity="0.65" />
      <path d="M15 20l5 5m0-5l-5 5M26 30h7" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" />
    </svg>
  );
}

export default function DropZone({ slot, title, hint, accent, file, data, busy, error, onFile, onClear }: Props) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const a = accentMap[accent];
  const loaded = !!data;
  const rangeLabel = data ? `A1:${String.fromCharCode(65 + Math.min(25, data.headers.length - 1))}${data.rows.length + 1}` : "—";

  const handleDrop = (e: DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const f = e.dataTransfer.files?.[0];
    if (f) onFile(f);
  };

  return (
    <div className="relative flex flex-col">
      {/* name-box tag */}
      <div className="flex items-end justify-between px-1">
        <span className={`font-mono text-[11px] font-semibold tracking-[0.18em] px-2 py-0.5 rounded-t-sm ${a.tag}`}>
          {slot} · {title.toUpperCase()}
        </span>
        <span className="font-mono text-[11px] text-moss tnum">{rangeLabel}</span>
      </div>

      <div
        role="button"
        tabIndex={0}
        aria-label={`Upload ${title}`}
        onClick={() => !busy && inputRef.current?.click()}
        onKeyDown={(e) => {
          if ((e.key === "Enter" || e.key === " ") && !busy) {
            e.preventDefault();
            inputRef.current?.click();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={handleDrop}
        className={`
          relative flex-1 min-h-[220px] cursor-pointer select-none overflow-hidden
          border border-line bg-ink-850/90 px-5 py-6 transition-all duration-300
          hover:border-moss hover:bg-ink-800
          ${dragging ? "ants scale-[1.015] bg-ink-800" : ""}
          ${loaded ? "border-leaf/35" : ""}
        `}
        style={{ "--ant": a.ant } as CSSProperties}
      >
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls,.xlsm,.csv"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) onFile(f);
            e.target.value = "";
          }}
        />

        {busy ? (
          <div className="flex h-full min-h-[172px] flex-col items-center justify-center gap-4">
            <span className="h-9 w-9 rounded-full border-2 border-line border-t-leaf animate-spin" />
            <p className="font-mono text-xs tracking-widest text-fog">PARSING WORKBOOK…</p>
          </div>
        ) : loaded && data ? (
          <div className="rise-in flex h-full flex-col gap-4">
            <div className="flex items-start gap-3">
              <SheetIcon className={`h-9 w-9 shrink-0 ${a.text}`} />
              <div className="min-w-0">
                <p className="truncate font-display text-base font-semibold text-mist" title={data.fileName}>
                  {data.fileName}
                </p>
                <p className="mt-0.5 font-mono text-[11px] text-fog">
                  sheet <span className="text-mist/80">{data.sheetName}</span> ·{" "}
                  <span className="tnum text-mist/80">{data.rows.length.toLocaleString()}</span> rows ×{" "}
                  <span className="tnum text-mist/80">{data.headers.length}</span> cols
                </p>
              </div>
            </div>
            <div className="flex flex-wrap gap-1.5">
              {data.headers.slice(0, 6).map((h) => (
                <span key={h} className={`border px-2 py-0.5 font-mono text-[11px] ${a.chip}`}>
                  {h}
                </span>
              ))}
              {data.headers.length > 6 && (
                <span className="px-1 py-0.5 font-mono text-[11px] text-moss">+{data.headers.length - 6}</span>
              )}
            </div>
            <button
              onClick={(e) => {
                e.stopPropagation();
                onClear();
              }}
              className="mt-auto self-start border border-line px-3 py-1.5 font-mono text-[11px] tracking-widest text-fog transition-colors hover:border-flare/60 hover:text-flare"
            >
              ✕ EJECT FILE
            </button>
          </div>
        ) : (
          <div className={`flex h-full min-h-[172px] flex-col items-center justify-center gap-3 text-center ${dragging ? "opacity-60" : ""}`}>
            <SheetIcon className={`h-11 w-11 ${a.text} transition-transform duration-300 ${dragging ? "scale-110 -translate-y-1" : ""}`} />
            <div>
              <p className="font-display text-sm font-semibold text-mist">
                {dragging ? "Release to load" : `Drop ${hint} here`}
              </p>
              <p className="mt-1 font-mono text-[11px] text-moss">
                .xlsx · .xls · .csv — or <span className={`${a.text} underline underline-offset-2`}>browse files</span>
              </p>
            </div>
          </div>
        )}

        {error && (
          <p className="rise-in absolute inset-x-0 bottom-0 border-t border-flare/40 bg-flare-dim px-4 py-2 font-mono text-[11px] text-flare">
            ▲ {error}
          </p>
        )}
      </div>
    </div>
  );
}
