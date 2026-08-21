import { useEffect, useState } from "react";
import type { CompareResult } from "../lib/excel";
import { useCountUp } from "../hooks/useReveal";

function Stat({ label, value, tone = "mist" }: { label: string; value: number; tone?: "mist" | "leaf" | "gold" }) {
  const toneCls = tone === "leaf" ? "text-leaf" : tone === "gold" ? "text-gold" : "text-mist";
  return (
    <div className="border border-line-soft bg-ink-850/80 px-4 py-3.5">
      <p className="font-mono text-[10px] font-semibold tracking-[0.2em] text-fog">{label}</p>
      <p className={`mt-1 font-display text-2xl font-bold tnum ${toneCls}`}>{value.toLocaleString("en-US")}</p>
    </div>
  );
}

export default function StatsRail({ result, active }: { result: CompareResult; active: boolean }) {
  const missing = useCountUp(result.missing.length, active);
  const filtered = useCountUp(result.filteredTotal, active);
  const matched = useCountUp(result.matched, active);
  const skipped = useCountUp(result.skippedDates ?? 0, active);
  const dups = useCountUp(result.duplicateKeys ?? 0, active);
  const rate = useCountUp(Math.round(result.matchRate * 100), active);

  const [barOn, setBarOn] = useState(false);
  useEffect(() => {
    if (!active) return;
    const t = setTimeout(() => setBarOn(true), 150);
    return () => clearTimeout(t);
  }, [active]);

  const missPct = result.filteredTotal === 0 ? 0 : (result.missing.length / result.filteredTotal) * 100;
  const clean = result.missing.length === 0;

  return (
    <div className="grid gap-3 lg:grid-cols-[1.25fr_1fr]">
      {/* hero stat */}
      <div
        className={`relative overflow-hidden border px-6 py-6 ${
          clean ? "border-leaf/40 bg-leaf-dim/50" : "border-flare/40 bg-flare-dim/40"
        }`}
      >
        <div className="flex items-baseline justify-between gap-4">
          <p className="font-mono text-[10px] font-semibold tracking-[0.24em] text-fog">
            MISSING BEFORE {result.thresholdLabel.toUpperCase()}
          </p>
          <span className={`h-2.5 w-2.5 rounded-full ${clean ? "bg-leaf led-on" : "bg-flare led-on"}`} />
        </div>
        <p className={`mt-2 font-display text-[76px] font-bold leading-none tnum sm:text-[96px] ${clean ? "text-leaf" : "text-flare"}`}>
          {missing}
        </p>
        <p className="mt-3 font-body text-sm text-fog">
          {clean
            ? "Every open baseline item is accounted for in the comparison file."
            : `open item${result.missing.length === 1 ? "" : "s"} present in the Ecap baseline but absent from the comparison workbook.`}
        </p>
      </div>

      {/* ledger */}
      <div className="grid grid-cols-2 gap-3">
        <Stat label="BASELINE ROWS IN SCOPE" value={filtered} />
        <Stat label="MATCHED IN COMPARISON" value={matched} tone="leaf" />
        {result.skippedDates != null && (
          <Stat label="UNPARSEABLE DATES SKIPPED" value={skipped} tone={skipped > 0 ? "gold" : "mist"} />
        )}
        {result.duplicateKeys != null && (
          <Stat label="DUPLICATE BASELINE KEYS" value={dups} tone={dups > 0 ? "gold" : "mist"} />
        )}
        <div className="col-span-2 border border-line-soft bg-ink-850/80 px-4 py-3.5">
          <div className="flex items-baseline justify-between">
            <p className="font-mono text-[10px] font-semibold tracking-[0.2em] text-fog">RECONCILIATION RATE</p>
            <p className="font-display text-xl font-bold tnum text-leaf">{rate}%</p>
          </div>
          <div className="mt-2 flex h-3 overflow-hidden bg-ink-950">
            <div
              className="h-full bg-leaf transition-[width] duration-1000 ease-out"
              style={{ width: barOn ? `${100 - missPct}%` : "0%" }}
            />
            <div
              className="h-full bg-flare transition-[width] duration-1000 ease-out"
              style={{ width: barOn ? `${missPct}%` : "0%" }}
            />
          </div>
          <div className="mt-2 flex gap-5 font-mono text-[10px] text-fog">
            <span className="flex items-center gap-1.5"><i className="h-2 w-2 bg-leaf" /> matched</span>
            <span className="flex items-center gap-1.5"><i className="h-2 w-2 bg-flare" /> missing</span>
          </div>
        </div>
      </div>
    </div>
  );
}
