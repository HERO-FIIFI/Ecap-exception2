import { useCallback, useMemo, useRef, useState } from "react";
import DropZone from "./DropZone";
import { useCountUp } from "../hooks/useReveal";
import { downloadBlob, isValidWorkbook, parseWorkbookFile, fmtCell, type Row, type SheetData } from "../lib/excel";
import {
  buildLinkerDemo,
  detectLinkerColumns,
  joinRiskText,
  linkRisks,
  openRowsFor,
  type Confidence,
  type LinkerConfig,
  type LinkerResult,
} from "../lib/fuzzy";
import { runServerFuzzy, type Engine } from "../lib/server";

interface Slot {
  file: File | null;
  data: SheetData | null;
  busy: boolean;
  error: string | null;
}
const emptySlot: Slot = { file: null, data: null, busy: false, error: null };
const wait = (ms: number) => new Promise((r) => setTimeout(r, ms));

interface Props {
  engine: Engine;
  serverOnline: boolean | null;
  log: (msg: string, kind?: "info" | "ok" | "warn" | "err") => void;
  toast: (msg: string) => void;
}

/* confidence → palette */
const conf: Record<Confidence, { badge: string; bar: string; label: string }> = {
  High: { badge: "border-leaf/60 bg-leaf/15 text-leaf", bar: "bg-leaf", label: "HIGH" },
  Medium: { badge: "border-gold/60 bg-gold/15 text-gold", bar: "bg-gold", label: "MEDIUM" },
  Low: { badge: "border-flare/60 bg-flare/15 text-flare", bar: "bg-flare", label: "LOW" },
  None: { badge: "border-line text-moss", bar: "bg-moss", label: "NO MATCH" },
};

function Select({
  label,
  value,
  onChange,
  options,
  disabled,
}: {
  label: string;
  value: string;
  onChange: (v: string) => void;
  options: string[];
  disabled?: boolean;
}) {
  return (
    <label className={`block ${disabled ? "opacity-45 saturate-50" : ""}`}>
      <span className="mb-1.5 block font-mono text-[10.5px] font-semibold tracking-[0.16em] text-fog">{label}</span>
      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        disabled={disabled}
        className="w-full appearance-none border border-line bg-ink-950 px-2.5 py-2 pr-7 font-mono text-[11px] text-mist outline-none transition-colors focus:border-leaf disabled:cursor-not-allowed"
      >
        {options.map((h) => (
          <option key={h} value={h}>
            {h}
          </option>
        ))}
      </select>
    </label>
  );
}

/** Toggleable set of text columns (chips to remove, select to add). */
function TextCols({
  label,
  headers,
  active,
  setActive,
  disabled,
  accent,
}: {
  label: string;
  headers: string[];
  active: string[];
  setActive: (v: string[]) => void;
  disabled?: boolean;
  accent: "leaf" | "gold";
}) {
  const remaining = headers.filter((h) => !active.includes(h));
  const chipCls =
    accent === "leaf"
      ? "border-leaf/50 bg-leaf/10 text-leaf hover:bg-leaf/20"
      : "border-gold/50 bg-gold/10 text-gold hover:bg-gold/20";
  return (
    <div className={disabled ? "opacity-45 saturate-50" : ""}>
      <span className="mb-1.5 block font-mono text-[10.5px] font-semibold tracking-[0.16em] text-fog">{label}</span>
      <div className="flex flex-wrap items-center gap-1.5">
        {active.map((c) => (
          <button
            key={c}
            type="button"
            disabled={disabled}
            onClick={() => setActive(active.filter((x) => x !== c))}
            title="remove column"
            className={`flex items-center gap-1.5 border px-2 py-1 font-mono text-[10.5px] transition-colors ${chipCls}`}
          >
            {c}
            <svg viewBox="0 0 10 10" className="h-2 w-2" aria-hidden>
              <path d="M1 1l8 8M9 1L1 9" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
            </svg>
          </button>
        ))}
        {remaining.length > 0 && (
          <select
            value=""
            disabled={disabled}
            onChange={(e) => {
              if (e.target.value) setActive([...active, e.target.value]);
            }}
            className="border border-dashed border-line bg-transparent px-2 py-1 font-mono text-[10.5px] text-moss outline-none hover:text-fog"
          >
            <option value="">+ column</option>
            {remaining.map((h) => (
              <option key={h} value={h}>
                {h}
              </option>
            ))}
          </select>
        )}
        {active.length === 0 && <span className="font-mono text-[10.5px] text-flare">select at least one</span>}
      </div>
    </div>
  );
}

export default function RiskLinker({ engine, serverOnline, log, toast }: Props) {
  const [ecap, setEcap] = useState<Slot>(emptySlot);
  const [ctl, setCtl] = useState<Slot>(emptySlot);
  const [running, setRunning] = useState(false);
  const [result, setResult] = useState<LinkerResult | null>(null);
  const [openRows, setOpenRows] = useState<Row[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [expanded, setExpanded] = useState<Set<number>>(new Set());

  // config
  const [statusCol, setStatusCol] = useState("IssueStatus");
  const [statusOpen, setStatusOpen] = useState("O");
  const [ecapRefCol, setEcapRefCol] = useState("IssueNo");
  const [ecapScopeCol, setEcapScopeCol] = useState("ImpBus");
  const [ecapTextCols, setEcapTextCols] = useState<string[]>(["IssueDesc", "IssueImpact"]);
  const [ctlRefCol, setCtlRefCol] = useState("ControlReference");
  const [ctlScopeCol, setCtlScopeCol] = useState("EntityDescription");
  const [ctlTextCols, setCtlTextCols] = useState<string[]>(["RiskDescription", "RiskDescriptionLong"]);

  const ecapRef = useRef(ecap);
  ecapRef.current = ecap;
  const ctlRef = useRef(ctl);
  ctlRef.current = ctl;

  const load = useCallback(
    async (which: "ecap" | "ctl", file: File) => {
      const set = which === "ecap" ? setEcap : setCtl;
      if (!isValidWorkbook(file)) {
        set((s) => ({ ...s, error: `"${file.name}" is not a supported workbook.` }));
        log(`linker: rejected "${file.name}"`, "err");
        return;
      }
      set((s) => ({ ...s, file, busy: true, error: null }));
      log(`linker: reading "${file.name}"…`);
      try {
        const data = await parseWorkbookFile(file);
        set({ file, data, busy: false, error: null });
        const det = detectLinkerColumns(data.headers, which === "ecap" ? "ecap" : "control");
        if (which === "ecap") {
          setStatusCol(det.statusCol);
          setEcapRefCol(det.refCol);
          setEcapScopeCol(det.scopeCol);
          setEcapTextCols(det.textCols.length ? det.textCols : [data.headers[0] ?? ""]);
          log(`linker: baseline mapped — status "${det.statusCol}", ref "${det.refCol}", scope "${det.scopeCol}"`, "ok");
        } else {
          setCtlRefCol(det.refCol);
          setCtlScopeCol(det.scopeCol);
          setCtlTextCols(det.textCols.length ? det.textCols : [data.headers[0] ?? ""]);
          log(`linker: control framework mapped — ref "${det.refCol}", scope "${det.scopeCol}"`, "ok");
        }
        setResult(null);
      } catch (e) {
        set((s) => ({ ...s, busy: false, error: e instanceof Error ? e.message : "Could not parse." }));
        log(`linker: failed to parse "${file.name}"`, "err");
      }
    },
    [log]
  );

  const cfg: LinkerConfig = useMemo(
    () => ({
      statusCol,
      statusOpenValue: statusOpen,
      ecapTextCols,
      controlTextCols: ctlTextCols,
      scopeBaseCol: ecapScopeCol,
      scopeControlCol: ctlScopeCol,
      ecapRefCol,
      controlRefCol: ctlRefCol,
    }),
    [statusCol, statusOpen, ecapTextCols, ctlTextCols, ecapScopeCol, ctlScopeCol, ecapRefCol, ctlRefCol]
  );

  const canRun = !!ecap.data && !!ctl.data && ecapTextCols.length > 0 && ctlTextCols.length > 0 && !running;

  const applyResult = useCallback(
    (res: LinkerResult, rows: Row[]) => {
      setResult(res);
      setOpenRows(rows);
      setExpanded(new Set());
      window.setTimeout(
        () => document.getElementById("linker-results")?.scrollIntoView({ behavior: "smooth", block: "start" }),
        120
      );
    },
    []
  );

  const runLocal = useCallback(async () => {
    const b = ecapRef.current.data!;
    const c = ctlRef.current.data!;
    log(`linker: ── local fuzzy run ──`);
    await wait(240);
    log(`linker: normalizing + tokenizing ${b.rows.length} baseline / ${c.rows.length} control rows…`);
    await wait(300);
    const res = linkRisks(b.rows, c.rows, cfg);
    const rows = openRowsFor(b.rows, cfg);
    log(
      `linker: graded ${res.openTotal} open exceptions → ${res.high} High · ${res.medium} Medium · ${res.low} Low · ${res.none} unmatched`,
      res.high + res.medium > 0 ? "ok" : "warn"
    );
    applyResult(res, rows);
  }, [cfg, log, applyResult]);

  const runServer = useCallback(async () => {
    const bf = ecapRef.current.file!;
    const cf = ctlRef.current.file!;
    log(`linker: ── server fuzzy run · POST /fuzzy ──`);
    const t0 = performance.now();
    try {
      log(`linker: uploading "${bf.name}" + "${cf.name}"…`);
      await wait(180);
      const resp = await runServerFuzzy(bf, cf, cfg);
      const ms = Math.round(performance.now() - t0);
      log(`linker: Flask graded in ${ms} ms → ${resp.high} High · ${resp.medium} Medium · ${resp.low} Low · ${resp.none} unmatched`, "ok");
      const rows = (resp.openRows ?? []) as Row[];
      applyResult(resp, rows);
    } catch (e) {
      const msg = e instanceof Error ? e.message : "server error";
      setError(`Flask /fuzzy failed — ${msg}. Switch to the LOCAL engine to run in-browser.`);
      log(`linker: server run failed — ${msg}`, "err");
    }
  }, [cfg, log, applyResult]);

  const run = () => {
    setError(null);
    if (engine === "server" && (!ecap.file || !ctl.file)) {
      setError("The SERVER engine uploads real workbook files — load both via the drop zones (demo data runs on the LOCAL engine).");
      log("linker: server run blocked — demo data has no files to upload", "warn");
      return;
    }
    setRunning(true);
    setResult(null);
    const p = engine === "server" ? runServer() : runLocal();
    p.finally(() => setRunning(false));
  };

  const loadDemo = async () => {
    log("linker: generating demo ECAP + control-testing workbooks…");
    await wait(200);
    const demo = buildLinkerDemo();
    setEcap({ file: null, data: { fileName: "ecap_demo.xlsx", sheetName: "ECAP", headers: Object.keys(demo.ecap[0]), rows: demo.ecap }, busy: false, error: null });
    setCtl({ file: null, data: { fileName: "controls_demo.xlsx", sheetName: "Controls", headers: Object.keys(demo.control[0]), rows: demo.control }, busy: false, error: null });
    const de = detectLinkerColumns(Object.keys(demo.ecap[0]), "ecap");
    const dc = detectLinkerColumns(Object.keys(demo.control[0]), "control");
    setStatusCol(de.statusCol);
    setEcapRefCol(de.refCol);
    setEcapScopeCol(de.scopeCol);
    setEcapTextCols(de.textCols);
    setCtlRefCol(dc.refCol);
    setCtlScopeCol(dc.scopeCol);
    setCtlTextCols(dc.textCols);
    setError(null);
    log(`linker: demo loaded — ${demo.ecap.length} exceptions · ${demo.control.length} controls · running…`, "ok");
    // run synchronously on the demo rows
    const c: LinkerConfig = {
      statusCol: de.statusCol,
      statusOpenValue: "O",
      ecapTextCols: de.textCols,
      controlTextCols: dc.textCols,
      scopeBaseCol: de.scopeCol,
      scopeControlCol: dc.scopeCol,
      ecapRefCol: de.refCol,
      controlRefCol: dc.refCol,
    };
    const res = linkRisks(demo.ecap, demo.control, c);
    applyResult(res, openRowsFor(demo.ecap, c));
  };

  const toggleExpand = (i: number) => {
    setExpanded((s) => {
      const n = new Set(s);
      if (n.has(i)) n.delete(i);
      else n.add(i);
      return n;
    });
  };

  const exportCsv = () => {
    if (!result) return;
    const head = ["ECAP Ref", "Confidence", "Score %", "Matched Control", "Shared Terms", "Scope Aligned", "Rationale"];
    const lines = [head.join(",")];
    const esc = (v: unknown) => {
      const s = String(v ?? "").replace(/"/g, '""');
      return /[",\n]/.test(s) ? `"${s}"` : s;
    };
    result.linked.forEach((m) => {
      const ref = fmtCell(openRows[m.ecapIndex]?.[result.ecapRefCol]);
      lines.push(
        [ref, m.confidence, Math.round(m.score * 100), m.controlRef, m.matchedTokens.length, m.scopeAligned ? "yes" : "no", m.rationale]
          .map(esc)
          .join(",")
      );
    });
    downloadBlob(new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8" }), "risk_linkage_audit.csv");
    toast("Risk linkage audit exported (CSV)");
  };

  return (
    <div>
      {/* ============ console ============ */}
      <section className="mb-6 border border-line bg-ink-900/80 shadow-[0_24px_60px_-30px_rgba(0,0,0,0.8)]">
        <div className="flex items-center justify-between border-b border-line-soft px-5 py-3">
          <div>
            <h3 className="font-mono text-[11px] font-semibold tracking-[0.24em] text-fog">RISK LINKER · FUZZY MATCH</h3>
            <p className="mt-0.5 font-body text-[12px] text-moss">
              ECAP baseline exceptions ↔ control-testing risks · graded High / Medium / Low
            </p>
          </div>
          <button
            onClick={loadDemo}
            disabled={running}
            className="flex items-center gap-2 border border-leaf/40 bg-leaf-dim px-3 py-1.5 font-mono text-[11px] tracking-widest text-leaf transition-all hover:bg-leaf hover:text-ink-950 disabled:cursor-not-allowed disabled:opacity-50"
          >
            <svg viewBox="0 0 14 14" className="h-3 w-3" fill="none" aria-hidden>
              <path d="M3 2l8 5-8 5V2z" fill="currentColor" />
            </svg>
            DEMO DATA
          </button>
        </div>

        <div className="grid gap-4 p-5 lg:grid-cols-[1fr_auto_1fr]">
          <DropZone
            slot="A"
            title="ECAP Baseline"
            hint="issues / exceptions export"
            accent="leaf"
            file={ecap.file}
            data={ecap.data}
            busy={ecap.busy}
            error={ecap.error}
            onFile={(f) => load("ecap", f)}
            onClear={() => {
              setEcap(emptySlot);
              setResult(null);
            }}
          />
          <div className="flex items-center justify-center px-1 lg:flex-col" aria-hidden>
            <div className="hidden h-10 w-px bg-line lg:block" />
            <span className="flex h-11 w-11 items-center justify-center border border-line bg-ink-850 text-leaf">
              <svg viewBox="0 0 24 24" className="h-5 w-5 lg:rotate-90" fill="none">
                <path d="M4 8h13m0 0l-3.5-3.5M17 8l-3.5 3.5M20 16H7m0 0l3.5-3.5M7 16l3.5 3.5" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </span>
            <div className="hidden h-10 w-px bg-line lg:block" />
          </div>
          <DropZone
            slot="B"
            title="Control Testing"
            hint="control framework / risk register"
            accent="gold"
            file={ctl.file}
            data={ctl.data}
            busy={ctl.busy}
            error={ctl.error}
            onFile={(f) => load("ctl", f)}
            onClear={() => {
              setCtl(emptySlot);
              setResult(null);
            }}
          />
        </div>

        {/* config */}
        <div className="border-t border-line-soft bg-ink-850/70 px-5 py-4">
          <div className="mb-3 flex items-center justify-between">
            <h4 className="font-mono text-[10.5px] font-semibold tracking-[0.2em] text-fog">MAPPING CONFIG</h4>
            <label className="flex items-center gap-2 font-mono text-[10.5px] text-fog">
              STATUS =
              <input
                value={statusOpen}
                onChange={(e) => setStatusOpen(e.target.value)}
                placeholder="O (blank = no filter)"
                className="w-28 border border-line bg-ink-950 px-2 py-1 font-mono text-[11px] text-mist outline-none focus:border-leaf"
              />
            </label>
          </div>
          <div className="grid gap-x-4 gap-y-3 sm:grid-cols-2 lg:grid-cols-3">
            <Select label="BASELINE STATUS COL" value={statusCol} onChange={setStatusCol} options={ecap.data?.headers ?? []} disabled={!ecap.data} />
            <Select label="BASELINE REF COL" value={ecapRefCol} onChange={setEcapRefCol} options={ecap.data?.headers ?? []} disabled={!ecap.data} />
            <Select label="BASELINE SCOPE COL" value={ecapScopeCol} onChange={setEcapScopeCol} options={ecap.data?.headers ?? []} disabled={!ecap.data} />
            <Select label="CONTROL REF COL" value={ctlRefCol} onChange={setCtlRefCol} options={ctl.data?.headers ?? []} disabled={!ctl.data} />
            <Select label="CONTROL SCOPE COL" value={ctlScopeCol} onChange={setCtlScopeCol} options={ctl.data?.headers ?? []} disabled={!ctl.data} />
            <div className="lg:col-span-3 grid gap-3 sm:grid-cols-2">
              <TextCols label="BASELINE RISK TEXT COLS (combined)" headers={ecap.data?.headers ?? []} active={ecapTextCols} setActive={setEcapTextCols} disabled={!ecap.data} accent="leaf" />
              <TextCols label="CONTROL RISK TEXT COLS (combined)" headers={ctl.data?.headers ?? []} active={ctlTextCols} setActive={setCtlTextCols} disabled={!ctl.data} accent="gold" />
            </div>
          </div>

          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-line-soft pt-4">
            <p className="max-w-xl font-mono text-[10.5px] leading-relaxed text-moss">
              {engine === "server"
                ? "SERVER engine posts both files + this mapping to Flask /fuzzy."
                : "LOCAL engine tokenizes risk text (HTML/accent normalized), scores token + bigram overlap, weighs department scope, and grades confidence — all in-browser."}
            </p>
            <button
              onClick={run}
              disabled={!canRun}
              className="flex items-center gap-3 border border-leaf/60 bg-leaf-dim px-6 py-3 font-mono text-xs font-bold tracking-[0.2em] text-leaf transition-all hover:-translate-y-0.5 hover:bg-leaf hover:text-ink-950 disabled:cursor-not-allowed disabled:opacity-40"
            >
              {running ? (
                <>
                  <svg viewBox="0 0 16 16" className="h-3.5 w-3.5 animate-spin" fill="none" aria-hidden>
                    <circle cx="8" cy="8" r="6" stroke="currentColor" strokeWidth="2" opacity="0.25" />
                    <path d="M14 8a6 6 0 0 0-6-6" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
                  </svg>
                  MATCHING…
                </>
              ) : (
                <>
                  <svg viewBox="0 0 16 16" className="h-3.5 w-3.5" fill="none" aria-hidden>
                    <circle cx="6.5" cy="6.5" r="4.5" stroke="currentColor" strokeWidth="1.8" />
                    <path d="M10 10l4 4" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
                  </svg>
                  RUN FUZZY MATCH
                </>
              )}
            </button>
          </div>
        </div>
      </section>

      {error && (
        <p className="rise-in mb-6 border border-flare/40 bg-flare-dim px-4 py-2.5 font-mono text-xs text-flare">▲ {error}</p>
      )}

      {/* ============ results ============ */}
      {result && (
        <section id="linker-results" className="scroll-mt-6 pb-20">
          <div className="mb-5 flex flex-wrap items-end justify-between gap-4">
            <div>
              <p className="font-mono text-[11px] font-semibold tracking-[0.28em] text-leaf">LINKAGE REPORT</p>
              <h3 className="mt-2 font-display text-2xl font-bold tracking-tight text-mist sm:text-3xl">
                {result.high + result.medium} of {result.openTotal} open exceptions linked to controls
              </h3>
              <p className="mt-1.5 font-mono text-[11px] text-moss">
                baseline <span className="text-fog">{result.total.toLocaleString()}</span> rows · open in scope{" "}
                <span className="text-fog">{result.openTotal.toLocaleString()}</span> · control framework{" "}
                <span className="text-fog">{result.linked.length ? result.controlHeaders.length : 0} cols</span>
              </p>
            </div>
            <button
              onClick={exportCsv}
              className="border border-line px-4 py-2 font-mono text-[11px] font-semibold tracking-widest text-fog transition-all hover:-translate-y-0.5 hover:border-moss hover:text-mist"
            >
              ↓ EXPORT AUDIT CSV
            </button>
          </div>

          <SummaryRail result={result} />
          <LinkTable result={result} openRows={openRows} expanded={expanded} toggle={toggleExpand} cfg={cfg} ctl={ctl.data} />
        </section>
      )}
    </div>
  );
}

/* ---------------- summary rail ---------------- */

function SummaryRail({ result }: { result: LinkerResult }) {
  const high = useCountUp(result.high, true);
  const med = useCountUp(result.medium, true);
  const low = useCountUp(result.low, true);
  const none = useCountUp(result.none, true);
  const open = result.openTotal || 1;
  const segs: [Confidence, number][] = [
    ["High", result.high],
    ["Medium", result.medium],
    ["Low", result.low],
    ["None", result.none],
  ];
  return (
    <div className="grid gap-3 lg:grid-cols-[1.25fr_1fr]">
      <div className="border border-line-soft bg-ink-850/80 px-5 py-5">
        <p className="font-mono text-[10px] font-semibold tracking-[0.22em] text-fog">CONFIDENCE DISTRIBUTION</p>
        <div className="mt-3 grid grid-cols-4 gap-3">
          {(["High", "Medium", "Low", "None"] as Confidence[]).map((c) => {
            const val = c === "High" ? high : c === "Medium" ? med : c === "Low" ? low : none;
            return (
              <div key={c} className="border border-line-soft bg-ink-950/60 px-3 py-3 text-center">
                <p className={`font-display text-3xl font-bold tnum ${c === "High" ? "text-leaf" : c === "Medium" ? "text-gold" : c === "Low" ? "text-flare" : "text-moss"}`}>
                  {val}
                </p>
                <p className="mt-1 font-mono text-[9.5px] tracking-[0.14em] text-fog">{conf[c].label}</p>
              </div>
            );
          })}
        </div>
        <div className="mt-4 flex h-3 overflow-hidden bg-ink-950">
          {segs.map(([c, n]) => (
            <div key={c} className={`${conf[c].bar} h-full transition-[width] duration-700`} style={{ width: `${(n / open) * 100}%` }} />
          ))}
        </div>
        <div className="mt-2 flex flex-wrap gap-4 font-mono text-[10px] text-fog">
          {segs.map(([c, n]) => (
            <span key={c} className="flex items-center gap-1.5">
              <i className={`h-2 w-2 ${conf[c].bar}`} /> {conf[c].label.toLowerCase()} {n}
            </span>
          ))}
        </div>
      </div>

      <div className="flex flex-col justify-between border border-line-soft bg-ink-850/80 px-5 py-5">
        <p className="font-mono text-[10px] font-semibold tracking-[0.22em] text-fog">COVERAGE</p>
        <div>
          <p className="mt-2 font-display text-5xl font-bold tnum text-mist">
            {Math.round(((result.high + result.medium) / open) * 100)}
            <span className="text-2xl text-moss">%</span>
          </p>
          <p className="mt-1 font-body text-sm text-fog">of open exceptions have at least a medium-confidence control link.</p>
        </div>
        <p className="mt-3 border-l-2 border-gold pl-3 font-mono text-[10.5px] leading-relaxed text-fog">
          <span className="text-gold">{result.none} unmatched</span> exception{result.none === 1 ? "" : "s"} may represent
          control-testing coverage gaps — review them first.
        </p>
      </div>
    </div>
  );
}

/* ---------------- link table ---------------- */

function LinkTable({
  result,
  openRows,
  expanded,
  toggle,
  cfg,
  ctl,
}: {
  result: LinkerResult;
  openRows: Row[];
  expanded: Set<number>;
  toggle: (i: number) => void;
  cfg: LinkerConfig;
  ctl: SheetData | null;
}) {
  const rows = result.linked
    .map((m, i) => ({ m, i, row: openRows[m.ecapIndex] }))
    .sort((a, b) => b.m.score - a.m.score);

  return (
    <div className="mt-4 border border-line-soft bg-ink-850/80">
      <div className="overflow-x-auto">
        <table className="w-full min-w-[860px] text-left">
          <thead>
            <tr className="border-b border-line-soft font-mono text-[10px] tracking-[0.16em] text-fog">
              <th className="px-4 py-2.5 font-semibold">ECAP REF</th>
              <th className="px-4 py-2.5 font-semibold">CONFIDENCE</th>
              <th className="px-4 py-2.5 font-semibold">SCORE</th>
              <th className="px-4 py-2.5 font-semibold">MATCHED CONTROL</th>
              <th className="px-4 py-2.5 font-semibold">SHARED TERMS</th>
              <th className="px-4 py-2.5 font-semibold">SCOPE</th>
              <th className="px-4 py-2.5 font-semibold">RATIONALE</th>
              <th className="px-2 py-2.5" />
            </tr>
          </thead>
          <tbody>
            {rows.map(({ m, i, row }) => {
              const c = conf[m.confidence];
              const isOpen = expanded.has(i);
              const ref = fmtCell(row?.[result.ecapRefCol]);
              const scope = row?.[cfg.scopeBaseCol];
              const ctlRow = ctl?.rows[m.controlIndex];
              return (
                <FragmentRow
                  key={i}
                  i={i}
                  m={m}
                  refLabel={ref}
                  scopeLabel={fmtCell(scope)}
                  ctlRow={ctlRow}
                  cfg={cfg}
                  ecapRow={row}
                  c={c}
                  isOpen={isOpen}
                  toggle={toggle}
                />
              );
            })}
            {rows.length === 0 && (
              <tr>
                <td colSpan={8} className="px-4 py-8 text-center font-mono text-xs text-moss">
                  No open exceptions to grade.
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function FragmentRow({
  i,
  m,
  refLabel,
  scopeLabel,
  ctlRow,
  cfg,
  ecapRow,
  c,
  isOpen,
  toggle,
}: {
  i: number;
  m: import("../lib/fuzzy").FuzzyMatch;
  refLabel: string;
  scopeLabel: string;
  ctlRow: Row | undefined;
  cfg: LinkerConfig;
  ecapRow: Row | undefined;
  c: { badge: string; bar: string; label: string };
  isOpen: boolean;
  toggle: (i: number) => void;
}) {
  return (
    <>
      <tr
        onClick={() => toggle(i)}
        className={`cursor-pointer border-b border-line-soft/60 transition-colors hover:bg-ink-800 ${isOpen ? "bg-ink-800" : ""}`}
      >
        <td className="px-4 py-3 font-mono text-xs font-semibold text-mist">{refLabel}</td>
        <td className="px-4 py-3">
          <span className={`inline-block border px-2 py-0.5 font-mono text-[10px] font-bold tracking-[0.12em] ${c.badge}`}>
            {c.label}
          </span>
        </td>
        <td className="px-4 py-3">
          <div className="flex items-center gap-2">
            <div className="h-1.5 w-14 overflow-hidden bg-ink-950">
              <div className={`h-full ${c.bar}`} style={{ width: `${Math.round(m.score * 100)}%` }} />
            </div>
            <span className="font-mono text-[11px] text-fog tnum">{Math.round(m.score * 100)}%</span>
          </div>
        </td>
        <td className="px-4 py-3 font-mono text-xs text-gold">{m.controlRef}</td>
        <td className="px-4 py-3 font-mono text-xs text-fog tnum">{m.matchedTokens.length}</td>
        <td className="px-4 py-3">
          <span className={`font-mono text-[10px] tracking-wider ${m.scopeAligned ? "text-leaf" : "text-moss"}`}>
            {m.scopeAligned ? "● ALIGNED" : "○ differs"}
          </span>
        </td>
        <td className="max-w-[280px] truncate px-4 py-3 font-body text-[12px] text-fog">{m.rationale}</td>
        <td className="px-2 py-3 text-center font-mono text-moss">{isOpen ? "▾" : "▸"}</td>
      </tr>
      {isOpen && (
        <tr className="border-b border-line-soft bg-ink-950/50">
          <td colSpan={8} className="px-6 py-4">
            <div className="grid gap-4 lg:grid-cols-2">
              <div>
                <p className="font-mono text-[10px] font-semibold tracking-[0.18em] text-leaf">BASELINE · {scopeLabel}</p>
                <p className="mt-1.5 font-body text-[13px] leading-relaxed text-mist">
                  {joinRiskText(ecapRow ?? {}, cfg.ecapTextCols)}
                </p>
              </div>
              <div>
                <p className="font-mono text-[10px] font-semibold tracking-[0.18em] text-gold">CONTROL · {fmtCell(ctlRow?.[cfg.scopeControlCol])}</p>
                <p className="mt-1.5 font-body text-[13px] leading-relaxed text-mist">
                  {ctlRow ? joinRiskText(ctlRow, cfg.controlTextCols) : "No matched control row."}
                </p>
              </div>
            </div>
            {m.matchedTokens.length > 0 && (
              <div className="mt-3">
                <p className="font-mono text-[10px] font-semibold tracking-[0.18em] text-fog">SHARED RISK TERMS</p>
                <div className="mt-1.5 flex flex-wrap gap-1.5">
                  {m.matchedTokens.map((t) => (
                    <span key={t} className="border border-leaf/40 bg-leaf/10 px-2 py-0.5 font-mono text-[10.5px] text-leaf">
                      {t}
                    </span>
                  ))}
                </div>
              </div>
            )}
            {m.alternatives.length > 0 && (
              <div className="mt-3">
                <p className="font-mono text-[10px] font-semibold tracking-[0.18em] text-fog">RUNNER-UP MATCHES</p>
                <div className="mt-1.5 flex flex-wrap gap-2">
                  {m.alternatives.map((a) => (
                    <span key={a.index} className="border border-line bg-ink-850 px-2 py-1 font-mono text-[10.5px] text-fog">
                      {a.ref} · <span className="text-mist tnum">{Math.round(a.score * 100)}%</span>{" "}
                      <span className={a.confidence === "High" ? "text-leaf" : a.confidence === "Medium" ? "text-gold" : "text-flare"}>
                        {a.confidence}
                      </span>
                    </span>
                  ))}
                </div>
              </div>
            )}
            <p className="mt-3 font-mono text-[10.5px] text-moss">
              text similarity <span className="text-fog tnum">{Math.round(m.textSim * 100)}%</span> · scope affinity{" "}
              <span className="text-fog tnum">{Math.round(m.scopeAffinity * 100)}%</span>
            </p>
          </td>
        </tr>
      )}
    </>
  );
}
