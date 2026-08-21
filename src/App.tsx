import { useCallback, useEffect, useRef, useState } from "react";
import DropZone from "./components/DropZone";
import MappingPanel, { type Phase } from "./components/MappingPanel";
import StatsRail from "./components/StatsRail";
import ResultsTable from "./components/ResultsTable";
import ActivityLog, { type LogEntry } from "./components/ActivityLog";
import RiskLinker from "./components/RiskLinker";
import { useReveal } from "./hooks/useReveal";
import {
  buildDemoWorkbooks,
  compareSheets,
  exportMissingCsv,
  exportMissingXlsx,
  fmtDate,
  guessComparisonKey,
  guessDateColumn,
  guessKeyColumn,
  isValidWorkbook,
  parseThreshold,
  parseWorkbookBuffer,
  parseWorkbookFile,
  type CompareResult,
  type SheetData,
} from "./lib/excel";
import { probeServer, runServerCompare, type Engine } from "./lib/server";

interface Slot {
  file: File | null;
  data: SheetData | null;
  busy: boolean;
  error: string | null;
}

const emptySlot: Slot = { file: null, data: null, busy: false, error: null };
const wait = (ms: number) => new Promise((r) => setTimeout(r, ms));
const now = () => new Date().toLocaleTimeString("en-GB", { hour12: false });

const LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ".split("");

const STEPS: [string, string][] = [
  ["01", "Load the Ecap exceptions baseline"],
  ["02", "Load the comparison workbook"],
  ["03", "Set the cutoff + match keys"],
  ["04", "Run the diff · export what's missing"],
];

export default function App() {
  const [base, setBase] = useState<Slot>(emptySlot);
  const [comp, setComp] = useState<Slot>(emptySlot);
  const [keyCol, setKeyCol] = useState("");
  const [dateCol, setDateCol] = useState("");
  const [compKeyCol, setCompKeyCol] = useState("");
  const [threshold, setThreshold] = useState("2026-04-01");
  const [phase, setPhase] = useState<Phase>("idle");
  const [result, setResult] = useState<CompareResult | null>(null);
  const [consoleError, setConsoleError] = useState<string | null>(null);
  const [logs, setLogs] = useState<LogEntry[]>([]);
  const [toast, setToast] = useState<string | null>(null);
  const [serverOnline, setServerOnline] = useState<boolean | null>(null);
  const [engine, setEngine] = useState<Engine>("local");
  const [mode, setMode] = useState<"diff" | "linker">("diff");

  const logId = useRef(0);
  const resultsRef = useRef<HTMLDivElement>(null);

  // latest-state mirrors so async mapping never reads stale closures
  const baseRef = useRef(base);
  baseRef.current = base;
  const compRef = useRef(comp);
  compRef.current = comp;
  const keyColRef = useRef(keyCol);
  keyColRef.current = keyCol;
  const logWrapRef = useReveal<HTMLDivElement>();
  const resultsRevealRef = useReveal<HTMLDivElement>();

  const log = useCallback((msg: string, kind: LogEntry["kind"] = "info") => {
    setLogs((ls) => [...ls.slice(-120), { id: ++logId.current, time: now(), msg, kind }]);
  }, []);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    window.setTimeout(() => setToast(null), 2800);
  }, []);

  // Auto-detect the Flask backend; arm the server engine when it answers.
  useEffect(() => {
    let alive = true;
    probeServer().then((ok) => {
      if (!alive) return;
      setServerOnline(ok);
      setEngine(ok ? "server" : "local");
      log(
        ok
          ? "Flask backend detected at /compare — SERVER engine armed"
          : "no backend at /compare — running on the LOCAL in-browser engine",
        ok ? "ok" : "info"
      );
    });
    return () => {
      alive = false;
    };
  }, [log]);

  /* ---------------- file intake ---------------- */

  const loadFile = async (which: "base" | "comp", file: File) => {
    const setter = which === "base" ? setBase : setComp;
    if (!isValidWorkbook(file)) {
      setter((s) => ({ ...s, error: `"${file.name}" is not a supported workbook (.xlsx / .xls / .csv).` }));
      log(`rejected "${file.name}" — unsupported format`, "err");
      return;
    }
    setter((s) => ({ ...s, file, busy: true, error: null }));
    log(`reading "${file.name}" (${(file.size / 1024).toFixed(1)} KB)…`);
    try {
      const data = await parseWorkbookFile(file);
      const next: Slot = { file, data, busy: false, error: null };
      setter(next);
      // sync mirrors immediately so a same-tick second load never reads stale state
      if (which === "base") baseRef.current = next;
      else compRef.current = next;
      log(`parsed "${file.name}" → sheet "${data.sheetName}", ${data.rows.length} rows × ${data.headers.length} cols`, "ok");
      applyAutoMapping(which === "base" ? data : null, which === "comp" ? data : null);
    } catch (e) {
      setter((s) => ({ ...s, busy: false, error: e instanceof Error ? e.message : "Could not parse this workbook." }));
      log(`failed to parse "${file.name}"`, "err");
    }
  };

  /** Auto-guess columns whenever a slot changes; keeps manual picks when still valid. */
  const applyAutoMapping = (newBase: SheetData | null, newComp: SheetData | null) => {
    const b = newBase ?? baseRef.current.data;
    const c = newComp ?? compRef.current.data;
    if (newBase) {
      const k = guessKeyColumn(newBase);
      const d = guessDateColumn(newBase);
      setKeyCol(k);
      setDateCol(d);
      keyColRef.current = k;
      log(`auto-detected baseline columns — key: "${k}", date: "${d}"`);
      if (c) setCompKeyCol(guessComparisonKey(c, k));
    }
    if (newComp && b) {
      const ck = guessComparisonKey(newComp, keyColRef.current || guessKeyColumn(b));
      setCompKeyCol(ck);
      log(`auto-matched comparison key → "${ck}"`);
    }
    setResult(null);
    setPhase(b && c ? "ready" : "idle");
  };

  const clearSlot = (which: "base" | "comp") => {
    (which === "base" ? setBase : setComp)(emptySlot);
    setResult(null);
    setPhase(phase === "running" ? "running" : "idle");
    log(`${which === "base" ? "baseline" : "comparison"} ejected`, "warn");
  };

  /* ---------------- the diff run ---------------- */

  const runPipeline = useCallback(
    async (b: SheetData, c: SheetData, kCol: string, dCol: string, cKeyCol: string, th: string) => {
      setConsoleError(null);
      if (!kCol || !dCol || !cKeyCol || !th) {
        setConsoleError("Complete the mapping — key columns, date column and threshold are all required.");
        return;
      }
      setPhase("running");
      setResult(null);
      log(`── run initiated · cutoff ${fmtDate(parseThreshold(th))} ──`);
      try {
        await wait(300);
        log(`indexing comparison keys on "${cKeyCol}" — ${c.rows.length.toLocaleString()} rows → hash set`);
        await wait(340);
        const res = compareSheets(b, c, kCol, dCol, cKeyCol, th);
        log(
          `baseline scan on "${dCol}" — ${res.filteredTotal.toLocaleString()} rows in scope, ${res.skippedDates} skipped (unparseable dates)${
            res.duplicateKeys ? `, ${res.duplicateKeys} duplicate keys` : ""
          }`,
          res.skippedDates ? "warn" : "info"
        );
        await wait(380);
        log(`diffing key sets… ${res.missing.length.toLocaleString()} missing · ${res.matched.toLocaleString()} matched`);
        await wait(260);
        log(
          `✓ run complete — reconciliation rate ${(res.matchRate * 100).toFixed(1)}%`,
          res.missing.length === 0 ? "ok" : "warn"
        );
        setResult(res);
        setPhase("done");
        window.setTimeout(() => resultsRef.current?.scrollIntoView({ behavior: "smooth", block: "start" }), 120);
      } catch (e) {
        setConsoleError(e instanceof Error ? e.message : "Unexpected error while diffing.");
        setPhase("ready");
        log(`run failed — ${e instanceof Error ? e.message : "unknown error"}`, "err");
      }
    },
    [log]
  );

  const runServerFlow = useCallback(
    async (bf: File, cf: File, th: string) => {
      setConsoleError(null);
      setPhase("running");
      setResult(null);
      log(`── server run · POST /compare · cutoff ${fmtDate(parseThreshold(th))} ──`);
      const t0 = performance.now();
      try {
        log(`uploading "${bf.name}" + "${cf.name}" (${((bf.size + cf.size) / 1024).toFixed(1)} KB)…`);
        await wait(220);
        const resp = await runServerCompare(bf, cf, th);
        const ms = Math.round(performance.now() - t0);
        const matched = Math.max(0, resp.total_filtered - resp.missing_count);
        const union: string[] = [];
        for (const it of resp.missing_items)
          for (const k of Object.keys(it)) if (!union.includes(k)) union.push(k);
        log(
          `Flask responded in ${ms} ms — ${resp.total_filtered.toLocaleString()} in scope, ${resp.missing_count.toLocaleString()} missing`,
          resp.missing_count ? "warn" : "ok"
        );
        log(`server applied backend column config (ID · Status="open" · Date < cutoff)`);
        setResult({
          source: "server",
          missing: resp.missing_items,
          filteredTotal: resp.total_filtered,
          baselineTotal: resp.total_baseline,
          comparisonTotal: resp.total_comparison,
          matched,
          matchRate: resp.total_filtered > 0 ? matched / resp.total_filtered : 1,
          headers: union.length ? union : ["ID"],
          thresholdLabel: fmtDate(parseThreshold(th)),
        });
        setPhase("done");
        window.setTimeout(() => resultsRef.current?.scrollIntoView({ behavior: "smooth", block: "start" }), 120);
      } catch (e) {
        const msg = e instanceof Error ? e.message : "server error";
        setConsoleError(
          `Flask /compare failed — ${msg}. Is the backend running? Switch to the LOCAL engine to diff in-browser instead.`
        );
        setPhase("ready");
        log(`server run failed — ${msg}`, "err");
      }
    },
    [log]
  );

  const executeRun = () => {
    if (phase === "running") return;
    if (engine === "server") {
      if (!base.file || !comp.file) {
        setConsoleError("The SERVER engine uploads real workbook files — both slots need one.");
        return;
      }
      if (!threshold) {
        setConsoleError("Set the date threshold before running.");
        return;
      }
      runServerFlow(base.file, comp.file, threshold);
    } else if (base.data && comp.data) {
      runPipeline(base.data, comp.data, keyCol, dateCol, compKeyCol, threshold);
    }
  };

  /* ---------------- demo session ---------------- */

  const loadDemo = async () => {
    log("generating demo workbooks in-memory…");
    await wait(240);
    const demo = buildDemoWorkbooks();
    const b = parseWorkbookBuffer(demo.baseline, "ecap_baseline_demo.xlsx");
    const c = parseWorkbookBuffer(demo.comparison, "cleared_items_demo.xlsx");
    setBase({ file: null, data: b, busy: false, error: null });
    setComp({ file: null, data: c, busy: false, error: null });
    const k = guessKeyColumn(b);
    const d = guessDateColumn(b);
    const ck = guessComparisonKey(c, k);
    setKeyCol(k);
    setDateCol(d);
    setCompKeyCol(ck);
    setThreshold("2026-04-01");
    setPhase("ready");
    log(`demo baseline loaded — ${b.rows.length} rows · key "${k}", date "${d}"`, "ok");
    log(`demo comparison loaded — ${c.rows.length} rows · key "${ck}"`, "ok");
    if (engine === "server") {
      const xlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
      const bFile = new File([demo.baseline.buffer as ArrayBuffer], "ecap_baseline_demo.xlsx", { type: xlsxType });
      const cFile = new File([demo.comparison.buffer as ArrayBuffer], "cleared_items_demo.xlsx", { type: xlsxType });
      setBase((s) => ({ ...s, file: bFile }));
      setComp((s) => ({ ...s, file: cFile }));
      log("demo workbooks materialized as files — uploading to Flask");
      runServerFlow(bFile, cFile, "2026-04-01");
    } else {
      runPipeline(b, c, k, d, ck, "2026-04-01");
    }
  };

  const resetAll = () => {
    setBase(emptySlot);
    setComp(emptySlot);
    setKeyCol("");
    setDateCol("");
    setCompKeyCol("");
    setResult(null);
    setConsoleError(null);
    setPhase("idle");
    log("session cleared", "warn");
  };

  const canRun =
    phase !== "running" &&
    !!threshold &&
    (engine === "server" ? !!base.file && !!comp.file : !!base.data && !!comp.data);
  const phaseLabel = phase === "idle" ? "IDLE" : phase === "ready" ? "ARMED" : phase === "running" ? "RUNNING" : "COMPLETE";
  const phaseColor = phase === "running" ? "bg-gold" : phase === "done" ? "bg-leaf" : phase === "ready" ? "bg-leaf" : "bg-moss";

  /* ---------------- render ---------------- */

  return (
    <div className="relative min-h-screen overflow-x-clip">
      {/* drifting selection sprites */}
      <div className="pointer-events-none fixed inset-0 z-0" aria-hidden>
        <div className="drift-cell left-[6%] top-[18%] h-16 w-24" style={{ animation: "drift-a 26s ease-in-out infinite" }} />
        <div className="drift-cell right-[9%] top-[44%] h-20 w-20" style={{ animation: "drift-b 32s ease-in-out infinite" }} />
        <div className="drift-cell bottom-[12%] left-[16%] h-14 w-32" style={{ animation: "drift-a 38s ease-in-out infinite reverse" }} />
      </div>

      <div className="relative z-10 mx-auto max-w-6xl px-4 sm:px-6">
        {/* ============ header ============ */}
        <header className="flex flex-wrap items-center justify-between gap-4 pb-5 pt-7">
          <div className="flex items-center gap-3.5">
            <svg viewBox="0 0 44 44" className="h-11 w-11" aria-hidden>
              <rect x="2" y="2" width="40" height="40" rx="7" fill="#111e17" stroke="#22392c" strokeWidth="1.5" />
              <path d="M10 14h24M10 22h24M10 30h24M19 8v28" stroke="#3ecf8e" strokeWidth="1.8" />
              <rect x="23" y="25" width="11" height="9" fill="#e8695c" />
            </svg>
            <div>
              <h1 className="font-display text-[22px] font-bold leading-none tracking-tight text-mist">
                Exception <span className="text-leaf">Checker</span>
              </h1>
              <p className="mt-1 font-mono text-[10px] tracking-[0.24em] text-moss">ECAP · XLS-DIFF RECONCILIATION CONSOLE</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            <span
              className="flex items-center gap-2 border border-line bg-ink-850 px-3 py-1.5 font-mono text-[11px] tracking-widest text-fog"
              title="Flask backend probe (GET /api/health)"
            >
              <i
                className={`h-2 w-2 rounded-full ${
                  serverOnline === null ? "bg-gold led-on" : serverOnline ? "bg-leaf" : "bg-moss"
                }`}
              />
              API {serverOnline === null ? "PROBING" : serverOnline ? "ONLINE" : "OFFLINE"}
            </span>
            <span className="flex items-center gap-2 border border-line bg-ink-850 px-3 py-1.5 font-mono text-[11px] tracking-widest text-fog">
              <i className={`h-2 w-2 rounded-full ${phaseColor} ${phase !== "idle" ? "led-on" : ""}`} />
              {phaseLabel}
            </span>
            <button
              onClick={resetAll}
              className="border border-line px-3 py-1.5 font-mono text-[11px] tracking-widest text-fog transition-colors hover:border-flare/60 hover:text-flare"
            >
              RESET
            </button>
          </div>
        </header>

        {/* ============ column-letter strip ============ */}
        <div className="relative mb-6 flex overflow-hidden border border-line-soft bg-ink-850/70" aria-hidden>
          <span className="flex w-8 shrink-0 items-center justify-center border-r border-line-soft bg-ink-800 font-mono text-[10px] text-moss">
            1
          </span>
          <div className="relative flex flex-1">
            {LETTERS.map((l) => (
              <span key={l} className="flex-1 border-r border-line-soft/60 py-1 text-center font-mono text-[10px] text-moss last:border-r-0">
                {l}
              </span>
            ))}
            <span className="col-glider pointer-events-none absolute inset-y-0 w-[calc(100%/26)] border border-leaf/70 bg-leaf/10" />
          </div>
        </div>

        {/* ============ mode tabs (workbook sheets) ============ */}
        <div className="mb-7 flex items-end gap-1" role="tablist" aria-label="Workspace mode">
          <button
            role="tab"
            aria-selected={mode === "diff"}
            onClick={() => setMode("diff")}
            className={`relative -mb-px border border-b-0 px-5 pb-2.5 pt-2 font-mono text-[11px] font-semibold tracking-[0.18em] transition-colors ${
              mode === "diff"
                ? "border-line bg-ink-850 text-leaf"
                : "border-transparent bg-ink-900/40 text-moss hover:text-fog"
            }`}
          >
            <span className="flex items-center gap-2">
              <svg viewBox="0 0 14 14" className="h-3.5 w-3.5" fill="none" aria-hidden>
                <path d="M2 4l3 3-3 3M7.5 11H12" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
              EXCEPTION DIFF
            </span>
            {mode === "diff" && <span className="absolute inset-x-0 top-0 h-0.5 bg-leaf" />}
          </button>
          <button
            role="tab"
            aria-selected={mode === "linker"}
            onClick={() => setMode("linker")}
            className={`relative -mb-px border border-b-0 px-5 pb-2.5 pt-2 font-mono text-[11px] font-semibold tracking-[0.18em] transition-colors ${
              mode === "linker"
                ? "border-line bg-ink-850 text-gold"
                : "border-transparent bg-ink-900/40 text-moss hover:text-fog"
            }`}
          >
            <span className="flex items-center gap-2">
              <svg viewBox="0 0 14 14" className="h-3.5 w-3.5" fill="none" aria-hidden>
                <circle cx="4.5" cy="4.5" r="2.5" stroke="currentColor" strokeWidth="1.4" />
                <circle cx="9.5" cy="9.5" r="2.5" stroke="currentColor" strokeWidth="1.4" />
                <path d="M6.3 6.3l1.4 1.4" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
              </svg>
              RISK LINKER
            </span>
            {mode === "linker" && <span className="absolute inset-x-0 top-0 h-0.5 bg-gold" />}
          </button>
          <div className="ml-2 flex-1 border-b border-line" />
          <span className="pb-2.5 pl-3 font-mono text-[10px] tracking-[0.18em] text-moss">
            {mode === "diff" ? "SHEET 1 · RECONCILIATION" : "SHEET 2 · CONTROL MAPPING"}
          </span>
        </div>

        {mode === "diff" && (
          <>
        {/* ============ lede + steps ============ */}
        <section className="mb-8 grid gap-6 lg:grid-cols-[1.5fr_1fr] lg:items-end">
          <div className="reveal in">
            <p className="font-mono text-[11px] font-semibold tracking-[0.28em] text-leaf">OPEN-ITEM RECONCILIATION</p>
            <h2 className="mt-3 max-w-xl font-display text-3xl font-bold leading-[1.08] tracking-tight text-mist sm:text-[40px]">
              What's in the baseline
              <br />
              but <span className="relative whitespace-nowrap">gone<span className="absolute -bottom-1 left-0 h-[3px] w-full bg-flare" /></span> from the comparison?
            </h2>
            <p className="mt-4 max-w-lg font-body text-[15px] leading-relaxed text-fog">
              Load the Ecap exceptions export and a comparison workbook, pick the cutoff date, and the console diffs them on
              your match key — surfacing every open item dated before the cutoff that the comparison file fails to cover.
            </p>
          </div>
          <ol className="grid gap-0 border border-line-soft bg-ink-850/60">
            {STEPS.map(([n, t], i) => (
              <li
                key={n}
                className={`flex items-center gap-4 px-4 py-2.5 transition-colors hover:bg-ink-800 ${i > 0 ? "border-t border-line-soft" : ""}`}
              >
                <span className="font-display text-lg font-bold text-leaf/80 tnum">{n}</span>
                <span className="font-body text-[13px] text-fog">{t}</span>
              </li>
            ))}
          </ol>
        </section>

        {/* ============ console ============ */}
        <section className="mb-6 border border-line bg-ink-900/80 shadow-[0_24px_60px_-30px_rgba(0,0,0,0.8)]">
          <div className="flex items-center justify-between border-b border-line-soft px-5 py-3">
            <h3 className="font-mono text-[11px] font-semibold tracking-[0.24em] text-fog">DIFF CONSOLE</h3>
            <button
              onClick={loadDemo}
              disabled={phase === "running"}
              className="group flex items-center gap-2 border border-leaf/40 bg-leaf-dim px-3 py-1.5 font-mono text-[11px] tracking-widest text-leaf transition-all hover:bg-leaf hover:text-ink-950 disabled:cursor-not-allowed disabled:opacity-50"
            >
              <svg viewBox="0 0 14 14" className="h-3 w-3" fill="none" aria-hidden>
                <path d="M3 2l8 5-8 5V2z" fill="currentColor" />
              </svg>
              {base.data || comp.data ? "REPLAY DEMO DATA" : "TRY DEMO DATA"}
            </button>
          </div>

          <div className="grid gap-4 p-5 lg:grid-cols-[1fr_auto_1fr]">
            <DropZone
              slot="A"
              title="Baseline"
              hint="the Ecap exceptions export"
              accent="leaf"
              file={base.file}
              data={base.data}
              busy={base.busy}
              error={base.error}
              onFile={(f) => loadFile("base", f)}
              onClear={() => clearSlot("base")}
            />
            <div className="flex items-center justify-center px-1 lg:flex-col" aria-hidden>
              <div className="hidden h-10 w-px bg-line lg:block" />
              <span className="flex h-11 w-11 items-center justify-center border border-line bg-ink-850 font-display text-[11px] font-bold tracking-widest text-leaf">
                <svg viewBox="0 0 24 24" className="h-5 w-5 lg:rotate-90" fill="none">
                  <path d="M4 8h13m0 0l-3.5-3.5M17 8l-3.5 3.5M20 16H7m0 0l3.5-3.5M7 16l3.5 3.5" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </span>
              <div className="hidden h-10 w-px bg-line lg:block" />
            </div>
            <DropZone
              slot="B"
              title="Comparison"
              hint="the file to check against"
              accent="gold"
              file={comp.file}
              data={comp.data}
              busy={comp.busy}
              error={comp.error}
              onFile={(f) => loadFile("comp", f)}
              onClear={() => clearSlot("comp")}
            />
          </div>

          {consoleError && (
            <p className="rise-in mx-5 mb-4 border border-flare/40 bg-flare-dim px-4 py-2.5 font-mono text-xs text-flare">
              ▲ {consoleError}
            </p>
          )}

          <MappingPanel
            baseline={base.data}
            comparison={comp.data}
            keyCol={keyCol}
            dateCol={dateCol}
            compKeyCol={compKeyCol}
            setKeyCol={setKeyCol}
            setDateCol={setDateCol}
            setCompKeyCol={setCompKeyCol}
            threshold={threshold}
            setThreshold={setThreshold}
            phase={phase}
            canRun={canRun}
            onRun={executeRun}
            engine={engine}
            serverOnline={serverOnline}
            onEngineChange={(e) => {
              setEngine(e);
              setConsoleError(null);
              log(`engine → ${e === "server" ? "Flask /compare (server)" : "local in-browser"}`);
            }}
          />
        </section>

        {/* ============ activity log ============ */}
        <div ref={logWrapRef} className="reveal mb-12">
          <ActivityLog logs={logs} />
        </div>

        {/* ============ results ============ */}
        {result && (
          <section ref={resultsRef} className="scroll-mt-6 pb-20">
            <div ref={resultsRevealRef} className="reveal in">
              <div className="mb-5 flex flex-wrap items-end justify-between gap-4">
                <div>
                  <p className="font-mono text-[11px] font-semibold tracking-[0.28em] text-leaf">RUN OUTPUT</p>
                  <h3 className="mt-2 font-display text-2xl font-bold tracking-tight text-mist sm:text-3xl">
                    {result.missing.length > 0 ? "Exceptions missing from comparison" : "Fully reconciled — nothing missing"}
                  </h3>
                  <p className="mt-1.5 font-mono text-[11px] text-moss">
                    engine{" "}
                    <span className="text-fog">{result.source === "server" ? "flask /compare" : "local sheetjs"}</span>
                    {result.baselineTotal != null && (
                      <>
                        {" "}
                        · baseline <span className="text-fog">{result.baselineTotal.toLocaleString()} rows</span>
                      </>
                    )}
                    {result.comparisonTotal != null && (
                      <>
                        {" "}
                        · comparison <span className="text-fog">{result.comparisonTotal.toLocaleString()} rows</span>
                      </>
                    )}
                    {result.keyCol && (
                      <>
                        {" "}
                        · key{" "}
                        <span className="text-fog">
                          "{result.keyCol}"
                          {result.source === "local" && compKeyCol ? ` ↔ "${compKeyCol}"` : ""}
                        </span>
                      </>
                    )}
                  </p>
                </div>
                {result.missing.length > 0 && (
                  <div className="flex gap-2">
                    <button
                      onClick={() => {
                        exportMissingXlsx(result);
                        showToast("XLSX ledger exported — check your downloads");
                      }}
                      className="border border-leaf/50 bg-leaf-dim px-4 py-2 font-mono text-[11px] font-semibold tracking-widest text-leaf transition-all hover:-translate-y-0.5 hover:bg-leaf hover:text-ink-950"
                    >
                      ↓ EXPORT .XLSX
                    </button>
                    <button
                      onClick={() => {
                        exportMissingCsv(result);
                        showToast("CSV ledger exported — check your downloads");
                      }}
                      className="border border-line px-4 py-2 font-mono text-[11px] font-semibold tracking-widest text-fog transition-all hover:-translate-y-0.5 hover:border-moss hover:text-mist"
                    >
                      ↓ EXPORT .CSV
                    </button>
                  </div>
                )}
              </div>

              <StatsRail result={result} active />

              {result.missing.length > 0 ? (
                <div className="pop-in mt-4" style={{ animationDelay: "0.15s" }}>
                  <ResultsTable result={result} />
                </div>
              ) : (
                <div className="pop-in mt-4 flex items-center gap-4 border border-leaf/40 bg-leaf-dim/50 px-6 py-6" style={{ animationDelay: "0.15s" }}>
                  <svg viewBox="0 0 24 24" className="h-10 w-10 shrink-0 text-leaf" fill="none" aria-hidden>
                    <circle cx="12" cy="12" r="9" stroke="currentColor" strokeWidth="1.8" />
                    <path d="M8 12.5l2.5 2.5L16 9.5" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
                  </svg>
                  <div>
                    <p className="font-display text-lg font-bold text-leaf">All clear before {result.thresholdLabel}</p>
                    <p className="mt-1 font-body text-sm text-fog">
                      All {result.filteredTotal.toLocaleString()} in-scope baseline items were found in the comparison file.
                      {(result.skippedDates ?? 0) > 0 && ` (${result.skippedDates} rows skipped — unparseable dates.)`}
                    </p>
                  </div>
                </div>
              )}
            </div>
          </section>
        )}
          </>
        )}

        {mode === "linker" && (
          <RiskLinker engine={engine} serverOnline={serverOnline} log={log} toast={showToast} />
        )}

        {/* ============ footer ============ */}
        <footer className="border-t border-line-soft py-7">
          <div className="flex flex-wrap items-center justify-between gap-x-6 gap-y-2 font-mono text-[10.5px] tracking-wider text-moss">
            <span>EXCEPTION CHECKER · XLS-DIFF v2.1</span>
            <span className="text-fog/70">
              BACKEND · cd backend → pip install -r requirements.txt → python app.py (serves this UI + /compare)
            </span>
            <span className="flex items-center gap-2">
              <i className="h-1.5 w-1.5 rounded-full bg-leaf" />
              LOCAL engine never uploads · SERVER engine posts to your own Flask
            </span>
          </div>
        </footer>
      </div>

      {/* toast */}
      {toast && (
        <div className="pop-in fixed bottom-6 right-6 z-50 flex items-center gap-3 border border-leaf/50 bg-ink-800 px-4 py-3 shadow-[0_16px_40px_-12px_rgba(0,0,0,0.7)]">
          <svg viewBox="0 0 20 20" className="h-4 w-4 text-leaf" fill="none" aria-hidden>
            <circle cx="10" cy="10" r="8" stroke="currentColor" strokeWidth="1.6" />
            <path d="M6.5 10.5l2.3 2.3 4.7-5" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
          <span className="font-mono text-xs text-mist">{toast}</span>
        </div>
      )}
    </div>
  );
}
