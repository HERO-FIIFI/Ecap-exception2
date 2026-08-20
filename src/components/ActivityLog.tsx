import { useEffect, useRef } from "react";

export interface LogEntry {
  id: number;
  time: string;
  msg: string;
  kind: "info" | "ok" | "warn" | "err";
}

const kindCls: Record<LogEntry["kind"], string> = {
  info: "text-fog",
  ok: "text-leaf",
  warn: "text-gold",
  err: "text-flare",
};

export default function ActivityLog({ logs }: { logs: LogEntry[] }) {
  const endRef = useRef<HTMLDivElement>(null);
  useEffect(() => {
    endRef.current?.scrollIntoView({ block: "nearest", behavior: "smooth" });
  }, [logs.length]);

  return (
    <div className="border border-line-soft bg-ink-950/90">
      <div className="flex items-center justify-between border-b border-line-soft px-4 py-2.5">
        <span className="font-mono text-[10px] font-semibold tracking-[0.22em] text-fog">ACTIVITY · STDOUT</span>
        <span className="flex gap-1.5">
          <i className="h-2 w-2 rounded-full bg-flare/70" />
          <i className="h-2 w-2 rounded-full bg-gold/70" />
          <i className="h-2 w-2 rounded-full bg-leaf/70" />
        </span>
      </div>
      <div className="grid-scroll h-44 overflow-y-auto px-4 py-3 font-mono text-[11.5px] leading-relaxed">
        {logs.length === 0 && <p className="text-moss caret">idle — awaiting workbook input</p>}
        {logs.map((l) => (
          <p key={l.id} className="log-in whitespace-pre-wrap">
            <span className="mr-2 text-moss tnum">[{l.time}]</span>
            <span className={kindCls[l.kind]}>{l.msg}</span>
          </p>
        ))}
        <div ref={endRef} />
      </div>
    </div>
  );
}
