import type { LinkerResult, LinkerConfig } from "./fuzzy";

export type Engine = "local" | "server";

export interface ServerCompareResponse {
  total_filtered: number;
  missing_count: number;
  missing_items: Record<string, unknown>[];
  total_baseline?: number;
  total_comparison?: number;
}

/** True when the Flask backend is reachable (JSON health endpoint). */
export async function probeServer(timeoutMs = 2500): Promise<boolean> {
  const ctrl = new AbortController();
  const timer = window.setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetch("/api/health", { method: "GET", signal: ctrl.signal });
    const ct = res.headers.get("content-type") ?? "";
    return res.ok && ct.includes("application/json");
  } catch {
    return false;
  } finally {
    window.clearTimeout(timer);
  }
}

/** POSTs both workbooks to Flask's /compare using the original form contract. */
export async function runServerCompare(
  baseline: File,
  comparison: File,
  threshold: string
): Promise<ServerCompareResponse> {
  const fd = new FormData();
  fd.append("baseline", baseline);
  fd.append("comparison", comparison);
  fd.append("date_threshold", threshold);

  const res = await fetch("/compare", { method: "POST", body: fd });
  let data: unknown = null;
  try {
    data = await res.json();
  } catch {
    /* non-JSON body */
  }
  const err =
    data && typeof data === "object" && "error" in data
      ? String((data as { error: unknown }).error)
      : null;
  if (!res.ok || err || !data || typeof data !== "object" || !("missing_items" in data)) {
    throw new Error(err || `Flask responded with ${res.status} ${res.statusText}`);
  }
  return data as ServerCompareResponse;
}

export interface FuzzyServerResponse extends Omit<LinkerResult, "linked"> {
  linked: LinkerResult["linked"];
  openRows?: Record<string, unknown>[];
}

/** POSTs both workbooks + mapping config to Flask's /fuzzy endpoint. */
export async function runServerFuzzy(
  ecap: File,
  control: File,
  cfg: LinkerConfig
): Promise<FuzzyServerResponse> {
  const fd = new FormData();
  fd.append("ecap", ecap);
  fd.append("control", control);
  fd.append("status_col", cfg.statusCol);
  fd.append("status_open_value", cfg.statusOpenValue);
  fd.append("ecap_text_cols", cfg.ecapTextCols.join(","));
  fd.append("control_text_cols", cfg.controlTextCols.join(","));
  fd.append("scope_base_col", cfg.scopeBaseCol);
  fd.append("scope_control_col", cfg.scopeControlCol);
  fd.append("ecap_ref_col", cfg.ecapRefCol);
  fd.append("control_ref_col", cfg.controlRefCol);

  const res = await fetch("/fuzzy", { method: "POST", body: fd });
  let data: unknown = null;
  try {
    data = await res.json();
  } catch {
    /* non-JSON body */
  }
  const err =
    data && typeof data === "object" && "error" in data
      ? String((data as { error: unknown }).error)
      : null;
  if (!res.ok || err || !data || typeof data !== "object" || !("linked" in data)) {
    throw new Error(err || `Flask responded with ${res.status} ${res.statusText}`);
  }
  return data as FuzzyServerResponse;
}
