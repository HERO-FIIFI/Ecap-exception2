import type { Row } from "./excel";

/* ============================================================
   Risk Linker — fuzzy matching between the ECAP baseline and
   the control-testing framework.

   Text pipeline: HTML-entity decode → accent fold → lowercase →
   tokenize → stopword strip → token / bigram overlap scoring.
   A department-scope affinity (ImpBus ↔ EntityDescription) is
   computed separately and used to grade confidence, mirroring
   the audit rules: High = scope aligned + strong term match,
   Medium = scope aligned + generic terms, Low = weak / scope
   mismatch, None = no usable overlap.
   ============================================================ */

export type Confidence = "High" | "Medium" | "Low" | "None";

export interface FuzzyMatch {
  ecapIndex: number;
  controlIndex: number; // -1 when no usable match
  controlRef: string; // human label of the matched control row
  score: number; // 0..1 combined
  textSim: number; // 0..1 risk-text similarity
  scopeAffinity: number; // 0..1 department alignment
  scopeAligned: boolean;
  confidence: Confidence;
  rationale: string;
  matchedTokens: string[];
  alternatives: { index: number; ref: string; score: number; confidence: Confidence }[];
}

export interface LinkerResult {
  total: number; // in-scope ECAP rows considered
  openTotal: number; // rows passing the status filter
  linked: FuzzyMatch[];
  high: number;
  medium: number;
  low: number;
  none: number;
  ecapHeaders: string[];
  controlHeaders: string[];
  ecapRefCol: string;
  controlRefCol: string;
}

/* ---------------- normalization ---------------- */

const ENTITY_MAP: Record<string, string> = {
  "&amp;": "&",
  "&lt;": "<",
  "&gt;": ">",
  "&quot;": '"',
  "&#39;": "'",
  "&apos;": "'",
  "&nbsp;": " ",
  "&#10;": " ",
  "&#13;": " ",
  "&#65533;": " ",
};

export function normalizeText(input: unknown): string {
  let s = String(input ?? "");
  // numeric entities (decimal) e.g. &#65533; &#10;
  s = s.replace(/&#(\d+);/g, (_, code) => {
    const n = parseInt(code, 10);
    return n === 10 || n === 13 || n === 65533 ? " " : String.fromCharCode(n);
  });
  // named entities
  s = s.replace(/&[#a-zA-Z0-9]+;/g, (m) => ENTITY_MAP[m] ?? " ");
  // fold accents / diacritics
  s = s
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  // keep letters, digits and spaces
  s = s.replace(/[^a-z0-9\s]/g, " ").replace(/\s+/g, " ").trim();
  return s;
}

const STOPWORDS = new Set(
  (
    "a an and are as at be but by due for from has have if in into is it its of on or " +
    "that the their this to was were will with not no was been being which who whom when " +
    "where while would could should may might can such than then there these those very " +
    "also per via upon over under both each any all some other more most less least own " +
    "same so too just only"
  ).split(/\s+/)
);

export function tokenize(input: unknown): string[] {
  return normalizeText(input)
    .split(" ")
    .filter((t) => t.length > 1 && !STOPWORDS.has(t));
}

function bigrams(tokens: string[]): Set<string> {
  const out = new Set<string>();
  for (let i = 0; i + 1 < tokens.length; i++) out.add(tokens[i] + " " + tokens[i + 1]);
  return out;
}

/* ---------------- similarity ---------------- */

export function jaccard(a: string[], b: string[]): number {
  const sa = new Set(a);
  const sb = new Set(b);
  if (sa.size === 0 || sb.size === 0) return 0;
  let inter = 0;
  sa.forEach((t) => {
    if (sb.has(t)) inter++;
  });
  return inter / (sa.size + sb.size - inter);
}

export function containment(a: string[], b: string[]): number {
  const sb = new Set(b);
  if (a.length === 0) return 0;
  let hit = 0;
  a.forEach((t) => {
    if (sb.has(t)) hit++;
  });
  return hit / a.length;
}

/** Combined token + bigram similarity, 0..1. */
export function similarity(textA: unknown, textB: unknown): { score: number; matched: string[] } {
  const ta = tokenize(textA);
  const tb = tokenize(textB);
  const jac = jaccard(ta, tb);
  const cont = Math.max(containment(ta, tb), containment(tb, ta));
  const bg = jaccard([...bigrams(ta)], [...bigrams(tb)]);
  const score = Math.min(1, 0.45 * jac + 0.35 * cont + 0.4 * bg);

  const sb = new Set(tb);
  const matched = [...new Set(ta.filter((t) => sb.has(t)))];
  return { score, matched };
}

/* ---------------- scope affinity ---------------- */

export function scopeAffinity(impBus: unknown, entityDesc: unknown): number {
  const a = tokenize(impBus);
  const b = tokenize(entityDesc);
  if (a.length === 0 || b.length === 0) return 0;
  return Math.min(1, jaccard(a, b) * 1.6 + containment(a, b) * 0.4);
}

/* ---------------- grading ---------------- */

export function grade(textSim: number, scopeAff: number): { confidence: Confidence; score: number } {
  const scopeAligned = scopeAff >= 0.55;
  const scopePartial = scopeAff >= 0.3;

  let score = textSim * 0.75 + scopeAff * 0.25;
  if (scopeAligned) score = Math.min(1, score * 1.15);
  else if (!scopePartial) score = Math.min(score, 0.3); // different domain caps the grade

  let confidence: Confidence;
  if (scopeAligned && textSim >= 0.45) confidence = "High";
  else if ((scopeAligned && textSim >= 0.2) || (scopePartial && textSim >= 0.25)) confidence = "Medium";
  else if (textSim >= 0.12) confidence = "Low";
  else confidence = "None";

  return { confidence, score };
}

function rationaleFor(m: { textSim: number; scopeAffinity: number; scopeAligned: boolean; matchedTokens: string[]; confidence: Confidence }): string {
  const terms = m.matchedTokens.length;
  if (m.confidence === "None")
    return "No meaningful term overlap between the exception risk and any control-testing risk description.";
  const scope = m.scopeAligned
    ? "department scope aligns"
    : m.scopeAffinity >= 0.3
      ? "department scope partially overlaps"
      : "department scope differs";
  const strength =
    m.confidence === "High"
      ? "strong shared risk terminology"
      : m.confidence === "Medium"
        ? "moderate shared terminology (some generic impact terms)"
        : "weak overlap driven by generic impact wording";
  return `${terms} shared risk term${terms === 1 ? "" : "s"} · ${scope} · ${strength}.`;
}

/* ---------------- the linker ---------------- */

export interface LinkerConfig {
  statusCol: string;
  statusOpenValue: string; // e.g. "O" — rows kept when status matches OR is empty
  ecapTextCols: string[]; // IssueDesc, IssueImpact, IssueRoot…
  controlTextCols: string[]; // RiskDescription, RiskDescriptionLong…
  scopeBaseCol: string; // ImpBus
  scopeControlCol: string; // EntityDescription
  ecapRefCol: string; // IssueNo
  controlRefCol: string; // ControlReference
}

function joinCols(row: Row, cols: string[]): string {
  return cols.map((c) => String(row[c] ?? "")).filter(Boolean).join(" . ");
}

export function joinRiskText(row: Row, cols: string[]): string {
  return joinCols(row, cols);
}

export function openRowsFor(ecap: Row[], cfg: LinkerConfig): Row[] {
  const openValue = cfg.statusOpenValue.trim().toLowerCase();
  return ecap.filter((r) => {
    const st = String(r[cfg.statusCol] ?? "").trim().toLowerCase();
    if (!st) return true;
    if (!openValue) return true;
    return st === openValue;
  });
}

function controlLabel(row: Row, refCol: string, fallback: string): string {
  const ref = String(row[refCol] ?? "").trim();
  return ref || fallback;
}

export function linkRisks(ecap: Row[], control: Row[], cfg: LinkerConfig): LinkerResult {
  // precompute control-side tokens + labels once
  const prepared = control.map((row, i) => ({
    i,
    label: controlLabel(row, cfg.controlRefCol, `row ${i + 1}`),
    text: joinCols(row, cfg.controlTextCols),
    scope: row[cfg.scopeControlCol],
  }));

  const openRows = openRowsFor(ecap, cfg);

  const linked: FuzzyMatch[] = openRows.map((row, idx) => {
    const ecapText = joinCols(row, cfg.ecapTextCols);
    const baseScope = row[cfg.scopeBaseCol];

    let best: FuzzyMatch | null = null;
    const scored: { index: number; ref: string; score: number; confidence: Confidence }[] = [];

    for (const c of prepared) {
      const { score: textSim, matched } = similarity(ecapText, c.text);
      const aff = scopeAffinity(baseScope, c.scope);
      const { confidence, score } = grade(textSim, aff);
      scored.push({ index: c.i, ref: c.label, score, confidence });

      const cand: FuzzyMatch = {
        ecapIndex: idx,
        controlIndex: c.i,
        controlRef: c.label,
        score,
        textSim,
        scopeAffinity: aff,
        scopeAligned: aff >= 0.55,
        confidence,
        rationale: "",
        matchedTokens: matched,
        alternatives: [],
      };
      if (!best || cand.score > best.score) best = cand;
    }

    if (!best) {
      return {
        ecapIndex: idx,
        controlIndex: -1,
        controlRef: "—",
        score: 0,
        textSim: 0,
        scopeAffinity: 0,
        scopeAligned: false,
        confidence: "None" as Confidence,
        rationale: "No control-testing rows available to compare against.",
        matchedTokens: [],
        alternatives: [],
      };
    }

    best.rationale = rationaleFor(best);
    best.alternatives = scored
      .filter((s) => s.index !== best!.controlIndex)
      .sort((a, b) => b.score - a.score)
      .slice(0, 3);
    return best;
  });

  const count = (c: Confidence) => linked.filter((m) => m.confidence === c).length;
  return {
    total: ecap.length,
    openTotal: openRows.length,
    linked,
    high: count("High"),
    medium: count("Medium"),
    low: count("Low"),
    none: count("None"),
    ecapHeaders: ecap.length ? Object.keys(ecap[0]) : [],
    controlHeaders: control.length ? Object.keys(control[0]) : [],
    ecapRefCol: cfg.ecapRefCol,
    controlRefCol: cfg.controlRefCol,
  };
}

/* ---------------- auto column detection ---------------- */

const pick = (headers: string[], ...patterns: RegExp[]) => {
  for (const p of patterns) {
    const hit = headers.find((h) => p.test(h));
    if (hit) return hit;
  }
  return "";
};

export function detectLinkerColumns(headers: string[], side: "ecap" | "control") {
  const first = headers[0] ?? "";
  if (side === "ecap") {
    return {
      statusCol: pick(headers, /^issuestatus$/i, /status/i) || first,
      refCol: pick(headers, /^issueno$/i, /issue.*no/i, /reference/i, /^id$/i) || first,
      scopeCol: pick(headers, /^impbus$/i, /impbus/i, /busowner/i, /department/i, /business/i) || first,
      textCols: [
        pick(headers, /^issuedesc$/i, /issue.*desc/i, /description/i),
        pick(headers, /^issueimpact$/i, /impact/i),
        pick(headers, /^issueroot$/i, /root.*cause/i, /cause/i),
      ].filter(Boolean),
    };
  }
  return {
    statusCol: "",
    refCol: pick(headers, /^controlreference$/i, /control.*ref/i, /reference/i) || first,
    scopeCol: pick(headers, /^entitydescription$/i, /entity/i, /department/i) || first,
    textCols: [
      pick(headers, /^riskdescription$/i, /risk.*desc/i, /description/i),
      pick(headers, /^riskdescriptionlong$/i, /risk.*long/i, /detailed/i),
    ].filter(Boolean),
  };
}

/* ---------------- demo data ---------------- */

export function buildLinkerDemo(): { ecap: Row[]; control: Row[] } {
  const ecap: Row[] = [
    {
      tblID: 299,
      IssueNo: "EPI/201809/0001",
      ImpBus: "EPIE1171 EPI-IT OPERATIONS",
      IssueDesc:
        "Performed data analytic procedures revealed the existence of 12 xpress accounts with debit balances in Ghana.",
      IssueImpact:
        "Customers can withdraw their moneys through other channels before failed transactions were reversed and the bank will suffer financial losses.",
      IssueRoot: "Configuration management gap",
      IssueStatus: "O",
    },
    {
      tblID: 300,
      IssueNo: "EPI/201809/0002",
      ImpBus: "EPIE0008 EPI-CENTRALISED RECONCILIATION",
      IssueDesc:
        "Staff in thirty affiliates had no restrictions on the reports they could access on the business object platform. Teller can view confidential reports designed exclusively for senior management.",
      IssueImpact: "Leakage of confidential account data to outsiders which may result in negative publicity.",
      IssueRoot: "Lack of effective segregation of duties",
      IssueStatus: "O",
    },
    {
      tblID: 301,
      IssueNo: "EPI/201901/0014",
      ImpBus: "EPIE0021 EPI-CARD OPERATIONS",
      IssueDesc: "Wrong inter-affiliate net settlement uploaded causing incorrect settlement amounts.",
      IssueImpact: "Revenue loss due to upload of wrong inter-affiliate net settlement.",
      IssueRoot: "Manual data entry error without review",
      IssueStatus: "O",
    },
    {
      tblID: 302,
      IssueNo: "EPI/201902/0007",
      ImpBus: "EPIE0021 EPI-CARD OPERATIONS",
      IssueDesc: "Incorrect foreign exchange rate loaded into the card management system before upload.",
      IssueImpact: "Revenue loss due to upload of wrong rate in CMS and Postilion which are forex related.",
      IssueRoot: "Rate not rechecked against group treasury",
      IssueStatus: "O",
    },
    {
      tblID: 303,
      IssueNo: "EPI/201903/0022",
      ImpBus: "EPIE0008 EPI-CENTRALISED RECONCILIATION",
      IssueDesc: "Operational loss figures not reconciled to finance loss general ledgers.",
      IssueImpact: "Lack of completeness of operational loss data and unidentified significant losses.",
      IssueRoot: "Reconciling items not posted to op loss GLs",
      IssueStatus: "O",
    },
    {
      tblID: 304,
      IssueNo: "EPI/201904/0009",
      ImpBus: "EPIE1171 EPI-IT OPERATIONS",
      IssueDesc: "Vacant trading positions left unfilled for extended periods reducing transaction oversight.",
      IssueImpact: "Weak revenue and inadequate structuring of transactions due to unavailable dedicated specialist.",
      IssueRoot: "Key posts not staffed with qualified personnel",
      IssueStatus: "O",
    },
    {
      tblID: 305,
      IssueNo: "EPI/201905/0003",
      ImpBus: "EPIE1171 EPI-IT OPERATIONS",
      IssueDesc: "Closed historic exception retained for regression sample only.",
      IssueImpact: "No current exposure.",
      IssueRoot: "n/a",
      IssueStatus: "C",
    },
  ];

  const control: Row[] = [
    {
      EntityReference: "ENT002398",
      EntityDescription: "ECI-TSG-Trade",
      ControlReference: "CTR045169",
      RiskDescription:
        "Lacunes dans la structuration/le suivi des revenus et des transactions en raison des postes vacants dans le personnel Trade",
      RiskDescriptionLong:
        "Faibles revenus et creation/structuration inadequate des transactions en raison de l indisponibilite d un Trade specialiste dedie aux transactions trade.",
    },
    {
      EntityReference: "ENT001382",
      EntityDescription: "EPI-CARD OPERATIONS EPROCESS GHANA",
      ControlReference: "CTR069607",
      RiskDescription: "Revenue loss Due to upload of wrong Inter-affiliate net settlement",
      RiskDescriptionLong: "Risk of uploading wrong Inter-affiliate net settlement resulting into revenue loss.",
    },
    {
      EntityReference: "ENT001382",
      EntityDescription: "EPI-CARD OPERATIONS EPROCESS GHANA",
      ControlReference: "CTR069608",
      RiskDescription: "Revenue loss Due to upload of wrong rate in CMS and Postilion",
      RiskDescriptionLong: "Risk of loading the wrong rate in CMS and Postilion causing potential revenue loss which are forex related.",
    },
    {
      EntityReference: "ENT002469",
      EntityDescription: "EMW-INTERNAL CONTROL",
      ControlReference: "CTR053364",
      RiskDescription: "Lack of completeness of operational loss data",
      RiskDescriptionLong: "Lack of identification of a significant loss.",
    },
    {
      EntityReference: "ENT003311",
      EntityDescription: "EPI-IT OPERATIONS",
      ControlReference: "CTR071205",
      RiskDescription: "Unauthorised access to confidential management reports and lack of segregation of duties",
      RiskDescriptionLong:
        "Disclosure of confidential information through unrestricted report access resulting in data leakage and reputational damage.",
    },
  ];

  return { ecap, control };
}
