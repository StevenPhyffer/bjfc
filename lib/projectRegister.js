// The Project Register: BJFC's own workbook on SharePoint. One row per project on "Projects",
// plus a "Milestones" and a "Risks" sheet. The team keeps it up to date in Excel; the Command
// Centre only reads it (like the invoice register) and builds the project dashboards from it.
// SHEETS is the one description of the workbook: the reader below, the starter workbook
// (scripts/make-project-register.js) and the tests all use it.
import fs from "node:fs";
import path from "node:path";
import { DATA_DIR } from "./config.js";
import { xlsxSheets } from "./extract.js";
import { cellDate } from "./register.js";
import { PROJECT_TYPES, suggestTypes } from "./projects.js";

export const STAGES = ["Current", "Closing", "Completed", "Terminated", "Historical"];
export const STATUSES = ["On Track", "At Risk", "Behind Programme"];
export const MILESTONE_STATES = ["Upcoming", "On Time", "At Risk", "Late", "Done"];
export const IMPACTS = ["High", "Medium", "Low"];
export const RISK_STATES = ["Open", "Closed"];

const CODE_COL = { key: "code", header: "Project No", match: /^(project\s*(no\.?|number|code|#)|code|no\.?)$/i, width: 12 };
export const SHEETS = {
  projects: {
    name: "Projects", tells: /project/i, needs: "description",
    columns: [
      CODE_COL,
      { key: "description", header: "Description", match: /^(description|title|project(\s*name)?|name)$/i, width: 40 },
      { key: "client", header: "Client", match: /^client/i, width: 28 },
      { key: "contract", header: "Contract No", match: /^contract\s*(no\.?|number|ref)/i, width: 30 },
      { key: "types", header: "Type", match: /^(project\s*)?types?$/i, width: 26, list: null },
      { key: "stage", header: "Stage", match: /^(stage|phase)$/i, width: 13, list: STAGES },
      { key: "status", header: "Status", match: /^status$/i, width: 18, list: STATUSES },
      { key: "progress", header: "Progress %", match: /progress|%\s*complete|complete\s*%/i, width: 12, kind: "percent" },
      { key: "start", header: "Start Date", match: /^start/i, width: 14, kind: "date" },
      { key: "end", header: "End Date", match: /^(end|finish|completion)/i, width: 14, kind: "date" },
      { key: "value", header: "Contract Value (R)", match: /value|contract\s*sum|^fee/i, width: 19, kind: "money" },
      { key: "manager", header: "Project Manager", match: /manager|engineer|responsible|lead/i, width: 22 },
      { key: "notes", header: "Notes", match: /^(notes?|comments?)$/i, width: 60, kind: "wrap" },
    ],
  },
  milestones: {
    name: "Milestones", tells: /milestone|deadline|deliverable/i, needs: "milestone",
    columns: [
      CODE_COL,
      { key: "milestone", header: "Milestone", match: /^(milestone|deliverable|task)/i, width: 44 },
      { key: "due", header: "Due Date", match: /^(due|date|target)/i, width: 14, kind: "date" },
      { key: "status", header: "Status", match: /^status$/i, width: 14, list: MILESTONE_STATES },
      { key: "notes", header: "Notes", match: /^(notes?|comments?)$/i, width: 60, kind: "wrap" },
    ],
  },
  risks: {
    name: "Risks", tells: /risk|issue/i, needs: "risk",
    columns: [
      CODE_COL,
      { key: "risk", header: "Risk", match: /^(risk|issue)/i, width: 44 },
      { key: "impact", header: "Impact", match: /^(impact|rating|severity|level)/i, width: 11, list: IMPACTS },
      { key: "owner", header: "Owner", match: /^(owner|responsible)/i, width: 20 },
      { key: "mitigation", header: "Mitigation", match: /mitigat|action|response/i, width: 50, kind: "wrap" },
      { key: "status", header: "Status", match: /^status$/i, width: 11, list: RISK_STATES },
      { key: "raised", header: "Date Raised", match: /^(date|raised)/i, width: 14, kind: "date" },
    ],
  },
};

// ---- Reading values the way people type them ----
const text = (v) => String(v ?? "").replace(/\s+/g, " ").trim();
export function normCode(v) {
  const s = text(v);
  const m = s.match(/^([A-Za-z]{2,6})[ _-]?(\d{1,4})([A-Za-z]?)$/);
  return m ? (m[1] + m[2] + m[3]).toUpperCase() : s.toUpperCase();
}
const pick = (v, rules) => {
  const s = text(v).toLowerCase();
  if (!s) return "";
  const hit = rules.find(([, re]) => re.test(s));
  return hit ? hit[0] : null; // null: filled in, but not a value we know
};
export const normStage = (v) => pick(v, [
  ["Closing", /clos(ing|ure)|ready|pending/], ["Current", /^(current|active|on-?going|in progress|live|open)/],
  ["Completed", /^(complete|closed|done|finish)/], ["Terminated", /terminat|cancel|abandon|stopp/], ["Historical", /histor|archiv|^old/],
]);
export const normStatus = (v) => pick(v, [
  ["Behind Programme", /behind|late|delay|red|critical/], ["At Risk", /risk|amber|concern|watch/], ["On Track", /track|on time|good|green|ok/],
]);
const normMilestone = (v) => pick(v, [["Done", /^(done|complete|achieved|met|finish)/], ["Late", /late|missed|overdue|behind/], ["At Risk", /risk|amber/], ["On Time", /on (time|track)/], ["Upcoming", /upcoming|planned|not started|future|pending/]]);
const normImpact = (v) => pick(v, [["High", /^h|critical|major|severe/], ["Medium", /^m|moderate/], ["Low", /^l|minor/]]);
const normRisk = (v) => pick(v, [["Closed", /clos|resolved|done/], ["Open", /open|active|live/]]) || "Open";
const num = (v) => {
  const s = String(v ?? "").replace(/[R\s,%]/gi, "");
  const n = Number(s);
  return s && Number.isFinite(n) ? n : null;
};
// Excel keeps a percentage cell as a fraction (0.91); typed text is "91" or "91%".
export function normProgress(v) {
  const n = num(v);
  if (n == null) return null;
  const pct = !/%/.test(String(v)) && n <= 1 ? n * 100 : n;
  return Math.round(Math.min(100, Math.max(0, pct)) * 10) / 10;
}
const isoDate = (v) => cellDate(v) || (/^\d{4}-\d{2}-\d{2}/.test(text(v)) ? text(v).slice(0, 10) : null);
// "Structural; Bridges" → ["Road Bridges", "Structural - Building"], in BJFC's own order.
export function normTypes(v) {
  const parts = text(v).split(/[;,/\n]|\band\b|&/i).map((p) => p.trim()).filter(Boolean);
  const got = new Set();
  for (const p of parts) {
    const exact = PROJECT_TYPES.find((t) => t.toLowerCase() === p.toLowerCase());
    for (const t of exact ? [exact] : suggestTypes(p)) got.add(t);
  }
  return PROJECT_TYPES.filter((t) => got.has(t));
}

// The header row: the first one near the top naming the project number and the sheet's own key column.
function header(sheet, spec) {
  for (const row of sheet.rows.slice(0, 15)) {
    const cols = {};
    for (const [col, val] of Object.entries(row)) {
      if (col === "r") continue;
      const c = spec.columns.find((c) => !(c.key in cols) && c.match.test(text(val)));
      if (c) cols[c.key] = col;
    }
    if (cols.code && cols[spec.needs]) return { cols, row: row.r, score: Object.keys(cols).length + (spec.tells.test(sheet.name) ? 100 : 0) };
  }
  return null;
}

function readRows(sheet, spec, found) {
  const out = [];
  for (const row of sheet.rows) {
    if (row.r <= found.row) continue;
    const code = normCode(row[found.cols.code]);
    if (!code) continue;
    const rec = { code, row: row.r };
    for (const c of spec.columns) {
      if (c.key === "code") continue;
      const raw = found.cols[c.key] ? row[found.cols[c.key]] : "";
      rec[c.key] = c.kind === "date" ? isoDate(raw) : c.kind === "percent" ? normProgress(raw) : c.kind === "money" ? num(raw) : c.key === "types" ? normTypes(raw) : text(raw);
    }
    out.push(rec);
  }
  return out;
}

// → { projects, milestones, risks, sheets, warnings }, or null when no sheet looks like a project list.
export function parseProjectRegister(buf) {
  const sheets = xlsxSheets(buf);
  const used = new Set();
  const pickSheet = (spec) => {
    const best = sheets.filter((s) => !used.has(s)).map((s) => ({ s, h: header(s, spec) })).filter((x) => x.h).sort((a, b) => b.h.score - a.h.score)[0];
    if (best) used.add(best.s);
    return best;
  };
  const p = pickSheet(SHEETS.projects);
  if (!p) return null;
  const warnings = [];
  const m = pickSheet(SHEETS.milestones);
  const r = pickSheet(SHEETS.risks);
  const where = (sheet, row) => `${sheet} row ${row}`;

  const projects = [];
  const seen = new Set();
  for (const rec of readRows(p.s, SHEETS.projects, p.h)) {
    if (seen.has(rec.code)) { warnings.push(`${where(p.s.name, rec.row)}: ${rec.code} is listed twice — the first row is used`); continue; }
    seen.add(rec.code);
    const stage = normStage(rec.stage);
    const status = normStatus(rec.status);
    if (stage === null) warnings.push(`${where(p.s.name, rec.row)}: stage "${rec.stage}" isn't one of ${STAGES.join(", ")}`);
    if (status === null) warnings.push(`${where(p.s.name, rec.row)}: status "${rec.status}" isn't one of ${STATUSES.join(", ")}`);
    projects.push({ ...rec, stage: stage || "", status: status || "" });
  }
  // A milestone or risk for a project that isn't on the Projects sheet is still shown (under its
  // number), with a warning — usually a typo in the number.
  const warnUnknown = (rows, sheet) => {
    for (const x of rows) if (!seen.has(x.code)) warnings.push(`${where(sheet, x.row)}: ${x.code} isn't on the Projects sheet`);
    return rows;
  };
  const milestones = m ? warnUnknown(readRows(m.s, SHEETS.milestones, m.h).filter((x) => x.milestone), m.s.name).map((x) => ({ ...x, status: normMilestone(x.status) || "" })) : [];
  const risks = r ? warnUnknown(readRows(r.s, SHEETS.risks, r.h).filter((x) => x.risk), r.s.name).map((x) => ({ ...x, impact: normImpact(x.impact) || "", status: normRisk(x.status) })) : [];
  return { projects, milestones, risks, sheets: { projects: p.s.name, milestones: m?.s.name || null, risks: r?.s.name || null }, warnings: warnings.slice(0, 50) };
}

// ---- The last register read, per SharePoint site; kept on disk so a restart shows it at once ----
const registers = new Map(); // site id → { ...parsed, file: { name, relPath, webUrl, modified }, readAt, error }
const fileFor = (siteId) => path.join(DATA_DIR, "sp-cache", `${String(siteId).replace(/[^\w-]/g, "_")}.projects.json`);

export function setProjectRegister(siteId, data) {
  registers.set(siteId, data);
  try {
    fs.mkdirSync(path.dirname(fileFor(siteId)), { recursive: true });
    fs.writeFileSync(fileFor(siteId) + ".tmp", JSON.stringify(data), { mode: 0o600 });
    fs.renameSync(fileFor(siteId) + ".tmp", fileFor(siteId));
  } catch {}
}
export function loadProjectRegister(siteId) {
  try {
    registers.set(siteId, JSON.parse(fs.readFileSync(fileFor(siteId), "utf8")));
  } catch {}
  return registers.get(siteId) || null;
}
export function forgetProjectRegister(siteId) {
  registers.delete(siteId);
  try { fs.rmSync(fileFor(siteId), { force: true }); } catch {}
}
// The register shown: the most recently read one (BJFC has one).
export const currentRegister = () => [...registers.values()].filter((r) => r?.projects).sort((a, b) => String(b.readAt).localeCompare(String(a.readAt)))[0] || null;
export const registerFor = (siteId) => registers.get(siteId) || null;
export const registerProblems = () => [...registers.values()].filter((r) => r?.error).map((r) => ({ path: r.path, error: r.error, checkedAt: r.checkedAt }));
