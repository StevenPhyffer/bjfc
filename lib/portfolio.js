// The project dashboards' figures: the Project Register (what the team says about each project)
// joined with what the Command Centre already knows — project types, the invoice register's rows
// and the project's files. Nothing is stored here; it is worked out on each request.
import * as idx from "./indexer.js";
import { currentRegister, registerProblems, STAGES } from "./projectRegister.js";
import { getConfig } from "./config.js";
import { listProjects, typesOf, projectName } from "./projects.js";

const DAY = 86400000;
const ACTIVE = new Set(["Current", "Closing"]);
const ARCHIVED = new Set(["Completed", "Terminated", "Historical"]);
const IMPACT_ORDER = { High: 0, Medium: 1, Low: 2, "": 3 };
const round2 = (n) => Math.round(n * 100) / 100;
export const NEAR_COMPLETE = 90; // % — "near completion" on the Overview

// Invoices from the invoice register, by project code (the register's "Project" column).
function invoicesByProject() {
  const by = new Map();
  for (const d of idx.getIndex().docs) {
    if (d.type !== "invoice" || !d.meta?.client) continue;
    const code = String(d.meta.client).toUpperCase().replace(/[\s_-]+/g, "");
    if (!by.has(code)) by.set(code, []);
    by.get(code).push(d);
  }
  return by;
}
function finance(invoices = []) {
  const sum = (f) => round2(invoices.reduce((t, d) => t + (f(d) || 0), 0));
  const last = invoices.reduce((m, d) => (d.meta.date && d.meta.date > m ? d.meta.date : m), "");
  return {
    invoices: invoices.length, invoiced: sum((d) => d.meta.total), outstanding: sum((d) => d.meta.balance),
    paid: round2(sum((d) => d.meta.total) - sum((d) => d.meta.balance)),
    overdue: sum((d) => (d.meta.status === "Overdue" ? d.meta.balance : 0)), overdueCount: invoices.filter((d) => d.meta.status === "Overdue").length,
    lastInvoice: last || null,
  };
}
function filesByProject() {
  const by = new Map();
  for (const d of idx.getIndex().docs) if (d.project) by.set(d.project, (by.get(d.project) || 0) + 1);
  return by;
}

const milestoneState = (m, today) => (m.status === "Done" ? "Done" : m.due && m.due < today ? "Late" : m.status || "Upcoming");

export function portfolio({ now = Date.now() } = {}) {
  const reg = currentRegister();
  const today = new Date(now).toISOString().slice(0, 10);
  const month = today.slice(0, 7);
  const inv = invoicesByProject();
  const files = filesByProject();
  const known = new Map(listProjects().map((p) => [p.code, p]));
  const rows = reg ? reg.projects : [...known.values()].map((p) => ({ code: p.code, description: p.name, types: [] }));

  const projects = rows.map((r) => {
    const stage = r.stage || "";
    const types = r.types?.length ? r.types : typesOf(r.code);
    const days = r.end ? Math.round((Date.parse(r.end) - Date.parse(today)) / DAY) : null;
    return {
      code: r.code, name: r.description || projectName(r.code), client: r.client || "", contract: r.contract || "", types,
      stage, status: ACTIVE.has(stage) ? r.status || "" : "", progress: r.progress ?? null, start: r.start || null, end: r.end || null,
      daysToEnd: days, value: r.value ?? null, manager: r.manager || "", notes: r.notes || "",
      active: ACTIVE.has(stage), archived: ARCHIVED.has(stage), inFolders: known.has(r.code),
      files: files.get(r.code) || 0, finance: finance(inv.get(r.code)),
    };
  });
  const byCode = new Map(projects.map((p) => [p.code, p]));
  const nameOf = (code) => byCode.get(code)?.name || projectName(code);

  const milestones = (reg?.milestones || []).map((m) => ({ ...m, name: nameOf(m.code), state: milestoneState(m, today) }))
    .sort((a, b) => (a.due || "9999").localeCompare(b.due || "9999") || a.code.localeCompare(b.code));
  const risks = (reg?.risks || []).filter((r) => r.status !== "Closed").map((r) => ({ ...r, name: nameOf(r.code) }))
    .sort((a, b) => IMPACT_ORDER[a.impact] - IMPACT_ORDER[b.impact] || a.code.localeCompare(b.code, "en", { numeric: true }));

  const active = projects.filter((p) => p.active);
  const count = (f) => active.filter(f).length;
  const kpis = {
    active: active.length,
    newThisMonth: count((p) => p.start?.startsWith(month)),
    onTrack: count((p) => p.status === "On Track"),
    atRisk: count((p) => p.status === "At Risk"),
    behind: count((p) => p.status === "Behind Programme"),
    noStatus: count((p) => !p.status),
    nearCompletion: count((p) => p.progress != null && p.progress >= NEAR_COMPLETE && p.progress < 100),
    contractValue: round2(active.reduce((t, p) => t + (p.value || 0), 0)),
    valued: count((p) => p.value != null),
  };
  const archive = {
    completed: projects.filter((p) => p.stage === "Completed").length,
    terminated: projects.filter((p) => p.stage === "Terminated").length,
    historical: projects.filter((p) => p.stage === "Historical").length,
    ready: projects.filter((p) => p.stage === "Closing").map((p) => p.code),
  };
  archive.total = archive.completed + archive.terminated + archive.historical;

  return {
    configured: Boolean(reg),
    // Where it's meant to be read from (Data sources › SharePoint), and anything that went wrong.
    registerPaths: getConfig().sharepoint.filter((s) => s.projectRegister && !s.demo).map((s) => s.projectRegister),
    problems: registerProblems(),
    register: reg ? { file: reg.file, readAt: reg.readAt, warnings: reg.warnings || [], error: reg.error || null, sheets: reg.sheets } : null,
    stages: STAGES, today, kpis, archive, projects, milestones, risks,
    unstaged: projects.filter((p) => !p.stage).length,
  };
}

// One project's page: its row, milestones, risks, invoices and newest files.
export function projectDetail(code, { now = Date.now() } = {}) {
  const all = portfolio({ now });
  const key = String(code || "").toUpperCase();
  const p = all.projects.find((x) => x.code === key);
  const known = listProjects().some((x) => x.code === key);
  if (!p && !known) return null;
  const invoices = (invoicesByProject().get(key) || []).map(idx.summarize).sort((a, b) => String(b.meta.date || "").localeCompare(String(a.meta.date || "")));
  const recent = idx.queryDocs({ project: key, limit: 8 }).rows;
  return {
    project: p || { code: key, name: projectName(key), types: typesOf(key), stage: "", status: "", files: 0, finance: finance(invoicesByProject().get(key)), notInRegister: true },
    milestones: all.milestones.filter((m) => m.code === key),
    risks: all.risks.filter((r) => r.code === key),
    invoices, recent, configured: all.configured, register: all.register, registerPaths: all.registerPaths, problems: all.problems, today: all.today,
  };
}

// For the assistant: the same, without the bulk.
export function portfolioForAgent() {
  const p = portfolio();
  const slim = (x) => ({ code: x.code, name: x.name, client: x.client || undefined, contract: x.contract || undefined, types: x.types, stage: x.stage || "not set", status: x.status || undefined, progress: x.progress ?? undefined, end: x.end || undefined, contract_value: x.value ?? undefined, invoiced: x.finance.invoiced, outstanding: x.finance.outstanding, overdue: x.finance.overdue || undefined, files: x.files });
  return {
    note: p.configured ? `From the Project Register (${p.register.file?.relPath || "SharePoint"}), read ${p.register.readAt}.` : "No Project Register is connected yet, so stage, status and progress aren't known; projects come from the project folders.",
    totals: p.kpis, archive: p.archive, projects: p.projects.map(slim),
    upcoming_milestones: p.milestones.filter((m) => m.state !== "Done").slice(0, 20).map((m) => ({ project: m.code, milestone: m.milestone, due: m.due, state: m.state })),
    open_risks: p.risks.slice(0, 20).map((r) => ({ project: r.code, risk: r.risk, impact: r.impact, owner: r.owner || undefined })),
  };
}
