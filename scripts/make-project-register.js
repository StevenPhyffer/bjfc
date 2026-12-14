#!/usr/bin/env node
// Builds a starter Project Register workbook, laid out the way the Command Centre reads it
// (lib/projectRegister.js SHEETS). Usage:
//   node scripts/make-project-register.js projects.json "BJFC Project Register.xlsx"
// projects.json: [{ code, description, client, contract, types: [..], stage, status, progress,
//                   start, end, value, manager, notes }] — any field may be left out.
// Client data stays out of git: keep the JSON and the workbook outside the repo.
import fs from "node:fs";
import { SHEETS, STAGES, STATUSES, MILESTONE_STATES, IMPACTS } from "../lib/projectRegister.js";
import { PROJECT_TYPES } from "../lib/projects.js";
import { writeXlsx } from "../lib/xlsxWrite.js";

export const HOW_TO = [
  "BJFC PROJECT REGISTER — read by the Command Centre",
  "",
  "This workbook feeds the project dashboards in the Command Centre (Overview, Current Projects, Project Archiving and each project's page).",
  "The Command Centre only reads it. Keep it up to date here in Excel; changes show on the dashboard within about 15 minutes, or at once with Refresh on the Overview.",
  "",
  "Projects sheet — one row per project:",
  "  Project No: the BJFC project code (DOT80, ETH11 …). It links the row to the project's SharePoint folder and its invoices.",
  `  Stage: ${STAGES.join(" / ")}. Current and Closing count as active. Closing = finished, waiting for closure approval (shown as 'ready for archiving').`,
  `  Status: ${STATUSES.join(" / ")} — for active projects.`,
  "  Progress %: how far the project is, 0–100%.",
  "  Start Date / End Date: planned start and completion.",
  "  Contract Value (R): the value used for 'Total Contract Value' on the Overview.",
  `  Type: one or more of ${PROJECT_TYPES.join(", ")} — separate several with a semicolon (;).`,
  "",
  "Milestones sheet — one row per milestone or deadline: Project No, Milestone, Due Date, Status.",
  `  Status: ${MILESTONE_STATES.join(" / ")}. A milestone past its due date that isn't Done is shown as Late.`,
  "",
  "Risks sheet — one row per risk: Project No, Risk, Impact, Owner, Mitigation, Status.",
  `  Impact: ${IMPACTS.join(" / ")}. Set Status to Closed when a risk is dealt with; closed risks drop off the dashboard.`,
  "",
  "Please keep the column headings as they are. Columns can be added to the right; rows can be sorted and filtered freely.",
  "Pre-filled on the first version: project codes and names (from BJFC Project List Aug 2025 and the project folders), DoT contract numbers and dates (from the Department's list of active projects), and a suggested Type and Stage. Please check them.",
];

export function buildRegister(projects) {
  const p = SHEETS.projects.columns;
  const row = (rec) => p.map((c) => (c.key === "types" ? (rec.types || []).join("; ") : rec[c.key] ?? null));
  const typesCol = p.find((c) => c.key === "types");
  return writeXlsx([
    { name: SHEETS.projects.name, table: true, columns: p.map((c) => (c === typesCol ? { ...c, list: null } : c)), rows: projects.map(row) },
    { name: SHEETS.milestones.name, table: true, columns: SHEETS.milestones.columns, rows: [] },
    { name: SHEETS.risks.name, table: true, columns: SHEETS.risks.columns, rows: [] },
    { name: "How to use", columns: [{ header: "", width: 140, kind: "note" }], rows: HOW_TO.map((l) => [l]) },
  ]);
}

if (process.argv[1] && import.meta.url.endsWith(process.argv[1].split("/").pop())) {
  const [input, out] = process.argv.slice(2);
  if (!input || !out) {
    console.error('usage: node scripts/make-project-register.js projects.json "BJFC Project Register.xlsx"');
    process.exit(1);
  }
  const projects = JSON.parse(fs.readFileSync(input, "utf8"));
  fs.writeFileSync(out, buildRegister(projects));
  console.log(`${out}: ${projects.length} projects`);
}
