// The Project Register: written by the starter script, read back the way the dashboard reads it,
// typed-by-hand variants, and the figures the Overview shows.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

process.env.DATA_DIR = fs.mkdtempSync(path.join(os.tmpdir(), "bjfc-preg-"));
process.env.DEMO_DATA = "off";
const pr = await import("../lib/projectRegister.js");
const { writeXlsx, colName, excelDate } = await import("../lib/xlsxWrite.js");
const { buildRegister } = await import("../scripts/make-project-register.js");
const { readZip, xlsxSheets } = await import("../lib/extract.js");
const idx = await import("../lib/indexer.js");
const { portfolio, projectDetail, portfolioForAgent } = await import("../lib/portfolio.js");

const STARTER = [
  { code: "DOT80", description: "P242 Rehab", client: "KZN Department of Transport", contract: "ZNB00137", types: ["Road Rehabilitation"], stage: "Current", status: "On Track", progress: 91, start: "2026-12-01", end: "2026-12-31", value: 12500000.5, manager: "A Joubert", notes: "Final quality report due" },
  { code: "ETH11", description: "Illovo Fire Station", types: ["Structural - Building"] },
];

test("the starter workbook is a well-formed .xlsx with lists, filters and a frozen header", () => {
  const buf = buildRegister(STARTER);
  const z = readZip(buf);
  for (const part of ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet4.xml"]) assert.ok(z.read(part), part);
  assert.deepEqual(xlsxSheets(buf).map((s) => s.name), ["Projects", "Milestones", "Risks", "How to use"]);
  const s1 = z.read("xl/worksheets/sheet1.xml");
  assert.match(s1, /state="frozen"/);
  assert.match(s1, /<autoFilter ref="A1:M3"\/>/);
  assert.match(s1, /sqref="F2:F1000"><formula1>"Current,Closing,Completed,Terminated,Historical"/);
  assert.match(z.read("xl/worksheets/sheet3.xml"), /<formula1>"High,Medium,Low"/);
  assert.equal(colName(0) + colName(25) + colName(26) + colName(27), "AZAAAB");
  assert.equal(excelDate("2026-12-10"), 46366);
  assert.match(z.read("xl/worksheets/sheet1.xml"), /<c r="I2" s="2"><v>46357<\/v><\/c>/, "dates are Excel dates");
  assert.match(readZip(writeXlsx([{ name: "x", table: true, columns: [{ header: "When", kind: "date" }], rows: [["soon"]] }])).read("xl/worksheets/sheet1.xml"), /<c r="A2" t="inlineStr"( s="\d")?><is><t xml:space="preserve">soon<\/t>/, "text in a date column stays text");
});

test("what the starter script writes is read back unchanged", () => {
  const reg = pr.parseProjectRegister(buildRegister(STARTER));
  assert.deepEqual(reg.sheets, { projects: "Projects", milestones: "Milestones", risks: "Risks" });
  const { row, ...dot } = reg.projects[0];
  assert.deepEqual(dot, { ...STARTER[0] });
  assert.deepEqual(reg.projects[1], { code: "ETH11", row: 3, description: "Illovo Fire Station", client: "", contract: "", types: ["Structural - Building"], stage: "", status: "", progress: null, start: null, end: null, value: null, manager: "", notes: "" });
  assert.deepEqual([reg.milestones, reg.risks, reg.warnings], [[], [], []]);
});

// A register typed by hand: other headings, a title above them, text where Excel would keep numbers.
const col = (header, kind) => ({ header, kind });
const HAND = writeXlsx([
  { name: "Risk log", columns: [col("Project No"), col("Issue"), col("Severity"), col("Action"), col("Status")], rows: [["Project No", "Issue", "Severity", "Action", "Status"], ["dot 80", "Weather delays", "med", "Extra crew", ""], ["DOT80", "Old risk", "High", "", "Resolved"], ["XYZ9", "Land access", "H", "", "open"]] },
  { name: "Sheet1", columns: [col("A"), col("B"), col("C"), col("D"), col("E"), col("F"), col("G"), col("H"), col("I")], rows: [
    ["BJFC PROJECTS 2026/27"],
    ["Project Number", "Title", "Phase", "Status", "% Complete", "Completion Date", "Fee", "Type", "Comments"],
    ["DOT80", "P242 Rehab", "active", "on track", "91%", "31.12.2026", "R 12 500 000", "Rehab; bridges", ""],
    ["DOT77", "P725 Upgrade", "Ongoing", "amber", "0.76", "", "", "Road Upgrades", ""],
    ["ETH06", "Hammarsdale", "closed", "", "", "", "", "", ""],
    ["DOT39", "uMlalazi Bridge", "pending closure", "behind", "100", "", "", "", ""],
    ["DOT80", "again", "", "", "", "", "", "", ""],
    ["MTU001", "Ward 18 Hall", "nearly there", "excellent", "", "", "", "", ""],
  ] },
  { name: "Deadlines", columns: [col("Project No"), col("Milestone"), col("Due Date"), col("Status")], rows: [["Project No", "Milestone", "Due Date", "Status"], ["DOT80", "Final Quality Report", "10.12.2026", "on time"], ["DOT77", "Performance Review", 46341, ""], ["DOT77", "Handover", "2026-12-20", "achieved"]] },
]);

test("a register typed by hand: headings, codes, stages, statuses, percentages, dates and amounts as people write them", () => {
  const reg = pr.parseProjectRegister(HAND);
  assert.deepEqual(reg.sheets, { projects: "Sheet1", milestones: "Deadlines", risks: "Risk log" });
  const by = Object.fromEntries(reg.projects.map((p) => [p.code, p]));
  assert.deepEqual(Object.keys(by), ["DOT80", "DOT77", "ETH06", "DOT39", "MTU001"]);
  assert.deepEqual([by.DOT80.stage, by.DOT80.status, by.DOT80.progress, by.DOT80.end, by.DOT80.value, by.DOT80.types], ["Current", "On Track", 91, "2026-12-31", 12500000, ["Road Bridges", "Road Rehabilitation"]]);
  assert.deepEqual([by.DOT77.stage, by.DOT77.status, by.DOT77.progress], ["Current", "At Risk", 76]);
  assert.deepEqual([by.ETH06.stage, by.DOT39.stage, by.DOT39.status, by.DOT39.progress], ["Completed", "Closing", "Behind Programme", 100]);
  assert.deepEqual([by.MTU001.stage, by.MTU001.status], ["", ""]);
  assert.deepEqual(reg.warnings, [
    "Sheet1 row 7: DOT80 is listed twice — the first row is used",
    'Sheet1 row 8: stage "nearly there" isn\'t one of Current, Closing, Completed, Terminated, Historical',
    'Sheet1 row 8: status "excellent" isn\'t one of On Track, At Risk, Behind Programme',
    "Risk log row 4: XYZ9 isn't on the Projects sheet",
  ]);
  assert.deepEqual(reg.risks.map((r) => [r.code, r.impact, r.status]), [["DOT80", "Medium", "Open"], ["DOT80", "High", "Closed"], ["XYZ9", "High", "Open"]]);
  assert.deepEqual(reg.milestones.map((m) => [m.code, m.due, m.status]), [["DOT80", "2026-12-10", "On Time"], ["DOT77", "2026-11-15", ""], ["DOT77", "2026-12-20", "Done"]]);
});

test("a workbook with no project list isn't taken for one", () => {
  assert.equal(pr.parseProjectRegister(writeXlsx([{ name: "Projects", columns: [col("Name"), col("Value")], rows: [["Name", "Value"], ["x", 1]] }])), null);
});

test("the Overview's figures: active, status counts, near completion, contract value, archive, milestones, risks, finances", () => {
  pr.setProjectRegister("site-a", { ...pr.parseProjectRegister(HAND), readAt: "2026-12-01T08:00:00Z", file: { name: "Register.xlsx" } });
  const inv = (id, total, balance, status, date) => ({ id, name: id, relPath: `Finance/${id}`, folder: "Finance", ext: ".xlsx", size: 1, modified: "2026-12-01", sourceId: "s", sourceName: "SP", sourceType: "sharepoint", agentAccess: true, type: "invoice", text: "", textIndexed: true, fromRegister: true, meta: { number: id, client: "DOT80", total, balance, status, date } });
  idx.setExtraDocs("t", [inv("IN1", 1000, 0, "Paid", "2026-10-01"), inv("IN2", 500, 500, "Overdue", "2026-11-01"), inv("IN3", 250, 250, "Unpaid", "2026-12-01"),
    { ...inv("f1", 0, 0), type: "other", project: "DOT77", meta: {} }]);
  const p = portfolio({ now: Date.parse("2026-12-14T10:00:00Z") });
  assert.equal(p.configured, true);
  assert.deepEqual(p.kpis, { active: 3, newThisMonth: 0, onTrack: 1, atRisk: 1, behind: 1, noStatus: 0, nearCompletion: 1, contractValue: 12500000, valued: 1 });
  assert.deepEqual(p.archive, { completed: 1, terminated: 0, historical: 0, ready: ["DOT39"], total: 1 });
  assert.equal(p.unstaged, 1);
  const dot80 = p.projects.find((x) => x.code === "DOT80");
  assert.deepEqual(dot80.finance, { invoices: 3, invoiced: 1750, outstanding: 750, paid: 1000, overdue: 500, overdueCount: 1, lastInvoice: "2026-12-01" });
  assert.equal(dot80.daysToEnd, 17);
  assert.equal(p.projects.find((x) => x.code === "DOT77").files, 1);
  assert.equal(p.projects.find((x) => x.code === "ETH06").status, "", "an archived project has no live status");
  // Due on 10 Dec and not done by the 14th: late, whatever its status says.
  assert.deepEqual(p.milestones.map((m) => [m.code, m.due, m.state]), [["DOT77", "2026-11-15", "Late"], ["DOT80", "2026-12-10", "Late"], ["DOT77", "2026-12-20", "Done"]]);
  assert.deepEqual(p.risks.map((r) => [r.code, r.impact]), [["XYZ9", "High"], ["DOT80", "Medium"]], "closed risks drop off; high first");

  const d = projectDetail("dot80", { now: Date.parse("2026-12-14T10:00:00Z") });
  assert.deepEqual([d.project.code, d.invoices.map((i) => i.meta.number), d.risks.length, d.milestones.length], ["DOT80", ["IN3", "IN2", "IN1"], 1, 1]);
  assert.equal(projectDetail("NOPE"), null);
  const a = portfolioForAgent();
  assert.equal(a.projects.find((x) => x.code === "DOT80").outstanding, 750);
  assert.equal(a.upcoming_milestones.length, 2);

  pr.forgetProjectRegister("site-a");
  assert.equal(portfolio().configured, false);
});

test("the last register read survives a restart", async () => {
  pr.setProjectRegister("site-b", { projects: [{ code: "ETH11" }], readAt: "2026-12-01T08:00:00Z" });
  const fresh = await import(`../lib/projectRegister.js?again=${Date.now()}`);
  assert.equal(fresh.registerFor("site-b"), null);
  assert.deepEqual(fresh.loadProjectRegister("site-b").projects, [{ code: "ETH11" }]);
  assert.equal(fs.statSync(path.join(process.env.DATA_DIR, "sp-cache", "site-b.projects.json")).mode & 0o777, 0o600);
  pr.forgetProjectRegister("site-b");
  assert.equal(fs.existsSync(path.join(process.env.DATA_DIR, "sp-cache", "site-b.projects.json")), false);
});
