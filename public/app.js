// BJFC Command Centre — front end (no build step, plain ES modules)
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
const zar = (n, dp = 0) => (n == null ? "—" : "R " + Number(n).toLocaleString("en-ZA", { minimumFractionDigits: dp, maximumFractionDigits: dp }).replace(/ /g, " "));
const zarShort = (n) => (n >= 1e6 ? `R ${(n / 1e6).toFixed(2)}m` : n >= 1e3 ? `R ${Math.round(n / 1e3)}k` : zar(n));
const fdate = (s) => (s ? new Date(s).toLocaleDateString("en-ZA", { day: "numeric", month: "short", year: "numeric" }) : "—");
const icon = (id, cls = "i") => `<svg class="${cls}"><use href="#i-${id}"/></svg>`;
const api = async (url, opts = {}) => {
  const res = await fetch(url, { headers: { "Content-Type": "application/json" }, ...opts, body: opts.body && JSON.stringify(opts.body) });
  if (res.status === 401 && url !== "/api/password") { location.href = "/login.html"; throw new Error("Signed out"); }
  const j = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(j.error || res.statusText);
  return j;
};
const store = {
  get: (k) => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { v == null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch {} },
};
function toast(msg, err = false) {
  const t = $("#toast");
  t.textContent = msg;
  t.className = "toast show" + (err ? " err" : "");
  clearTimeout(toast.t);
  toast.t = setTimeout(() => (t.className = "toast"), 3200);
}

const TYPE_LABEL = { quote: "Quote", invoice: "Invoice", report: "Report", minutes: "Minutes", drawing: "Drawing", spreadsheet: "Sheet", policy: "Policy", other: "File" };
const statusBadge = (s) => {
  if (!s) return "";
  const l = s.toLowerCase();
  const cls = /overdue|declined|expired/.test(l) ? "critical" : /unpaid|awaiting|draft|preparation|submitted/.test(l) ? "warning" : /paid|accepted|connected/.test(l) ? "good" : "neutral";
  return `<span class="badge ${cls}">${esc(s)}</span>`;
};
const ftype = (d) => `<div class="ftype ${d.sourceType === "sharepoint" ? "sp" : d.type}">${esc(d.sourceType === "sharepoint" ? "SP" : (d.ext || "").replace(".", "").slice(0, 4) || "—")}</div>`;

// ---------------- Theme ----------------
function currentTheme() {
  const t = document.documentElement.dataset.theme;
  return t || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
}
function setTheme(t) {
  if (t === "system") { delete document.documentElement.dataset.theme; store.set("bjfc-theme", null); }
  else { document.documentElement.dataset.theme = t; store.set("bjfc-theme", t); }
  $("#theme-btn use").setAttribute("href", currentTheme() === "dark" ? "#i-sun" : "#i-moon");
}
$("#theme-btn").onclick = () => setTheme(currentTheme() === "dark" ? "light" : "dark");
setTheme(store.get("bjfc-theme") || "system");
matchMedia("(prefers-color-scheme: dark)").addEventListener("change", () => setTheme(store.get("bjfc-theme") || "system"));

// ---------------- Status / nav badges ----------------
let STATUS = {};
// The library in the side menu: one entry per area; the open one lists its categories beneath it.
let LIBRARY = [];
let navOpen = {};
const TYPE_NONE = "Not yet typed";
function renderAreas(open = navOpen) {
  navOpen = open || {};
  const box = $("#nav-areas");
  if (!box) return;
  $("#nav-areas-label").hidden = !LIBRARY.length;
  const n = (x) => x.toLocaleString();
  const link = (o) => "#/documents?" + new URLSearchParams(Object.entries(o).filter(([, v]) => v)).toString();
  const row = (href, label, count, active) => `<a href="${href}" class="${active ? "active" : ""}"><span class="nav-name">${esc(label)}</span><span class="count">${n(count)}</span></a>`;
  box.innerHTML = LIBRARY.map((a) => {
    const isOpen = a.area === navOpen.area;
    const narrowed = navOpen.category || navOpen.ptype || navOpen.project;
    let sub = "";
    if (isOpen && a.types) {
      // Projects: by type, and the open type lists its projects.
      sub = a.types.map((t) => {
        const tOpen = navOpen.ptype === t.type;
        return row(link({ area: a.area, ptype: t.type }), t.type === "none" ? TYPE_NONE : t.type, t.files, tOpen && !navOpen.project)
          + (tOpen && t.projects.length ? `<div class="nav-sub">${t.projects.map((pr) => row(link({ area: a.area, ptype: t.type, project: pr.code }), pr.name, pr.files, navOpen.project === pr.code)).join("")}</div>` : "");
      }).join("");
    } else if (isOpen) {
      sub = a.categories.map((c) => row(link({ area: a.area, category: c.category }), c.category, c.files, c.category === navOpen.category)).join("");
    }
    return `<a href="${link({ area: a.area })}" class="${isOpen && !narrowed ? "active" : ""}" aria-expanded="${isOpen}">${icon("folder")}<span class="nav-name">${esc(a.area)}</span><span class="count">${n(a.files)}</span></a>`
      + (sub ? `<div class="nav-sub">${sub}</div>` : "");
  }).join("");
}
async function refreshStatus() {
  try {
    const [s, f, m] = await Promise.all([api("/api/status"), api("/api/financials"), api("/api/monitor")]);
    STATUS = s;
    $("#n-quotes").textContent = f.quotes.count;
    $("#n-invoices").textContent = f.invoices.count;
    $("#n-files").textContent = s.index.files.toLocaleString();
    api("/api/documents/facets").then((a) => { LIBRARY = a; renderAreas(); }).catch(() => {});
    const crit = m.alerts.length;
    $("#n-alerts").textContent = crit || "";
    $("#n-alerts").className = "count" + (crit ? " alert" : "");
    $("#bn-alerts").hidden = !crit;
    $("#bn-alerts").textContent = crit;
    const pill = $("#ai-pill");
    pill.classList.toggle("offline", s.aiMode !== "claude");
    $("#ai-pill-t").textContent = s.aiMode === "claude" ? "AI agent online" : "Offline demo mode";
    $("#ai-pill-s").textContent = s.aiMode === "claude" ? "Ready" : "Add an API key in Settings";
  } catch {}
}

// ---------------- Router ----------------
const pages = {};
let cleanup = null;
function route() {
  const [p, qs] = (location.hash.slice(2) || "overview").split("?");
  const params = new URLSearchParams(qs || "");
  const name = pages[p] ? p : "overview";
  if (cleanup) { cleanup(); cleanup = null; }
  const navKey = name === "documents" ? (params.get("type") === "quote" ? "quotes" : params.get("type") === "invoice" ? "invoices" : params.get("area") ? `area:${params.get("area")}` : "documents") : name === "project" ? "current" : name;
  $$("#nav a, #bottom-nav a").forEach((a) => a.classList.toggle("active", a.dataset.page === navKey));
  renderAreas(name === "documents" && !params.get("type") ? { area: params.get("area"), category: params.get("category"), ptype: params.get("ptype"), project: params.get("project") } : {});
  $("#app").classList.remove("nav-open");
  $(".content").scrollTop = 0;
  cleanup = pages[name](params) || null;
}
window.addEventListener("hashchange", route);
$("#menu-btn").onclick = () => $("#app").classList.toggle("nav-open");
$("#nav-close").onclick = $("#nav-scrim").onclick = () => $("#app").classList.remove("nav-open");
$("#search-btn").onclick = () => { location.hash = "#/documents"; setTimeout(() => $("#q")?.focus(), 50); };
$("#global-search").onsubmit = (e) => {
  e.preventDefault();
  const q = $("input", e.target).value.trim();
  if (q) location.hash = `#/documents?q=${encodeURIComponent(q)}`;
};
const setTitle = (t, sub = "") => { $("#page-title").textContent = t; $("#page-sub").textContent = sub; document.title = `${t} · BJFC Command Centre`; };
const view = (html) => ($("#view").innerHTML = html);

// ---------------- Charts (single-series sparkline + 2-series line chart) ----------------
function sparkline(values, max = 100) {
  if (!values.length) return "";
  const w = 200, h = 36;
  const pts = values.map((v, i) => `${((i / Math.max(1, values.length - 1)) * w).toFixed(1)},${(h - 2 - (v / max) * (h - 4)).toFixed(1)}`);
  return `<svg class="spark" viewBox="0 0 ${w} ${h}" preserveAspectRatio="none" aria-hidden="true"><polyline points="${pts.join(" ")}" fill="none" stroke="var(--series)" stroke-width="2" vector-effect="non-scaling-stroke" stroke-linejoin="round"/></svg>`;
}
// One measure over time (0–100%), as a filled line with a hover read-out.
function areaChart(history, key, label, color) {
  const W = 600, H = 120, pl = 30, pb = 4;
  const x = (i) => pl + (i / Math.max(1, history.length - 1)) * (W - pl - 4);
  const y = (v) => 6 + (1 - v / 100) * (H - pb - 6);
  const line = history.map((p, i) => `${i ? "L" : "M"}${x(i).toFixed(1)},${y(p[key]).toFixed(1)}`).join("");
  const grid = [0, 50, 100].map((v) => `<line x1="${pl}" x2="${W}" y1="${y(v)}" y2="${y(v)}" stroke="var(--grid)"/><text x="${pl - 6}" y="${y(v) + 4}" text-anchor="end" font-size="10" fill="var(--muted)">${v}%</text>`).join("");
  return `<div class="chart" data-chart="${key}" data-label="${esc(label)}">
    <svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none" role="img" aria-label="${esc(label)} over the last ${Math.round((history.length * 3) / 60)} minutes">
      ${grid}
      ${history.length > 1 ? `<path d="${line}L${x(history.length - 1).toFixed(1)},${y(0)}L${x(0)},${y(0)}Z" fill="${color}" opacity=".16"/><path d="${line}" fill="none" stroke="${color}" stroke-width="2" vector-effect="non-scaling-stroke" stroke-linejoin="round"/>` : ""}
      <line class="xh" y1="6" y2="${H - pb}" stroke="var(--muted)" stroke-dasharray="3 3" style="display:none"/>
      <rect x="${pl}" y="0" width="${W - pl}" height="${H}" fill="transparent" class="hit"/>
    </svg><div class="tip"></div></div>`;
}
function bindChart(el, history) {
  if (!el) return;
  const svg = $("svg", el), tip = $(".tip", el), xh = $(".xh", el), hit = $(".hit", el), key = el.dataset.chart;
  hit.onmousemove = (e) => {
    const r = svg.getBoundingClientRect();
    const frac = Math.min(1, Math.max(0, (e.clientX - r.left - (30 / 600) * r.width) / (r.width * (566 / 600))));
    const i = Math.round(frac * (history.length - 1));
    const p = history[i];
    if (!p) return;
    const px = 30 + (i / Math.max(1, history.length - 1)) * 566;
    xh.setAttribute("x1", px); xh.setAttribute("x2", px); xh.style.display = "";
    tip.style.display = "block";
    tip.innerHTML = `<b>${new Date(p.t).toLocaleTimeString()}</b><br>${esc(el.dataset.label)} ${p[key]}%`;
    const left = (px / 600) * r.width;
    tip.style.left = Math.min(left + 10, r.width - 130) + "px";
    tip.style.top = "8px";
  };
  hit.onmouseleave = () => { tip.style.display = "none"; xh.style.display = "none"; };
}
// A ring that fills with the percentage; the number sits in the middle in normal text colour.
function ring(pct, color, label) {
  const p = Math.max(0, Math.min(100, pct || 0)), r = 52, c = 2 * Math.PI * r;
  return `<svg class="ring" viewBox="0 0 128 128" role="img" aria-label="${esc(label)} ${p.toFixed(0)} percent">
    <circle cx="64" cy="64" r="${r}" fill="none" stroke="var(--surface-3)" stroke-width="12"/>
    <circle cx="64" cy="64" r="${r}" fill="none" stroke="${color}" stroke-width="12" stroke-linecap="round" stroke-dasharray="${((p / 100) * c).toFixed(1)} ${c.toFixed(1)}" transform="rotate(-90 64 64)"/>
    <text x="64" y="62" text-anchor="middle" dominant-baseline="middle" font-size="28" font-weight="700" fill="var(--text)">${p.toFixed(0)}<tspan font-size="14" dy="-8" fill="var(--muted)">%</tspan></text>
    <text x="64" y="86" text-anchor="middle" font-size="10.5" font-weight="600" fill="var(--muted)" letter-spacing=".06em">${esc(label.toUpperCase())}</text></svg>`;
}

// ---------------- Document drawer ----------------
async function openDoc(id) {
  const dr = $("#drawer");
  dr.innerHTML = `<div class="dh"><h3>Loading…</h3></div>`;
  dr.classList.add("open"); $("#scrim").classList.add("open");
  try {
    const d = await api(`/api/documents/${id}`);
    const m = d.meta || {};
    const kv = [
      ["Type", TYPE_LABEL[d.type]], ["Number", m.number], ["Client", m.client], ["Project", m.project],
      ["Date", m.date], [d.type === "quote" ? "Valid until" : "Due date", m.dueDate], ["Total (incl. VAT)", m.total != null && zar(m.total, 2)],
      ["Balance due", m.balance != null && d.type === "invoice" && zar(m.balance, 2)], ["Prepared by", m.preparedBy],
      ["Project", d.project && `${d.projectName}${d.projectTypes?.length ? ` — ${d.projectTypes.join(", ")}` : ""}`], ["Category", d.area && `${d.area} › ${d.category}${d.categorisedBy === "content" ? "" : " (from its name and folder)"}`], ["Location", `${d.sourceName} › ${d.folder}`], ["Modified", fdate(d.modified)], ["Size", `${(d.size / 1024).toFixed(1)} KB`],
    ].filter(([, v]) => v);
    dr.innerHTML = `
      <div class="dh">${ftype(d)}<div style="flex:1;min-width:0"><h3>${esc(d.name)}</h3><div class="small muted">${esc(d.relPath)}</div></div>
        ${statusBadge(m.status)}<button class="icon-btn" data-close aria-label="Close">${icon("x")}</button></div>
      <div class="db">
        <div class="kv">${kv.map(([k, v]) => `<div><span>${esc(k)}</span><b>${esc(v)}</b></div>`).join("")}</div>
        <div style="display:flex;gap:8px;flex-wrap:wrap">
          ${d.view ? `<button class="btn primary" data-view>${icon("ext")} View</button>` : ""}
          <button class="btn${d.view ? "" : " primary"}" data-ask>${icon("spark")} Ask AI about this</button>
          ${d.sourceType === "sharepoint" ? (d.webUrl ? `<a class="btn" target="_blank" rel="noopener" href="${esc(d.webUrl)}">${icon("ext")} Open in SharePoint</a>` : "") : `<a class="btn" target="_blank" href="/api/documents/${d.id}/raw">${icon("ext")} Open file</a>`}
        </div>
        ${d.live && d.textIndexed ? `<div class="small muted">Read from SharePoint just now — the content isn't stored in the Command Centre.</div>` : ""}
        ${d.textIndexed ? `<div class="doc-text">${esc(d.text)}</div>` : `<div class="callout">${icon("info")}<div>${esc(d.liveError ? `Couldn't read this file from SharePoint: ${d.liveError}` : d.live ? "This file has no readable text (for example a scanned PDF). Open it in SharePoint to view it." : "Only this file's name and location are known here (a drawing, photo or other file that can't be read as text, or a very large file). Open it to view it.")}</div></div>`}
      </div>`;
    $("[data-close]", dr).onclick = closeDrawer;
    if (d.view) $("[data-view]", dr).onclick = () => openViewer(d);
    $("[data-ask]", dr).onclick = () => { closeDrawer(); askAssistant(`Summarise ${m.number || d.name} (doc id ${d.id}) and tell me anything I should act on.`); };
  } catch (e) {
    dr.innerHTML = `<div class="dh"><h3>Couldn't open document</h3><button class="icon-btn" data-close>${icon("x")}</button></div><div class="db">${esc(e.message)}</div>`;
    $("[data-close]", dr).onclick = closeDrawer;
  }
}
function closeDrawer() { $("#drawer").classList.remove("open"); $("#scrim").classList.remove("open"); }
$("#scrim").onclick = closeDrawer;
document.addEventListener("keydown", (e) => e.key === "Escape" && (closeViewer() || closeDrawer()));

// ---------------- Document viewer ----------------
// PDFs and pictures as they are; Word, Excel and PowerPoint files as a PDF copy made by SharePoint.
function openViewer(d) {
  const v = $("#viewer");
  const src = `/api/documents/${d.id}/view`;
  v.innerHTML = `
    <div class="vh">${ftype(d)}<div style="flex:1;min-width:0"><h3>${esc(d.name)}</h3>
      <div class="small muted">${esc(d.view === "office" ? "Shown as a PDF copy — the original on SharePoint isn't changed" : d.relPath)}</div></div>
      <a class="btn" target="_blank" rel="noopener" href="${src}">${icon("ext")} New tab</a>
      ${d.webUrl ? `<a class="btn" target="_blank" rel="noopener" href="${esc(d.webUrl)}">${icon("ext")} SharePoint</a>` : ""}
      <button class="icon-btn" data-close aria-label="Close viewer">${icon("x")}</button></div>
    <div class="vb">${d.view === "image" ? `<img src="${src}" alt="${esc(d.name)}"/>` : `<iframe src="${src}" title="${esc(d.name)}"></iframe>`}</div>`;
  $("[data-close]", v).onclick = closeViewer;
  v.classList.add("open");
  v.setAttribute("aria-hidden", "false");
}
// True when a viewer was open (so Escape closes it and leaves the drawer behind it).
function closeViewer() {
  const v = $("#viewer");
  if (!v.classList.contains("open")) return false;
  v.classList.remove("open");
  v.setAttribute("aria-hidden", "true");
  v.innerHTML = ""; // stops the download
  return true;
}
document.addEventListener("click", (e) => {
  const a = e.target.closest("[data-doc]");
  if (a) { e.preventDefault(); openDoc(a.dataset.doc); }
});

// ---------------- Markdown (safe: escape first, then format) ----------------
function md(src) {
  const inline = (s) =>
    s.replace(/`([^`]+)`/g, "<code>$1</code>")
      .replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>")
      .replace(/(^|[^*])\*([^*\n]+)\*/g, "$1<i>$2</i>")
      .replace(/(^|\W)_([^_\n]+)_(?=\W|$)/g, "$1<i>$2</i>")
      .replace(/\[([^\]]+)\]\(doc:([\w]+)\)/g, '<a class="doc" data-doc="$2" href="#">$1</a>')
      .replace(/\[([^\]]+)\]\((https?:[^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>');
  const lines = esc(src).split("\n");
  let out = "", i = 0;
  while (i < lines.length) {
    const l = lines[i];
    if (/^```/.test(l)) { let code = ""; i++; while (i < lines.length && !/^```/.test(lines[i])) code += lines[i++] + "\n"; i++; out += `<pre><code>${code}</code></pre>`; continue; }
    if (/^\s*\|.*\|\s*$/.test(l) && /^\s*\|?\s*:?-{2,}/.test(lines[i + 1] || "")) {
      const cells = (r) => r.trim().replace(/^\||\|$/g, "").split("|").map((c) => c.trim());
      const aligns = cells(lines[i + 1]).map((c) => (/-:$/.test(c) ? "r" : ""));
      let t = `<table><thead><tr>${cells(l).map((c, k) => `<th class="${aligns[k] || ""}">${inline(c)}</th>`).join("")}</tr></thead><tbody>`;
      i += 2;
      while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) { t += `<tr>${cells(lines[i]).map((c, k) => `<td class="${aligns[k] || ""}">${inline(c)}</td>`).join("")}</tr>`; i++; }
      out += t + "</tbody></table>"; continue;
    }
    let m;
    if ((m = l.match(/^(#{1,4})\s+(.*)/))) { out += `<h${m[1].length + 1}>${inline(m[2])}</h${m[1].length + 1}>`; i++; continue; }
    if (/^\s*[-*]\s+/.test(l)) { out += "<ul>"; while (i < lines.length && /^\s*[-*]\s+/.test(lines[i])) { let item = lines[i++].replace(/^\s*[-*]\s+/, ""); while (i < lines.length && /^\s{2,}\S/.test(lines[i]) && !/^\s*[-*]\s+/.test(lines[i])) item += "<br>" + lines[i++].trim().replace(/^&gt;\s?/, ""); out += `<li>${inline(item)}</li>`; } out += "</ul>"; continue; }
    if (/^\s*\d+[.)]\s+/.test(l)) { out += "<ol>"; while (i < lines.length && /^\s*\d+[.)]\s+/.test(lines[i])) out += `<li>${inline(lines[i++].replace(/^\s*\d+[.)]\s+/, ""))}</li>`; out += "</ol>"; continue; }
    if (/^&gt;\s?/.test(l)) { out += `<blockquote>${inline(l.replace(/^&gt;\s?/, ""))}</blockquote>`; i++; continue; }
    if (/^\s*(---|\*\*\*)\s*$/.test(l)) { out += "<hr>"; i++; continue; }
    if (!l.trim()) { i++; continue; }
    let para = l; i++;
    while (i < lines.length && lines[i].trim() && !/^(#|\s*[-*]\s|\s*\d+[.)]\s|```|\s*\||&gt;)/.test(lines[i])) para += "<br>" + lines[i++];
    out += `<p>${inline(para)}</p>`;
  }
  return out;
}

// =====================================================================
// Pages
// =====================================================================
const SUGGESTIONS = [
  ["Which invoices are overdue?", "and who should I chase first"],
  ["Show all open quotes", "awaiting client response"],
  ["How is the business doing?", "cash flow, debtors & advice"],
  ["Is the server healthy?", "CPU, disks, backups"],
  ["Find the Sandhaven stormwater report", "search across PC & server"],
  ["What do we have for Thukela Agri?", "every file for one client"],
];
function askAssistant(q) {
  pendingQuestion = q;
  location.hash = "#/assistant";
}
let pendingQuestion = null;

// ---------------- Projects: Overview, Current Projects, Project Archiving, one project ----------------
// All from /api/portfolio: the Project Register on SharePoint joined with types, invoices and files.
const STATUS_CLS = { "On Track": "good", "At Risk": "warning", "Behind Programme": "critical" };
const MS_CLS = { Done: "good", "On Time": "good", Upcoming: "neutral", "At Risk": "warning", Late: "critical" };
const IMPACT_CLS = { High: "critical", Medium: "warning", Low: "neutral" };
const STAGE_CLS = { Current: "good", Closing: "warning", Completed: "neutral", Terminated: "critical", Historical: "neutral" };
const pill = (v, map) => (v ? `<span class="badge ${map[v] || "neutral"}">${esc(v)}</span>` : `<span class="small muted">—</span>`);
const fmonth = (s) => (s ? new Date(s).toLocaleDateString("en-ZA", { month: "short", year: "numeric" }) : "—");
const fday = (s) => (s ? new Date(s).toLocaleDateString("en-ZA", { day: "numeric", month: "short", year: "numeric" }) : "—");
// "8 Dec" this year, "15 Jan 2027" otherwise — for narrow tables.
const fshort = (s) => (!s ? "—" : s.slice(0, 4) === String(new Date().getFullYear()) ? new Date(s).toLocaleDateString("en-ZA", { day: "numeric", month: "short" }) : fday(s));
// R 48.5M, like the draft dashboard; R 850k; R 1.2bn.
const zarCompact = (n) => (n == null ? "—" : n >= 1e9 ? `R ${(n / 1e9).toFixed(1)}bn` : n >= 1e6 ? `R ${(n / 1e6).toFixed(1)}M` : n >= 1e3 ? `R ${Math.round(n / 1e3)}k` : zar(n));
const pct = (n, of) => (of ? `${Math.round((n / of) * 100)}% of active` : "—");
const ago = (iso) => {
  if (!iso) return "never";
  const min = Math.round((Date.now() - Date.parse(iso)) / 60000);
  return min < 1 ? "just now" : min < 60 ? `${min} min ago` : min < 1440 ? `${Math.round(min / 60)} h ago` : `${Math.round(min / 1440)} days ago`;
};
const progress = (p) => (p.progress == null ? `<span class="small muted">—</span>`
  : `<div class="prog"><b>${Math.round(p.progress)}%</b><div class="bar ${STATUS_CLS[p.status] || ""}" role="img" aria-label="${Math.round(p.progress)}% complete"><i style="width:${Math.min(100, p.progress)}%"></i></div></div>`);
const projectLink = (code) => `#/project?code=${encodeURIComponent(code)}`;
const siteRoot = (url) => (String(url || "").match(/^https:\/\/[^/]+\/sites\/[^/]+/) || [])[0] || "";
const ORDER = { "Behind Programme": 0, "At Risk": 1, "On Track": 2, "": 3 };
const byUrgency = (a, b) => ORDER[a.status || ""] - ORDER[b.status || ""] || String(a.end || "9999").localeCompare(String(b.end || "9999")) || a.code.localeCompare(b.code, "en", { numeric: true });

let PORTFOLIO = null;
const loadPortfolio = async (fresh = false) => (PORTFOLIO = await api(fresh ? "/api/portfolio/refresh" : "/api/portfolio", fresh ? { method: "POST" } : {}));

// Where the figures come from, and a way to re-read the register now.
function registerLine(p, onRefresh) {
  const r = p.register;
  const problems = (p.problems || []).map((x) => `<div class="small" style="color:var(--critical-ink)">${icon("alert")} ${esc(x.error)}</div>`).join("");
  const warnings = r?.warnings?.length ? `<details class="small muted"><summary style="cursor:pointer">${r.warnings.length} thing(s) in the register to check</summary>${r.warnings.map((w) => `<div>${esc(w)}</div>`).join("")}</details>` : "";
  const html = r
    ? `<div class="reg-line small muted">${icon("db")}<span>From <b>${esc(r.file?.name || "the Project Register")}</b> on SharePoint · read ${esc(ago(r.readAt))}${r.file?.modified ? ` · last edited ${esc(fday(r.file.modified))}` : ""}</span>
        <button class="btn sm" data-reg-refresh type="button">${icon("refresh")} Refresh</button>${r.file?.webUrl ? `<a class="btn sm" target="_blank" rel="noopener" href="${esc(r.file.webUrl)}">${icon("ext")} Open in Excel</a>` : ""}</div>${problems}${warnings}`
    : `${problems}`;
  setTimeout(() => {
    const b = $("[data-reg-refresh]");
    if (b) b.onclick = async () => {
      b.disabled = true;
      try { const fresh = await loadPortfolio(true); if (fresh.refreshErrors?.length) toast(fresh.refreshErrors[0], true); else toast("Project Register read again"); onRefresh(fresh); }
      catch (e) { toast(e.message, true); b.disabled = false; }
    };
  });
  return html;
}

const setupCard = (p) => p.configured ? "" : `<div class="callout">${icon("info")}<div><b>Connect the Project Register to switch on progress, status, milestones and risks.</b><br>
  It's a workbook on SharePoint with a Projects, a Milestones and a Risks sheet, kept up to date by the team in Excel. ${p.registerPaths?.length ? `It's set to <span class="mono">${esc(p.registerPaths[0])}</span>, but hasn't been read yet.` : `Set its path under <a href="#/sources">Data sources › SharePoint</a> (Project register).`}
  Until then the projects below come from the project folders.</div></div>`;

function donut(a) {
  const parts = [["Completed", a.completed, "var(--m-ram)"], ["Terminated", a.terminated, "var(--m-disk)"], ["Historical", a.historical, "var(--m-cpu)"]];
  const C = 2 * Math.PI * 40;
  let at = 0;
  const gap = a.total && parts.filter(([, n]) => n).length > 1 ? 2.5 : 0;
  const segs = parts.filter(([, n]) => n).map(([label, n, color]) => {
    const len = (n / a.total) * C;
    const s = `<circle cx="50" cy="50" r="40" fill="none" stroke="${color}" stroke-width="13" stroke-dasharray="${Math.max(0, len - gap)} ${C}" stroke-dashoffset="${-at}" transform="rotate(-90 50 50)"><title>${label}: ${n}</title></circle>`;
    at += len;
    return s;
  }).join("");
  return `<div class="donut"><svg viewBox="0 0 100 100" role="img" aria-label="${a.total} archived projects: ${parts.map(([l, n]) => `${n} ${l.toLowerCase()}`).join(", ")}">
      <circle cx="50" cy="50" r="40" fill="none" stroke="var(--surface-3)" stroke-width="13"/>${segs}
      <text x="50" y="49" text-anchor="middle" class="d-n">${a.total}</text><text x="50" y="61" text-anchor="middle" class="d-l">archived</text></svg>
    <div class="legend">${parts.map(([label, n, color]) => `<a href="#/archive?stage=${label}"><i style="background:${color}"></i>${label}<b>${n}</b></a>`).join("")}</div></div>`;
}

const projRow = (p, cols) => `<tr class="click" data-go="${projectLink(p.code)}">${cols.map((c) => c(p)).join("")}</tr>`;
const COL = {
  code: { h: "Project No", f: (p) => `<td class="name">${esc(p.code)}</td>` },
  desc: { h: "Description", f: (p) => `<td class="desc">${esc(p.name)}${p.types?.length ? `<div class="small muted">${esc(p.types.join(" · "))}</div>` : ""}</td>` },
  client: { h: "Client / Contract", cls: "hide-sm", f: (p) => `<td class="hide-sm client">${esc(p.client || "—")}${p.contract ? `<div class="small muted ell" title="${esc(p.contract)}">${esc(p.contract)}</div>` : ""}</td>` },
  progress: { h: "Progress", f: (p) => `<td>${progress(p)}</td>` },
  status: { h: "Status", f: (p) => `<td class="nowrap">${pill(p.status, STATUS_CLS)}</td>` },
  stage: { h: "Stage", cls: "hide-sm", f: (p) => `<td class="hide-sm nowrap">${pill(p.stage, STAGE_CLS)}</td>` },
  end: { h: "End Date", f: (p) => `<td class="small nowrap">${esc(fmonth(p.end))}</td>` },
  value: { h: "Value", cls: "num hide-sm", f: (p) => `<td class="num hide-sm">${p.value != null ? zarCompact(p.value) : "—"}</td>` },
  invoiced: { h: "Invoiced", cls: "num hide-sm", f: (p) => `<td class="num hide-sm">${p.finance.invoiced ? zarCompact(p.finance.invoiced) : "—"}</td>` },
  outstanding: { h: "Outstanding", cls: "num hide-sm", f: (p) => `<td class="num hide-sm">${p.finance.outstanding ? `<span${p.finance.overdue ? ' style="color:var(--critical-ink)"' : ""}>${zarCompact(p.finance.outstanding)}</span>` : "—"}</td>` },
  files: { h: "Files", cls: "num hide-sm", f: (p) => `<td class="num small hide-sm">${p.files.toLocaleString()}</td>` },
  view: { h: "", f: () => `<td class="small" style="text-align:right"><span class="btn sm">View</span></td>` },
};
const projTable = (list, keys, empty) => list.length
  ? `<table class="t"><thead><tr>${keys.map((k) => `<th class="${COL[k].cls || ""}">${COL[k].h}</th>`).join("")}</tr></thead><tbody>${list.map((p) => projRow(p, keys.map((k) => COL[k].f))).join("")}</tbody></table>`
  : `<div class="empty">${empty}</div>`;
const wireRows = (root = document) => $$("[data-go]", root).forEach((el) => (el.onclick = (e) => { if (!e.target.closest("a")) location.hash = el.dataset.go; }));

const msTable = (list, withProject = true) => list.length ? `<table class="t"><thead><tr><th>Date</th>${withProject ? "<th>Project</th>" : ""}<th>Milestone</th><th>Status</th></tr></thead><tbody>${list.map((m) => `
  <tr${withProject ? ` class="click" data-go="${projectLink(m.code)}"` : ""}><td class="small nowrap">${esc(fshort(m.due))}</td>${withProject ? `<td class="name">${esc(m.code)}</td>` : ""}<td>${esc(m.milestone)}${m.notes ? `<div class="small muted">${esc(m.notes)}</div>` : ""}</td><td class="nowrap">${pill(m.state, MS_CLS)}</td></tr>`).join("")}</tbody></table>`
  : `<div class="empty">No milestones in the register${withProject ? "" : " for this project"} yet.</div>`;
const riskTable = (list, withProject = true) => list.length ? `<table class="t"><thead><tr>${withProject ? "<th>Project</th>" : ""}<th>Risk</th><th>Impact</th></tr></thead><tbody>${list.map((r) => `
  <tr${withProject ? ` class="click" data-go="${projectLink(r.code)}"` : ""}>${withProject ? `<td class="name">${esc(r.code)}</td>` : ""}<td>${esc(r.risk)}${r.mitigation || r.owner ? `<div class="small muted">${esc([r.owner, r.mitigation].filter(Boolean).join(" — "))}</div>` : ""}</td><td class="nowrap">${pill(r.impact, IMPACT_CLS)}</td></tr>`).join("")}</tbody></table>`
  : `<div class="empty">No open risks in the register${withProject ? "" : " for this project"}.</div>`;

const cardHead = (title, ic, link, linkText) => `<div class="card-h navy">${icon(ic)}<h2>${title}</h2>${link ? `<div class="right"><a class="link" href="${link}">${linkText} →</a></div>` : ""}</div>`;

pages.overview = () => {
  setTitle("Overview", `Plan • Deliver • Archive — ${new Date().toLocaleDateString("en-ZA", { weekday: "long", day: "numeric", month: "long", year: "numeric" })}`);
  view(`<div class="stack pm">
    <section class="pm-hero"><div><h2>Project Management Excellence</h2><p>Delivering infrastructure for a better tomorrow</p></div>
      <blockquote>“Commit to the Lord whatever you do, and He will establish your plans.”<cite>Proverbs 16:3</cite></blockquote></section>
    <div id="pm-setup"></div>
    <section class="pm-kpis" id="pm-kpis">${'<div class="pm-kpi slate"><div><b>—</b><span>Loading…</span></div></div>'.repeat(6)}</section>
    <section class="grid pm-row">
      <div class="card">${cardHead("Current Projects", "hat", "#/current", "View all")}<div class="table-wrap" id="pm-current"><div class="empty">Loading…</div></div></div>
      <div class="card">${cardHead("Project Archiving", "archive", "#/archive", "View archive")}<div class="card-b" id="pm-archive"></div></div>
    </section>
    <section class="grid g-3 pm-row3">
      <div class="card">${cardHead("Milestones & Deadlines", "calendar", "#/current?view=milestones", "View schedule")}<div class="table-wrap" id="pm-ms"></div></div>
      <div class="card">${cardHead("Project Risks", "alert", "#/current?view=risks", "View risks")}<div class="table-wrap" id="pm-risks"></div></div>
      <div class="card">${cardHead("Quick Actions", "bolt")}<div class="qa" id="pm-qa"></div></div>
    </section>
    <div id="pm-reg"></div>
  </div>`);
  const draw = (p) => {
    const k = p.kpis;
    $("#pm-setup").innerHTML = setupCard(p);
    $("#pm-kpis").innerHTML = [
      ["navy", "hat", k.active, "Active Projects", k.newThisMonth ? `↑ ${k.newThisMonth} new this month` : "Current and closing", "#/current"],
      ["green", "check", k.onTrack, "On Track", pct(k.onTrack, k.active), "#/current?status=On%20Track"],
      ["amber", "alert", k.atRisk, "At Risk", pct(k.atRisk, k.active), "#/current?status=At%20Risk"],
      ["red", "alert", k.behind, "Behind Programme", pct(k.behind, k.active), "#/current?status=Behind%20Programme"],
      ["blue", "flag", k.nearCompletion, "Near Completion", `90%+ done · ${pct(k.nearCompletion, k.active)}`, "#/current?near=1"],
      ["slate", "cash", k.contractValue ? zarCompact(k.contractValue) : "—", "Total Contract Value", k.valued < k.active ? `${k.valued} of ${k.active} active projects valued` : "Active projects", "#/finance"],
    ].map(([cls, ic, n, label, foot, href]) => `<a class="pm-kpi ${cls}${String(n).length > 5 ? " long" : ""}" href="${href}">${icon(ic)}<div><b>${esc(n)}</b><span>${label}</span><small>${esc(foot)}</small></div></a>`).join("");
    const current = (p.configured ? p.projects.filter((x) => x.active) : p.projects).slice().sort(byUrgency);
    $("#pm-current").innerHTML = projTable(current.slice(0, 7), ["code", "desc", "client", "progress", "status", "end"], p.configured ? "No active projects in the register." : "No projects found yet.");
    $("#pm-archive").innerHTML = `${donut(p.archive)}
      ${p.archive.ready.length ? `<a class="ready" href="#/archive?stage=Closing">${icon("check")}<div><b>Ready for Archiving</b><span class="small">${p.archive.ready.length} project${p.archive.ready.length > 1 ? "s" : ""} pending closure approval</span></div><span class="btn sm">Review →</span></a>` : ""}`;
    $("#pm-ms").innerHTML = msTable(p.milestones.filter((m) => m.state !== "Done").slice(0, 6));
    $("#pm-risks").innerHTML = riskTable(p.risks.slice(0, 5));
    const site = siteRoot(p.register?.file?.webUrl);
    $("#pm-qa").innerHTML = [
      [p.register?.file?.webUrl || "#/sources", "plus", "Add / Update Project", Boolean(p.register?.file?.webUrl)],
      ["#/current?focus=1", "search", "Search Projects"],
      [site ? `${site}/Shared%20Documents` : "", "upload", "Upload Docs", true],
      ["#/documents?area=Projects&category=Reports%20%26%20designs", "chart", "View Reports"],
      ["#/archive", "archive", "Manage Archive"],
      ["#/monitor", "pulse", "System Health"],
    ].filter(([href]) => href).map(([href, ic, label, ext]) => `<a href="${esc(href)}"${ext ? ' target="_blank" rel="noopener"' : ""}>${icon(ic)}<span>${label}</span></a>`).join("");
    $("#pm-reg").innerHTML = registerLine(p, draw);
    wireRows($("#view"));
  };
  loadPortfolio().then(draw).catch((e) => toast(e.message, true));
};

// ---------------- Current Projects (and the full schedule and risk list) ----------------
pages.current = (params) => {
  const tab = ["milestones", "risks"].includes(params.get("view")) ? params.get("view") : "projects";
  setTitle("Current Projects", tab === "milestones" ? "Milestones & deadlines across all projects" : tab === "risks" ? "Open risks across all projects" : "Every active project — progress, status and finances");
  const state = { q: params.get("q") || "", status: params.get("status") || "", type: params.get("type") || "", stage: params.get("stage") || "active", near: params.get("near") === "1" };
  view(`<div class="stack">
    <div class="tabs">${[["projects", "Projects"], ["milestones", "Milestones"], ["risks", "Risks"]].map(([k, l]) => `<a href="#/current${k === "projects" ? "" : `?view=${k}`}" class="${tab === k ? "active" : ""}">${l}</a>`).join("")}</div>
    ${tab === "projects" ? `<div class="filters">
      <input class="input" id="f-q" type="search" placeholder="Search by number, name, client or contract…" value="${esc(state.q)}"/>
      <select class="input" id="f-stage"><option value="active">Active (current + closing)</option><option value="all">All projects</option>${["Current", "Closing", "Completed", "Terminated", "Historical"].map((s) => `<option>${s}</option>`).join("")}<option value="none">Stage not set</option></select>
      <select class="input" id="f-status"><option value="">Any status</option>${Object.keys(STATUS_CLS).map((s) => `<option>${s}</option>`).join("")}<option value="none">No status</option></select>
      <select class="input" id="f-type"><option value="">Any type</option></select></div>` : ""}
    <div class="card"><div class="table-wrap" id="cp-tbl"><div class="empty">Loading…</div></div></div>
    <div id="cp-reg"></div></div>`);
  const draw = (p) => {
    $("#cp-reg").innerHTML = registerLine(p, draw);
    if (tab === "milestones") { $("#cp-tbl").innerHTML = msTable(p.milestones); return wireRows(); }
    if (tab === "risks") { $("#cp-tbl").innerHTML = riskTable(p.risks); return wireRows(); }
    const types = [...new Set(p.projects.flatMap((x) => x.types))];
    const ft = $("#f-type");
    if (ft.options.length === 1) ft.innerHTML += types.map((t) => `<option>${esc(t)}</option>`).join("");
    if (!p.configured && state.stage === "active") state.stage = "all";
    $("#f-stage").value = state.stage; $("#f-status").value = state.status; ft.value = state.type;
    const q = state.q.toLowerCase();
    const list = p.projects.filter((x) =>
      (state.stage === "all" || (state.stage === "active" ? x.active : state.stage === "none" ? !x.stage : x.stage === state.stage))
      && (!state.status || (state.status === "none" ? !x.status : x.status === state.status))
      && (!state.type || x.types.includes(state.type))
      && (!state.near || (x.progress >= 90 && x.progress < 100))
      && (!q || [x.code, x.name, x.client, x.contract].join(" ").toLowerCase().includes(q))).sort(byUrgency);
    $("#cp-tbl").innerHTML = `<div class="small muted" style="padding:10px 14px 0">${list.length} project${list.length === 1 ? "" : "s"}${state.near ? " · near completion (90%+)" : ""}</div>`
      + projTable(list, ["code", "desc", "client", "stage", "progress", "status", "end", "value", "outstanding"], "No projects match.");
    wireRows($("#cp-tbl"));
  };
  if (tab === "projects") {
    const go = () => loadPortfolio().then(draw);
    $("#f-q").oninput = () => { state.q = $("#f-q").value; PORTFOLIO && draw(PORTFOLIO); };
    for (const [id, key] of [["#f-stage", "stage"], ["#f-status", "status"], ["#f-type", "type"]]) $(id).onchange = (e) => { state[key] = e.target.value; state.near = false; draw(PORTFOLIO); };
    if (params.get("focus")) setTimeout(() => $("#f-q")?.focus(), 50);
    go().catch((e) => toast(e.message, true));
  } else loadPortfolio().then(draw).catch((e) => toast(e.message, true));
};

// ---------------- Project Archiving ----------------
pages.archive = (params) => {
  const stage = params.get("stage") || "";
  setTitle("Project Archiving", "Finished projects, and those waiting for closure approval");
  view(`<div class="stack"><section class="grid g-main">
      <div class="card">${cardHead("Archive", "archive")}<div class="card-b" id="ar-donut"></div></div>
      <div class="card">${cardHead("Ready for Archiving", "check")}<div class="table-wrap" id="ar-ready"></div></div></section>
    <div class="tabs">${[["", "All archived"], ["Completed", "Completed"], ["Terminated", "Terminated"], ["Historical", "Historical"], ["Closing", "Pending closure"]].map(([k, l]) => `<a href="#/archive${k ? `?stage=${k}` : ""}" class="${stage === k ? "active" : ""}">${l}</a>`).join("")}</div>
    <div class="card"><div class="table-wrap" id="ar-tbl"></div></div><div id="ar-reg"></div></div>`);
  const draw = (p) => {
    $("#ar-donut").innerHTML = donut(p.archive);
    const ready = p.projects.filter((x) => x.stage === "Closing");
    $("#ar-ready").innerHTML = projTable(ready, ["code", "desc", "end"], "Nothing waiting for closure approval. Set a project's Stage to Closing in the register when it's finished.");
    const list = p.projects.filter((x) => (stage ? x.stage === stage : x.archived)).sort((a, b) => String(b.end || "").localeCompare(String(a.end || "")));
    $("#ar-tbl").innerHTML = projTable(list, ["code", "desc", "client", "stage", "end", "value", "invoiced", "outstanding", "files"], p.configured ? "No projects here yet." : "Connect the Project Register to see archived projects.");
    $("#ar-reg").innerHTML = registerLine(p, draw);
    wireRows($("#view"));
  };
  loadPortfolio().then(draw).catch((e) => toast(e.message, true));
};

// ---------------- One project ----------------
pages.project = (params) => {
  const code = params.get("code") || "";
  setTitle(code || "Project", "Loading…");
  view(`<div class="stack" id="pj"><div class="card"><div class="empty">Loading…</div></div></div>`);
  api(`/api/portfolio/${encodeURIComponent(code)}`).then((d) => {
    const p = d.project;
    const f = p.finance;
    setTitle(`${p.code} — ${p.name}`, [p.client, p.contract].filter(Boolean).join(" · ") || (p.types?.length ? p.types.join(" · ") : "Project"));
    const left = p.daysToEnd == null ? "" : p.daysToEnd < 0 ? `${-p.daysToEnd} days past end date` : `${p.daysToEnd} days to go`;
    $("#pj").innerHTML = `
      ${p.notInRegister && d.configured ? `<div class="callout">${icon("info")}<div>This project isn't in the Project Register yet, so its stage, status and progress aren't known. Add a row for <b>${esc(p.code)}</b> to the register.</div></div>` : setupCard(d)}
      <section class="card pj-head"><div class="grow"><div class="chips">${pill(p.stage || "Stage not set", STAGE_CLS)} ${p.status ? pill(p.status, STATUS_CLS) : ""} ${(p.types || []).map((t) => `<span class="chip">${esc(t)}</span>`).join(" ")}</div>
          ${p.manager ? `<div class="small muted">Project manager: <b>${esc(p.manager)}</b></div>` : ""}${p.notes ? `<p class="small" style="margin:6px 0 0">${esc(p.notes)}</p>` : ""}</div>
        <div class="right"><a class="btn" href="#/documents?area=Projects&project=${encodeURIComponent(p.code)}">${icon("folder")} Files (${p.files.toLocaleString()})</a>
          <button class="btn primary" id="pj-ask">${icon("spark")} Ask AI about this project</button></div></section>
      <section class="grid g-4">
        <div class="card kpi"><div class="label">Progress</div><div class="value">${p.progress != null ? `${Math.round(p.progress)}%` : "—"}</div>${p.progress != null ? `<div class="bar ${STATUS_CLS[p.status] || ""}"><i style="width:${p.progress}%"></i></div>` : `<div class="foot">Not in the register</div>`}</div>
        <div class="card kpi"><div class="label">End date</div><div class="value">${esc(fmonth(p.end))}</div><div class="foot">${esc(left || (p.start ? `Started ${fday(p.start)}` : ""))}</div></div>
        <div class="card kpi"><div class="label">Contract value</div><div class="value">${p.value != null ? zarCompact(p.value) : "—"}</div><div class="foot">${p.value && f.invoiced ? `<b>${Math.round((f.invoiced / p.value) * 100)}%</b> invoiced` : ""}</div></div>
        <div class="card kpi"><div class="label">Outstanding</div><div class="value"${f.overdue ? ' style="color:var(--critical-ink)"' : ""}>${zarShort(f.outstanding)}</div><div class="foot">Invoiced <b>${zarShort(f.invoiced)}</b> · paid <b>${zarShort(f.paid)}</b>${f.overdue ? ` · <b style="color:var(--critical-ink)">${zarShort(f.overdue)} overdue</b>` : ""}</div></div>
      </section>
      <section class="grid g-2">
        <div class="card">${cardHead("Milestones & Deadlines", "calendar")}<div class="table-wrap">${msTable(d.milestones, false)}</div></div>
        <div class="card">${cardHead("Risks", "alert")}<div class="table-wrap">${riskTable(d.risks, false)}</div></div>
      </section>
      <div class="card" id="finance">${cardHead("Finance", "cash", `#/documents?type=invoice&q=${encodeURIComponent(p.code)}`, "All invoices")}<div class="table-wrap">${d.invoices.length ? `<table class="t"><thead><tr><th>Invoice</th><th>Date</th><th>Description</th><th class="num">Total</th><th class="num">Balance</th><th>Status</th></tr></thead><tbody>${d.invoices.map((i) => `
        <tr class="click" data-doc="${i.id}"><td class="name">${esc(i.meta.number)}</td><td class="small">${esc(fday(i.meta.date))}</td><td class="small">${esc(i.meta.project || "")}</td><td class="num">${zar(i.meta.total)}</td><td class="num">${i.meta.balance ? zar(i.meta.balance) : "—"}</td><td>${statusBadge(i.meta.status)}</td></tr>`).join("")}</tbody></table>`
        : `<div class="empty">No invoices for ${esc(p.code)} in the invoice register.</div>`}</div></div>
      <div class="card">${cardHead("Recently changed files", "folder", `#/documents?area=Projects&project=${encodeURIComponent(p.code)}`, "All files")}<div class="card-b"><div class="list">${d.recent.map((x) => `<div class="list-row" data-doc="${x.id}">${ftype(x)}<div class="grow"><div class="t">${esc(x.name)}</div><div class="meta">${esc(x.folder)}</div></div><span class="small muted">${fdate(x.modified)}</span></div>`).join("") || `<div class="empty">No files found for this project.</div>`}</div></div></div>`;
    $("#pj-ask").onclick = () => askAssistant(`How is project ${p.code} (${p.name}) going? Summarise its progress, milestones, risks and finances, and anything I should act on.`);
  }).catch((e) => view(`<div class="card"><div class="empty">${esc(e.message)} — <a href="#/current">back to Current Projects</a></div></div>`));
};

// ---------------- Finance (company figures, then per project) ----------------
pages.finance = () => {
  setTitle("Finance", "Debtors and billing — for the company and per project");
  view(`<div class="stack">
    <section class="grid g-4" id="fn-kpis">${'<div class="card kpi"><div class="label">Loading…</div><div class="value">—</div></div>'.repeat(4)}</section>
    <div class="card">${cardHead("Per project", "cash")}<div class="table-wrap" id="fn-proj"><div class="empty">Loading…</div></div></div>
    <section class="grid g-2">
      <div class="card"><div class="card-h"><h2>Overdue invoices</h2><div class="right"><a class="btn sm" href="#/documents?type=invoice&status=overdue">All overdue</a></div></div><div class="card-b"><div class="list" id="fn-overdue"></div></div></div>
      <div class="card"><div class="card-h"><h2>Open quotes</h2><span class="sub">Awaiting client response</span><div class="right"><a class="btn sm" href="#/documents?type=quote">All quotes</a></div></div><div class="card-b"><div class="list" id="fn-quotes"></div></div></div>
    </section></div>`);
  const docRow = (d, right) => `<div class="list-row" data-doc="${d.id}">${ftype(d)}<div class="grow"><div class="t">${esc(d.meta?.number ? `${d.meta.number} · ${d.meta.client || ""}` : d.name)}</div><div class="meta">${esc(d.meta?.project || `${d.sourceName} › ${d.folder}`)}</div></div>${right || ""}</div>`;
  Promise.all([api("/api/financials"), loadPortfolio(), api("/api/documents?type=invoice&status=overdue&sort=overdue"), api("/api/documents?type=quote&status=open")]).then(([f, p, overdue, openq]) => {
    $("#fn-kpis").innerHTML = `
      <div class="card kpi clickable" data-go="#/documents?type=invoice&status=unpaid"><div class="label"><span class="ic">${icon("cash")}</span>Outstanding debtors</div><div class="value">${zarShort(f.invoices.outstanding)}</div><div class="foot"><b>${f.invoices.unpaid}</b> unpaid invoices</div></div>
      <div class="card kpi clickable" data-go="#/documents?type=invoice&status=overdue"><div class="label"><span class="ic" style="background:var(--critical-bg);color:var(--critical-ink)">${icon("clock")}</span>Overdue</div><div class="value">${zarShort(f.invoices.overdueValue)}</div><div class="foot"><b>${f.invoices.overdue}</b> invoices past due date</div></div>
      <div class="card kpi clickable" data-go="#/documents?type=invoice"><div class="label"><span class="ic">${icon("invoice")}</span>Billed, last 90 days</div><div class="value">${zarShort(f.invoices.billedLast90Days)}</div><div class="foot"><b>${f.invoices.count}</b> invoices in the register</div></div>
      <div class="card kpi clickable" data-go="#/documents?type=quote&status=open"><div class="label"><span class="ic">${icon("quote")}</span>Open quotes</div><div class="value">${zarShort(f.quotes.openValue)}</div><div class="foot"><b>${f.quotes.open}</b> awaiting · win rate <b>${f.quotes.winRate != null ? Math.round(f.quotes.winRate * 100) + "%" : "—"}</b></div></div>`;
    const rows = p.projects.filter((x) => x.finance.invoices || x.value != null).sort((a, b) => b.finance.outstanding - a.finance.outstanding || b.finance.invoiced - a.finance.invoiced);
    $("#fn-proj").innerHTML = rows.length ? `<table class="t"><thead><tr><th>Project</th><th>Stage</th><th class="num">Contract value</th><th class="num">Invoiced</th><th class="num">Paid</th><th class="num">Outstanding</th><th class="num">Overdue</th><th class="num">Last invoice</th></tr></thead><tbody>${rows.map((x) => `
      <tr class="click" data-go="${projectLink(x.code)}"><td><b>${esc(x.code)}</b> <span class="small muted">${esc(x.name)}</span></td><td>${pill(x.stage, STAGE_CLS)}</td><td class="num">${x.value != null ? zarCompact(x.value) : "—"}</td><td class="num">${x.finance.invoices ? zarCompact(x.finance.invoiced) : "—"}</td><td class="num">${x.finance.invoices ? zarCompact(x.finance.paid) : "—"}</td><td class="num">${x.finance.outstanding ? zarCompact(x.finance.outstanding) : "—"}</td><td class="num"${x.finance.overdue ? ' style="color:var(--critical-ink)"' : ""}>${x.finance.overdue ? zarCompact(x.finance.overdue) : "—"}</td><td class="num small">${esc(fday(x.finance.lastInvoice))}</td></tr>`).join("")}</tbody></table>`
      : `<div class="empty">No project has invoices in the invoice register yet.</div>`;
    $("#fn-overdue").innerHTML = overdue.slice(0, 6).map((d) => docRow(d, `<div style="text-align:right"><div class="amt">${zar(d.meta.balance)}</div><div class="small" style="color:var(--critical-ink)">${d.meta.daysOverdue} days late</div></div>`)).join("") || `<div class="empty">Nothing overdue</div>`;
    $("#fn-quotes").innerHTML = openq.slice(0, 6).map((d) => docRow(d, `<div class="amt">${zar(d.meta.total)}</div>`)).join("") || `<div class="empty">No open quotes</div>`;
    wireRows($("#view"));
  }).catch((e) => toast(e.message, true));
};

// ---------------- Assistant ----------------
const chatState = { id: store.get("bjfc-conv") || crypto.randomUUID(), log: [] };
store.set("bjfc-conv", chatState.id);
const TOOL_LABEL = { search_documents: "Searching files", list_documents: "Listing documents", read_document: "Reading document", financial_summary: "Crunching the numbers", get_system_status: "Checking systems", search_sharepoint: "Searching SharePoint" };

pages.assistant = () => {
  setTitle("AI Assistant", STATUS.aiMode === "claude" ? "Ask about your files, finances and systems" : "Offline demo mode");
  view(`<div class="card chat">
    <div class="chat-head"><span class="chip accent">${icon("spark")} ${STATUS.aiMode === "claude" ? "AI Assistant" : "Offline demo"}</span>
      <span class="small muted" id="scope"></span><div style="margin-left:auto"><button class="btn sm" id="new-chat">${icon("plus")} New chat</button></div></div>
    <div class="chat-log" id="log"></div>
    <div class="composer"><form id="composer"><textarea rows="1" placeholder="${matchMedia("(max-width: 760px)").matches ? "Ask anything…" : "Ask about quotes, invoices, clients, projects, or your systems…"}" aria-label="Message"></textarea><button class="btn primary" id="send">${icon("send")}</button></form>
    <div class="note">The assistant only reads files from folders you've allowed under Data sources. It never edits or deletes anything.</div></div>
  </div>`);
  api("/api/sources").then((s) => { $("#scope") && ($("#scope").textContent = `Can see: ${s.filter((x) => x.enabled && x.agentAccess).map((x) => x.name.split(" – ")[0]).join(", ")}`); }).catch(() => {});
  const log = $("#log"), ta = $("#composer textarea");
  const renderAll = () => {
    if (!chatState.log.length) {
      log.innerHTML = `<div class="welcome"><h2>How can I help, boss?</h2><div class="muted">I can find any document, pull up quotes and invoices, give business advice and check on your IT systems.</div>
        <div class="prompts">${SUGGESTIONS.map(([q, s]) => `<button data-q="${esc(q)}"><b>${esc(q)}</b><span>${esc(s)}</span></button>`).join("")}</div></div>`;
      $$(".prompts button", log).forEach((b) => (b.onclick = () => send(b.dataset.q)));
      return;
    }
    log.innerHTML = chatState.log.map(renderMsg).join("");
    log.scrollTop = log.scrollHeight;
  };
  const renderMsg = (m) => m.role === "user"
    ? `<div class="msg user"><div class="av">You</div><div class="bubble">${esc(m.text)}</div></div>`
    : `<div class="msg ai"><div class="av">AI</div><div class="bubble">${m.steps.length ? `<div class="steps">${m.steps.map((s) => `<span class="step ${s.done ? (s.error ? "err" : "done") : ""}">${s.done ? "" : '<span class="spin"></span>'}${esc(s.label)}${s.count != null ? ` · ${s.count}` : ""}</span>`).join("")}</div>` : ""}
        <div class="md">${m.text ? md(m.text) : m.error ? "" : '<span class="typing"><i></i><i></i><i></i></span>'}${m.error ? `<p class="err">⚠ ${esc(m.error)}</p>` : ""}</div></div></div>`;

  let busy = false;
  async function send(text) {
    if (busy || !text.trim()) return;
    busy = true; $("#send").disabled = true;
    chatState.log.push({ role: "user", text });
    const ai = { role: "ai", text: "", steps: [] };
    chatState.log.push(ai);
    renderAll();
    const update = () => { const last = $$(".msg", log).pop(); if (last) last.outerHTML = renderMsg(ai); log.scrollTop = log.scrollHeight; };
    try {
      const res = await fetch("/api/chat", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ conversationId: chatState.id, message: text }) });
      const reader = res.body.getReader(), dec = new TextDecoder();
      let buf = "", raf = 0;
      for (;;) {
        const { value, done } = await reader.read();
        if (done) break;
        buf += dec.decode(value, { stream: true });
        const parts = buf.split("\n\n"); buf = parts.pop();
        for (const p of parts) {
          if (!p.startsWith("data: ")) continue;
          const ev = JSON.parse(p.slice(6));
          if (ev.type === "text") ai.text += ev.text;
          else if (ev.type === "tool") ai.steps.push({ id: ev.id, label: describeTool(ev.name, ev.input) });
          else if (ev.type === "tool_result") { const s = ai.steps.find((x) => x.id === ev.id); if (s) Object.assign(s, { done: true, count: ev.count, error: ev.error }); }
          else if (ev.type === "error") ai.error = ev.error;
        }
        cancelAnimationFrame(raf); raf = requestAnimationFrame(update);
      }
    } catch (e) { ai.error = e.message; }
    ai.text = ai.text.trim();
    if (!ai.text && !ai.error) ai.error = "No response.";
    busy = false; if ($("#send")) { $("#send").disabled = false; update(); }
  }
  const describeTool = (name, input = {}) => {
    const base = TOOL_LABEL[name] || name;
    const bits = [input.query && `“${input.query}”`, input.status, input.doc_type && input.doc_type + "s", input.client].filter(Boolean);
    return bits.length ? `${base}: ${bits.join(" ")}` : base;
  };
  $("#composer").onsubmit = (e) => { e.preventDefault(); const t = ta.value; ta.value = ""; ta.style.height = ""; send(t); };
  ta.onkeydown = (e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); $("#composer").requestSubmit(); } };
  ta.oninput = () => { ta.style.height = "auto"; ta.style.height = Math.min(ta.scrollHeight, 160) + "px"; };
  $("#new-chat").onclick = async () => {
    await api("/api/chat/reset", { method: "POST", body: { conversationId: chatState.id } }).catch(() => {});
    chatState.id = crypto.randomUUID(); store.set("bjfc-conv", chatState.id); chatState.log = []; renderAll(); ta.focus();
  };
  renderAll();
  ta.focus();
  if (pendingQuestion) { const q = pendingQuestion; pendingQuestion = null; send(q); }
};

// ---------------- Documents (all / quotes / invoices) ----------------
pages.documents = (params) => {
  const type = params.get("type") || "";
  const state = { type, status: params.get("status") || "", q: params.get("q") || "", source: "", sort: params.get("status") === "overdue" ? "overdue" : "", kind: "", since: "", area: params.get("area") || "", category: params.get("category") || "", ptype: params.get("ptype") || "", project: params.get("project") || "" };
  const projectLabel = state.project && (LIBRARY.find((a) => a.types)?.types.flatMap((t) => t.projects).find((x) => x.code === state.project)?.name || state.project);
  const titles = { quote: "Quotes", invoice: "Invoices" };
  setTitle(titles[type] || projectLabel || (state.ptype === "none" ? "Projects not yet typed" : state.ptype) || state.area || "All files",
    type ? "" : projectLabel ? "Every file of this project" : state.ptype ? "Files of every project of this type" : state.area ? "Files categorised under this area — pick a category to narrow it down" : "Office PC, file server & SharePoint");
  const statusTabs = type === "invoice" ? [["", "All"], ["unpaid", "Unpaid"], ["overdue", "Overdue"], ["paid", "Paid"]]
    : type === "quote" ? [["", "All"], ["open", "Awaiting"], ["accepted", "Accepted"], ["declined", "Declined"], ["expired", "Expired"]]
    : [["", "All"], ["t:report", "Reports"], ["t:minutes", "Minutes"], ["t:spreadsheet", "Sheets"], ["t:drawing", "Drawings"], ["t:quote", "Quotes"], ["t:invoice", "Invoices"]];
  view(`<div class="stack">
    ${type ? `<section class="grid g-4" id="doc-kpis"></section>` : ""}
    <div class="card">
      <div class="toolbar">
        <div class="tabs" id="tabs">${statusTabs.map(([v, l]) => `<button data-v="${v}" class="${(v.startsWith("t:") ? state.type === v.slice(2) && !type : state.status === v) || (!v && !state.status && (type || !state.type)) ? "on" : ""}">${l}</button>`).join("")}</div>
        <input class="input" id="q" placeholder="Filter by keyword, client, number…" value="${esc(state.q)}" style="max-width:340px;flex:1 1 220px;min-width:200px"/>
        <select class="input" id="src" style="max-width:200px" aria-label="Location"><option value="">All locations</option></select>
        ${type ? "" : `<select class="input" id="area" style="max-width:170px" aria-label="Area"><option value="">All areas</option></select><select class="input" id="category" style="max-width:220px" aria-label="Category" hidden><option value="">All categories</option></select>`}
        ${type ? "" : `<select class="input" id="kind" style="max-width:150px" aria-label="File kind"><option value="">Any file kind</option><option value="pdf">PDF</option><option value="word">Word</option><option value="excel">Excel</option><option value="drawing">Drawings (DWG)</option><option value="image">Photos</option><option value="email">Emails</option></select>`}
        <select class="input" id="since" style="max-width:150px" aria-label="Period"><option value="">Any date</option><option value="7">Last 7 days</option><option value="30">Last 30 days</option><option value="90">Last 90 days</option><option value="365">Last 12 months</option><option value="ytd">This year</option></select>
        <select class="input" id="sort" style="max-width:170px" aria-label="Sort"><option value="">Newest first</option><option value="oldest">Oldest first</option>${type ? `<option value="amount">Largest amount</option>` : `<option value="name">Name A–Z</option><option value="size">Largest file</option>`}${type === "invoice" ? `<option value="overdue">Most overdue</option>` : ""}<option value="relevance">Best match</option></select>
        <span class="small muted" id="cnt" style="margin-left:auto"></span>
        ${type ? `<button class="btn sm" id="ask-ai">${icon("spark")} Ask AI</button>` : ""}
      </div>
      <div class="table-wrap" id="tbl"><div class="empty">Loading…</div></div>
    </div></div>`);
  api("/api/sources").then((srcs) => {
    api("/api/sharepoint").then((sps) => {
      $("#src").innerHTML += [...srcs.map((s) => [s.id, s.name]), ...sps.map((s) => [s.id, "SharePoint – " + s.displayName])].map(([v, l]) => `<option value="${esc(v)}">${esc(l)}</option>`).join("");
    });
  });
  // Area › category: the library's top folders, and the folders below the chosen one.
  if (!type) api("/api/documents/facets").then((areas) => {
    const n = (x) => x.toLocaleString();
    const cats = () => {
      const a = areas.find((x) => x.area === state.area);
      if (!a?.categories.some((c) => c.category === state.category)) state.category = "";
      $("#category").hidden = !a?.categories.length;
      $("#category").innerHTML = `<option value="">All categories</option>` + (a?.categories || []).map((c) => `<option value="${esc(c.category)}">${esc(c.category)} (${n(c.files)})</option>`).join("");
      $("#category").value = state.category || "";
    };
    if (!areas.some((a) => a.area === state.area)) state.area = "";
    $("#area").hidden = !areas.length;
    $("#area").innerHTML = `<option value="">All areas</option>` + areas.map((a) => `<option value="${esc(a.area)}">${esc(a.area)} (${n(a.files)})</option>`).join("");
    $("#area").value = state.area || "";
    cats();
    $("#area").onchange = (e) => { state.area = e.target.value; state.category = ""; cats(); load(); };
    $("#category").onchange = (e) => { state.category = e.target.value; load(); };
  }).catch(() => {});
  if (type) {
    api("/api/financials").then((f) => {
      const k = type === "invoice"
        ? [["Total invoices", f.invoices.count, ""], ["Outstanding", zarShort(f.invoices.outstanding), `${f.invoices.unpaid} unpaid`], ["Overdue", zarShort(f.invoices.overdueValue), `${f.invoices.overdue} invoices`], ["Billed (90 days)", zarShort(f.invoices.billedLast90Days), "incl. VAT"]]
        : [["Total quotes", f.quotes.count, ""], ["Awaiting response", f.quotes.open, ""], ["Pipeline value", zarShort(f.quotes.openValue), "incl. VAT"], ["Win rate", f.quotes.winRate != null ? Math.round(f.quotes.winRate * 100) + "%" : "—", "accepted vs declined"]];
      $("#doc-kpis").innerHTML = k.map(([l, v, s]) => `<div class="card kpi"><div class="label">${l}</div><div class="value">${v}</div><div class="foot">${s}</div></div>`).join("");
    });
    $("#ask-ai").onclick = () => askAssistant(type === "invoice" ? "Review my unpaid invoices and tell me who to chase first." : "Review my open quotes — which should I follow up and why?");
  }
  const load = async () => {
    const qs = new URLSearchParams();
    if (state.type) qs.set("type", state.type);
    if (state.status) qs.set("status", state.status);
    if (state.q) qs.set("q", state.q);
    if (state.source) qs.set("source", state.source);
    if (!type && state.area) qs.set("area", state.area);
    if (!type && state.area && state.category) qs.set("category", state.category);
    if (!type && state.ptype) qs.set("ptype", state.ptype);
    if (!type && state.project) qs.set("project", state.project);
    if (state.kind) qs.set("kind", state.kind);
    if (state.since) qs.set("since", state.since === "ytd" ? `${new Date().getFullYear()}-01-01` : new Date(Date.now() - state.since * 86400000).toISOString().slice(0, 10));
    if (state.sort) qs.set("sort", state.sort);
    qs.set("page", "1");
    const { rows, total } = await api("/api/documents?" + qs);
    const noun = state.type === "invoice" ? "invoice" : state.type === "quote" ? "quote" : "file";
    $("#cnt").textContent = total > rows.length ? `Showing ${rows.length.toLocaleString()} of ${total.toLocaleString()} ${noun}s` : `${total.toLocaleString()} ${noun}${total === 1 ? "" : "s"}`;
    if (!rows.length) return ($("#tbl").innerHTML = `<div class="empty">Nothing found.</div>`);
    const t = state.type;
    const head = t === "invoice" ? "<th>Invoice</th><th>Client</th><th>Project</th><th>Date</th><th>Due</th><th>Status</th><th class='num'>Total</th><th class='num'>Balance</th>"
      : t === "quote" ? "<th>Quote</th><th>Client</th><th>Project</th><th>Date</th><th>Status</th><th class='num'>Total (incl. VAT)</th>"
      : "<th>Name</th><th>Type</th><th>Location</th><th>Modified</th>";
    // Cell classes (c-*) drive the stacked-card layout on phones.
    const row = (d) => {
      const m = d.meta || {};
      if (t === "invoice") return `<td class="name c-title">${esc(m.number || d.name)}</td><td class="c-sub">${esc(m.client)}</td><td class="small c-hide">${esc(m.project)}</td><td class="small c-meta" data-label="Issued">${fdate(m.date)}</td><td class="small c-hide">${fdate(m.dueDate)}</td><td class="c-status">${statusBadge(m.status)}${m.daysOverdue ? ` <span class="small" style="color:var(--critical-ink)">${m.daysOverdue}d</span>` : ""}</td><td class="num c-hide">${zar(m.total, 2)}</td><td class="num c-amount"><b>${zar(m.balance, 2)}</b></td>`;
      if (t === "quote") return `<td class="name c-title">${esc(m.number || d.name)}</td><td class="c-sub">${esc(m.client)}</td><td class="small c-meta">${esc(m.project)}</td><td class="small c-hide">${fdate(m.date)}</td><td class="c-status">${statusBadge(m.status)}</td><td class="num c-amount"><b>${zar(m.total, 2)}</b></td>`;
      return `<td class="c-title" style="grid-column:1/-1"><div style="display:flex;gap:10px;align-items:center">${ftype(d)}<div style="min-width:0"><div class="name" style="overflow-wrap:anywhere">${esc(d.name)}</div>${d.snippet ? `<div class="small muted" style="max-width:520px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(d.snippet)}</div>` : ""}</div></div></td><td class="c-hide"><span class="chip">${esc(TYPE_LABEL[d.type])}</span></td><td class="small c-meta indent">${esc(d.area ? [d.area, d.projectName, d.category].filter(Boolean).join(" › ") : d.sourceName)}<div class="muted c-hide-m">${esc(d.folder)}</div></td><td class="small c-status">${fdate(d.modified)}</td>`;
    };
    $("#tbl").innerHTML = `<table class="t cards"><thead><tr>${head}</tr></thead><tbody>${rows.map((d) => `<tr class="click" data-doc="${d.id}">${row(d)}</tr>`).join("")}</tbody></table>`;
  };
  $$("#tabs button").forEach((b) => (b.onclick = () => {
    $$("#tabs button").forEach((x) => x.classList.toggle("on", x === b));
    const v = b.dataset.v;
    if (v.startsWith("t:")) { state.type = v.slice(2); state.status = ""; } else { state.status = v; if (!type) state.type = ""; }
    // "Overdue" lists the most overdue first; leaving it goes back to newest first.
    if (v === "overdue") state.sort = "overdue"; else if (state.sort === "overdue") state.sort = "";
    $("#sort").value = state.sort;
    load();
  }));
  let deb;
  $("#q").oninput = (e) => { clearTimeout(deb); deb = setTimeout(() => { state.q = e.target.value.trim(); load(); }, 200); };
  $("#src").onchange = (e) => { state.source = e.target.value; load(); };
  for (const k of ["kind", "since", "sort"]) if ($("#" + k)) $("#" + k).onchange = (e) => { state[k] = e.target.value; load(); };
  $("#sort").value = state.sort;
  load().catch((e) => toast(e.message, true));
};

// ---------------- Project types ----------------
pages.projects = () => {
  setTitle("Project types", "Which kind of work each project is — its files are filed under these in the Library");
  view(`<div class="stack"><div class="card">
    <div class="card-h"><h2>Projects</h2><span class="sub">Suggested from the folder names. Tick or untick to correct one — a project can have more than one type. Changes save at once.</span></div>
    <div class="table-wrap" id="proj-tbl"><div class="empty">Loading…</div></div></div></div>`);
  const draw = ({ types, projects }) => {
    if (!projects.length) return ($("#proj-tbl").innerHTML = `<div class="empty">No projects yet. They appear once a SharePoint site with a projects folder has synced.</div>`);
    $("#proj-tbl").innerHTML = `<table class="t"><thead><tr><th>Project</th><th class="num">Files</th>${types.map((t) => `<th class="small" style="text-align:center">${esc(t)}</th>`).join("")}<th></th></tr></thead><tbody>${projects.map((p) => `
      <tr data-code="${esc(p.code)}"><td class="name">${esc(p.name)}</td><td class="num small">${p.files.toLocaleString()}</td>
      ${types.map((t) => `<td style="text-align:center"><input type="checkbox" data-t="${esc(t)}" aria-label="${esc(p.name)}: ${esc(t)}" ${p.types.includes(t) ? "checked" : ""}/></td>`).join("")}
      <td class="small">${p.confirmed ? `<span class="badge good">Confirmed</span>` : p.types.length ? `<span class="badge warning">Suggested</span>` : `<span class="badge critical">Needs a type</span>`}</td></tr>`).join("")}</tbody></table>`;
    $$("#proj-tbl tr[data-code]").forEach((tr) => $$("input", tr).forEach((inp) => (inp.onchange = async () => {
      try {
        await api(`/api/projects/${tr.dataset.code}`, { method: "PATCH", body: { types: $$("input:checked", tr).map((x) => x.dataset.t) } });
        draw(await api("/api/projects"));
        refreshStatus();
      } catch (e) { toast(e.message, true); }
    })));
  };
  api("/api/projects").then(draw).catch((e) => toast(e.message, true));
};

// ---------------- Monitor ----------------
pages.monitor = () => {
  setTitle("System monitor", "Live — refreshes every 3 seconds");
  view(`<div class="stack"><div class="card"><div class="card-h"><h2>Active alerts</h2><div class="right"><button class="btn sm" id="ask-it">${icon("spark")} Ask AI for advice</button></div></div><div class="card-b" id="alerts"></div></div><div class="stack" id="machines"></div><div class="card" id="app-svc" hidden></div></div>`);
  $("#ask-it").onclick = () => askAssistant("Look at the system status and alerts. What's the biggest IT risk right now and what should I do about it?");
  const LEVEL = { good: "Healthy", warning: "Warning", serious: "Serious", critical: "Critical" };
  const pctCls = (p) => (p >= 90 ? "critical" : p >= 85 ? "warning" : "");
  // Status is said in words as well as colour.
  const state = (p) => (p >= 90 ? ["critical", "Critical"] : p >= 85 ? ["warning", "High"] : ["good", "Healthy"]);
  const badge = (p) => { const [c, t] = state(p); return `<span class="badge ${c}">${t}</span>`; };
  const gb = (n) => (n >= 1000 ? `${(n / 1024).toFixed(1)} TB` : `${n >= 100 ? n.toFixed(0) : n.toFixed(1)} GB`);
  const stat = (l, v) => `<div><div class="l">${l}</div><div class="v">${v}</div></div>`;
  const span = (h) => `${Math.max(1, Math.round((h.length * 3) / 60))} min`;
  const panel = (kind, title, sub, pct, body) => `<section class="metric ${kind}"><header><span class="dot"></span><h4>${title}</h4><span class="small muted">${sub}</span><span class="right">${badge(pct)}</span></header>${body}</section>`;
  const draw = async () => {
    const mon = await api("/api/monitor");
    $("#alerts").innerHTML = mon.alerts.length ? mon.alerts.map((a) => `<div class="alert-row"><span class="badge ${a.level}">${LEVEL[a.level]}</span><div><b>${esc(a.machine)}</b> — ${esc(a.message)}</div></div>`).join("") : `<div class="empty">No alerts — everything looks healthy.</div>`;
    const host = $("#machines");
    if (!host.children.length) host.innerHTML = mon.machines.map((m) => `<div class="card machine" id="m-${m.id}"></div>`).join("");
    for (const m of mon.machines) {
      const l = m.latest || {}, h = m.history || [];
      const el = $(`#m-${m.id}`);
      if (!el || el.matches(":hover") && $(".tip[style*='block']", el)) continue; // don't redraw under the pointer mid-read
      const icn = m.kind === "local" ? "pc" : /nas/i.test(m.name) ? "nas" : "server";
      const cpu = l.cpu ?? 0, mem = l.memory?.percent ?? 0, disks = l.disks || [];
      const avg = (k) => (h.length ? h.reduce((a, p) => a + p[k], 0) / h.length : 0), peak = (k) => Math.max(0, ...h.map((p) => p[k]));
      const used = disks.reduce((a, d) => a + d.usedGB, 0), total = disks.reduce((a, d) => a + d.totalGB, 0);
      const diskPct = total ? (100 * used) / total : 0, fullest = Math.max(0, ...disks.map((d) => d.percent));
      el.innerHTML = `
        <div class="head"><div class="ic">${icon(icn)}</div><div style="flex:1;min-width:0"><h3>${esc(m.name)} ${m.kind === "simulated" ? '<span class="sim-tag" title="Simulated for the demo — connect a real monitoring agent in production">SIMULATED</span>' : '<span class="live-tag" title="Measured on the machine every 3 seconds">LIVE</span>'}</h3>
          <div class="small muted">${esc(l.os || m.role || "")}${l.host ? " · " + esc(l.host) : ""}${l.cpuModel ? " · " + esc(l.cpuModel.replace(/\(R\)|\(TM\)| CPU/g, "")) : ""}</div></div>
          <div class="facts">${l.uptimeHours ? `<span><b>${l.uptimeHours > 48 ? Math.round(l.uptimeHours / 24) + " days" : Math.round(l.uptimeHours) + " h"}</b> uptime</span>` : ""}${l.network?.[0] ? `<span><b>${esc(l.network[0].ip)}</b> ${esc(l.network[0].iface)}</span>` : ""}</div>
          <span class="badge ${l.online ? "good" : "critical"}">${l.online ? "Online" : "Offline"}</span></div>
        <div class="metrics">
          ${panel("cpu", "Processor", `${l.cores || "?"} core${l.cores === 1 ? "" : "s"}`, cpu, `
            <div class="top">${ring(cpu, "var(--m-cpu)", "CPU")}<div class="stats">${stat("Average", avg("cpu").toFixed(0) + "%")}${stat("Peak", peak("cpu").toFixed(0) + "%")}${stat("Load (1 min)", (l.load?.[0] ?? 0).toFixed(2))}${stat("Window", span(h))}</div></div>
            ${areaChart(h, "cpu", "CPU", "var(--m-cpu)")}
            ${l.perCore?.length > 1 ? `<div class="sub-h">Per core</div><div class="cores">${l.perCore.slice(0, 32).map((c, i) => `<div class="core" title="Core ${i + 1}: ${c.toFixed(0)}%"><i style="height:${Math.max(4, c)}%"></i></div>`).join("")}</div>` : ""}`)}
          ${panel("ram", "Memory", gb(l.memory?.totalGB ?? 0) + " installed", mem, `
            <div class="top">${ring(mem, "var(--m-ram)", "RAM")}<div class="stats">${stat("In use", gb(l.memory?.usedGB ?? 0))}${stat("Free", gb(Math.max(0, (l.memory?.totalGB ?? 0) - (l.memory?.usedGB ?? 0))))}${stat("Average", avg("mem").toFixed(0) + "%")}${stat("Peak", peak("mem").toFixed(0) + "%")}</div></div>
            ${areaChart(h, "mem", "Memory", "var(--m-ram)")}
            ${l.app ? `<div class="sub-h">Command Centre itself</div><div class="disk"><div class="row"><span>${l.app.rssMB} MB of memory</span><span class="muted">running ${l.app.uptimeHours > 48 ? Math.round(l.app.uptimeHours / 24) + " days" : l.app.uptimeHours >= 1 ? Math.round(l.app.uptimeHours) + " h" : Math.round(l.app.uptimeHours * 60) + " min"} · Node ${esc(l.app.node)}</span></div><div class="bar"><i style="width:${Math.min(100, (100 * l.app.rssMB) / ((l.memory?.totalGB || 1) * 1024)).toFixed(1)}%"></i></div></div>` : ""}`)}
          ${panel("disk", "Storage", `${disks.length} volume${disks.length === 1 ? "" : "s"}`, fullest, `
            <div class="top">${ring(diskPct, "var(--m-disk)", "Used")}<div class="stats">${stat("Used", gb(used))}${stat("Free", gb(Math.max(0, total - used)))}${stat("Capacity", gb(total))}${stat("Fullest", fullest + "%")}</div></div>
            <div class="sub-h">Volumes</div>
            ${disks.map((d) => `<div class="disk"><div class="row"><span>${esc(d.mount)}${d.percent >= 85 ? " " + badge(d.percent) : ""}</span><span class="muted">${gb(d.usedGB)} of ${gb(d.totalGB)} · <b style="color:var(--text)">${d.percent}%</b></span></div><div class="bar ${pctCls(d.percent)}"><i style="width:${d.percent}%"></i></div></div>`).join("") || '<div class="muted small">No disks reported</div>'}`)}
        </div>
        ${l.services || l.processes ? `<div class="extras">
          ${l.services ? `<div><div class="sub-h">Services</div>${l.services.map((s) => `<div class="svc"><span class="badge ${s.status}">${LEVEL[s.status]}</span><div class="grow"><div>${esc(s.name)}</div><div class="d">${esc(s.detail)}</div></div></div>`).join("")}</div>` : ""}
          ${l.processes ? `<div><div class="sub-h">Busiest programs</div><table class="t"><tbody>${l.processes.map((p) => `<tr><td class="small">${esc(p.name)}</td><td class="num small">${p.cpu.toFixed(1)}% CPU</td><td class="num small muted">${p.mem.toFixed(1)}% mem</td></tr>`).join("")}</tbody></table></div>` : ""}
        </div>` : ""}`;
      $$("[data-chart]", el).forEach((c) => bindChart(c, h));
    }
    const svc = $("#app-svc");
    if (mon.app?.length) {
      svc.hidden = false;
      svc.innerHTML = `<div class="card-h"><h2>Command Centre services</h2><span class="sub">What the app depends on, checked live</span></div><div class="card-b svc-grid">${mon.app.map((s) => `<div class="svc"><span class="badge ${s.status}">${LEVEL[s.status]}</span><div class="grow"><div>${esc(s.name)}</div><div class="d">${esc(s.detail)}</div></div></div>`).join("")}</div>`;
    }
  };
  draw().catch((e) => toast(e.message, true));
  const t = setInterval(() => draw().catch(() => {}), 3000);
  return () => clearInterval(t);
};

// ---------------- Data sources ----------------
pages.sources = () => {
  setTitle("Data sources", "What the AI agent can see");
  view(`<div class="stack">
    <div class="card"><div class="card-h"><h2>Computer & server folders</h2><span class="sub">Files are read in place — nothing is uploaded or moved</span><div class="right"><button class="btn sm" id="rescan">${icon("refresh")} Rescan now</button></div></div>
      <div class="card-b"><div id="src-list"></div>
      <form id="add-src" class="form-grid" style="margin-top:14px;padding-top:16px;border-top:1px solid var(--border)">
        <div class="field"><label>Folder path</label><input class="input" name="path" list="vols" placeholder="/Volumes/Projects or ~/Documents" required/><datalist id="vols"></datalist><span class="hint">For a server share: connect it in Finder (Go › Connect to Server, e.g. smb://BJFC-SRV01/Projects), then pick it from /Volumes.</span></div>
        <div class="field"><label>Display name</label><input class="input" name="name" placeholder="e.g. Server – Projects share"/></div>
        <div class="field"><label>Type</label><select class="input" name="type"><option value="local">This computer</option><option value="server">Network server / NAS</option></select></div>
        <div class="field" style="align-content:end"><button class="btn primary">${icon("plus")} Add folder</button></div>
      </form></div></div>

    <div class="card"><div class="card-h"><div class="ftype sp-logo" style="width:34px;height:34px">S</div><div><h2>SharePoint</h2><div class="sub">Connect Microsoft 365 sites so the agent can search them alongside local files</div></div></div>
      <div class="card-b"><div id="sp-list"></div>
      <form id="add-sp" class="form-grid" style="margin-top:14px;padding-top:16px;border-top:1px solid var(--border)">
        <div class="field full"><label>SharePoint site URL</label><input class="input" name="siteUrl" placeholder="https://bjfc.sharepoint.com/sites/Projects" required/></div>
        <div class="field"><label>Display name</label><input class="input" name="displayName" placeholder="e.g. Projects intranet"/></div>
        <div class="callout full" id="sp-app-note" hidden>${icon("info")}<div>Uses the Command Centre's own Microsoft app, so no credentials are needed here. Your IT admin must first grant it <b>read</b> access to the site (Sites.Selected); until then, connecting says access is denied.</div></div>
        <div class="field sp-cred-f"><label>Directory (tenant) ID</label><input class="input sp-cred" name="tenantId" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"/></div>
        <div class="field sp-cred-f"><label>Application (client) ID</label><input class="input sp-cred" name="clientId" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"/></div>
        <div class="field sp-cred-f"><label>Client secret</label><input class="input sp-cred" name="clientSecret" type="password" autocomplete="off" placeholder="Stored locally on this computer only"/></div>
        <div class="field full"><label>Folders to index <span class="small muted">(optional — one per line, from the library root; blank = the whole site)</span></label><textarea class="input" name="folders" rows="3" placeholder="BJFC Projects&#10;BJFC_Accounts/BJ-FC_Finance_Accounts"></textarea></div>
        <div class="field full"><label>Folders listed by name only <span class="small muted">(optional — for big or sensitive folders: files are found by name and read from SharePoint only when someone opens one; their content isn't stored here)</span></label><textarea class="input" name="listOnly" rows="2" placeholder="BJFC Admin&#10;BJFC Projects"></textarea></div>
        <div class="field full"><label>Folders to leave out <span class="small muted">(optional — one per line)</span></label><textarea class="input" name="exclude" rows="2" placeholder="BJFC Projects/DoT KZN"></textarea></div>
        <div class="field full"><label>Invoice register <span class="small muted">(optional — path of the "schedule of invoices" workbook; its rows become the debtor figures under Finance)</span></label><input class="input" name="invoiceRegister" placeholder="BJFC_Accounts/Accounts Administration/Schedule of Invoices.xlsx"/></div>
        <div class="field full"><label>Project register <span class="small muted">(optional — path of the Project Register workbook; it drives the Overview, Current Projects and Project Archiving)</span></label><input class="input" name="projectRegister" placeholder="BJFC Admin/BJ-FC Projects/BJFC Project Register.xlsx"/></div>
        <label class="check full"><input type="checkbox" name="agentAccess" checked/><span><b>Allow the AI agent to search this site</b><br><span class="small muted">You can switch this off at any time.</span></span></label>
        <label class="check full" id="sp-demo-row"><input type="checkbox" name="demo" id="sp-demo"/><span><b>Demo mode</b> — simulate a connection with sample libraries (no Microsoft 365 credentials needed)</span></label>
        <div class="full" style="display:flex;gap:10px;align-items:center;flex-wrap:wrap"><button class="btn primary" id="sp-btn">${icon("plus")} Connect site</button><span class="small muted" id="sp-msg"></span></div>
        <details class="full" id="sp-help"><summary class="small" style="cursor:pointer;font-weight:600">How to get these details (5 minutes, done once by your IT admin)</summary>
          <ol class="steps-list" style="margin-top:8px">
            <li>Go to <b>entra.microsoft.com</b> › App registrations › <b>New registration</b> (name it "BJFC Command Centre").</li>
            <li>Copy the <b>Application (client) ID</b> and <b>Directory (tenant) ID</b> from the Overview page.</li>
            <li>Certificates & secrets › <b>New client secret</b> — copy the value.</li>
            <li>API permissions › Add › Microsoft Graph › Application permissions › <b>Sites.Read.All</b> (or Sites.Selected to restrict to specific sites) › <b>Grant admin consent</b>.</li>
            <li>Paste the three values above and press <b>Connect site</b>. Access is read-only.</li>
          </ol></details>
      </form></div></div></div>`);

  const srcIcon = (t) => icon(t === "server" ? "server" : "pc");
  const renderSources = (list) => {
    $("#src-list").innerHTML = list.map((s) => `<div class="src" data-id="${s.id}"><div class="ic">${srcIcon(s.type)}</div>
      <div class="grow"><b>${esc(s.name)}</b> ${s.exists ? `<span class="chip">${s.files} files</span>` : '<span class="badge critical">Folder not found</span>'}<div class="small muted mono">${esc(s.path)}</div></div>
      <div class="toggles"><label><span class="switch"><input type="checkbox" data-k="enabled" ${s.enabled ? "checked" : ""}/><span></span></span>Indexed</label>
      <label><span class="switch"><input type="checkbox" data-k="agentAccess" ${s.agentAccess ? "checked" : ""}/><span></span></span>AI access</label>
      <button class="btn sm ghost danger" data-del>${icon("trash")}</button></div></div>`).join("") || `<div class="empty">No folders yet.</div>`;
    $$("#src-list .src").forEach((row) => {
      $$("input[data-k]", row).forEach((inp) => (inp.onchange = async () => { renderSources(await api(`/api/sources/${row.dataset.id}`, { method: "PATCH", body: { [inp.dataset.k]: inp.checked } })); refreshStatus(); }));
      $("[data-del]", row).onclick = async () => { renderSources(await api(`/api/sources/${row.dataset.id}`, { method: "DELETE" })); toast("Folder removed"); refreshStatus(); };
    });
  };
  const renderSp = (list) => {
    $("#sp-list").innerHTML = list.map((s) => `<div class="src" data-id="${s.id}"><div class="ic sp-logo">S</div>
      <div class="grow"><b>${esc(s.displayName)}</b> ${statusBadge(s.status === "connected" ? "Connected" : s.status)} ${s.demo ? '<span class="sim-tag">DEMO</span>' : ""}
        <div class="small muted">${esc(s.siteUrl)}</div>
        <div class="small muted">${(s.availableLibraries || []).map((l) => esc(l.name)).join(" · ")}${s.syncing ? " — syncing…" : s.lastSync ? ` — ${s.syncedFiles} files (${s.textFiles ?? s.syncedFiles} with text) synced ${new Date(s.lastSync).toLocaleString()}` : ""}</div>
        ${s.lastError ? `<div class="small" style="color:var(--critical, #c0392b)">Last sync failed: ${esc(s.lastError)}</div>` : ""}
        ${s.demo ? "" : `<details class="small" data-scope><summary class="muted" style="cursor:pointer">${(s.folders?.length || 0) + (s.listOnly?.length || 0) ? `Limited to ${[s.folders?.length ? `${s.folders.length} indexed` : "", s.listOnly?.length ? `${s.listOnly.length} by name only` : ""].filter(Boolean).join(" + ")} folder(s)` : "Whole site"}${s.exclude?.length ? ` · ${s.exclude.length} left out` : ""}${s.invoiceRegister ? " · invoice register set" : ""}${s.projectRegister ? " · project register set" : ""}</summary>
          <div class="field" style="margin-top:8px"><label>Folders to index, content searchable (one per line; blank = the whole site)</label><textarea class="input" data-folders rows="4">${esc((s.folders || []).join("\n"))}</textarea></div>
          <div class="field"><label>Folders listed by name only (content read from SharePoint when a file is opened, not stored)</label><textarea class="input" data-listonly rows="3">${esc((s.listOnly || []).join("\n"))}</textarea></div>
          <div class="field"><label>Folders to leave out</label><textarea class="input" data-exclude rows="2">${esc((s.exclude || []).join("\n"))}</textarea></div>
          <div class="field"><label>Invoice register (path of the workbook)</label><input class="input" data-register value="${esc(s.invoiceRegister || "")}"/></div>
          <button class="btn sm" data-save-scope type="button">Save and sync</button>
          <div class="field" style="margin-top:12px"><label>Project register (path of the workbook — drives the project dashboards; read again every 15 minutes)</label><input class="input" data-preg value="${esc(s.projectRegister || "")}" placeholder="BJFC Admin/BJ-FC Projects/BJFC Project Register.xlsx"/></div>
          <button class="btn sm" data-save-preg type="button">Save and read it now</button></details>`}
        ${s.syncErrorCount ? `<details class="small muted"><summary style="cursor:pointer">${s.syncErrorCount} file(s) couldn't be read</summary>${(s.syncErrors || []).map((e) => `<div class="mono">${esc(e)}</div>`).join("")}</details>` : ""}</div>
      <div class="toggles"><label><span class="switch"><input type="checkbox" data-k="agentAccess" ${s.agentAccess ? "checked" : ""}/><span></span></span>AI access</label>
      <button class="btn sm" data-sync ${s.syncing ? "disabled" : ""}>${icon("refresh")} ${s.syncing ? "Syncing…" : "Sync"}</button><button class="btn sm ghost danger" data-del>${icon("trash")}</button></div></div>`).join("")
      || `<div class="callout">${icon("info")}<div>No SharePoint sites connected yet. Add one below — or tick <b>Demo mode</b> to show how it works.</div></div>`;
    $$("#sp-list .src").forEach((row) => {
      const id = row.dataset.id;
      $("input[data-k]", row).onchange = async (e) => renderSp(await api(`/api/sharepoint/${id}`, { method: "PATCH", body: { agentAccess: e.target.checked } }));
      $("[data-sync]", row).onclick = async () => { try { renderSp(await api(`/api/sharepoint/${id}/sync`, { method: "POST" })); toast("Sync started"); } catch (e) { toast(e.message, true); } };
      $("[data-del]", row).onclick = async () => { renderSp(await api(`/api/sharepoint/${id}`, { method: "DELETE" })); toast("Site disconnected"); refreshStatus(); };
      const save = $("[data-save-scope]", row);
      const savePreg = $("[data-save-preg]", row);
      if (savePreg) savePreg.onclick = async () => {
        savePreg.disabled = true;
        try {
          renderSp(await api(`/api/sharepoint/${id}`, { method: "PATCH", body: { projectRegister: $("[data-preg]", row).value } }));
          const p = await api("/api/portfolio");
          toast(p.problems?.length ? p.problems[0].error : p.configured ? `Project register read: ${p.projects.length} projects` : "Project register cleared", Boolean(p.problems?.length));
        } catch (e) { toast(e.message, true); savePreg.disabled = false; }
      };
      if (save) save.onclick = async () => { try { renderSp(await api(`/api/sharepoint/${id}`, { method: "PATCH", body: { folders: $("[data-folders]", row).value, listOnly: $("[data-listonly]", row).value, exclude: $("[data-exclude]", row).value, invoiceRegister: $("[data-register]", row).value } })); toast("Saved; syncing"); } catch (e) { toast(e.message, true); } };
    });
    // While a site syncs, check back every few seconds (stops once this page is left).
    clearTimeout(spPoll);
    if (list.some((s) => s.syncing)) {
      spPoll = setTimeout(() => {
        if (!$("#sp-list")) return;
        api("/api/sharepoint").then((l) => { renderSp(l); if (!l.some((s) => s.syncing)) refreshStatus(); });
      }, 3000);
    }
  };
  let spPoll;
  api("/api/sources").then(renderSources);
  api("/api/sharepoint").then(renderSp);
  api("/api/sharepoint/options").then((o) => {
    if (o.appCredentials) { $$(".sp-cred-f").forEach((f) => (f.hidden = true)); $("#sp-help").hidden = true; $("#sp-app-note").hidden = false; }
    if (!o.demo) $("#sp-demo-row").hidden = true;
  });
  api("/api/volumes").then((v) => ($("#vols").innerHTML = v.map((p) => `<option value="${esc(p)}">`).join("")));
  $("#sp-demo").onchange = (e) => $$(".sp-cred").forEach((i) => (i.disabled = e.target.checked));
  $("#rescan").onclick = async () => { const r = await api("/api/rescan", { method: "POST" }); toast(`Indexed ${r.files} files in ${r.ms} ms`); api("/api/sources").then(renderSources); refreshStatus(); };
  $("#add-src").onsubmit = async (e) => {
    e.preventDefault();
    const f = Object.fromEntries(new FormData(e.target));
    try { renderSources(await api("/api/sources", { method: "POST", body: f })); e.target.reset(); toast("Folder added and indexed"); refreshStatus(); } catch (err) { toast(err.message, true); }
  };
  $("#add-sp").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const body = Object.fromEntries(fd);
    body.agentAccess = fd.has("agentAccess"); body.demo = fd.has("demo");
    $("#sp-btn").disabled = true; $("#sp-msg").textContent = "Connecting to Microsoft 365…";
    try {
      await api("/api/sharepoint", { method: "POST", body });
      renderSp(await api("/api/sharepoint"));
      e.target.reset(); $$(".sp-cred").forEach((i) => (i.disabled = false));
      $("#sp-msg").textContent = ""; toast("SharePoint site connected; syncing files in the background");
    } catch (err) { $("#sp-msg").textContent = err.message; }
    $("#sp-btn").disabled = false;
  };
};

// ---------------- Settings ----------------
pages.settings = () => {
  setTitle("Settings");
  view(`<div class="grid g-2" style="align-items:start">
    <div class="card"><div class="card-h"><h2>AI engine</h2></div><div class="card-b"><form id="ai-form" class="stack" style="gap:14px">
      <div class="field"><label>Anthropic API key</label><div style="display:flex;gap:8px"><input class="input" name="apiKey" type="password" autocomplete="off" placeholder="sk-ant-…"/><button class="btn" type="button" id="rm-key">Remove</button></div><span class="hint" id="key-hint"></span></div>
      <div class="field"><label>Model</label><select class="input" name="model">
        <option value="claude-opus-5-5">Claude Opus 5.5 — best quality (recommended)</option>
        <option value="claude-sonnet-5-5">Claude Sonnet 5.5 — faster, lower cost</option>
        <option value="claude-haiku-4-5">Claude Haiku 4.5 — fastest, cheapest</option></select></div>
      <div class="field"><label>Thinking effort</label><select class="input" name="effort"><option value="low">Low — quick answers</option><option value="medium">Medium — balanced</option><option value="high">High — deeper analysis</option></select></div>
      <div class="field"><label>Mode</label><select class="input" name="aiMode"><option value="claude">Live AI (uses the API key)</option><option value="offline">Offline demo (no internet needed)</option></select></div>
      <div><button class="btn primary">Save</button></div></form></div></div>
    <div class="stack">
      <div class="card"><div class="card-h"><h2>Account</h2><span class="sub" id="me"></span></div><div class="card-b"><form id="pw-form" class="stack" style="gap:12px">
        <div class="field"><label>Current password</label><input class="input" name="current" type="password" autocomplete="current-password" required/></div>
        <div class="field"><label>New password</label><input class="input" name="password" type="password" autocomplete="new-password" minlength="10" required/><span class="hint">At least 10 characters. Changing it signs out your other devices.</span></div>
        <div><button class="btn primary">Change password</button></div></form></div></div>
      <div class="card"><div class="card-h"><h2>Users</h2><span class="sub">People who can sign in</span></div><div class="card-b"><div id="users"></div>
        <form id="user-form" class="form-grid" style="margin-top:12px;padding-top:14px;border-top:1px solid var(--border)">
          <div class="field"><label>Name</label><input class="input" name="name" required/></div>
          <div class="field"><label>Email</label><input class="input" name="email" type="email" required/></div>
          <div class="field"><label>Sign-in</label><select class="input" name="signIn"><option value="password">Email &amp; password</option><option value="microsoft">Microsoft account only</option></select></div>
          <div class="field" id="tmp-pw"><label>Temporary password</label><input class="input" name="password" type="text" minlength="10" autocomplete="off" required/></div>
          <div class="field"><label>Role</label><select class="input" name="role"><option value="user">User</option><option value="admin">Admin</option></select></div>
          <div class="full"><button class="btn">${icon("plus")} Add user</button></div></form></div></div>
      <div class="card"><div class="card-h"><h2>Appearance</h2></div><div class="card-b"><div class="tabs" id="theme-tabs"><button data-t="system">System</button><button data-t="light">${icon("sun")} Light</button><button data-t="dark">${icon("moon")} Dark</button></div></div></div>
      <div class="card"><div class="card-h"><h2>Privacy & security</h2></div><div class="card-b"><ul class="steps-list">
        <li>Runs on this computer only (localhost) — not reachable from the internet.</li>
        <li>Files are read in place and never modified, moved or deleted.</li>
        <li>Only excerpts the agent needs for a question are sent to Anthropic's API; Anthropic doesn't train on API data.</li>
        <li>The API key and SharePoint secrets are stored locally on this machine.</li>
        <li>You control exactly which folders and sites the agent can see under Data sources.</li></ul></div></div>
      <div class="card"><div class="card-h"><h2>Index</h2></div><div class="card-b small" id="idx-info"></div></div>
    </div></div>`);
  const f = $("#ai-form");
  api("/api/settings").then((s) => {
    f.model.value = s.model; f.effort.value = s.effort || "medium"; f.aiMode.value = s.aiMode || "claude";
    $("#key-hint").textContent = s.hasKey ? `Key saved (${s.apiKey}). Leave blank to keep it.` : "No key saved — the assistant runs in offline demo mode.";
  });
  $("#rm-key").onclick = async () => { await api("/api/settings", { method: "POST", body: { removeKey: true } }); toast("API key removed"); refreshStatus(); pages.settings(); };
  f.onsubmit = async (e) => {
    e.preventDefault();
    const b = Object.fromEntries(new FormData(f));
    try { await api("/api/settings", { method: "POST", body: b }); toast("Settings saved"); await refreshStatus(); pages.settings(); } catch (err) { toast(err.message, true); }
  };
  api("/api/me").then((m) => ($("#me").textContent = `${m.name} · ${m.email}`));
  const renderUsers = (list) => ($("#users").innerHTML = list.map((u) => `<div class="list-row" style="cursor:default"><div class="ftype">${esc(u.name.slice(0, 2))}</div><div class="grow"><div class="t">${esc(u.name)}</div><div class="meta">${esc(u.email)}</div></div>${u.password ? "" : `<span class="chip">Microsoft</span>`}<span class="chip">${esc(u.role)}</span></div>`).join(""));
  api("/api/users").then(renderUsers);
  $("#pw-form").onsubmit = async (e) => {
    e.preventDefault();
    try { await api("/api/password", { method: "POST", body: Object.fromEntries(new FormData(e.target)) }); e.target.reset(); toast("Password changed"); } catch (err) { toast(err.message, true); }
  };
  const uf = $("#user-form");
  const syncSignIn = () => { const ms = uf.signIn.value === "microsoft"; $("#tmp-pw").hidden = ms; uf.password.required = !ms; };
  uf.signIn.onchange = syncSignIn;
  $("#user-form").onsubmit = async (e) => {
    e.preventDefault();
    try { renderUsers(await api("/api/users", { method: "POST", body: Object.fromEntries(new FormData(e.target)) })); e.target.reset(); syncSignIn(); toast("User added"); } catch (err) { toast(err.message, true); }
  };
  const tt = () => $$("#theme-tabs button").forEach((b) => b.classList.toggle("on", b.dataset.t === (store.get("bjfc-theme") || "system")));
  $$("#theme-tabs button").forEach((b) => (b.onclick = () => { setTheme(b.dataset.t); tt(); }));
  tt();
  const i = STATUS.index || {};
  $("#idx-info").innerHTML = `<div class="kv"><div><span>Files indexed</span><b>${i.files ?? "—"}</b></div><div><span>Text searchable</span><b>${i.textIndexed ?? "—"}</b></div><div><span>Last scan</span><b>${i.scannedAt ? new Date(i.scannedAt).toLocaleTimeString() : "—"}</b></div><div><span>Scan time</span><b>${i.ms ?? "—"} ms</b></div></div>${(i.errors || []).map((e) => `<div class="small" style="color:var(--critical-ink);margin-top:8px">${esc(e)}</div>`).join("")}`;
};

// ---------------- Boot ----------------
api("/api/me").then((m) => {
  $("#user-name").textContent = m.name;
  $("#user-email").textContent = m.email;
  $("#user-av").textContent = m.name.split(/\s+/).map((w) => w[0]).join("").slice(0, 2).toUpperCase();
}).catch(() => {});
$("#logout").onclick = async () => { await fetch("/api/logout", { method: "POST", headers: { "Content-Type": "application/json" } }); location.href = "/login.html"; };
await refreshStatus();
setInterval(refreshStatus, 15000);
route();
