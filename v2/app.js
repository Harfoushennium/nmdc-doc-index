"use strict";

const $ = id => document.getElementById(id);
const content = $("content");

let token = location.hash.slice(1) || sessionStorage.getItem("nmdc-session") || "";
if (location.hash) {
  sessionStorage.setItem("nmdc-session", token);
  history.replaceState(null, "", location.pathname);
}

let page = "Dashboard";
let scope = "events";
let query = "";
let column = "";
let sort = "";
let desc = false;
let offset = 0;
let sequence = 0;
let currentStatus = {};
let currentReview = null;
let dirty = false;
let flagDirty = false;
let lastDraftError = "";
let lastFlagError = "";
let draftQueue = Promise.resolve();
let flagQueue = Promise.resolve();
let fields = [];
let columns = [];
let timer;
let filters = {};
let group = "";
let indexColumns = [];
let rowRequest = 0;
let resultsTab = "generate";
let settingsTab = "general";
let classTab = "studio";
let reviewTab = "decisions";
let wizardState = null;
let studioFieldId = "Discipline";
let studioView = "map";
let studioFilterVal = "";
let studioSearch = "";
let studioPage = 0;

window.nmdcFlushPendingSaves = async () => {
  let dq, fq;
  do {
    dq = draftQueue;
    fq = flagQueue;
    await dq.catch(() => {});
    await fq.catch(() => {});
  } while (dq !== draftQueue || fq !== flagQueue);
  const error = lastDraftError || lastFlagError;
  return { ok: !error, dirty: !!(dirty || flagDirty), error };
};

const el = (tag, text, cls) => {
  const e = document.createElement(tag);
  if (text !== undefined) e.textContent = text;
  if (cls) e.className = cls;
  return e;
};

function button(text, fn, cls) {
  const e = el("button", text, cls);
  e.type = "button";
  e.addEventListener("click", () => Promise.resolve().then(fn).catch(err => notice(err.message)));
  return e;
}

function toast(msg) {
  const host = $("toasts");
  if (!host || !msg) return;
  host.replaceChildren();
  const t = el("div", msg, "toast");
  host.append(t);
  setTimeout(() => { t.style.opacity = "0"; t.style.transition = "opacity .25s"; setTimeout(() => t.remove(), 260); }, 2800);
}

function notice(text) {
  $("notice").textContent = text || "";
  if (text) toast(text);
}

function makeIconBadge(kind) {
  const sp = document.createElement("span");
  const isLock = kind === "unreadable" || kind === "encrypted";
  const isFolder = kind === "folder";
  const tone = isFolder ? "blue" : isLock ? "red" : kind === "excluded" || kind === "superseded" ? "amber" : "green";
  sp.className = "ico-badge " + tone;
  sp.setAttribute("aria-hidden", "true");
  const path = isFolder
    ? '<path d="M3 6.5A2.5 2.5 0 0 1 5.5 4h3.67c.7 0 1.37.3 1.84.82l1.17 1.3c.28.31.68.48 1.1.48H18.5A2.5 2.5 0 0 1 21 9.1v8.4A2.5 2.5 0 0 1 18.5 20h-13A2.5 2.5 0 0 1 3 17.5v-11Z"/>'
    : isLock
      ? '<path d="M17 10h-1V7a4 4 0 1 0-8 0v3H7a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-8a2 2 0 0 0-2-2Zm-7-3a2 2 0 1 1 4 0v3h-4V7Z"/>'
      : '<path d="M6 2a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8.83a2 2 0 0 0-.59-1.42l-4.82-4.82A2 2 0 0 0 13.17 2H6Zm2 9h8v2H8v-2Zm0 4h8v2H8v-2Zm0-8h4v2H8V7Z"/>';
  sp.innerHTML = `<svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor">${path}</svg>`;
  return sp;
}

function openDrawer(titleText, bodyNodes, footNodes = []) {
  const bg = $("drawer-bg");
  if (!bg) return;
  $("drawer-title").textContent = titleText || "Details";
  $("drawer-body").replaceChildren(...(Array.isArray(bodyNodes) ? bodyNodes : [bodyNodes]));
  $("drawer-foot").replaceChildren(...footNodes);
  bg.classList.add("open");
}

function closeDrawer() {
  const bg = $("drawer-bg");
  if (bg) bg.classList.remove("open");
}

function openQuickJump() {
  const existing = document.getElementById("quick-jump-modal");
  if (existing) { existing.remove(); return; }
  const overlay = el("div", undefined, "modal-overlay");
  overlay.id = "quick-jump-modal";
  overlay.onclick = ev => { if (ev.target === overlay) overlay.remove(); };
  const box = el("div", undefined, "card modal-box");
  box.append(el("h3", "Quick Jump (Ctrl+K)"));
  const inp = el("input");
  inp.type = "search";
  inp.placeholder = "Jump to a screen or action…";
  inp.setAttribute("aria-label", "Quick jump search");
  const list = el("div");
  list.style.display = "grid";
  list.style.gap = "5px";
  const targets = [
    ["1. Dashboard — Start & Source Folders", () => navigate("Dashboard")],
    ["2. Files — Discovery, Filter & Scan", () => navigate("Files")],
    ["3. Classification — Studio, Rules & Custom Fields", () => navigate("Classification")],
    ["4. Review — Save Choices & Approve Snapshot", () => navigate("Review")],
    ["5. Results — Consolidated Index & Multi-Sheet Excel", () => navigate("Results")],
    ["History — Approved Snapshots & Exports", () => navigate("History")],
    ["Settings — Theme, Folders, Backups & AI Support", () => navigate("Settings")],
    ["Help / Report Issue (Privacy-Redacted)", () => openHelpModal()],
  ];
  function drawList() {
    const q = inp.value.trim().toLowerCase();
    list.replaceChildren();
    for (const [label, fn] of targets) {
      if (q && !label.toLowerCase().includes(q)) continue;
      const b = button(label, () => { overlay.remove(); return fn(); }, "ghost");
      b.style.justifyContent = "flex-start";
      list.append(b);
    }
  }
  inp.oninput = drawList;
  drawList();
  const bar = toolbar(box);
  bar.append(button("Close (Esc)", () => overlay.remove()));
  box.append(inp, list, bar);
  overlay.append(box);
  document.body.append(overlay);
  setTimeout(() => inp.focus(), 20);
}

async function api(path, body, raw = false) {
  body = await window.nmdcDesktopSelection(path, body);
  const opt = { headers: { Authorization: "Bearer " + token } };
  if (body !== undefined) {
    opt.method = "POST";
    opt.headers["Content-Type"] = "application/json";
    opt.body = JSON.stringify(body);
  }
  const res = await fetch(path, opt);
  if (!res.ok) {
    let msg = "Request failed";
    try { const d = await res.json(); msg = d.error || msg; } catch (_) {}
    throw Error(msg);
  }
  return raw ? res.blob() : res.json();
}

function select(opts, value, onchange) {
  const e = el("select");
  for (const [v, label] of opts) {
    const o = el("option", label);
    o.value = v;
    e.append(o);
  }
  e.value = value;
  e.onchange = () => onchange(e.value);
  return e;
}

function card(title, parent = content) {
  const e = el("div", undefined, "card");
  if (title) e.append(el("h3", title));
  parent.append(e);
  return e;
}

function toolbar(parent) {
  const e = el("div", undefined, "toolbar");
  parent.append(e);
  return e;
}

function tabsBar(parent, items, activeId, onPick) {
  const bar = el("div", undefined, "tabs");
  for (const [id, label] of items) {
    const b = button(label, () => onPick(id), id === activeId ? "tab active" : "tab");
    bar.append(b);
  }
  parent.append(bar);
  return bar;
}

function table(parent, rows, keys, click) {
  const wrap = el("div", undefined, "scroll");
  const t = el("table");
  const head = el("thead");
  const tr = el("tr");
  for (const k of keys) {
    const h = el("th", k);
    if (click) h.onclick = () => click(k);
    tr.append(h);
  }
  head.append(tr);
  t.append(head);
  const body = el("tbody");
  for (const r of rows) {
    const rtr = el("tr");
    for (const k of keys) {
      const v = r[k] ?? "";
      const td = el("td", typeof v === "object" ? JSON.stringify(v) : String(v));
      td.title = td.textContent;
      rtr.append(td);
    }
    body.append(rtr);
  }
  t.append(body);
  wrap.append(t);
  parent.append(wrap);
}

function editGrid(parent, headers, rows, defaults = {}) {
  const controls = toolbar(parent);
  const wrap = el("div", undefined, "scroll");
  const t = el("table");
  const head = el("thead");
  const hr = el("tr");
  const body = el("tbody");
  for (const k of headers) hr.append(el("th", k));
  hr.append(el("th", "Action"));
  head.append(hr);
  t.append(head, body);
  wrap.append(t);
  parent.append(wrap);
  function draw() {
    body.replaceChildren();
    rows.forEach((r, i) => {
      const tr = el("tr");
      for (const k of headers) {
        const td = el("td");
        let inp;
        if (k === "Enabled?") {
          inp = el("input");
          inp.type = "checkbox";
          inp.checked = r[k] === true || String(r[k]).toUpperCase() === "TRUE";
          inp.onchange = () => { r[k] = inp.checked; };
        } else if (k === "Match Behavior" || k === "Match Type") {
          const opts = k === "Match Behavior" ? ["ALL UNIQUE", "FIRST"] : ["CONTAINS", "ALL TERMS", "EXACT", "WILDCARD"];
          inp = select(opts.map(v => [v, v]), r[k] || opts[0], v => { r[k] = v; });
        } else {
          inp = el("input");
          inp.value = r[k] ?? "";
          inp.oninput = () => { r[k] = inp.value; };
        }
        td.append(inp);
        tr.append(td);
      }
      const td = el("td");
      td.append(button("Remove", () => { rows.splice(i, 1); draw(); }));
      tr.append(td);
      body.append(tr);
    });
  }
  controls.append(button("Add row", () => {
    rows.push(Object.fromEntries(headers.map(k => [k, defaults[k] ?? ""])));
    draw();
  }));
  draw();
  return controls;
}

function renderStepper(workflow) {
  const host = $("stepper");
  if (!host) return;
  host.replaceChildren();
  const stages = workflow?.stages || [
    { id: "Dashboard", label: "1. Setup", state: "active" },
    { id: "Files", label: "2. Files", state: "pending" },
    { id: "Classification", label: "3. Classification", state: "pending" },
    { id: "Review", label: "4. Review", state: "pending" },
    { id: "Results", label: "5. Results", state: "pending" },
  ];
  for (const st of stages) {
    const cls = "step " + (st.id === page ? "current" : st.status || st.state || "pending");
    const b = button(st.label, () => navigate(st.id), cls);
    if (st.accessible === false) b.disabled = true;
    if (st.reason) b.title = st.reason;
    host.append(b);
  }
}

function syncThemeUi(theme) {
  const isLight = theme === "light";
  document.documentElement.setAttribute("data-theme", isLight ? "light" : "dark");
  const btn = $("theme-toggle");
  if (btn) {
    btn.innerHTML = isLight
      ? '<svg class="ico" width="14" height="14" viewBox="0 0 24 24" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg> Dark'
      : '<svg class="ico" width="14" height="14" viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41"/></svg> Light';
  }
}

async function status() {
  currentStatus = await api("/api/status");
  $("status").textContent = "Job: " + currentStatus.job.status + " · Approved events: " + currentStatus.events.toLocaleString();
  syncThemeUi(currentStatus.settings.theme);
  document.body.classList.toggle("dark", currentStatus.settings.theme === "dark");
  document.body.classList.toggle("compact", currentStatus.settings.density === "compact");
  return currentStatus;
}

async function navigate(p) {
  clearTimeout(timer);
  rowRequest++;
  await draftQueue;
  await flagQueue;
  dirty = false;
  page = p;
  if (p === "Results") {
    scope = "events";
    query = "";
    column = "";
    sort = "";
    offset = 0;
    columns = [];
    filters = {};
    group = "";
  }
  sequence++;
  $("title").textContent = p;
  document.querySelectorAll("nav button").forEach(b => b.classList.toggle("active", b.dataset.page === p));
  notice("");
  content.replaceChildren();
  await render();
}

function openHelpModal() {
  const existing = document.getElementById("support-modal");
  if (existing) existing.remove();
  const overlay = el("div", undefined, "modal-overlay");
  overlay.id = "support-modal";
  const box = el("div", undefined, "card modal-box");
  box.append(el("h3", "Help / Report Issue (Privacy-Redacted)"));
  box.append(el("p", "Generates a numbered SUPPORT_REPORTS package outside DATA and project root. Zero raw document rows, passwords, or auth tokens are included.", "muted"));
  const cat = select([
    ["extraction_issue", "Extraction / Missing Rows"],
    ["classification_issue", "Classification / Rules"],
    ["excel_export_issue", "Excel Export / Updater"],
    ["ui_issue", "Desktop UI / Layout"],
    ["recovery_issue", "Backup / Recovery"],
    ["general_support", "General Support"],
  ], "general_support", () => {});
  const titleInp = el("input");
  titleInp.placeholder = "Short issue title";
  const sumInp = el("textarea");
  sumInp.placeholder = "Describe what happened and what you expected";
  sumInp.rows = 4;
  const bar = toolbar(box);
  bar.append(
    button("Generate Support Report", async () => {
      const res = await api("/api/support/reports", {
        category: cat.value,
        title: titleInp.value,
        summary: sumInp.value,
        screen: page,
      });
      overlay.remove();
      notice("Support report created: " + res.report_id + " (" + res.folder + ")");
    }, "primary"),
    button("Cancel", () => overlay.remove())
  );
  box.append(el("label", "Category"), cat, el("label", "Title"), titleInp, el("label", "Details"), sumInp, bar);
  overlay.append(box);
  document.body.append(overlay);
}

async function renderDashboard(s, seq) {
  const metrics = s.job.status === "running" ? null : await api("/api/dashboard");
  if (seq !== sequence) return;
  renderStepper(metrics?.workflow);

  const mode = metrics?.workflow?.workflow_mode || s.settings.workflow_mode || "update";
  const modeCard = card("Start workflow — choose mode");
  const modeRow = el("div", undefined, "mode-row");
  const newBtn = button("New Search (fresh source selection)", async () => {
    await api("/api/workflow-mode", { mode: "new" });
    await render();
  }, mode === "new" ? "primary" : "");
  const updBtn = button("Update Existing Index (incremental from approved snapshot)", async () => {
    await api("/api/workflow-mode", { mode: "update" });
    await render();
  }, mode === "update" ? "primary" : "");
  modeRow.append(newBtn, updBtn);
  modeCard.append(modeRow, el("p", mode === "new"
    ? "New Search mode active: prior approved metrics are dimmed until you scan and approve the new selection."
    : "Update Existing Index mode active: starts from your verified approved snapshot.", "muted"));

  const kpiWrap = el("div", undefined, "grid" + (mode === "new" ? " faded" : ""));
  content.append(kpiWrap);
  for (const [label, v] of [
    ["Approved documents", metrics?.documents?.toLocaleString() ?? "Processing"],
    ["Approved revisions", metrics?.revisions?.toLocaleString() ?? "Processing"],
    ["Approved events", s.events.toLocaleString()],
    ["Current job", s.job.status],
    ["Approved version", s.approved_run || "None"],
  ]) {
    const c = el("div", undefined, "card");
    c.append(el("div", label), el("div", v, "metric"));
    kpiWrap.append(c);
  }

  if (metrics?.groups) {
    const nonEmpty = Object.entries(metrics.groups).filter(([, rows]) => Array.isArray(rows) && rows.length > 0);
    if (nonEmpty.length) {
      const grpWrap = el("div", undefined, "split-two" + (mode === "new" ? " faded" : ""));
      content.append(grpWrap);
      for (const [field, rows] of nonEmpty) {
        const chart = card("Documents by " + field, grpWrap);
        for (const row of rows.slice(0, 8)) {
          const line = el("div", undefined, "bar-row");
          line.onclick = () => { studioFieldId = field; studioView = "docs"; studioFilterVal = row.value; navigate("Classification"); };
          const pct = Math.round((row.count / Math.max(1, metrics.documents)) * 100);
          const track = el("div", undefined, "bar-track");
          const fill = el("div", undefined, "bar-fill");
          fill.style.width = pct + "%";
          track.append(fill);
          line.append(el("span", row.value, "bar-lbl"), track, el("span", row.count.toLocaleString() + " docs", "bar-cnt"));
          chart.append(line);
        }
      }
    }
  }

  // Multi-source folders grid (R06)
  const roots = metrics?.source_roots || [];
  const srcCard = card("Source folders (read-only DATA)");
  srcCard.append(el("p", "Add one or more read-only project folders. Removing a folder here never deletes files on disk or approved index records.", "muted"));
  const srcBar = toolbar(srcCard);
  srcBar.append(
    button("Add source folder", async () => {
      await api("/api/source-roots", { action: "add" });
      await render();
    }, "primary"),
    button("Undo folder change", async () => {
      await api("/api/source-roots", { action: "undo" });
      await render();
    }),
    button("Discover Files →", () => navigate("Files"), "primary")
  );
  if (roots.length && window.NmdcGrid) {
    const gridHost = el("div");
    srcCard.append(gridHost);
    const grid = window.NmdcGrid.create(gridHost, {
      label: "Source folders",
      rows: roots,
      rowId: r => r.id,
      columns: [
        {
          key: "path",
          label: "Location",
          render: r => {
            const box = el("div", undefined, "name-cell");
            const txt = el("div", undefined, "name-text");
            txt.append(el("strong", r.path || ""));
            box.append(makeIconBadge("folder"), txt);
            return box;
          },
        },
        { key: "status", label: "Status", render: r => el("span", String(r.status || ""), "badge " + (String(r.status).toUpperCase() === "AVAILABLE" ? "ok" : "warn")) },
        { key: "enabled", label: "Enabled", render: r => el("span", r.enabled ? "Included" : "Excluded", "badge " + (r.enabled ? "blue" : "")) },
      ],
      onDeleteKey: async ids => {
        if (!ids.length) return;
        await api("/api/source-roots", { action: "remove", ids });
        await render();
      },
    });
    const actBar = toolbar(srcCard);
    actBar.append(
      button("Toggle selected enabled", async () => {
        const ids = [...grid.getChecked()];
        if (!ids.length) throw Error("Check at least one folder first.");
        const first = roots.find(r => r.id === ids[0]);
        await api("/api/source-roots", { action: "toggle", ids, enabled: first ? !first.enabled : true });
        await render();
      }),
      button("Remove selected", async () => {
        const ids = [...grid.getChecked()];
        if (!ids.length) throw Error("Check at least one folder first.");
        await api("/api/source-roots", { action: "remove", ids });
        await render();
      })
    );
  } else {
    srcCard.append(el("p", s.settings.data_dir || "No source folders selected yet."));
  }

  // Project portfolio (R05)
  const portfolio = metrics?.portfolio?.projects || [];
  const portCard = card("Project Portfolio (" + portfolio.length + " projects)");
  if (!portfolio.length) {
    portCard.append(el("p", "No approved project records yet.", "muted"));
  } else {
    const pSearch = el("input");
    pSearch.type = "search";
    pSearch.placeholder = "Filter projects…";
    const pHost = el("div");
    portCard.append(pSearch, pHost);
    const drawPort = () => {
      pHost.replaceChildren();
      const q = pSearch.value.trim().toLowerCase();
      const filtered = q ? portfolio.filter(r => String(r.project_no || "").toLowerCase().includes(q)) : portfolio;
      const flat = filtered.map(r => ({
        Project: r.project_no,
        Documents: r.documents,
        Revisions: r.revisions,
        Events: r.events,
        "Main Groups": Object.entries(r.groups || {}).map(([k, v]) => k + ": " + v).join(" · "),
      }));
      table(pHost, flat, ["Project", "Documents", "Revisions", "Events", "Main Groups"]);
    };
    pSearch.oninput = drawPort;
    drawPort();
  }
}

async function renderFiles(s, seq) {
  renderStepper();
  const c = card("Discovery & extraction");
  const bar = toolbar(c);
  const scanBtn = button("Incremental scan", async () => { await api("/api/scan", { full: false }); await render(); }, "primary");
  const fullBtn = button("Full rescan", async () => { await api("/api/scan", { full: true }); await render(); });
  for (const x of [scanBtn, fullBtn]) x.disabled = s.job.status === "running";
  bar.append(
    button("Refresh discovery", () => render()),
    scanBtn,
    fullBtn,
    button("Continue to Classification →", () => navigate("Classification"))
  );

  const j = card("Processing job");
  j.append(el("p", "Status: " + s.job.status + (s.job.phase ? " · " + s.job.phase : "")));
  if (s.job.message) j.append(el("p", s.job.message, "muted"));
  if (s.job.status === "running") {
    const meter = el("progress");
    meter.max = s.job.total || 1;
    meter.value = s.job.current || 0;
    j.append(meter, button("Cancel scan", async () => {
      await api("/api/cancel", {});
      notice("Cancellation requested; stopping at next safe boundary.");
    }));
    return;
  }

  // Read-only discovery preview
  let disc = { files: [], discovered: 0, ready: 0, excluded: 0, unreadable: 0 };
  try { disc = await api("/api/discover"); } catch (_) {}
  if (seq !== sequence) return;
  const dCard = card("Discovered workbooks (" + (disc.discovered ?? disc.files?.length ?? 0) + ")");
  dCard.append(el("p",
    "Discovered: " + (disc.discovered || 0) +
    " · Ready: " + (disc.ready || 0) +
    " · Superseded/Excluded: " + (disc.excluded || 0) +
    " · Encrypted/Unreadable: " + (disc.unreadable || 0), "muted"));
  if (disc.files?.length && window.NmdcGrid) {
    const host = el("div");
    dCard.append(host);
    const openFileDrawer = r => {
      const kv = el("div", undefined, "kv");
      for (const [k, v] of [
        ["Workbook", r.relative_path || ""],
        ["Source Root", r.source_root || ""],
        ["Status", r.status || ""],
        ["Modified Date", r.modified || "—"],
        ["Notes", r.reason || "Verified read-only source register."],
      ]) {
        kv.append(el("div", k, "k"), el("div", String(v)));
      }
      openDrawer(r.relative_path || "Workbook Details", [kv], [button("Done", closeDrawer, "primary")]);
    };
    window.NmdcGrid.create(host, {
      label: "Discovered workbooks",
      rows: disc.files,
      rowId: r => r.relative_path,
      searchPlaceholder: "Search registers…",
      facetFilters: [
        { key: "status", label: "Status" },
        { key: "source_root", label: "Source Root" },
      ],
      columns: [
        {
          key: "relative_path",
          label: "Workbook",
          render: r => {
            const st = String(r.status || "").toLowerCase();
            const kind = st.includes("unreadable") || st.includes("encrypt") ? "unreadable" : st.includes("exclud") || st.includes("supersed") ? "excluded" : "ready";
            const box = el("div", undefined, "name-cell");
            const txt = el("div", undefined, "name-text");
            txt.append(el("strong", r.relative_path || ""));
            if (r.reason) txt.append(el("span", r.reason, "sub-cell"));
            box.append(makeIconBadge(kind), txt);
            return box;
          },
        },
        { key: "source_root", label: "Source Root" },
        {
          key: "status",
          label: "Discovery Status",
          render: r => {
            const st = String(r.status || "");
            const low = st.toLowerCase();
            const cls = low.includes("unreadable") || low.includes("encrypt") ? "err" : low.includes("exclud") || low.includes("supersed") ? "warn" : "ok";
            return el("span", st, "badge " + cls);
          },
        },
        { key: "modified", label: "Modified Date" },
        {
          key: "reason",
          label: "Details",
          render: r => {
            const b = button("Inspect →", () => openFileDrawer(r), "ghost sm");
            b.addEventListener("click", ev => ev.stopPropagation());
            return b;
          },
        },
      ],
    });
  } else {
    dCard.append(el("p", "Add a source folder on Dashboard to discover Excel workbooks.", "muted"));
  }

  // Coverage verification summary
  let cov = null;
  try { cov = await api("/api/coverage"); } catch (_) {}
  if (seq !== sequence) return;
  if (cov?.workbooks?.length) {
    const covCard = card("Extraction coverage verification (" + cov.total + " workbooks · " + (cov.issues || 0) + " flags)");
    const counts = { VERIFIED: 0, PARTIAL: 0, UNKNOWN: 0, UNREADABLE: 0 };
    for (const w of cov.workbooks) counts[w.coverage_status] = (counts[w.coverage_status] || 0) + 1;
    covCard.append(el("p",
      "Verified: " + counts.VERIFIED +
      " · Partial: " + counts.PARTIAL +
      " · Unknown: " + counts.UNKNOWN +
      " · Unreadable: " + counts.UNREADABLE, "muted"));
    table(covCard, cov.workbooks.map(w => ({
      Workbook: w.source_file,
      Status: w.coverage_status,
      Sheets: Array.isArray(w.worksheets) ? w.worksheets.length : 0,
      "Extracted Rows": w.extracted_rows ?? 0,
      Flags: (w.flags || []).length,
    })), ["Workbook", "Status", "Sheets", "Extracted Rows", "Flags"]);
  }

  // Existing permanent scope inventory controls
  const inventory = await api("/api/sources");
  if (seq !== sequence) return;
  const invCard = card("Source inventory — permanent scope");
  invCard.append(el("p", "Scope exclusions are separate from proposal acceptance. A new scan is required after changing scope.", "muted"));
  for (const f of inventory) {
    const line = toolbar(invCard);
    line.append(
      el("span", f.relative_path + " · " + f.selection_status + (f.owner_excluded ? " · Owner excluded" : "")),
      button(f.owner_excluded ? "Include in scope" : "Exclude from scope", async () => {
        if (!confirm("Change permanent source scope? A new scan will be required.")) return;
        const note = prompt("Reason / owner note", "") || "";
        await api("/api/source-choice", { source: f.relative_path, include: f.owner_excluded, note });
        await render();
      })
    );
  }
}

async function renderClassification(s, seq) {
  renderStepper();
  tabsBar(content, [
    ["studio", "Classification Studio"],
    ["rules", "Rules & Mappings"],
    ["custom", "Custom Fields & Keywords"],
    ["history", "Config Version History"],
  ], classTab, id => { classTab = id; render(); });

  if (classTab === "studio") {
    const data = await api("/api/classification/studio");
    if (seq !== sequence) return;
    const st = data.studio || { fields: [], lists: [] };
    const evalMap = new Map((data.evaluations || []).map(e => [e.field_id || e.name, e]));

    const builtinFields = [
      { id: "Source Family", name: "Source Family", col: "Source Family", method: "Built-in Taxonomy", requirement: "required", builtin: true },
      { id: "Discipline", name: "Discipline", col: "Discipline", method: "Built-in Rules", requirement: "required", builtin: true },
      { id: "Category", name: "Category", col: "Category", method: "Built-in Rules", requirement: "required", builtin: true },
      { id: "Subcategory", name: "Subcategory", col: "Subcategory", method: "Built-in Rules", requirement: "optional", builtin: true },
    ];
    const dynamicFields = (st.fields || []).map(f => ({
      id: f.id,
      name: f.name || f.id,
      col: f.heading || f.name || f.id,
      method: f.method || "conditional_rules",
      requirement: f.requirement || "optional",
      builtin: false,
      raw: f,
    }));
    const allFields = [...builtinFields, ...dynamicFields];
    const activeField = allFields.find(f => f.id === studioFieldId || f.name === studioFieldId) || allFields[1] || allFields[0];
    studioFieldId = activeField.id;

    // 2-Column REV04.5 Studio Layout
    const layout = el("div", undefined, "studio-layout");
    content.append(layout);

    // Left Fields Rail
    const rail = card("Fields (" + allFields.length + ")", layout);
    const railTop = toolbar(rail);
    railTop.append(
      button("+ Add Classification (6-stage wizard)", () => {
        wizardState = {
          step: 1,
          field: {
            id: "fld-" + Date.now().toString(36),
            name: "",
            heading: "",
            method: "conditional_rules",
            source_fields: ["Document Title"],
            requirement: "optional",
            enabled: true,
            blank_representation: "",
            rules: [{
              enabled: true,
              priority: 10,
              logic: "ALL",
              assigned_value: "",
              conditions: [{ field: "Document Title", operator: "CONTAINS_ANY", terms: [] }],
              exclusions: [],
            }],
          },
        };
        render();
      }, "primary sm")
    );

    const fList = el("div", undefined, "field-list");
    for (const f of allFields) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "field-item" + (f.id === activeField.id ? " active" : "");
      const meta = el("div", undefined, "f-meta");
      meta.append(el("strong", f.name), el("span", f.method));
      const ev = evalMap.get(f.id) || evalMap.get(f.name);
      const badgeText = f.builtin ? "Core" : (ev ? `${ev.found ?? 0}/${ev.applicable ?? 0}` : "Custom");
      const badgeCls = f.builtin ? "badge blue" : (ev && ev.missing_required > 0 ? "badge warn" : "badge ok");
      btn.append(meta, el("span", badgeText, badgeCls));
      btn.onclick = () => {
        studioFieldId = f.id;
        studioFilterVal = "";
        studioPage = 0;
        render();
      };
      fList.append(btn);
    }
    rail.append(fList);

    const railFoot = toolbar(rail);
    railFoot.style.marginTop = "12px";
    railFoot.style.paddingTop = "10px";
    railFoot.style.borderTop = "1px solid var(--border)";
    railFoot.append(
      button("Search Lists (" + (st.lists?.length || 0) + ")", () => {
        const overlay = el("div", undefined, "modal-overlay");
        overlay.onclick = ev => { if (ev.target === overlay) overlay.remove(); };
        const box = el("div", undefined, "card modal-box");
        box.append(el("h3", "Reusable Search Lists (e.g., Vessels)"));
        box.append(el("p", "Match official names & aliases into one clean semicolon-separated cell (no duplicate document rows).", "muted"));
        if (st.lists?.length) {
          table(box, st.lists.map(l => ({ Name: l.name || l.id, Entries: (l.entries || []).length })), ["Name", "Entries"]);
        } else {
          box.append(el("p", "No search lists imported yet. Paste CSV lines (Official Name, Alias1; Alias2) below to import.", "muted"));
        }
        const nameInp = el("input");
        nameInp.placeholder = "List name (e.g., NMDC Fleet Vessels)";
        const csvInp = el("textarea");
        csvInp.rows = 4;
        csvInp.placeholder = "DLB-1000, DLB1000; Derrick Lay Barge 1000\nSEP-750, SEP750; Jack-Up 750";
        const mBar = toolbar(box);
        mBar.append(
          button("Import & Save List", async () => {
            const imported = await api("/api/classification/lists/import", { name: nameInp.value || "Imported List", text: csvInp.value });
            st.lists = [...(st.lists || []).filter(x => x.id !== imported.list.id), imported.list];
            await api("/api/classification/studio", st);
            overlay.remove();
            notice("Search list '" + imported.list.name + "' saved (" + (imported.list.entries?.length || 0) + " entries).");
            await render();
          }, "primary"),
          button("Close", () => overlay.remove())
        );
        box.append(nameInp, csvInp, mBar);
        overlay.append(box);
        document.body.append(overlay);
      }, "sm"),
      button("Save Studio Configuration", async () => {
        await api("/api/classification/studio", st);
        notice("Classification Studio configuration saved.");
        await render();
      }, "sm")
    );

    // Right Studio Workspace
    const rightCol = el("div");
    layout.append(rightCol);

    if (wizardState) {
      const w = card("Classification Wizard — Step " + wizardState.step + " of 6", rightCol);
      const f = wizardState.field;
      const stages = ["1. Define", "2. Detection", "3. Configure", "4. Requirements", "5. Preview & Review", "6. Excel Output"];
      tabsBar(w, stages.map((lbl, idx) => [String(idx + 1), lbl]), String(wizardState.step), v => { wizardState.step = Number(v); render(); });
      if (wizardState.step === 1) {
        const nameInp = el("input"); nameInp.placeholder = "Classification name"; nameInp.value = f.name || ""; nameInp.oninput = () => { f.name = nameInp.value; };
        w.append(el("label", "Name"), nameInp);
      } else if (wizardState.step === 2) {
        w.append(el("label", "Detection method"), select([
          ["search_list", "Search List"],
          ["conditional_rules", "Conditional Rules (REV24)"],
          ["pattern", "Pattern Extraction"],
          ["direct", "Direct Field Copy"],
          ["derived", "Derived / Formula"],
          ["manual", "Manual Entry"],
          ["combined", "Combined"],
        ], f.method || "conditional_rules", v => { f.method = v; }));
      } else if (wizardState.step === 3) {
        const r0 = (f.rules && f.rules[0]) || { enabled: true, priority: 10, logic: "ALL", assigned_value: "", conditions: [{ field: "Document Title", operator: "CONTAINS_ANY", terms: [] }], exclusions: [] };
        const c0 = (r0.conditions && r0.conditions[0]) || { field: "Document Title", operator: "CONTAINS_ANY", terms: [] };
        r0.conditions = [c0];
        f.rules = [r0];
        const opSel = select([
          ["CONTAINS_ANY", "CONTAINS_ANY"], ["CONTAINS_ALL", "CONTAINS_ALL"], ["CONTAINS_NONE", "CONTAINS_NONE"],
          ["EQUALS_ANY", "EQUALS_ANY"], ["STARTS_WITH_ANY", "STARTS_WITH_ANY"], ["ENDS_WITH_ANY", "ENDS_WITH_ANY"],
        ], c0.operator || "CONTAINS_ANY", v => { c0.operator = v; });
        const termsInp = el("input"); termsInp.placeholder = "Keywords (comma separated)"; termsInp.value = (c0.terms || []).join(", ");
        termsInp.oninput = () => { c0.terms = termsInp.value.split(",").map(x => x.trim()).filter(Boolean); };
        const resInp = el("input"); resInp.placeholder = "Assigned value"; resInp.value = r0.assigned_value || ""; resInp.oninput = () => { r0.assigned_value = resInp.value; };
        w.append(el("label", "Operator"), opSel, el("label", "Keywords"), termsInp, el("label", "Assigned value"), resInp);
      } else if (wizardState.step === 4) {
        w.append(el("label", "Completeness policy"), select([
          ["optional", "Optional"], ["conditional", "Conditional"], ["required", "Required (blocks approval if missing)"],
        ], f.requirement || "optional", v => { f.requirement = v; }));
      } else if (wizardState.step === 5) {
        const prevBox = el("div");
        w.append(button("Run Live Preview on Approved Documents", async () => {
          const res = await api("/api/classification/preview", { field: f });
          prevBox.replaceChildren(el("p", "Matched: " + (res.found ?? 0) + " / " + (res.applicable ?? 0) + " · Missing required: " + (res.missing_required ?? 0) + " · Conflicts: " + (res.conflicts ?? 0)));
        }, "primary"), prevBox);
      } else if (wizardState.step === 6) {
        const hInp = el("input"); hInp.placeholder = "Excel column heading"; hInp.value = f.heading || f.name || ""; hInp.oninput = () => { f.heading = hInp.value; };
        w.append(el("label", "Excel Output Heading"), hInp);
      }
      const wBar = toolbar(w);
      if (wizardState.step > 1) wBar.append(button("← Back", () => { wizardState.step--; render(); }));
      if (wizardState.step < 6) wBar.append(button("Next →", () => { wizardState.step++; render(); }, "primary"));
      else wBar.append(button("Finish & Save Classification", async () => {
        st.fields = [...(st.fields || []).filter(x => x.id !== f.id), f];
        await api("/api/classification/studio", st);
        studioFieldId = f.id;
        wizardState = null;
        notice("Classification saved.");
        await render();
      }, "primary"));
      wBar.append(button("Cancel Wizard", () => { wizardState = null; render(); }));
    }

    const workCard = card("", rightCol);
    const headRow = toolbar(workCard);
    headRow.style.justifyContent = "space-between";
    headRow.style.marginTop = "0";
    const headLeft = el("div");
    const h3 = el("h3", activeField.name);
    h3.style.margin = "0";
    const badges = el("div", undefined, "toolbar");
    badges.style.margin = "4px 0 0";
    badges.append(
      el("span", activeField.method, "badge"),
      el("span", activeField.requirement || "optional", "badge blue")
    );
    headLeft.append(h3, badges);
    const headRight = el("div", undefined, "toolbar");
    headRight.style.margin = "0";
    headRight.append(
      button("Edit Rules", () => {
        if (activeField.builtin) {
          classTab = "rules";
          render();
        } else {
          wizardState = { step: 3, field: JSON.parse(JSON.stringify(activeField.raw)) };
          render();
        }
      }, "sm")
    );
    headRow.append(headLeft, headRight);

    // 4 Live Segmented Views matching REV04.5 Mockup
    tabsBar(workCard, [
      ["map", "Visual Distribution Map"],
      ["fix", "Fix Missing / Unclassified"],
      ["docs", "All Documents"],
      ["excel", "Excel Preview"],
    ], studioView, id => { studioView = id; studioPage = 0; render(); });

    const bodyHost = el("div");
    workCard.append(bodyHost);

    // Load real live documents & grouping from the approved snapshot
    const qFilters = {};
    if (studioView === "docs" && studioFilterVal) {
      qFilters[activeField.col] = [studioFilterVal];
    } else if (studioView === "fix") {
      qFilters[activeField.col] = ["", "UNCLASSIFIED"];
    }
    const params = new URLSearchParams({
      scope: "documents",
      q: studioSearch,
      page: String(studioPage),
      filters: JSON.stringify(qFilters),
      group: studioView === "map" ? activeField.col : "",
    });
    let idx = { count: 0, rows: [], fields: [], groups: [] };
    try { idx = await api("/api/index?" + params); } catch (_) {}
    if (seq !== sequence) return;

    if (studioView === "map") {
      const groups = idx.groups || [];
      const total = Math.max(1, idx.count || 0);
      bodyHost.append(el("p", `Live distribution across ${idx.count.toLocaleString()} approved documents — click any bar to inspect those documents:`, "muted"));
      if (!groups.length) {
        bodyHost.append(el("p", "No approved documents indexed yet. Complete a scan and approval to populate live distributions.", "muted"));
      } else {
        for (const g of groups.slice(0, 25)) {
          const valLabel = g.value || "(Blank)";
          const rowEl = el("div", undefined, "bar-row" + (studioFilterVal === g.value ? " selected" : ""));
          rowEl.onclick = () => {
            studioFilterVal = g.value;
            studioView = "docs";
            studioPage = 0;
            render();
          };
          const pct = Math.max(2, Math.round((g.count / total) * 100));
          const track = el("div", undefined, "bar-track");
          const fill = el("div", undefined, "bar-fill");
          fill.style.width = pct + "%";
          track.append(fill);
          rowEl.append(
            el("span", valLabel, "bar-lbl"),
            track,
            el("span", `${g.count.toLocaleString()} (${pct}%)`, "bar-cnt")
          );
          bodyHost.append(rowEl);
        }
      }
    } else if (studioView === "docs" || studioView === "fix") {
      const fBar = el("div", undefined, "filter-bar");
      const sInp = el("input");
      sInp.type = "search";
      sInp.placeholder = "Search documents…";
      sInp.value = studioSearch;
      sInp.oninput = () => {
        clearTimeout(timer);
        timer = setTimeout(() => { studioSearch = sInp.value.trim(); studioPage = 0; render(); }, 180);
      };
      const pager = el("div", undefined, "nmdc-grid-bulk");
      pager.append(
        el("span", `${idx.count.toLocaleString()} matching documents`, "nmdc-grid-count"),
        button("Previous", () => { studioPage = Math.max(0, studioPage - 1); render(); }, "sm"),
        button("Next", () => { if ((studioPage + 1) * 100 < idx.count) { studioPage++; render(); } }, "sm")
      );
      fBar.append(sInp, pager);
      bodyHost.append(fBar);

      if (studioView === "docs" && studioFilterVal) {
        const cBar = el("div", undefined, "chip-bar");
        const pill = el("span", `${activeField.name}: ${studioFilterVal} `, "filter-chip");
        const x = button("✕", () => { studioFilterVal = ""; studioPage = 0; render(); });
        pill.append(x);
        cBar.append(pill);
        bodyHost.append(cBar);
      }

      if (!idx.rows?.length) {
        bodyHost.append(el("p", studioView === "fix"
          ? `All approved documents have a valid ${activeField.name} value (0 missing / unclassified).`
          : "No matching documents found.", "muted"));
      } else {
        const cols = ["Project No.", "Document No.", "Document Title", activeField.col, "Latest Revision", "Source File"]
          .filter((v, i, a) => a.indexOf(v) === i);
        table(bodyHost, idx.rows, cols);
      }
    } else {
      // Excel Preview
      bodyHost.append(el("p", `Live preview of how your organized columns appear on the Excel INDEX sheet (${idx.count.toLocaleString()} total documents):`, "muted"));
      const previewCols = ["Project No.", "Document No.", "Document Title", "Source Family", "Discipline", "Category", "Subcategory", ...dynamicFields.map(d => d.col)]
        .filter((v, i, a) => a.indexOf(v) === i);
      if (idx.rows?.length) table(bodyHost, idx.rows.slice(0, 25), previewCols);
      else bodyHost.append(el("p", "No approved documents available for preview yet.", "muted"));
    }
    return;
  }

  if (classTab === "rules") {
    const data = await api("/api/rules");
    if (seq !== sequence) return;
    const c = card("Classification rules");
    c.append(el("p", "Edits affect the next scan; approved records remain unchanged."));
    const controls = toolbar(c);
    const wrap = el("div", undefined, "scroll");
    const t = el("table");
    const thead = el("thead");
    const head = el("tr");
    const tbody = el("tbody");
    for (const k of data.columns) head.append(el("th", k));
    head.append(el("th", "Action"));
    thead.append(head);
    t.append(thead, tbody);
    function draw() {
      tbody.replaceChildren();
      data.rows.forEach((r, i) => {
        const tr = el("tr");
        for (const k of data.columns) {
          const td = el("td");
          const inp = el("input");
          inp.value = r[k] ?? "";
          inp.oninput = () => { r[k] = inp.value; };
          td.append(inp);
          tr.append(td);
        }
        const td = el("td");
        td.append(button("Remove", () => { data.rows.splice(i, 1); draw(); }));
        tr.append(td);
        tbody.append(tr);
      });
    }
    draw();
    controls.append(
      button("Add rule", () => { data.rows.push(Object.fromEntries(data.columns.map(k => [k, ""]))); draw(); }),
      button("Save rules", async () => {
        if (!confirm("Save classification rules? New scan required.")) return;
        await api("/api/rules", data);
        notice("Rules saved. Run a new scan.");
      }, "primary")
    );
    wrap.append(t);
    c.append(wrap);

    const projects = await api("/api/project-mappings");
    if (seq !== sequence) return;
    const pm = card("Project identity overrides");
    pm.append(el("p", "Use exact source paths and approved project numbers. Save requires a new scan."));
    const pbar = editGrid(pm, projects.columns, projects.rows);
    pbar.append(button("Save project mappings", async () => {
      await api("/api/project-mappings", projects);
      notice("Project mappings saved; rescan required.");
    }, "primary"));
    return;
  }

  if (classTab === "custom") {
    const custom = await api("/api/custom-fields");
    if (seq !== sequence) return;
    const cf = card("Custom Fields & Keywords — derived Document view");
    cf.append(el("p", "Define derived fields and keyword/results. Core extracted records are never edited. Search In accepts semicolon-separated Document columns or ALL TEXT."));
    editGrid(cf, ["Enabled?", "Field Name", "Search In", "Match Behavior", "Separator", "Notes"], custom.fields, { "Enabled?": true, "Search In": "Document Title", "Match Behavior": "ALL UNIQUE", Separator: " | " });
    const km = card("Keyword mappings");
    const mbar = editGrid(km, ["Enabled?", "Field Name", "Keyword / Pattern", "Result", "Match Type", "Priority", "Notes"], custom.mappings, { "Enabled?": true, "Match Type": "CONTAINS", Priority: "10" });
    mbar.append(button("Save and apply custom fields", async () => {
      await api("/api/custom-fields", custom);
      notice("Derived fields saved. Open Results → Browse Consolidated Index (Documents) to see the results.");
    }, "primary"));
    return;
  }

  const versions = await api("/api/config-history");
  if (seq !== sequence) return;
  const recovery = card("Configuration version history");
  if (!versions.length) recovery.append(el("p", "No previous configuration versions yet."));
  for (const v of versions) {
    const line = toolbar(recovery);
    line.append(
      el("span", v.kind + " · " + new Date(v.modified * 1000).toLocaleString()),
      button("Restore this configuration", async () => {
        if (!confirm("Restore this previous configuration version? Current configuration will be retained in history.")) return;
        await api("/api/config-restore", { id: v.id, confirm: true });
        await render();
        notice("Configuration restored. Rescan if required.");
      })
    );
  }
}

async function renderReview(s, seq) {
  renderStepper();
  const r = await api("/api/review");
  if (seq !== sequence) return;
  currentReview = r;
  dirty = !!r.draft_dirty;
  flagDirty = !!r.flag_dirty;
  lastDraftError = "";
  lastFlagError = "";
  draftQueue = Promise.resolve();
  flagQueue = Promise.resolve();

  if (!r.run) {
    card("No pending proposal").append(el("p", "Scan source workbooks first."));
    return;
  }

  // Impact & exception summary banner (T04)
  if (r.impact) {
    const imp = card("Proposal impact summary — " + r.run);
    const eligibleCount = r.files.filter(f => f["Eligible For Bulk Accept"]).length;
    imp.append(el("p",
      "Files: " + r.files.length +
      " · Accepted: " + (r.impact.accepted_files ?? 0) +
      " · Deferred: " + (r.impact.deferred_files ?? 0) +
      " · Eligible for bulk accept: " + eligibleCount +
      " · Blocking files: " + (r.impact.blocking_files ?? 0) +
      " · Removals: " + (r.impact.removed_files ?? 0) +
      " · Open flags: " + r.flags.length, "muted"));
  }

  tabsBar(content, [
    ["decisions", "File Decisions (" + r.files.length + ")"],
    ["issues", "Extraction Issues & Flags (" + r.flags.length + ")"],
  ], reviewTab, id => { reviewTab = id; render(); });

  const c = card("Affected files — " + r.run);
  const bar = toolbar(c);
  const approve = button("Approve saved choices", async () => {
    await flagQueue;
    if (dirty || flagDirty) throw Error("Save changes before approving.");
    if (!confirm("Approve the saved file choices?")) return;
    await api("/api/approve", { run: r.run, draft_version: r.draft_version, flag_version: r.flag_version });
    await render();
  }, "primary");
  approve.disabled = !r.saved || flagDirty;

  const save = button("Save file choices", async () => {
    await draftQueue;
    await api("/api/save-choices", { run: r.run, files: r.files, draft_version: r.draft_version });
    dirty = false;
    lastDraftError = "";
    await render();
  }, "primary");

  function persistDraft() {
    dirty = true;
    approve.disabled = true;
    const filesCopy = JSON.parse(JSON.stringify(r.files));
    draftQueue = draftQueue.catch(() => {}).then(async () => {
      try {
        const d = await api("/api/draft", { run: r.run, files: filesCopy, draft_version: r.draft_version });
        r.draft_version = d.draft_version;
        lastDraftError = "";
        notice("Draft retained. Save file choices before approval.");
      } catch (e) {
        lastDraftError = e.message || "Draft save failed";
        notice(lastDraftError);
        throw e;
      }
    });
    draftQueue.catch(() => {});
  }

  bar.append(
    button("Accept all eligible", async () => {
      for (const f of r.files) {
        if (f["Eligible For Bulk Accept"]) f["Accept Update?"] = true;
      }
      persistDraft();
      await draftQueue;
      await render();
    }),
    save,
    approve,
    button("Discard unsaved draft", async () => {
      await draftQueue;
      if (!confirm("Discard unsaved choices? The historical draft will remain available.")) return;
      await api("/api/discard-draft", { run: r.run, draft_version: r.draft_version, flag_version: r.flag_version, confirm: true });
      dirty = false;
      lastDraftError = "";
      await render();
    }),
    ...["HOLD", "REJECT"].map(decision => button(decision === "HOLD" ? "Hold proposal" : "Reject proposal", async () => {
      await draftQueue;
      if (!confirm(decision + " this proposal? Approved records will not change.")) return;
      await api("/api/proposal-decision", { run: r.run, draft_version: r.draft_version, flag_version: r.flag_version, decision, note: prompt("Owner note", "") || "" });
      await render();
    }))
  );

  if (reviewTab === "decisions") {
    for (const f of r.files) {
      const row = el("div", undefined, "card");
      const cb = el("input");
      cb.type = "checkbox";
      cb.checked = f["Accept Update?"];
      cb.onchange = () => { f["Accept Update?"] = cb.checked; persistDraft(); };
      const label = el("label", " Accept update — " + f["Source File"] + (f["Has Blocker"] ? " [BLOCKER]" : ""));
      label.prepend(cb);
      const note = el("input");
      note.placeholder = "Owner note";
      note.value = f["Owner Note"] || "";
      note.oninput = () => { f["Owner Note"] = note.value; persistDraft(); };
      row.append(label, el("p", f["Change Type"] + " · Added " + f.Added + " · Modified " + f.Modified + " · Removed " + f.Removed), note);
      if (f["Change Type"] === "REMOVED") {
        row.append(el("p", "Uncheck to retain the approved records. To accept removal, enter an explicit owner note confirming it is intentional.", "muted"));
      }
      const detail = el("details");
      const detailBody = el("div");
      let pg = 0;
      detail.append(el("summary", "Inspect record differences"), detailBody);
      async function drawDetails() {
        const data = await api("/api/review-details?" + new URLSearchParams({ run: r.run, source: f["Source File"], page: pg }));
        detailBody.replaceChildren(el("p", data.count + " changed records"));
        const nav = toolbar(detailBody);
        nav.append(
          button("Previous differences", () => { pg = Math.max(0, pg - 1); return drawDetails(); }),
          button("Next differences", () => { if ((pg + 1) * 50 < data.count) pg++; return drawDetails(); })
        );
        for (const change of data.rows) {
          const item = el("details");
          item.append(el("summary", change.type + " · " + change.identity));
          const records = [];
          for (const k of change.fields) records.push({ Field: k, Before: change.before?.[k] ?? "", After: change.after?.[k] ?? "" });
          table(item, records, ["Field", "Before", "After"]);
          const evidence = change.after || change.before || {};
          item.append(el("p", (evidence["Source File"] || "") + " · " + (evidence["Source Sheet"] || "") + " · Row " + (evidence["Source Row"] || "")));
          detailBody.append(item);
        }
      }
      detail.ontoggle = () => { if (detail.open) drawDetails().catch(e => notice(e.message)); };
      row.append(detail);
      c.append(row);
    }
  }

  // Review flags & Extraction Issues subview (always accessible in Review)
  const flags = card("Review flags — " + r.flags.length);
  const chosen = new Set();
  function editFlag(f) {
    flagDirty = true;
    approve.disabled = true;
    const change = { id: f["Flag ID"], decision: f["User Decision"] || "", comment: f["User Comment"] || "", status: f["Resolution Status"] || "OPEN" };
    flagQueue = flagQueue.catch(() => {}).then(async () => {
      try {
        const result = await api("/api/flag-draft", { run: r.run, flag_version: r.flag_version, changes: [change] });
        r.flag_version = result.flag_version;
        lastFlagError = "";
        notice("Flag draft retained. Save flag decisions before scan or approval.");
      } catch (e) {
        lastFlagError = e.message || "Flag draft save failed";
        notice(lastFlagError);
        throw e;
      }
    });
    flagQueue.catch(() => {});
  }

  for (const f of r.flags) {
    const line = el("div", undefined, "card");
    const cb = el("input");
    cb.type = "checkbox";
    cb.onchange = () => cb.checked ? chosen.add(f["Flag ID"]) : chosen.delete(f["Flag ID"]);
    const label = el("label", " " + f["Flag Level"] + " · " + f["Flag Code"]);
    label.prepend(cb);
    const comment = el("input");
    comment.placeholder = "Flag owner comment";
    comment.value = f["User Comment"] || "";
    comment.oninput = () => { f["User Comment"] = comment.value; editFlag(f); };
    line.append(
      label,
      el("p", f["Plain-English Problem"]),
      el("p", f["Source File"] + " · Worksheet: " + (f["Worksheet Name"] || "Not identified") + " · Row: " + (f["Source Row"] || "—") + " · Cell: " + (f["Source Cell"] || "—")),
      el("p", f["Recommended User Action"]),
      select([["", "No decision"], ...["ACKNOWLEDGED", "NO ACTION REQUIRED", "NEEDS SOURCE CORRECTION", "NEEDS PARSER/MAPPING FIX", "HOLD FOR REVIEW"].map(x => [x, x])], f["User Decision"] || "", v => { f["User Decision"] = v; editFlag(f); }),
      select(["OPEN", "ACKNOWLEDGED", "RESOLVED", "DEFERRED"].map(x => [x, x]), f["Resolution Status"] || "OPEN", v => { f["Resolution Status"] = v; editFlag(f); }),
      comment,
      button("Clear decision and comment", () => {
        f["User Decision"] = "";
        f["User Comment"] = "";
        f["Resolution Status"] = "OPEN";
        editFlag(f);
        comment.value = "";
        line.querySelectorAll("select").forEach((sel, i) => { sel.value = i ? "OPEN" : ""; });
      })
    );
    flags.append(line);
  }

  const note = el("input");
  note.placeholder = "Expected correction / owner comment";
  flags.append(
    button("Save flag decisions", async () => {
      await flagQueue;
      await api("/api/flag-save", { run: r.run, flag_version: r.flag_version, changes: [] });
      flagDirty = false;
      lastFlagError = "";
      await render();
    }, "primary"),
    note,
    button("Generate parser/mapping fix report", async () => {
      await flagQueue;
      if (flagDirty) throw Error("Save flag decisions first.");
      if (!chosen.size) throw Error("Select findings first.");
      const result = await api("/api/report", { run: r.run, flag_version: r.flag_version, ids: [...chosen], comment: note.value });
      await render();
      notice("Report created: " + result.fix_request_folder);
    }),
    button("Retry after fix (full rescan)", async () => {
      await flagQueue;
      if (dirty || flagDirty) throw Error("Save choices and flag decisions first.");
      await api("/api/scan", { full: true });
      await navigate("Files");
    })
  );

  // Manual extraction issue entry (R18)
  const manualCard = card("Report a manual extraction issue");
  const mSrc = el("input"); mSrc.placeholder = "Source workbook filename";
  const mSheet = el("input"); mSheet.placeholder = "Worksheet name";
  const mLoc = el("input"); mLoc.placeholder = "Row / cell location";
  const mExp = el("input"); mExp.placeholder = "Expected extraction result";
  const mAct = el("input"); mAct.placeholder = "Actual observed result";
  manualCard.append(mSrc, mSheet, mLoc, mExp, mAct, button("Add manual extraction issue", async () => {
    await api("/api/review/manual-issue", {
      run: r.run, source_file: mSrc.value, worksheet: mSheet.value, location: mLoc.value, expected: mExp.value, actual: mAct.value,
    });
    notice("Manual extraction issue added to review flags.");
    await render();
  }));
}

async function renderResults(s, seq) {
  renderStepper();
  tabsBar(content, [
    ["generate", "Generate Multi-Sheet Excel & Exports"],
    ["update", "Update Existing Workbook"],
    ["browse", "Browse Consolidated Index"],
  ], resultsTab, id => { resultsTab = id; render(); });

  if (resultsTab === "generate") {
    const msCard = card("Standard Multi-Sheet Excel (INDEX + REVISION HISTORY + TRANSACTION HISTORY)");
    const expCheck = el("input"); expCheck.type = "checkbox";
    const expLabel = el("label", " Include optional macro-free DOCUMENT EXPLORER sheet");
    expLabel.prepend(expCheck);
    const planBox = el("div");
    let latestPlan = null;
    const msBar = toolbar(msCard);
    msBar.append(
      button("1. Preview Multi-Sheet Plan", async () => {
        const p = new URLSearchParams({ explorer: expCheck.checked ? "1" : "0" });
        latestPlan = await api("/api/export-multisheet-plan?" + p);
        planBox.replaceChildren(el("p",
          "Snapshot: " + (latestPlan.run || "None") +
          " · INDEX rows: " + latestPlan.index_rows +
          " · REVISION HISTORY rows: " + latestPlan.revision_rows +
          " · TRANSACTION HISTORY rows: " + latestPlan.transaction_rows +
          " · Fits single workbook: " + (latestPlan.preflight?.fits_single_workbook ? "Yes" : "Partition required")));
      }),
      button("2. Download Multi-Sheet XLSX", async () => {
        const p = new URLSearchParams({ explorer: expCheck.checked ? "1" : "0" });
        const plan = latestPlan || await api("/api/export-multisheet-plan?" + p);
        p.set("run", plan.run);
        p.set("preview", plan.preview);
        let filename = "NMDC_DOCUMENT_INDEX.xlsx";
        if (!plan.preflight.fits_single_workbook) {
          if (!confirm("Excel capacity limits exceeded. Confirm partitioned multi-workbook ZIP with Master Directory?")) return;
          p.set("partition", "confirmed");
          filename = "NMDC_DOCUMENT_INDEX_PARTS.zip";
        }
        const blob = await api("/api/export-multisheet?" + p, undefined, true);
        const saved = await window.nmdcDesktopSaveDownload(blob, filename);
        if (saved.status === "cancelled") { notice("Export save cancelled. No file was written."); return; }
        if (saved.status !== "completed") throw Error(saved.error || "Export save failed.");
        notice("Saved " + saved.filename + ".");
      }, "primary")
    );
    msCard.append(expLabel, planBox);

    // Classic single-table XLSX / CSV / JSON export (preserved for backward compatibility)
    const c = card("Approved export configuration (Single-table XLSX / CSV / JSON)");
    const bar = toolbar(c);
    bar.append(select([["events", "Events"], ["documents", "Documents"], ["revisions", "Revisions"]], scope, v => {
      scope = v; column = ""; sort = ""; offset = 0; columns = []; filters = {}; group = ""; indexColumns = [];
      render().catch(e => notice(e.message));
    }));
    const search = el("input"); search.type = "search"; search.placeholder = "Search +AND / -EXCLUDE"; search.value = query;
    search.oninput = () => { query = search.value; offset = 0; clearTimeout(timer); timer = setTimeout(() => loadRows(c, seq, null, true).catch(e => notice(e.message)), 200); };
    bar.append(search);
    const profiles = Object.entries(s.settings.export_profiles || {}).filter(([, v]) => v.scope === scope);
    bar.append(select([["", "Load export profile"], ...profiles.map(([name]) => [name, name])], "", v => {
      if (v) { columns = [...s.settings.export_profiles[v].columns]; loadRows(c, seq, null, true).catch(e => notice(e.message)); }
    }));
    bar.append(button("Save profile", async () => {
      const name = prompt("Export profile name");
      if (!name) return;
      await api("/api/profile", { name, scope, columns });
      notice("Export profile saved.");
      await status();
    }));
    const controls = el("div");
    bar.append(controls);
    const out = el("div"); out.id = "results";
    c.append(out);
    await loadRows(c, seq, controls, true);
    return;
  }

  if (resultsTab === "update") {
    const uCard = card("Update Existing Compatible Workbook (Key-Preserving)");
    uCard.append(el("p", "Preserves user-added columns strictly by canonical key (never row number), archives orphaned notes, blocks unverified XLSM in-place overwrites, and creates a verified backup before replacing.", "muted"));
    const pathInp = el("input"); pathInp.placeholder = "Full path to existing NMDC .xlsx or .xlsm workbook";
    const infoBox = el("div");
    const modeSel = select([["update", "Safe In-Place Update (macro-free .xlsx only)"], ["versioned_copy", "Create Safe Versioned .xlsx Copy"]], "update", () => {});
    const polSel = select([["keep_approved", "Keep Approved Values (report conflicts)"], ["preserve_user_edits", "Preserve User Edits"]], "keep_approved", () => {});
    const uBar = toolbar(uCard);
    uBar.append(
      button("Inspect Workbook", async () => {
        const res = await api("/api/export-inspect", { path: pathInp.value });
        infoBox.replaceChildren(el("p", "Status: " + res.status + " — " + res.reason));
      }),
      button("Run Safe Update", async () => {
        const res = await api("/api/export-update", { path: pathInp.value, mode: modeSel.value, reconcile_policy: polSel.value });
        infoBox.replaceChildren(el("p", "Updated: " + res.output_path + " · Backup: " + res.backup_path + " · Conflicts: " + res.managed_conflicts_count + " · Orphans archived: " + res.archived_orphans_count));
        notice("Workbook updated safely.");
      }, "primary")
    );
    uCard.append(el("label", "Target Workbook Path"), pathInp, el("label", "Update Mode"), modeSel, el("label", "Conflict Policy"), polSel, uBar, infoBox);
    return;
  }

  // Browse Consolidated Index subtab
  const c = card("Approved index");
  const bar = toolbar(c);
  bar.append(select([["events", "Events"], ["documents", "Documents"], ["revisions", "Revisions"]], scope, v => {
    scope = v; column = ""; sort = ""; offset = 0; columns = []; filters = {}; group = ""; indexColumns = [];
    render().catch(e => notice(e.message));
  }));
  const search = el("input"); search.type = "search"; search.placeholder = "Search +AND / -EXCLUDE"; search.value = query;
  search.oninput = () => { query = search.value; offset = 0; clearTimeout(timer); timer = setTimeout(() => loadRows(c, seq, null, false).catch(e => notice(e.message)), 200); };
  bar.append(search);
  const saved = Object.entries(s.settings.index_views || {});
  bar.append(
    select([["", "Load saved view"], ...saved.map(([name]) => [name, name])], "", v => {
      if (!v) return;
      const view = s.settings.index_views[v];
      scope = view.scope; query = view.query; column = view.column; sort = view.sort; desc = view.desc; group = view.group; filters = view.filters; indexColumns = view.columns; offset = 0;
      render().catch(e => notice(e.message));
    }),
    button("Save index view", async () => {
      const name = prompt("View name");
      if (!name) return;
      await api("/api/index-view", { name, scope, query, column, sort, desc, group, filters, columns: indexColumns.length ? indexColumns : fields });
      notice("Saved index view");
      await status();
      await render();
    }),
    button("Reset filters", () => { query = ""; column = ""; sort = ""; group = ""; filters = {}; indexColumns = []; offset = 0; return render(); })
  );
  const controls = el("div");
  bar.append(controls);
  const out = el("div"); out.id = "results";
  c.append(out);
  await loadRows(c, seq, controls, false);
}

async function renderHistory(s, seq) {
  renderStepper();
  const rows = await api("/api/history");
  if (seq !== sequence) return;
  const c = card("Update and approval history (" + rows.length + ")");
  if (rows.length && window.NmdcGrid) {
    const host = el("div");
    c.append(host);
    window.NmdcGrid.create(host, {
      rows: rows.map((r, i) => ({ ...r, _rowId: "h-" + i })),
      rowId: r => r._rowId,
      columns: [
        { key: "at", label: "Date / Time" },
        { key: "operation", label: "Operation" },
        { key: "ref", label: "Run / Ref" },
        { key: "description", label: "Description" },
        { key: "status", label: "Status" },
      ],
    });
  } else {
    table(c, rows, rows.length ? Object.keys(rows[0]) : ["operation", "ref", "status"]);
  }

  // Snapshot compare (R24)
  const cmpCard = card("Compare two approved snapshots");
  const runA = el("input"); runA.placeholder = "Snapshot Run ID A";
  const runB = el("input"); runB.placeholder = "Snapshot Run ID B";
  const cmpOut = el("div");
  cmpCard.append(runA, runB, button("Compare Snapshots", async () => {
    const res = await api("/api/history/compare?" + new URLSearchParams({ a: runA.value.trim(), b: runB.value.trim() }));
    cmpOut.replaceChildren(el("p",
      "Added docs: " + res.added_documents +
      " · Changed docs: " + res.changed_documents +
      " · Removed docs: " + res.removed_documents +
      " · Event delta: " + res.events_delta));
  }), cmpOut);

  const drafts = await api("/api/draft-history");
  if (seq !== sequence) return;
  const h = card("Historical review drafts — read only");
  for (const draft of drafts) {
    const d = el("details");
    d.append(el("summary", draft.run + " · " + draft.file + " · v" + draft.version));
    table(d, Object.entries(draft.choices).map(([source, ch]) => ({ source, accept: ch.accept, note: ch.note })), ["source", "accept", "note"]);
    h.append(d);
  }
}

async function renderSettings(s, seq) {
  renderStepper();
  tabsBar(content, [
    ["general", "General"],
    ["locations", "File locations"],
    ["support", "AI Support & Maintenance"],
    ["updates", "Engine & updates"],
    ["recovery", "Backup & recovery"],
    ["advanced", "Advanced"],
  ], settingsTab, id => { settingsTab = id; render(); });

  if (settingsTab === "general") {
    const c = card("Appearance");
    c.append(select([["light", "Light"], ["dark", "Dark"]], s.settings.theme || "light", v => api("/api/preferences", { theme: v, density: s.settings.density || "comfortable" }).then(() => status()).catch(e => notice(e.message))));
    c.append(select([["comfortable", "Comfortable"], ["compact", "Compact"]], s.settings.density || "comfortable", v => api("/api/preferences", { theme: currentStatus.settings.theme || "light", density: v }).then(() => status()).catch(e => notice(e.message))));
    return;
  }

  if (settingsTab === "locations") {
    const rp = card("Report output location (Parser & Support reports)");
    rp.append(el("p", s.settings.report_parent || "Default: separate NMDC_V2_Reports folder"), button("Select report folder", async () => {
      await api("/api/report-directory", {});
      await render();
    }));
    return;
  }

  if (settingsTab === "support") {
    const diag = await api("/api/support/diagnostics");
    const reg = await api("/api/support/reports");
    if (seq !== sequence) return;
    const dCard = card("Environment Health Diagnostics (" + diag.overall.toUpperCase() + ")");
    table(dCard, diag.checks.map(x => ({ Check: x.label, Status: x.status, Detail: x.detail })), ["Check", "Status", "Detail"]);
    dCard.append(button("Report New Issue", openHelpModal, "primary"));

    const rCard = card("Support Issue Register (" + (reg.reports?.length || 0) + ")");
    if (reg.reports?.length) {
      table(rCard, reg.reports.map(x => ({ ID: x.report_id, Category: x.category, Title: x.title, Status: x.status, Verified: x.retry_verified ? "Yes" : "No" })), ["ID", "Category", "Title", "Status", "Verified"]);
    } else {
      rCard.append(el("p", "No support reports generated yet.", "muted"));
    }
    return;
  }

  if (settingsTab === "updates") {
    const uCard = card("Verify Signed / Manifested Update Package (No Code Execution)");
    const uPath = el("input"); uPath.placeholder = "Full path to update .zip package";
    const uOut = el("div");
    uCard.append(uPath, button("Verify Package Integrity", async () => {
      const res = await api("/api/support/verify-update", { path: uPath.value.trim() });
      uOut.replaceChildren(el("p", "VERIFIED: " + res.version + " (" + res.channel + ") · " + res.files_verified + " file(s) matched SHA-256."));
    }, "primary"), uOut);
    return;
  }

  if (settingsTab === "recovery") {
    const d = card("Recovery");
    const retention = el("input");
    retention.type = "number";
    retention.min = "1";
    retention.max = "100";
    retention.value = String(s.settings.backup_retention || 10);
    retention.setAttribute("aria-label", "Verified backups to retain");
    d.append(el("p", "Verified backups to retain (1–100). At least one verified good backup is always retained."), retention, button("Save backup retention", async () => {
      await api("/api/backup-policy", { keep: Number(retention.value) });
      notice("Backup retention saved.");
    }));
    const bar = toolbar(d);
    bar.append(
      button("Create verified backup", async () => {
        const r = await api("/api/backup", {});
        notice("Verified backup: " + r.path);
      }, "primary"),
      button("Rebuild disposable read cache", async () => {
        const r = await api("/api/cache-rebuild", {});
        notice("Cache rebuilt cleanly (" + r.events + " approved events preserved).");
      }),
      button("Undo last approval", async () => {
        if (confirm("Restore the previous approved version?")) {
          await api("/api/undo", { confirm: prompt("Type UNDO to restore the previous approved index", "") });
          await render();
        }
      }),
      button("Restore backup to new workspace", async () => {
        if (!confirm("Restore a recovery ZIP into a new isolated workspace? Active data will not change.")) return;
        const r = await api("/api/restore-copy", {});
        if (r.workspace) notice("Recovered workspace: " + r.workspace);
      }),
      button("Reset active index", async () => {
        const confirmation = prompt("Type RESET to clear active index and proposals after a verified backup. Settings and audit history are retained.", "");
        if (confirmation !== "RESET") return;
        await api("/api/reset", { confirm: confirmation });
        await render();
        notice("Index reset. Backup retained; rescan to rebuild.");
      })
    );
    const bkps = await api("/api/backups");
    if (seq !== sequence) return;
    if (bkps.backups?.length) {
      table(d, bkps.backups.map(b => ({ File: b.file, Reason: b.reason, Files: b.files, Bytes: b.bytes })), ["File", "Reason", "Files", "Bytes"]);
    }
    return;
  }

  // Advanced tab: legacy migration
  const migration = card("Legacy migration — side-by-side");
  const previewBox = el("div");
  migration.append(
    el("p", "Preview the legacy package read-only. Review blockers and exact identities before importing into a new isolated workspace."),
    button("Preview legacy package", async () => {
      const preview = await api("/api/migration-preview", {});
      if (preview.cancelled) return;
      previewBox.replaceChildren();
      let remappedSource = "";
      const sourceNote = el("p", "DATA folder for migrated workspace: " + (preview.source_path || "Not declared in legacy package"), "muted");
      previewBox.append(el("p", "Preview SHA-256: " + (preview.preview_sha256 || "—") + " · Blockers: " + (preview.blockers?.length || 0)));
      if (preview.blockers?.length) { notice("Migration blocked: " + preview.blockers.join("; ")); return; }
      previewBox.append(
        sourceNote,
        button("Select moved DATA folder (optional)", async () => {
          const picked = await api("/api/migration-source", {});
          if (picked.cancelled) return;
          remappedSource = picked.source_root || "";
          sourceNote.textContent = "DATA folder for migrated workspace (remapped): " + (remappedSource || preview.source_path || "Not declared");
        }),
        button("Clear remapped DATA folder", async () => {
          await api("/api/migration-source", { clear: true });
          remappedSource = "";
          sourceNote.textContent = "DATA folder for migrated workspace: " + (preview.source_path || "Not declared in legacy package");
        }),
        button("Import this exact preview", async () => {
          const confirmation = prompt("Type MIGRATE to import into a new isolated workspace. Legacy and active data remain unchanged.", "");
          if (confirmation !== "MIGRATE") return;
          const payload = { confirm: confirmation, preview_sha256: preview.preview_sha256 };
          if (remappedSource) payload.source_root = remappedSource;
          const result = await api("/api/migration-import", payload);
          notice("Imported workspace: " + result.workspace + ". Launch it separately to reconcile the migrated records and settings.");
        })
      );
    }),
    previewBox
  );
}

async function render() {
  await flagQueue;
  const seq = ++sequence;
  const s = await status();
  if (seq !== sequence) return;
  content.replaceChildren();

  if (page === "Dashboard") return renderDashboard(s, seq);
  if (page === "Files") return renderFiles(s, seq);
  if (page === "Classification") return renderClassification(s, seq);
  if (page === "Review") return renderReview(s, seq);
  if (page === "Results") return renderResults(s, seq);
  if (page === "History") return renderHistory(s, seq);
  if (page === "Settings") return renderSettings(s, seq);
}

async function loadRows(c, seq, control, isExportMode) {
  const request = ++rowRequest;
  const params = new URLSearchParams({ scope, q: query, column, sort, desc: desc ? "1" : "0", page: String(offset), filters: JSON.stringify(filters), group });
  const r = await api("/api/index?" + params);
  if (seq !== sequence || request !== rowRequest) return;
  fields = r.fields;
  if (control) {
    control.replaceChildren(select([["", "All fields"], ...fields.map(k => [k, k])], column, v => {
      column = v; offset = 0; loadRows(c, seq, null, isExportMode).catch(e => notice(e.message));
    }));
  }
  const out = c.querySelector("#results");
  out.replaceChildren();
  const bar = toolbar(out);
  bar.append(
    el("span", r.count.toLocaleString() + " matching records"),
    button("Previous", () => { offset = Math.max(0, offset - 1); return loadRows(c, seq, null, isExportMode); }),
    button("Next", () => { if ((offset + 1) * 100 < r.count) offset++; return loadRows(c, seq, null, isExportMode); })
  );

  if (!isExportMode) {
    const controls = toolbar(out);
    const filterField = select(fields.map(k => [k, k]), fields.includes(column) ? column : fields[0], () => {});
    const value = el("input");
    value.placeholder = "Exact value (comma separated)";
    controls.append(
      filterField,
      value,
      button("Apply column filter", () => { filters[filterField.value] = value.value.split(",").map(x => x.trim()); offset = 0; return loadRows(c, seq, null, false); }),
      select([["", "Group by field"], ...fields.map(k => [k, k])], group, v => { group = v; offset = 0; loadRows(c, seq, null, false).catch(e => notice(e.message)); })
    );
    for (const [k, vs] of Object.entries(filters)) {
      controls.append(button(k + ": " + vs.join(", ") + " ×", () => { delete filters[k]; offset = 0; return loadRows(c, seq, null, false); }));
    }
    if (r.groups?.length) {
      const g = el("details");
      g.append(el("summary", "Grouped counts (top 100)"));
      table(g, r.groups, ["value", "count"]);
      out.append(g);
    }
    if (!indexColumns.length) indexColumns = [...fields];
    table(out, r.rows, indexColumns, k => { desc = sort === k ? !desc : false; sort = k; loadRows(c, seq, null, false).catch(e => notice(e.message)); });
    return;
  }

  if (!columns.length) columns = [...fields];
  const choices = el("div", undefined, "fields");
  for (const k of fields) {
    const lab = el("label", " " + k);
    const cb = el("input");
    cb.type = "checkbox";
    cb.checked = columns.includes(k);
    cb.onchange = () => { columns = cb.checked ? [...columns, k] : columns.filter(x => x !== k); };
    lab.prepend(cb);
    choices.append(lab);
  }
  out.append(choices);
  const actions = toolbar(out);
  for (const fmt of ["xlsx", "csv", "json"]) {
    actions.append(button("Download " + fmt.toUpperCase(), async () => {
      const p = new URLSearchParams({ scope, q: query, column, sort, desc: desc ? "1" : "0", format: fmt, columns: columns.join("|"), filters: JSON.stringify(filters) });
      let filename = "NMDC_DOCUMENT_INDEX." + fmt;
      const plan = await api("/api/export-plan?" + p);
      notice(plan.availability);
      p.set("run", plan.run);
      p.set("preview", plan.preview);
      let hasExceptions = false;
      if (fmt === "xlsx") {
        if (plan.date_exceptions?.length) {
          if (!confirm(plan.date_exceptions.length + " date values precede the Excel date system. Preserve the original ISO dates as literal text and proceed?")) return;
          p.set("literal_dates", "confirmed");
        }
        const literal = Object.values(plan.links || {}).reduce((a, v) => a + v.literal_unverified, 0);
        if (literal) {
          if (!confirm(literal + " nonempty hyperlink targets cannot be safely converted to active Excel links. Preserve these targets as literal text and proceed?")) return;
          p.set("literal_links", "confirmed");
        }
        if (plan.parts > 1) {
          if (!confirm("Export " + plan.rows + " rows as " + plan.parts + " separate single-table Excel files?")) return;
          p.set("partition", "confirmed");
          filename = "NMDC_INDEX_PARTS.zip";
        }
        hasExceptions = !!(plan.exceptions?.length || plan.date_exceptions?.length);
      }
      const blob = await api("/api/export?" + p, undefined, true);
      const saved = await window.nmdcDesktopSaveDownload(blob, filename);
      if (saved.status === "cancelled") { notice("Export save cancelled. No file was written."); return; }
      if (saved.status !== "completed") throw Error(saved.error || "Export save failed.");
      if (hasExceptions) {
        const report = new Blob([JSON.stringify({ links: plan.exceptions, dates: plan.date_exceptions }, null, 2)], { type: "application/json" });
        const exSaved = await window.nmdcDesktopSaveDownload(report, "NMDC_EXPORT_EXCEPTIONS.json");
        if (exSaved.status === "cancelled") { notice("Saved " + saved.filename + ". Exception report save was cancelled."); return; }
        if (exSaved.status !== "completed") throw Error(exSaved.error || "Exception report save failed.");
        notice("Saved " + saved.filename + " and " + exSaved.filename + ".");
        return;
      }
      notice("Saved " + saved.filename + ".");
    }, fmt === "xlsx" ? "primary" : ""));
  }
}

document.querySelectorAll("nav button").forEach(b => { b.onclick = () => navigate(b.dataset.page).catch(e => notice(e.message)); });
if ($("toggle-sidebar")) $("toggle-sidebar").onclick = () => {
  document.body.classList.toggle("sidebar-collapsed");
  $("toggle-sidebar").textContent = document.body.classList.contains("sidebar-collapsed") ? "»" : "«";
};
if ($("help-report")) $("help-report").onclick = openHelpModal;
if ($("quick-jump")) $("quick-jump").onclick = openQuickJump;
if ($("drawer-close")) $("drawer-close").onclick = closeDrawer;
if ($("drawer-bg")) $("drawer-bg").onclick = ev => { if (ev.target === $("drawer-bg")) closeDrawer(); };
if ($("theme-toggle")) $("theme-toggle").onclick = async () => {
  try {
    const next = document.documentElement.getAttribute("data-theme") === "light" ? "dark" : "light";
    await api("/api/preferences", { theme: next });
    await status();
    if (page === "Settings") await render();
  } catch (e) { notice(e.message); }
};

document.addEventListener("keydown", ev => {
  if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "k") {
    ev.preventDefault();
    openQuickJump();
  } else if (ev.key === "Escape") {
    closeDrawer();
    const qm = document.getElementById("quick-jump-modal");
    if (qm) qm.remove();
    const sm = document.getElementById("support-modal");
    if (sm) sm.remove();
  }
});

/* Drag-to-Resize Sidebar & Right Slide-Over Inspector Drawer (NMDC-UX-REV04.5) */
(() => {
  const savedSb = localStorage.getItem("nmdc-sidebar-w");
  if (savedSb && /^\d+px$/.test(savedSb)) document.documentElement.style.setProperty("--sidebar-w", savedSb);
  const sbHandle = $("sidebar-resizer");
  const drHandle = $("drawer-resizer");
  let mode = null;

  if (sbHandle) {
    sbHandle.addEventListener("mousedown", e => {
      e.preventDefault();
      mode = "sidebar";
      sbHandle.classList.add("dragging");
      document.body.style.cursor = "col-resize";
    });
    sbHandle.addEventListener("dblclick", () => {
      document.body.classList.remove("sidebar-collapsed");
      document.documentElement.style.setProperty("--sidebar-w", "226px");
      localStorage.setItem("nmdc-sidebar-w", "226px");
      if ($("toggle-sidebar")) $("toggle-sidebar").textContent = "«";
    });
  }
  if (drHandle) {
    drHandle.addEventListener("mousedown", e => {
      e.preventDefault();
      mode = "drawer";
      drHandle.classList.add("dragging");
      document.body.style.cursor = "col-resize";
    });
    drHandle.addEventListener("dblclick", () => {
      document.documentElement.style.setProperty("--drawer-w", "460px");
    });
  }
  window.addEventListener("mousemove", e => {
    if (!mode) return;
    if (mode === "sidebar") {
      if (e.clientX < 110) {
        document.body.classList.add("sidebar-collapsed");
        if ($("toggle-sidebar")) $("toggle-sidebar").textContent = "»";
      } else {
        document.body.classList.remove("sidebar-collapsed");
        if ($("toggle-sidebar")) $("toggle-sidebar").textContent = "«";
        const w = Math.max(175, Math.min(360, Math.round(e.clientX))) + "px";
        document.documentElement.style.setProperty("--sidebar-w", w);
        localStorage.setItem("nmdc-sidebar-w", w);
      }
    } else if (mode === "drawer") {
      const w = Math.max(340, Math.min(Math.round(window.innerWidth * 0.85), Math.round(window.innerWidth - e.clientX))) + "px";
      document.documentElement.style.setProperty("--drawer-w", w);
    }
  });
  window.addEventListener("mouseup", () => {
    if (!mode) return;
    if (sbHandle) sbHandle.classList.remove("dragging");
    if (drHandle) drHandle.classList.remove("dragging");
    document.body.style.cursor = "";
    mode = null;
  });
})();

$("refresh").onclick = async () => {
  try {
    const flushed = await window.nmdcFlushPendingSaves();
    if (!flushed.ok) throw Error("Pending review edits could not be saved: " + flushed.error);
    await render();
  } catch (e) { notice(e.message); }
};

$("exit").onclick = async () => {
  if (window.nmdcDesktopRequestClose()) return;
  if (!confirm("Exit local application?")) return;
  const previousInert = document.body.inert;
  document.body.inert = true;
  try {
    const flushed = await window.nmdcFlushPendingSaves();
    if (!flushed.ok) throw Error("Pending review edits could not be saved: " + flushed.error);
    await api("/api/exit", {});
    content.replaceChildren(el("p", "Application closed."));
    $("status").textContent = "Closed";
    clearInterval(poll);
  } catch (e) { notice(e.message); }
  finally { document.body.inert = previousInert; }
};

const poll = setInterval(async () => {
  try {
    const before = currentStatus.job?.status;
    await status();
    if (page === "Files" && before === "running") await render();
  } catch (e) { notice(e.message); }
}, 3000);

navigate("Dashboard").catch(e => notice(e.message));
