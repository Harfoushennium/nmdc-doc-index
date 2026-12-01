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

function notice(text) { $("notice").textContent = text || ""; }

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

async function status() {
  currentStatus = await api("/api/status");
  $("status").textContent = "Job: " + currentStatus.job.status + " · Approved events: " + currentStatus.events.toLocaleString();
  const identity=currentStatus.package||{};
  const build=$("build-identity");if(build){build.textContent=identity.revision?"Build "+identity.revision.slice(0,12):identity.kind||"Unidentified build";build.title=(identity.contract||"Unspecified UX contract")+(identity.revision?" · "+identity.revision:"");}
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

function openHelpModal(target = null) {
  const existing = document.getElementById("support-modal");
  if (existing) existing.remove();
  const overlay = el("div", undefined, "modal-overlay");
  overlay.id = "support-modal";
  const box = el("div", undefined, "card modal-box");
  box.append(el("h3", "Help / Report Issue (Privacy-Redacted)"));
  box.append(el("p", "Creates a local numbered report. No source workbooks are automatically collected. Review the report and remove confidential details before sharing.", "muted"));
  const cat = select([
    ["extraction_issue", "Extraction / Missing Rows"],
    ["classification_issue", "Classification / Rules"],
    ["excel_export_issue", "Excel Export / Updater"],
    ["ui_issue", "Desktop UI / Layout"],
    ["performance_issue","Performance / Slow operation"],
    ["recovery_issue", "Backup / Recovery"],
    ["general_support", "General Support"],
  ], "general_support", () => {});
  const titleInp = el("input");
  titleInp.placeholder = "Short issue title";
  const sumInp = el("textarea");
  sumInp.placeholder = "Describe what happened and what you expected";
  sumInp.rows = 4;
  const expected=el("textarea");expected.placeholder="Expected result";expected.rows=2;
  const diagnostics=el("input");diagnostics.type="checkbox";diagnostics.checked=true;
  const diagLabel=el("label","Include environment diagnostics");diagLabel.prepend(diagnostics);
  const previewArea=el("pre");
  const evidence=el("details");evidence.append(el("summary","Optional reviewed evidence and GitHub references"));
  const sample=el("textarea");sample.rows=4;sample.placeholder="Paste only a sanitized log excerpt or synthetic sample (max 48 KB).";
  const shot=el("input");shot.type="file";shot.accept="image/png";
  const shotPreview=el("img");shotPreview.style.maxWidth="100%";shotPreview.alt="Selected screenshot";shotPreview.hidden=true;
  let screenshot="";
  const reviewed=el("input");reviewed.type="checkbox";
  const consent=el("label","I reviewed the evidence and removed confidential information.");consent.prepend(reviewed);
  const issueURL=el("input");issueURL.placeholder="GitHub issue URL (optional)";
  const pullURL=el("input");pullURL.placeholder="GitHub pull request URL (optional)";
  evidence.append(el("p","Only the explicitly selected material is included locally. No automatic source attachment.","muted"),
    el("label","Sanitized text or log excerpt"),sample,el("label","Select reviewed PNG screenshot (max 750 KB)"),shot,shotPreview,
    consent,el("label","Issue reference"),issueURL,el("label","Pull request reference"),pullURL);
  if(target?.flag_id){cat.value="extraction_issue";titleInp.value="Extraction issue: "+target.code;sumInp.value=target.message||"";}
  const draft=()=>({category:cat.value,title:titleInp.value,summary:sumInp.value,actual:sumInp.value,expected:expected.value,screen:page,include_diagnostics:diagnostics.checked,evidence:{sample_text:sample.value,screenshot_png:screenshot,reviewed:reviewed.checked,issue_url:issueURL.value,pull_url:pullURL.value},...(target?.flag_id?{flag_id:target.flag_id,run:target.run}:{})});
  const bar = toolbar(box);
  let preview=null;
  const generate=button("Generate Support Report",async()=>{
    if(!preview)throw Error("Inspect the report preview first.");
    const res=await api("/api/support/reports",{...draft(),preview_token:preview.token});
    overlay.remove();notice("Support report created: "+res.report_id+" ("+res.folder+")");
  },"primary");
  generate.disabled=true;
  const reset=()=>{preview=null;generate.disabled=true;previewArea.textContent="";};
  for(const input of [cat,titleInp,sumInp,expected,diagnostics,sample,reviewed,issueURL,pullURL])input.addEventListener("input",reset);
  for(const input of [sample,shot])input.addEventListener("input",()=>{reviewed.checked=false;reset();});
  shot.addEventListener("change",async()=>{
    screenshot="";shotPreview.hidden=true;shotPreview.removeAttribute("src");reviewed.checked=false;reset();
    const file=shot.files?.[0];if(!file)return;
    if(file.size>750000||file.type!=="image/png"){notice("Choose a PNG screenshot below 750 KB.");shot.value="";return;}
    const reader=new FileReader();reader.onload=()=>{
      if(shot.files?.[0]!==file)return;
      const url=String(reader.result||"");if(!url.startsWith("data:image/png;base64,")){notice("Invalid PNG screenshot.");return;}
      screenshot=url.split(",")[1];shotPreview.src=url;shotPreview.hidden=false;reset();
    };reader.onerror=()=>notice("Could not read selected screenshot.");reader.readAsDataURL(file);
  });
  bar.append(button("Preview privacy-redacted report",async()=>{preview=await api("/api/support/preview",draft());previewArea.textContent=JSON.stringify(preview.preview,null,2);generate.disabled=false;}),generate,button("Cancel",()=>overlay.remove()));
  box.append(diagLabel,evidence,previewArea);
  box.append(el("label", "Category"), cat, el("label", "Title"), titleInp, el("label", "Details"), sumInp,el("label","Expected result"),expected, bar);
  overlay.append(box);
  document.body.append(overlay);
}

async function renderDashboard(s, seq) {
  const metrics = s.job.status === "running" ? null : await api("/api/dashboard");
  if (seq !== sequence) return;
  renderStepper(metrics?.workflow);

  const mode = metrics?.workflow?.workflow_mode || s.settings.workflow_mode || (s.approved_run?"update":"new");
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
  updBtn.disabled=!s.approved_run;
  if(updBtn.disabled)updBtn.title="Approve an initial index or import a verified existing workspace first.";
  // R04: separate workflow choices, with concise labels and explanations.
  // Keep the existing callbacks and accessible names for compatibility.
  for (const [btn, label, description, selected] of [
    [newBtn, "New Search", "Start a new index with a fresh source selection.", mode === "new"],
    [updBtn, "Update Existing Index", "Continue from the verified existing index.", mode === "update"],
  ]) {
    btn.setAttribute("aria-label", btn.textContent);
    btn.setAttribute("aria-pressed", String(selected));
    btn.className = "workflow-choice" + (selected ? " active" : "");
    btn.replaceChildren(el("strong", label, "workflow-choice-title"),
      el("span", description, "workflow-choice-description"));
    modeRow.append(btn);
  }
  modeCard.append(modeRow, el("p", mode === "new"
    ? "New Search mode active: prior approved metrics are dimmed until you scan and approve the new selection."
    : "Update Existing Index mode active: starts from your verified approved snapshot.", "muted"));

  // Multi-source folders grid (R06)
  const roots = metrics?.source_roots || [];
  const srcCard = card("Source folders (read-only DATA)");
  srcCard.append(el("p", "Add one or more read-only project folders. Removing a folder here never deletes files on disk or approved index records.", "muted"));
  const srcBar = toolbar(srcCard);
  const discoverNext=button("Discover Files →", () => navigate("Files"), "primary");
  discoverNext.disabled=!roots.some(r=>r.enabled&&r.status==="AVAILABLE");
  srcBar.append(
    button("Add source folder", async () => {
      await api("/api/source-roots", { action: "add" });
      await render();
    }, "primary"),
    button("Undo folder change", async () => {
      await api("/api/source-roots", { action: "undo" });
      await render();
    }),
    discoverNext
  );
  if (roots.length && window.NmdcGrid) {
    const gridHost = el("div");
    srcCard.append(gridHost);
    const initial=new Set(roots.filter(r=>r.enabled).map(r=>r.id));
    const save=button("Save folder selection",async()=>{
      await api("/api/source-roots",{action:"set_included",ids:[...grid.getChecked()]});
      await render();
    },"primary");
    save.disabled=true;
    const grid = window.NmdcGrid.create(gridHost, {
      rows: roots,
      rowId: r => r.id,initialChecked:[...initial],label:"Source folders",reorderable:true,
      onCheckedChange:ids=>{const pending=ids.size!==initial.size||[...ids].some(id=>!initial.has(id));save.disabled=!pending;discoverNext.disabled=pending||!roots.some(r=>ids.has(r.id)&&r.status==="AVAILABLE");if(pending)notice("Save the included folders before continuing.");},
      columns: [
        { key: "path", label: "Location" },
        { key: "status", label: "Status" },
        { key: "enabled", label: "Enabled" },
      ],
      onDeleteKey: async ids => {
        if (!ids.size) return;
        if(!save.disabled){notice("Save or undo folder inclusion changes before removing folders.");return;}
        try{await api("/api/source-roots", { action: "remove", ids: [...ids] });await render();}
        catch(error){notice(error.message);}
      },
    });
    const actBar = toolbar(srcCard);
    actBar.append(
      save,
      button("Remove highlighted folders", async () => {
        if(!save.disabled)throw Error("Save or undo folder inclusion changes before removing folders.");
        const ids = [...grid.getHighlighted()];
        if (!ids.length) throw Error("Highlight one or more folder rows first.");
        await api("/api/source-roots", { action: "remove", ids });
        await render();
      })
    );
  } else {
    srcCard.append(el("p", s.settings.data_dir || "No source folders selected yet."));
  }

  const kpiWrap = el("div", undefined, "grid");
  content.append(kpiWrap);
  for (const [label, v] of [
    ["Approved documents", metrics?.documents?.toLocaleString() ?? "Processing"],
    ["Approved revisions", metrics?.revisions?.toLocaleString() ?? "Processing"],
    ["Approved events", s.events.toLocaleString()],
    ["Current job", s.job.status],
    ["Approved version", s.approved_run || "None"],
  ]) {
    const c = el("div", undefined, "card");
    if (mode === "new" && label !== "Current job") c.classList.add("faded");
    c.append(el("div", label), el("div", v, "metric"));
    kpiWrap.append(c);
  }

  // Project portfolio (R05)
  const portfolio = metrics?.portfolio?.projects || [];
  const portCard = card("Project Portfolio (" + portfolio.length + " projects)");
  if(mode==="new")portCard.classList.add("faded");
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
      const filtered = q ? portfolio.filter(r => (String(r.project_no||"")+" "+String(r.project_name||"")).toLowerCase().includes(q)) : portfolio;
      const groups=metrics.portfolio.main_groups||[];
      const flat = filtered.map(r => ({"Project No.":r.project_no,"Project Name":r.project_name===r.project_no?"Not available":r.project_name,...Object.fromEntries(groups.map(g=>[g,r.groups?.[g]||0]))}));
      table(pHost, flat, ["Project No.","Project Name",...groups]);
    };
    pSearch.oninput = drawPort;
    drawPort();
  }
  if (metrics?.groups) {
    for (const [field, rows] of Object.entries(metrics.groups)) {
      const chart = card("Documents by " + field);
      if (mode === "new") chart.classList.add("faded");
      for (const row of rows) {
        const line = toolbar(chart);
        const meter = el("progress");
        meter.max = Math.max(1, metrics.documents);
        meter.value = row.count;
        line.append(el("span", row.value + ": " + row.count), meter);
      }
    }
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
    const eligible=r=>["READY","OWNER_EXCLUDED"].includes(r.status);
    const initial=new Set(disc.files.filter(r=>eligible(r)&&r.included).map(r=>r.id));
    const actions=toolbar(dCard);
    let saveSelection, pending=false;
    const updatePending=ids=>{
      pending=ids.size!==initial.size||[...ids].some(id=>!initial.has(id));
      scanBtn.disabled=pending;fullBtn.disabled=pending;
      if(saveSelection)saveSelection.disabled=!pending;
      if(pending)notice("Save the file selection before scanning.");
    };
    const grid=window.NmdcGrid.create(host, {
      rows:disc.files,rowId:r=>r.id,canCheck:eligible,initialChecked:[...initial],reorderable:true,
      columns:[
        {key:"filename",label:"Workbook"},{key:"project",label:"Project"},{key:"group",label:"Main group"},
        {key:"modified",label:"Modified date"},{key:"status",label:"Status"},{key:"relative_path",label:"Relative path"}
      ],
      onCheckedChange:updatePending,
      onDeleteKey:(ids,g)=>g.setChecked([...g.getChecked()].filter(id=>!ids.has(id))),
      renderDetail:(detail,r)=>detail.append(el("p",r.source_root+" / "+r.relative_path),el("p",r.reason||"Ready"))
    });
    saveSelection=button("Save file selection",async()=>{
      const checked=grid.getChecked();
      const choices=disc.files.filter(r=>eligible(r)&&checked.has(r.id)!==initial.has(r.id)).map(r=>({source:r.relative_path,include:checked.has(r.id),note:checked.has(r.id)?"":"Excluded using Files table; review existing contributions separately."}));
      await api("/api/source-choice",{choices});notice("File selection saved. Run scan to stage the proposal.");await render();
    },"primary");
    saveSelection.disabled=true;
    actions.append(button("Include selected",()=>grid.setChecked(new Set([...grid.getChecked(),...grid.getHighlighted()]))),
      button("Exclude selected",()=>{const selected=grid.getHighlighted();grid.setChecked([...grid.getChecked()].filter(id=>!selected.has(id)));}),
      button("Invert visible",()=>grid.invertChecked()),saveSelection);
  } else {
    dCard.append(el("p", "Add a source folder on Dashboard to discover Excel workbooks.", "muted"));
  }

  // Coverage verification summary
  let cov = null;
  try { cov = await api("/api/coverage"); } catch (_) {}
  if (seq !== sequence) return;
  if (cov?.workbooks?.length) {
    const covCard = card("Extraction coverage verification (" + cov.total + " workbooks · " + (cov.issues || 0) + " flags)");
    const counts = {};
    for (const w of cov.workbooks) counts[w.coverage_status] = (counts[w.coverage_status] || 0) + 1;
    covCard.append(el("p", Object.entries(counts).map(([k,v])=>k.replaceAll("_"," ")+": "+v).join(" · "), "muted"));
    covCard.append(el("p", cov.scope_note || "Row coverage only; mapped values have not been independently reconciled.", "muted"));
    if(cov.run_id) covCard.append(el("p","Evidence run: "+cov.run_id,"muted"));
    table(covCard, cov.workbooks.map(w => ({
      Workbook: w.source_file,
      Status: w.coverage_status,
      Sheets: Array.isArray(w.worksheets) ? w.worksheets.length : 0,
      "Extracted Rows": w.extracted_rows ?? 0,
      "Unaccounted Rows": w.unaccounted_rows ?? "Unknown",
      Reason: w.selection_reason || "",
      Flags: (w.flags || []).length,
    })), ["Workbook", "Status", "Sheets", "Extracted Rows","Unaccounted Rows","Reason","Flags"]);
    for(const w of cov.workbooks.filter(x=>x.worksheets?.some(s=>s.issues?.length))){
      const details=el("details");details.append(el("summary",w.source_file+" — "+w.coverage_status));
      const rows=w.worksheets.flatMap(s=>(s.issues||[]).map(i=>({Worksheet:s.worksheet,Cell:i.cell,Row:i.row,Code:i.code,Expected:i.expected,Actual:i.actual})));
      table(details,rows,["Worksheet","Cell","Row","Code","Expected","Actual"]);covCard.append(details);
    }
  }

  // Existing permanent scope inventory controls
  const inventory = await api("/api/sources");
  if (seq !== sequence) return;
  const invCard = el("details",undefined,"card");invCard.append(el("summary","Previously indexed sources — advanced scope controls"));content.append(invCard);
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
    const st = data.studio || { fields: [], search_lists: [], decisions: {} };
    const sourceFields = ["Document Title", "Document No.", "Company Document No.", "Source Sheet",
      "Source File", "Source Family", "Project No.", "Discipline", "Category", "Subcategory",
      "Latest Revision", "Latest Event Date", "Latest Event Status"];
    sourceFields.push(...(st.fields||[]).filter(f=>f.enabled!==false&&f.id!==wizardState?.field?.id).map(f=>f.heading||f.name));
    const options = [...new Set(sourceFields)].map(x => [x, x]);
    const methods = [["search_list","Find names from a list"],["conditional_rules","Recognize words and assign a value"],
      ["pattern","Extract part of text"],["direct","Copy existing information"],["derived","Calculate from existing information"],
      ["manual","Enter values myself"],["combined","Combine search list with conditions"]];
    const operators = [["CONTAINS_ANY","Contains any of (OR)"],["CONTAINS_ALL","Contains all of (AND)"],
      ["CONTAINS_NONE","Contains none of"],["EQUALS_ANY","Equals any of"],["STARTS_WITH_ANY","Starts with any of"],["ENDS_WITH_ANY","Ends with any of"]];
    const clone = x => JSON.parse(JSON.stringify(x));
    const newCondition = () => ({field:"Document Title",operator:"CONTAINS_ANY",terms:[]});
    const newRule = () => ({enabled:true,priority:10,logic:"AND",assigned_value:"",conditions:[newCondition()],exclusions:[]});
    const rerender = () => render().catch(e => notice(e.message));
    const openWizard = (field, step=1) => {
      wizardState = {step, maxStep:field ? 6 : 1, selectedRule:0, studio:clone(st),
        field:field ? clone(field) : {id:"fld-"+Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,7),
          name:"",heading:"",method:"conditional_rules",search_fields:["Document Title"],requirement:"optional",
          enabled:true,include_excel:true,position:100,blank_display:"",rules:[newRule()]}};
      rerender();
    };
    const c = card("Dynamic classifications (" + (st.fields?.length || 0) + ")");
    c.append(el("p","Choose a classification to edit its detection or review the values. Changes remain draft until restaging and approval.","muted"));
    const bar = toolbar(c);
    bar.append(button("+ Add Classification (6-stage wizard)", () => openWizard(null), "primary"));
    if (st.fields?.length) {
      const summaries = new Map((data.summaries || []).map(x => [x.field_id,x]));
      const rows = st.fields.map(f => ({...f, found:summaries.get(f.id)?.found ?? 0,
        review:summaries.get(f.id)?.blocking_count ?? 0, blanks:summaries.get(f.id)?.valid_blanks ?? 0}));
      const host=el("div"); c.append(host);
      window.NmdcGrid.create(host,{rows,rowId:r=>r.id,selectable:false,reorderable:true,
        columns:[{key:"name",label:"Classification"},{key:"found",label:"Found"},{key:"review",label:"Blocking"},
          {key:"blanks",label:"Valid blanks"},{key:"heading",label:"Excel heading"}],
        renderDetail:(detail,f)=>{
          const actions=toolbar(detail);
          actions.append(button("Edit detection",()=>openWizard(st.fields.find(x=>x.id===f.id),3)),button("Review values",()=>openWizard(st.fields.find(x=>x.id===f.id),5),"primary"),
            button("Edit Excel output",()=>openWizard(st.fields.find(x=>x.id===f.id),6)),
            button("Duplicate",()=>{const copy=clone(st.fields.find(x=>x.id===f.id));copy.id="fld-"+Date.now().toString(36);copy.name+=" copy";copy.heading=copy.name;openWizard(copy,1);}),
            button("Remove field",async()=>{
              if(!confirm("Remove this classification from the next proposed index? The approved version stays unchanged."))return;
              const draft=clone(st);draft.fields=draft.fields.filter(x=>x.id!==f.id);
              if(draft.decisions)delete draft.decisions[f.id];
              await api("/api/classification/studio",draft);await render();
            }));
        }});
    } else c.append(el("p","No dynamic classifications defined yet.","muted"));
    if (!wizardState) return;

    const w=card("Classification Wizard — Step "+wizardState.step+" of 6");
    const state=wizardState, f=state.field, draft=state.studio;
    draft.search_lists ||= [];draft.decisions ||= {};f.rules ||= [];
    const stages=["1. Define","2. Detection","3. Configure","4. Requirements","5. Preview & Review","6. Excel Output"];
    const nav=tabsBar(w,stages.map((label,i)=>[String(i+1),label]),String(state.step),v=>{state.step=Number(v);rerender();});
    [...nav.children].forEach((b,i)=>{b.disabled=i+1>state.maxStep; if(b.disabled)b.title="Complete earlier steps first.";});
    function textInput(parent,label,value,onChange,placeholder="") {
      const inp=el("input");inp.value=value??"";inp.placeholder=placeholder||label;inp.oninput=()=>onChange(inp.value);
      parent.append(el("label",label),inp);return inp;
    }
    function sourcePicker(parent) {
      parent.append(el("label","Search within these extracted fields"));
      f.search_fields ||= ["Document Title"];
      const row=toolbar(parent);
      for(const field of sourceFields){
        const cb=el("input");cb.type="checkbox";cb.checked=f.search_fields.includes(field);
        cb.onchange=()=>{f.search_fields=cb.checked?[...new Set([...f.search_fields,field])]:f.search_fields.filter(x=>x!==field);};
        const label=el("label"," "+field);label.prepend(cb);row.append(label);
      }
    }
    function conditionEditor(parent,conditions,title,optional=false) {
      const host=optional?el("details"):el("div");
      if(optional)host.append(el("summary",title));else host.append(el("h4",title));
      parent.append(host);
      conditions.forEach((cond,i)=>{
        const line=toolbar(host);
        line.append(select(options,cond.field||"Document Title",v=>cond.field=v),
          select(operators,cond.operator||"CONTAINS_ANY",v=>cond.operator=v));
        const inp=el("textarea");inp.rows=2;inp.placeholder="Keywords (comma separated)";
        inp.value=Array.isArray(cond.terms)?cond.terms.join(", "):cond.terms||"";
        inp.oninput=()=>cond.terms=inp.value.split(/[,;\r\n]+/).map(x=>x.trim()).filter(Boolean);
        line.append(inp,button("Remove condition",()=>{conditions.splice(i,1);rerender();}));
      });
      host.append(button("+ Add condition",()=>{conditions.push(newCondition());rerender();}));
    }
    function rulesEditor(parent,combined=false) {
      if(!combined&&!f.rules.length)f.rules.push(newRule());
      const t=el("table"), head=el("thead"), hr=el("tr");
      for(const label of ["Enabled",combined?"Gate":"Assign value","Keywords","Priority","Matches",""])hr.append(el("th",label));
      head.append(hr);t.append(head);
      const body=el("tbody");
      const ruleSignature=()=>JSON.stringify([f,draft.search_lists,draft.fields,draft.decisions]);
      const countCells=[];
      let dragRule=null;
      function moveRule(from,to){
        if(from===to||from<0||to<0||from>=f.rules.length||to>=f.rules.length)return;
        const [moved]=f.rules.splice(from,1);f.rules.splice(to,0,moved);
        f.rules.forEach((rule,k)=>rule.priority=(k+1)*10);state.selectedRule=to;state.rulePreview=null;rerender();
      }
      f.rules.forEach((r,i)=>{
        const tr=el("tr"), check=el("input");check.type="checkbox";check.checked=r.enabled!==false;
        check.onchange=()=>{r.enabled=check.checked;};
        tr.draggable=true;
        tr.ondragstart=ev=>{dragRule=i;ev.dataTransfer?.setData("application/x-nmdc-rule",String(i));if(ev.dataTransfer)ev.dataTransfer.effectAllowed="move";};
        tr.ondragend=()=>{dragRule=null;};
        tr.ondragover=ev=>{if(dragRule!==null)ev.preventDefault();};
        tr.ondrop=ev=>{ev.preventDefault();if(dragRule!==null&&ev.dataTransfer?.getData("application/x-nmdc-rule")===String(dragRule))moveRule(dragRule,i);dragRule=null;};
        const td=el("td");td.append(check);
        const n=(r.conditions||[]).reduce((a,c)=>a+(Array.isArray(c.terms)?c.terms.length:0),0);
        const action=el("td");action.append(button("Edit",()=>{state.selectedRule=i;rerender();}));
        const count=el("td","—");count.dataset.ruleMatchIndex=String(i);count.setAttribute("aria-label","Rule "+(i+1)+" match count");countCells.push(count);
        tr.append(td,el("td",combined?"Condition "+(i+1):r.assigned_value||"(Not set)"),el("td",String(n)),el("td",String(r.priority??10)),count,action);
        body.append(tr);
      });
      t.append(body);const wrap=el("div",undefined,"scroll");wrap.append(t);parent.append(wrap,
        button("+ Add rule",()=>{const r=newRule();r.priority=(f.rules.length+1)*10;f.rules.push(r);state.selectedRule=f.rules.length-1;rerender();}));
      if(!f.rules.length)return;
      const countLabel=el("span","Preview not run for this draft.","muted");
      function refreshCounts(){
        const current=state.rulePreview?.signature===ruleSignature();
        countCells.forEach((cell,i)=>cell.textContent=current?String(state.rulePreview.matches.find(x=>x.index===i)?.count??0):"—");
        countLabel.textContent=current?"Counts include overlaps before priority or manual assignment.":"Rules changed — refresh match counts.";
      }
      const countBar=toolbar(parent);
      countBar.append(button("Preview rule matches",async()=>{
        const signature=ruleSignature();
        const result=await api("/api/classification/preview",{field:f,studio:draft});
        state.rulePreview={signature,matches:result.rule_matches||[]};refreshCounts();
      }),countLabel);
      parent.addEventListener("input",refreshCounts);parent.addEventListener("change",refreshCounts);refreshCounts();
      const i=Math.max(0,Math.min(state.selectedRule,f.rules.length-1)),r=f.rules[i];state.selectedRule=i;
      const editor=card("Rule "+(i+1),parent);r.conditions||=[];r.exclusions||=[];
      if(!combined)textInput(editor,"Assign value",r.assigned_value,v=>r.assigned_value=v,"Assigned value");
      editor.append(el("label","Match conditions"),select([["AND","All conditions (AND)"],["OR","Any condition (OR)"]],r.logic==="OR"?"OR":"AND",v=>r.logic=v));
      conditionEditor(editor,r.conditions,"When");
      conditionEditor(editor,r.exclusions,"Advanced exclusions",true);
      const controls=toolbar(editor);
      function move(delta){moveRule(i,i+delta);}
      controls.append(button("Move up",()=>move(-1)),button("Move down",()=>move(1)),button("Delete rule",()=>{f.rules.splice(i,1);state.selectedRule=0;rerender();}));
      if(!combined)editor.append(el("label","When rules disagree"),select([["flag","Flag conflict for review"],["first_priority","First matching rule by priority"]],f.conflict_mode||"flag",v=>f.conflict_mode=v));
    }
    function listEditor(parent) {
      parent.append(el("label","Reusable search list"),select([["","Choose a list"],...draft.search_lists.map(l=>[l.id,l.name])],f.search_list_id||"",v=>{f.search_list_id=v;rerender();}));
      parent.append(button("+ New search list",()=>{const id="list-"+Date.now().toString(36);draft.search_lists.push({id,name:f.name||"New list",items:[]});f.search_list_id=id;rerender();}));
      const list=draft.search_lists.find(l=>l.id===f.search_list_id);
      if(list){
        textInput(parent,"List name",list.name,v=>list.name=v);
        const input=el("textarea");input.rows=7;input.placeholder="SEP-650 | SEP 650, SEP650";
        input.value=list.items.map(r=>r.canonical+(r.aliases?.length?" | "+r.aliases.join(", "):"")).join("\n");
        input.oninput=()=>{list.items=input.value.split(/\r?\n/).map(line=>{
          const parts=line.split(/[|\t]/);return {canonical:parts.shift().trim(),aliases:parts.join(",").split(/[,;]+/).map(x=>x.trim()).filter(Boolean)};
        }).filter(x=>x.canonical);};
        parent.append(el("p","One official name per line, followed by | and aliases. Paste rows from Excel or type them directly.","muted"),input);
        const file=el("input");file.type="file";file.accept=".xlsx,.csv,.txt";
        const imported=el("div");
        parent.append(el("label","Import reusable names (column A: official name, other columns: aliases)"),file,imported);
        file.onchange=async()=>{
          try{
            const selected=file.files[0];if(!selected)return;
            if(selected.size>1_200_000)throw Error("Choose a search list under 1.2 MB.");
            const request={id:list.id,name:list.name};
            if(selected.name.toLowerCase().endsWith(".xlsx")){
              const bytes=new Uint8Array(await selected.arrayBuffer());let binary="";
              for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
              request.xlsx_base64=btoa(binary);
            }else request.text=await selected.text();
            async function preview(sheet=""){
              const result=await api("/api/classification/lists/import",{...request,worksheet:sheet});
              imported.replaceChildren();
              if(result.worksheets){
                const chooser=select([["","Choose worksheet"],...result.worksheets.map(s=>[s,s])],"",()=>{});
                imported.append(chooser,button("Preview selected sheet",()=>preview(chooser.value)));return;
              }
              imported.append(el("p",result.items.length+" names ready for review (first 100 shown)"));
              const previewTable=el("div");imported.append(previewTable);table(previewTable,result.items.slice(0,100).map(x=>({Name:x.canonical,Aliases:x.aliases.join("; ")})),["Name","Aliases"]);
              imported.append(button("Use imported list in draft",()=>{list.items=result.items;rerender();},"primary"));
            }
            await preview();
          }catch(e){notice(e.message);}
        };
      }
      sourcePicker(parent);
    }
    if(state.step===1)textInput(w,"Name",f.name,v=>f.name=v,"Classification name");
    else if(state.step===2)w.append(el("label","Detection method"),select(methods,f.method,v=>{f.method=v;if(v==="combined"&&f.rules.length===1&&!f.rules[0].assigned_value)f.rules=[];rerender();}));
    else if(state.step===3){
      if(f.method==="search_list"||f.method==="combined")listEditor(w);
      if(f.method==="conditional_rules"||f.method==="combined")rulesEditor(w,f.method==="combined");
      if(f.method==="pattern"){
        f.pattern_name||="diameter";w.append(el("label","Text pattern"),select([["diameter","Pipeline diameter"],["doc_code","Document code"],["year","Year"],["revision","Revision"]],f.pattern_name,v=>f.pattern_name=v));sourcePicker(w);
      }
      if(f.method==="direct"||f.method==="derived"){
        f.source_field||="Document Title";w.append(el("label","Extracted information"),select(options,f.source_field,v=>f.source_field=v));
        if(f.method==="derived"){f.derived_op||="trim";w.append(el("label","Calculation"),select([["trim","Trim spaces"],["uppercase","Uppercase"],["lowercase","Lowercase"],["year","Year"],["month","Month"],["prefix","First characters"],["suffix","Last characters"]],f.derived_op,v=>{f.derived_op=v;rerender();}));if(["prefix","suffix"].includes(f.derived_op))textInput(w,"Number of characters",f.derived_arg||4,v=>f.derived_arg=v);}
      }
      if(f.method==="manual")w.append(el("p","Enter verified values in the Preview & Review step."));
    }else if(state.step===4){
      w.append(el("label","When is a value required?"),select([["optional","Optional"],["conditional","Required when conditions apply"],["required","Always required"]],f.requirement||"optional",v=>{f.requirement=v;rerender();}));
      if(f.requirement==="conditional"){f.applicability_conditions||=[];conditionEditor(w,f.applicability_conditions,"Required when all of these conditions apply");}
    }else if(state.step===5){
      const prevBox=el("div");
      const runPreview=async()=>{
        const res=await api("/api/classification/preview",{field:f,studio:draft});
        prevBox.replaceChildren(el("p","Matched: "+res.found+" / "+res.applicable+" · Missing required: "+res.missing_required+" · Valid blanks: "+res.valid_blanks+" · Conflicts: "+res.conflicts+" · Stale: "+res.stale_decisions));
        const allRows=res.rows||[];
        const impact=res.impact_counts||{};
        prevBox.append(el("p","Impact versus approved index: "+Object.entries(impact).map(([k,v])=>k.replaceAll("_"," ")+": "+v).join(" · "),"muted"));
        const groupBar=toolbar(prevBox), filterBox=el("div"),host=el("div");
        prevBox.append(filterBox,host);
        const groupFields=[["source_family","Source family"],["project_no","Project"],["discipline","Discipline"],["category","Category"],["subcategory","Subcategory"],["value","Proposed value"],["status","Review status"],["impact","Change impact"]];
        const hierarchy=["source_family","project_no","discipline","category","subcategory"];
        let visibleRows=allRows,groupKey=state.previewGroup||"status",groupValue=state.previewValue??null,groupPath=state.previewPath||[];
        let dragging=null;
        const groupSelect=select([["hierarchy","Classification hierarchy"],...groupFields],groupKey,v=>{groupKey=v;groupValue=null;groupPath=[];state.previewGroup=v;state.previewValue=null;state.previewPath=[];drawGroups();applyFilter();});
        groupBar.append(el("label","Group by"),groupSelect,button("Show all",()=>{groupValue=null;groupPath=[];state.previewValue=null;state.previewPath=[];drawGroups();applyFilter();}));
        const grid=window.NmdcGrid.create(host,{rows:allRows,rowId:r=>r.doc_key,reorderable:true,
          onRowDrag:(event,ids)=>{dragging=ids;event.dataTransfer?.setData("application/x-nmdc-classification-rows","checked");if(event.dataTransfer)event.dataTransfer.effectAllowed="copy";},
          onRowDragEnd:()=>{dragging=null;},
          columns:[{key:"document_no",label:"Document"},{key:"document_title",label:"Title"},{key:"project_no",label:"Project"},{key:"previous_value",label:"Approved value"},{key:"value",label:"Proposed value"},{key:"impact",label:"Impact"},{key:"status",label:"Status"}],
          renderDetail:(detail,r)=>detail.append(el("p",(r.evidence||[]).join(" · ")||"No matching evidence"),el("p",r.source_file||"","muted"))});
        function drawGroups(){
          filterBox.replaceChildren();
          if(groupKey==="hierarchy"){
            const tree=el("div");tree.setAttribute("aria-label","Classification hierarchy");
            function level(parent,rows,depth,path){
              const groups=new Map(),key=hierarchy[depth];
              for(const row of rows){const value=String(row[key]??"");if(!groups.has(value))groups.set(value,[]);groups.get(value).push(row);}
              for(const [value,members] of [...groups].sort((a,b)=>a[0].localeCompare(b[0]))){
                const current=[...path,value],node=el("details"),heading=el("summary",(value||"(Blank)")+" ("+members.length+")");
                node.append(heading);node.style.marginLeft=depth?"12px":"0";parent.append(node);
                node.append(button("View "+members.length+" documents",()=>{groupPath=current;state.previewPath=current;applyFilter();}));
                if(depth<hierarchy.length-1){
                  let populated=false;node.ontoggle=()=>{if(node.open&&!populated){populated=true;level(node,members,depth+1,current);}};
                  if(groupPath.length>depth&&current.every((x,i)=>x===groupPath[i]))node.open=true;
                }
              }
            }
            level(tree,allRows,0,[]);filterBox.append(tree);return;
          }
          const groups=new Map();for(const r of allRows){const k=String(r[groupKey]??"");groups.set(k,(groups.get(k)||0)+1);}
          filterBox.replaceChildren();
          const entries=[...groups.entries()].sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0]));
          const groupPick=select([["","All groups"],...entries.map(([k,n],i)=>[String(i+1),(k||"(Blank)")+" ("+n+")"])],groupValue===null?"":String(entries.findIndex(([k])=>k===groupValue)+1),v=>{groupValue=v?entries[Number(v)-1][0]:null;state.previewValue=groupValue;applyFilter();});
          filterBox.append(groupPick);
          if(groupKey==="value"){
            const targets=toolbar(filterBox);targets.append(el("span","Drag selected documents to a value, or use Assign value:","muted"));
            for(const [value,n] of entries.filter(([v])=>v.trim()).slice(0,30)){
              const target=button(value+" ("+n+")",()=>apply("assign",value));
              target.title="Assign this value to checked visible documents";
              target.ondragover=event=>{if(dragging?.length)event.preventDefault();};
              target.ondrop=event=>{
                event.preventDefault();
                if(event.dataTransfer?.getData("application/x-nmdc-classification-rows")!=="checked"||!dragging?.length)return;
                const ids=[...dragging];dragging=null;apply("assign",value,ids).catch(e=>notice(e.message));
              };targets.append(target);
            }
          }
        }
        function applyFilter(){
          visibleRows=groupKey==="hierarchy"?allRows.filter(r=>groupPath.every((v,i)=>String(r[hierarchy[i]]??"")===v)):groupValue===null?allRows:allRows.filter(r=>String(r[groupKey]??"")===groupValue);
          grid.setRows(visibleRows);grid.setChecked([]);
          count.textContent=visibleRows.length+" of "+allRows.length+" documents";
        }
        const count=el("span","","muted");groupBar.append(count);drawGroups();applyFilter();
        const actions=toolbar(prevBox);
        state.decisionUndo||=[];
        const apply=async(action,presetValue=null,dragIds=null)=>{
          const ids=dragIds?new Set(dragIds):grid.getChecked();
          const selected=grid.visibleRows().filter(r=>ids.has(r.doc_key));if(!selected.length)throw Error("Select at least one visible document.");
          if(action==="accept_blank"&&["required","conditional"].includes(f.requirement)&&selected.some(r=>r.applicable))throw Error("Required applicable values cannot be blank.");
          let value="";if(action==="assign"){value=presetValue??(prompt("Verified value","")||"");if(!value.trim())return;}
          let reason="";if(action!=="reopen"){reason=prompt("Reason / source evidence","")||"";if(!reason.trim())return;}
          draft.decisions||={};
          const decisions=draft.decisions[f.id]||={};
          state.decisionUndo.push(JSON.parse(JSON.stringify(decisions)));
          for(const row of selected){if(action==="reopen")delete decisions[row.doc_key];else decisions[row.doc_key]={action,value,reason,fingerprint:row.fingerprint};}
          await runPreview();
        };
        const undo=button("Undo last decision",async()=>{if(!state.decisionUndo.length)return;draft.decisions[f.id]=state.decisionUndo.pop();await runPreview();});undo.disabled=!state.decisionUndo.length;
        actions.append(button("Assign value",()=>apply("assign")),button("Accept valid blank",()=>apply("accept_blank")),button("Reopen decision",()=>apply("reopen")),undo);
      };
      w.append(button("Run Live Preview",runPreview,"primary"),prevBox);
    }else if(state.step===6){
      textInput(w,"Excel Output Heading",f.heading||f.name,v=>f.heading=v,"Excel column heading");
      const cb=el("input");cb.type="checkbox";cb.checked=f.include_excel!==false;cb.onchange=()=>f.include_excel=cb.checked;
      const label=el("label"," Include in standard Excel output");label.prepend(cb);w.append(label);
      textInput(w,"Column position",f.position??100,v=>f.position=Number(v));
      w.append(el("label","Represent accepted blank as"),select([["","Blank"],["N/A","N/A"],["—","Dash"]],f.blank_display||"",v=>f.blank_display=v));
    }
    const wBar=toolbar(w);
    if(state.step>1)wBar.append(button("← Back",()=>{state.step--;rerender();}));
    if(state.step<6)wBar.append(button("Next →",()=>{
      if(state.step===1&&!String(f.name||"").trim())throw Error("Enter a classification name.");
      if(state.step===3&&["search_list","combined"].includes(f.method)&&!draft.search_lists.find(l=>l.id===f.search_list_id&&l.items.length))throw Error("Create or choose a search list with at least one name.");
      if(state.step===4&&f.requirement==="conditional"&&!f.applicability_conditions?.length)throw Error("Define when this field is required.");
      state.step++;state.maxStep=Math.max(state.maxStep,state.step);rerender();
    },"primary"));
    else wBar.append(button("Finish & Save Classification",async()=>{
      draft.fields=[...(draft.fields||[]).filter(x=>x.id!==f.id),f];
      await api("/api/classification/studio",draft);wizardState=null;
      notice("Classification saved as draft. Rescan and approve before Excel output changes.");await render();
    },"primary"));
    wBar.append(button("Cancel Wizard",()=>{wizardState=null;rerender();}));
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
    card("No pending proposal").append(el("p", s.approved_run?"The approved index is ready. Open Results to generate Excel.":"Scan source workbooks first."));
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
    const host=el("div");c.append(host);
    const grid=window.NmdcGrid.create(host,{rows:r.files,rowId:f=>f["Source File"],selectable:false,reorderable:true,initialActiveId:r.files[0]?.["Source File"],
      columns:[
        {key:"Accept Update?",label:"Accept",render:f=>{
          const cb=el("input");cb.type="checkbox";cb.checked=!!f["Accept Update?"];
          cb.setAttribute("aria-label","Accept update "+f["Source File"]);
          cb.onclick=e=>e.stopPropagation();
          cb.onchange=()=>{
            if(cb.checked&&f["Has Blocker"]){cb.checked=false;notice("Resolve the blocking issue or defer this file.");return;}
            if(cb.checked&&f["Change Type"]==="REMOVED"){
              const note=prompt("Confirm intentional removal and enter the reason","");
              if(!note?.trim()){cb.checked=false;return;}
              f["Owner Note"]=note;
            }
            f["Accept Update?"]=cb.checked;persistDraft();
          };return cb;
        }},
        {key:"Source File",label:"Workbook"},{key:"Project No.",label:"Project"},
        {key:"Change Type",label:"Change"},{key:"Added",label:"Added"},{key:"Modified",label:"Modified"},
        {key:"Removed",label:"Removed"},{key:"Has Blocker",label:"Blocked"},
        {key:"Owner Note",label:"Owner note",render:f=>{
          const note=el("input");note.placeholder="Owner note";note.value=f["Owner Note"]||"";
          note.onclick=e=>e.stopPropagation();note.oninput=()=>{f["Owner Note"]=note.value;persistDraft();};return note;
        }}
      ],
      bulkActions:[
        {label:"Accept selected eligible",onClick:({highlighted,api:g})=>{for(const f of r.files)if(highlighted.has(f["Source File"])&&f["Eligible For Bulk Accept"])f["Accept Update?"]=true;persistDraft();g.setRows(r.files);}},
        {label:"Defer selected",onClick:({highlighted,api:g})=>{for(const f of r.files)if(highlighted.has(f["Source File"]))f["Accept Update?"]=false;persistDraft();g.setRows(r.files);}}
      ],
      renderDetail:(detail,f)=>{
        detail.append(el("p",f["Source File"]+" · "+f["Change Type"]+(f["Has Blocker"]?" · Blocking issue":"")));
        if(f["Change Type"]==="REMOVED")detail.append(el("p","Keep unchecked to retain prior approved records. Checking requires an explicit removal reason.","muted"));
        const panel=el("details"), body=el("div");let pg=0;
        panel.append(el("summary","Inspect record differences"),body);
        async function draw(){
          const data=await api("/api/review-details?"+new URLSearchParams({run:r.run,source:f["Source File"],page:pg}));
          body.replaceChildren(el("p",data.count+" changed records"));
          const nav=toolbar(body);nav.append(button("Previous differences",()=>{pg=Math.max(0,pg-1);return draw();}),button("Next differences",()=>{if((pg+1)*50<data.count)pg++;return draw();}));
          for(const change of data.rows){
            const item=el("details");item.append(el("summary",change.type+" · "+change.identity));
            table(item,change.fields.map(k=>({Field:k,Before:change.before?.[k]??"",After:change.after?.[k]??""})),["Field","Before","After"]);
            const evidence=change.after||change.before||{};item.append(el("p",(evidence["Source File"]||"")+" · "+(evidence["Source Sheet"]||"")+" · Row "+(evidence["Source Row"]||"")));
            body.append(item);
          }
        }
        panel.ontoggle=()=>{if(panel.open)draw().catch(e=>notice(e.message));};detail.append(panel);
      }});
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
      button("Track repair in Support",()=>openHelpModal({flag_id:f["Flag ID"],run:r.run,code:f["Flag Code"],message:f["Plain-English Problem"]})),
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
    const expCheck=el("input");expCheck.type="checkbox";
    const expLabel=el("label"," Include optional macro-free DOCUMENT EXPLORER sheet");expLabel.prepend(expCheck);
    const planBox=el("div"),columnsBox=el("div"),profileBar=el("div");
    let latestPlan=null,selected=null,schema=null;
    const profileSelect=select([["","Default columns"],...Object.keys(s.settings.multisheet_profiles||{}).map(n=>[n,n])],s.settings.last_multisheet_profile||"",async v=>{
      const stored=s.settings.multisheet_profiles?.[v];
      expCheck.checked=!!stored?.explorer;
      await loadSchema(v);
    });
    const keys=[["INDEX","index_fields","index_rows"],["REVISION HISTORY","revision_fields","revision_rows"],["TRANSACTION HISTORY","transaction_fields","transaction_rows"]];
    function clearPlan(){latestPlan=null;planBox.replaceChildren(el("p","Preview the current column selection before generating.","muted"));download.disabled=true;}
    function params(){return new URLSearchParams({explorer:expCheck.checked?"1":"0",columns:JSON.stringify(selected)});}
    function drawColumns(){
      columnsBox.replaceChildren();
      for(const [title,key] of keys){
        const d=el("details");d.append(el("summary",title+" — "+selected[key].length+" columns"));
        const required=new Set(schema.mandatory_columns[key]);
        const ordered=[...selected[key],...schema.available_columns[key].filter(x=>!selected[key].includes(x))];
        for(const field of ordered){
          const line=el("div",undefined,"toolbar"),check=el("input");check.type="checkbox";check.checked=selected[key].includes(field);check.disabled=required.has(field);
          const label=el("label",field+(required.has(field)?" (required)":""));label.prepend(check);line.append(label);
          check.onchange=()=>{selected[key]=check.checked?[...selected[key],field]:selected[key].filter(x=>x!==field);clearPlan();drawColumns();};
          for(const [direction,text] of [[-1,"↑"],[1,"↓"]]){
            const move=button(text,()=>{const i=selected[key].indexOf(field),j=i+direction;if(i<0||j<0||j>=selected[key].length)return;[selected[key][i],selected[key][j]]=[selected[key][j],selected[key][i]];clearPlan();drawColumns();});
            move.disabled=!check.checked||(selected[key].indexOf(field)+direction<0)||(selected[key].indexOf(field)+direction>=selected[key].length);
            line.append(move);
          }d.append(line);
        }columnsBox.append(d);
      }
    }
    async function loadSchema(profile=""){
      clearPlan();const p=new URLSearchParams({explorer:expCheck.checked?"1":"0"});if(profile)p.set("profile",profile);
      schema=await api("/api/export-multisheet-plan?"+p);
      selected=Object.fromEntries(keys.map(([,key])=>[key,[...schema[key]]]));
      drawColumns();
      if(profile){const changes=Object.values(schema.unselected_columns||{}).flat(),missing=Object.values(schema.missing_profile_columns||{}).flat();if(changes.length||missing.length)columnsBox.prepend(el("p","Profile review: "+changes.length+" available unselected columns; "+missing.length+" unavailable saved columns.","muted"));}
    }
    const preview=button("2. Preview selected output",async()=>{
      latestPlan=await api("/api/export-multisheet-plan?"+params());
      planBox.replaceChildren(el("p","Snapshot: "+latestPlan.run+" · Documents: "+latestPlan.index_rows+" · Revisions: "+latestPlan.revision_rows+" · Transactions: "+latestPlan.transaction_rows+" · "+(latestPlan.preflight.fits_single_workbook?"Single workbook":"Partition required")));
      for(const [title,key,rows] of keys){const d=el("details");d.append(el("summary",title+" — first five rows"));table(d,latestPlan.sample[rows],latestPlan[key]);planBox.append(d);}
      if(latestPlan.ambiguity_flags?.length)planBox.append(el("p","Revision chronology warnings: "+latestPlan.ambiguity_flags.length+" — review before relying on latest values."));
      download.disabled=false;
    });
    const download=button("3. Generate & Save",async()=>{
      if(!latestPlan)throw Error("Preview current columns before generating.");
      const p=params();p.set("run",latestPlan.run);p.set("preview",latestPlan.preview);
      let filename="NMDC_DOCUMENT_INDEX.xlsx";
      if(!latestPlan.preflight.fits_single_workbook){if(!confirm("Confirm partitioned workbook ZIP with Master Directory?"))return;p.set("partition","confirmed");filename="NMDC_DOCUMENT_INDEX_PARTS.zip";}
      const blob=await api("/api/export-multisheet?"+p,undefined,true);
      const saved=await window.nmdcDesktopSaveDownload(blob,filename);
      if(saved.status==="cancelled"){notice("Export save cancelled. No file was written.");return;}
      if(saved.status!=="completed")throw Error(saved.error||"Export save failed.");
      notice("Saved "+saved.filename+"."+(saved.error?" "+saved.error:""));
      if(saved.receipt){const actions=toolbar(planBox);if(filename.endsWith(".xlsx"))actions.append(button("Open Excel",()=>window.nmdcDesktopOpenDelivered(saved.receipt,"open")));actions.append(button("Show folder",()=>window.nmdcDesktopOpenDelivered(saved.receipt,"folder")));}
    },"primary");
    expCheck.onchange=clearPlan;download.disabled=true;
    profileBar.append(el("span","1. Select information"),profileSelect,button("Save profile",async()=>{
      const name=prompt("Multi-sheet export profile name",profileSelect.value);if(!name)return;
      await api("/api/multisheet-profile",{name,columns:selected,explorer:expCheck.checked});notice("Profile saved.");await render();
    }));
    msCard.append(profileBar,expLabel,columnsBox,preview,download,planBox);
    if(s.settings.last_multisheet_profile)expCheck.checked=!!s.settings.multisheet_profiles?.[s.settings.last_multisheet_profile]?.explorer;
    await loadSchema(s.settings.last_multisheet_profile||"");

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
    const uCard = card("Update Existing Workbook");
    uCard.append(el("p","Inspect the original workbook and review changes before updating. Compatible managed tables retain existing user cells, formulas, formatting and unrelated workbook parts. Unsupported structural changes require a separate data-only copy; the original is protected.","muted"));
    const pathInp=el("input");pathInp.placeholder="Existing NMDC workbook path";
    const infoBox=el("div");
    let inspected=null;
    const polSel=select([["keep_approved","Use approved index values"],["preserve_user_edits","Preserve prior values in separate columns (copy only)"]],"keep_approved",()=>clearPreview());
    const modeSel=select([["versioned_copy","Separate data-only XLSX copy"]],"versioned_copy",()=>{applyBtn.disabled=!inspected?.tokens?.[modeSel.value];});
    const applyBtn=button("2. Apply confirmed update",async()=>{
      if(!inspected?.tokens?.[modeSel.value])throw Error("Inspect the workbook first.");
      const message=modeSel.value==="update"?"Update the compatible existing managed tables? A verified backup is created before replacement.":"Create a separate data-only copy? Formulas, formatting, macros and advanced workbook features may not carry over. The original is unchanged.";
      if(!confirm(message))return;
      const res=await api("/api/export-update",{path:pathInp.value,mode:modeSel.value,reconcile_policy:polSel.value,preview:inspected.tokens[modeSel.value]});
      infoBox.replaceChildren(el("p","Saved: "+res.output_path),el("p","Backup: "+res.backup_path),el("p","Archived notes: "+res.archived_orphans_count+" · Changed managed values: "+res.managed_conflicts_count));
      inspected=null;applyBtn.disabled=true;notice("Workbook update completed.");
    },"primary");
    function clearPreview(){inspected=null;applyBtn.disabled=true;infoBox.replaceChildren();}
    pathInp.oninput=clearPreview;applyBtn.disabled=true;
    const uBar=toolbar(uCard);
    uBar.append(button("1. Inspect & preview",async()=>{
      clearPreview();
      const result=await api("/api/export-inspect",{path:pathInp.value,compare:true,reconcile_policy:polSel.value});
      inspected=result;
      infoBox.append(el("p",result.reason));
      if(result.status==="UNSUPPORTED")return;
      modeSel.replaceChildren();
      for(const [key,label] of [["update","Update existing workbook"],["versioned_copy","Create separate data-only copy"]]){
        if(result.tokens?.[key]){const opt=el("option",label);opt.value=key;modeSel.append(opt);}
      }
      table(infoBox,Object.entries(result.counts||{}).map(([name,v])=>({Sheet:name,Existing:v.existing,Added:v.added,Removed:v.removed,"Changed cells":v.changed_cells})),["Sheet","Existing","Added","Removed","Changed cells"]);
      if(result.differences?.length){
        const details=el("details");details.append(el("summary","Inspect changed values ("+result.changed_cells+(result.differences_truncated?"; first 200 shown":"")+")"));
        table(details,result.differences,["sheet","key","field","existing_value","approved_value"]);infoBox.append(details);
      }
      applyBtn.disabled=!result.tokens?.[modeSel.value];
    }),applyBtn);
    uCard.append(el("label","Workbook path"),pathInp,el("label","Conflict policy"),polSel,el("label","Delivery method"),modeSel,uBar,infoBox);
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
    const allRows=rows.map((r,i)=>({...r,_rowId:"h-"+i}));
    const controls=toolbar(c), host=el("div");
    const operation=select([["","All operations"],...Array.from(new Set(rows.map(r=>r.operation))).sort().map(x=>[x,x])],"",()=>applyHistoryFilters());
    const stateFilter=select([["","All statuses"],...Array.from(new Set(rows.map(r=>r.status))).sort().map(x=>[x,x])],"",()=>applyHistoryFilters());
    operation.setAttribute("aria-label","History operation filter");
    stateFilter.setAttribute("aria-label","History status filter");
    const from=el("input"),to=el("input");from.type="date";to.type="date";
    from.setAttribute("aria-label","History from date");to.setAttribute("aria-label","History to date");
    from.onchange=to.onchange=()=>applyHistoryFilters();
    const count=el("span",rows.length+" matching operations","muted");
    controls.append(operation,stateFilter,el("span","From"),from,el("span","To"),to,button("Clear history filters",()=>{operation.value=stateFilter.value=from.value=to.value="";applyHistoryFilters();}),count);
    c.append(host);
    const grid=window.NmdcGrid.create(host, {
      rows: allRows,
      rowId: r => r._rowId,selectable:false,reorderable:true,
      columns: [
        { key: "at", label: "Date / Time" },
        { key: "operation", label: "Operation" },
        { key: "ref", label: "Run / Ref" },
        { key: "description", label: "Description" },
        { key: "status", label: "Status" },
      ],
      renderDetail:(detail,r)=>{
        table(detail,[{Field:"Reference",Value:r.ref},{Field:"Description",Value:r.description},
          {Field:"Status",Value:r.status},{Field:"Historical output",Value:r.historical_export_path||"Not recorded"},
          {Field:"Note",Value:r.Note||""}],["Field","Value"]);
        if(r.snapshot_id&&s.approved_run&&r.snapshot_id!==s.approved_run&&r.operation==="APPROVED"){
          detail.append(button("Compare with current index",async()=>{
            const cmp=await api("/api/history/compare?"+new URLSearchParams({a:r.snapshot_id,b:s.approved_run}));
            table(detail,[{Added:cmp.added_documents,Modified:cmp.changed_documents,Removed:cmp.removed_documents,"Event difference":cmp.events_delta}],["Added","Modified","Removed","Event difference"]);
            showConfigComparison(detail,cmp);
          }),button("Restore as new snapshot",async()=>{
            const typed=prompt("This creates a new approved version from the selected snapshot, preserves history, and requires a rescan for subsequent changes. Type RESTORE to confirm.");
            if(typed!=="RESTORE")return;
            const result=await api("/api/restore-snapshot",{run_id:r.snapshot_id,confirm:typed});
            notice("Restored as "+result.run_id+"; backup verified.");await render();
          }));
        }
      },
    });
    function applyHistoryFilters(){
      if(from.value&&to.value&&from.value>to.value){notice("History end date must not precede its start date.");return;}
      const filtered=allRows.filter(r=>{
        if(operation.value&&r.operation!==operation.value)return false;
        if(stateFilter.value&&r.status!==stateFilter.value)return false;
        if(!from.value&&!to.value)return true;
        const match=String(r.at||"").match(/^\d{4}-\d{2}-\d{2}/);
        if(!match)return false;
        const day=match[0];return (!from.value||day>=from.value)&&(!to.value||day<=to.value);
      });
      grid.setRows(filtered);count.textContent=filtered.length+" matching operations";
    }
  } else {
    table(c, rows, rows.length ? Object.keys(rows[0]) : ["operation", "ref", "status"]);
  }

  function showConfigComparison(parent,comparison){
    const names={parser_version:"Parser version",extraction_configuration:"Extraction rules",classification_studio:"Classification Studio",custom_fields:"Custom fields"};
    const states={CHANGED:"Changed",UNCHANGED:"Unchanged",NOT_PINNED:"Historical evidence unavailable"};
    const items=Object.entries(comparison.configuration||{}).map(([k,v])=>({Configuration:names[k]||k,Status:states[v.status]||v.status}));
    if(items.length){parent.append(el("p","Configuration comparison (separate from record changes)","muted"));table(parent,items,["Configuration","Status"]);}
  }
  // Snapshot compare (R24)
  const cmpCard = el("details",undefined,"card");cmpCard.append(el("summary","Compare other approved snapshots"));content.append(cmpCard);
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
    showConfigComparison(cmpOut,res);
  }), cmpOut);

  const drafts = await api("/api/draft-history");
  if (seq !== sequence) return;
  const h = el("details",undefined,"card");h.append(el("summary","Historical review drafts — read only"));content.append(h);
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
      for(const report of reg.reports.filter(x=>x.installation&&!x.retry_verified))rCard.append(button("Verify completed retry: "+report.report_id,async()=>{const result=await api("/api/support/verify-retry",{report_id:report.report_id});await render();notice("Verified retry "+result.retry_evidence.run+" for "+result.report_id);}));
    } else {
      rCard.append(el("p", "No support reports generated yet.", "muted"));
    }
    return;
  }

  if (settingsTab === "updates") {
    const uCard = card("Inspect update package integrity (not trusted installation)");
    const uPath = el("input"); uPath.placeholder = "Full path to update .zip package";
    const uOut = el("div");
    uCard.append(uPath, button("Verify Package Integrity", async () => {
      const res = await api("/api/support/verify-update", { path: uPath.value.trim() });
      uOut.replaceChildren(el("p", "Checksums matched: " + res.files_verified + " file(s). Version: " + res.version + ". Publisher trust and installed-version compatibility are not verified; installation is unavailable."));
    }, "primary"), uOut);
    const reports=await api("/api/support/reports");
    const eligible=reports.reports.filter(x=>x.retry_target&&!x.retry_verified);
    const install=card("Install data-only parser profile repair");
    install.append(el("p","Executable updates are not installed here. Obtain the expected SHA-256 independently from the reviewed repair record; do not copy it from the untrusted ZIP.","muted"));
    const reportId=select([["","Select tracked support report"],...eligible.map(x=>[x.report_id,x.report_id+" — "+x.title])],"",()=>{});
    const digest=el("input");digest.placeholder="Independently trusted package SHA-256";
    const consent=el("input");consent.type="checkbox";
    const consentLabel=el("label","I reviewed the repair evidence and authorize this configuration-only change");consentLabel.prepend(consent);
    install.append(reportId,digest,consentLabel,button("Install verified profile configuration",async()=>{
      const res=await api("/api/support/install-profile",{path:uPath.value.trim(),report_id:reportId.value,expected_sha256:digest.value.trim(),confirm:consent.checked});
      notice("Configuration installed for "+res.report_id+". Run extraction again, then verify the completed retry in Support.");
      await render();
    },"primary"));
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
if ($("toggle-sidebar")) $("toggle-sidebar").onclick = () => { document.body.classList.toggle("sidebar-collapsed"); };
if ($("help-report")) $("help-report").onclick = openHelpModal;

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
