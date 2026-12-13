"use strict";

const $ = id => document.getElementById(id);
const content = $("content");

let token = location.hash.slice(1) || sessionStorage.getItem("nmdc-session") || "";
if (location.hash) {
  sessionStorage.setItem("nmdc-session", token);
  history.replaceState(null, "", location.pathname);
}

let page = "Documents";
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
let groupEdit=null;
let classTab = "columns";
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

function renderStepper(workflow = currentStatus.workflow) {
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
  for (const [index, st] of stages.entries()) {
    const nav = document.querySelector('nav [data-page="'+st.id+'"]');
    nav.disabled = st.accessible === false || st.status === "faded";
    nav.title = st.status === "faded" ? "Switch to Update to use the previous index." : st.reason || st.id;
    if(st.id==="Files"&&!nav.disabled&&workflow?.pending)nav.title="Review pending changes before scanning again.";
    if(st.id==="Review")nav.classList.toggle("attention",st.status==="attention"||!!workflow?.pending);
    const cls = "step " + (st.id === page ? "current" : st.status || st.state || "pending");
    const b = button(st.label, () => navigate(st.id), cls);
    b.disabled = nav.disabled;
    b.title = nav.title;
    b.dataset.number = st.status === "completed" ? "✓" : String(index + 1);
    if (st.id === page) b.setAttribute("aria-current","step");
    host.append(b);
  }
}

async function status() {
  currentStatus = await api("/api/status");
  $("status").textContent = currentStatus.job.status==="running" ? "Scanning · "+(currentStatus.job.phase||"Starting") :
    currentStatus.settings.workflow_mode==="new"&&currentStatus.approved_run ? "New index in progress · previous index preserved" :
    currentStatus.approved_run ? "Approved index · "+currentStatus.events.toLocaleString()+(currentStatus.events===1?" transaction":" transactions") : "Local workspace · Original files stay unchanged";
  const identity=currentStatus.package||{};
  const build=$("build-identity");if(build){build.textContent=identity.revision?"Build "+identity.revision.slice(0,12):identity.kind||"Unidentified build";build.title=(identity.contract||"Unspecified UX contract")+(identity.revision?" · "+identity.revision:"");}
  const dark=currentStatus.settings.theme==="dark";
  document.body.classList.toggle("dark",dark);
  $("theme-toggle").textContent=dark?"Light mode":"Dark mode";
  document.body.classList.toggle("compact", currentStatus.settings.density === "compact");
  return currentStatus;
}

async function navigate(p) {
  clearTimeout(timer);
  rowRequest++;
  const saved = await window.nmdcFlushPendingSaves();
  if (!saved.ok) throw Error("Could not retain review edits. " + saved.error);
  dirty = false;
  if(p==="Classification"&&!wizardState&&!groupEdit)classTab="columns";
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
  $("title").textContent = ({Classification:"Grouping columns",Dashboard:"Source folders",Files:"Update index",Results:"Export",Review:"Review changes",History:"Activity history"})[p]||p;
  window.scrollTo(0,0);
  content.dataset.page = p;
  document.querySelectorAll("nav button").forEach(b => {
    if (b.dataset.page === p) b.setAttribute("aria-current","page");
    else b.removeAttribute("aria-current");
  });
  document.querySelectorAll("nav button").forEach(b => b.classList.toggle("active", b.dataset.page === p));
  notice("");
  content.replaceChildren();
  await render();
}

function openHelpModal(target = null) {
  const existing = document.getElementById("support-modal");
  if (existing) existing.remove();
  const overlay = el("dialog", undefined, "modal-overlay");
  overlay.setAttribute("aria-label","Report an issue");
  overlay.onclose=()=>overlay.remove();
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
  overlay.showModal();
  titleInp.focus();
}

async function renderDashboard(s, seq) {
  const metrics = s.job.status === "running" ? null : await api("/api/dashboard");
  if (seq !== sequence) return;
  renderStepper(metrics?.workflow || s.workflow);
  if (!metrics) {
    const job = card("Processing source files");
    job.append(el("p", s.job.phase || "Starting"));
    if (s.job.total > 0) {
      const meter = el("progress");
      meter.max = s.job.total;
      meter.value = s.job.current;
      job.append(meter, el("span", " " + s.job.current + " of " + s.job.total));
    }
    job.append(button("View progress and cancellation options", () => navigate("Files"), "primary"));
    return;
  }

  const mode = metrics?.workflow?.workflow_mode || s.settings.workflow_mode || (s.approved_run?"update":"new");
  const modeCard = card("Choose your workflow");
  if (metrics.proposed.run) {
    const proposal = el("div",undefined,"proposal");
    const p = metrics.proposed;
    proposal.append(el("strong","Pending review"), el("span",p.files+" affected files · "+p.flags+" flags"),
      button("Continue review →",()=>navigate("Review"),"primary"));
    modeCard.prepend(proposal);
  }
  const modeRow = el("div", undefined, "mode-row");
  const newBtn = button("New Search (fresh source selection)", async () => {
    await api("/api/workflow-mode", { mode: "new" });
    await render();
  }, mode === "new" ? "primary" : "");
  const updBtn = button("Update Existing Index (incremental from approved snapshot)", async () => {
    await api("/api/workflow-mode", { mode: "update" });
    await render();
  }, mode === "update" ? "primary" : "");
  updBtn.disabled=!s.approved_run || Boolean(metrics.proposed.run && mode !== "update");
  newBtn.disabled=Boolean(metrics.proposed.run && mode !== "new");
  if(!s.approved_run)updBtn.title="Approve an initial index or import a verified existing workspace first.";
  // R04: separate workflow choices, with concise labels and explanations.
  // Keep the existing callbacks and accessible names for compatibility.
  for (const [btn, label, description, selected] of [
    [newBtn, "New Search", "Start a new index with a fresh source selection.", mode === "new"],
    [updBtn, "Update Existing Index", s.approved_run ? "Reuse approved sources and process changes." : "Available after your first approval.", mode === "update"],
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

  const portfolioCard = card("Project portfolio");
  if(mode==="new" && !metrics.proposed.run) portfolioCard.classList.add("faded");
  const bar = toolbar(portfolioCard);
  const pick = select([["approved","Approved index"],["staged","Staged before decisions"]],metrics.proposed.run?"staged":"approved",drawPortfolio);
  pick.setAttribute("aria-label","Portfolio version");
  pick.options[1].disabled=!metrics.proposed.run;
  const search = el("input");
  search.type="search";
  search.placeholder="Filter projects…";
  search.setAttribute("aria-label","Filter projects");
  const count = el("strong");
  const summary = el("p",undefined,"muted");
  const host = el("div");
  bar.append(pick, search, count);
  portfolioCard.append(summary,host);
  if (!s.approved_run && !metrics.proposed.run) bar.hidden=true;
  function drawPortfolio(){
    const view = pick.value==="staged" ? metrics.proposed : metrics;
    const {projects,main_groups:groups}=view.portfolio;
    const q=search.value.trim().toLowerCase();
    const rows=projects.filter(r=>(r.project_no+" "+r.project_name).toLowerCase().includes(q));
    count.textContent=rows.length+" of "+projects.length+" projects";
    host.replaceChildren();
    summary.textContent=pick.value==="staged"
      ? "Before file decisions. Changes from approved totals — "+["documents","revisions","events"].map(k=>{
          const delta=view[k]-metrics[k];
          return (delta>0?"+":"")+delta.toLocaleString()+" "+k;
        }).join(" · ")
      : projects.length ? "Counts from the last approved index." : "Approve your first review to see project totals here.";
    if(!rows.length){
      if(q) host.append(el("p","No matching projects."));
      return;
    }
    const flat=rows.map(r=>({"Project No.":r.project_no,"Project Name":r.project_name===r.project_no?"—":r.project_name,
      Documents:r.documents,Revisions:r.revisions,Events:r.events,...Object.fromEntries(groups.map(g=>["Group · "+g,r.groups[g]||0]))}));
    table(host,flat,Object.keys(flat[0]));
  }
  search.oninput=drawPortfolio;
  drawPortfolio();
  if(metrics.documents){
    const charts=el("div",undefined,"charts"+(mode==="new"?" faded":""));
    content.append(charts);
    for(const [field,rows] of Object.entries(metrics.groups)){
      const chart=card("Documents by "+field,charts);
      for(const row of rows){
        const line=button("",()=>{
          registerState={run:s.approved_run,q:"",filters:{[field]:[row.value==="UNCLASSIFIED"?"":row.value]},sort:"Document No.",desc:false,page:0,selected:""};
          return navigate("Documents");
        },"distribution");
        line.disabled=mode==="new"||Boolean(metrics.proposed.run)||Boolean(wizardState);
        line.title=line.disabled?"Chart shows the previous approved snapshot":"Inspect matching documents";
        const meter=el("progress");
        meter.max=Math.max(1,metrics.documents);
        meter.value=row.count;
        meter.setAttribute("aria-label",row.value);
        line.append(el("span",row.value),meter,el("strong",row.count.toLocaleString()));
        chart.append(line);
      }
    }
  }
}

async function renderFiles(s, seq) {
  renderStepper();
  const c = card("Discovery & extraction");
  const bar = toolbar(c);
  const next = button("Continue to Classification →", () => navigate("Classification"));
  const canContinue = s.job.status !== "running" && !s.settings.requires_rescan &&
    s.workflow?.stages.find(stage=>stage.id==="Classification")?.accessible !== false;
  next.disabled = !canContinue;
  if (next.disabled) next.title = "Complete a scan first.";
  const scanBtn = button("Incremental scan", async () => { await api("/api/scan", { full: false }); await render(); }, "primary");
  const fullBtn = button("Full rescan", async () => { await api("/api/scan", { full: true }); await render(); });
  for (const x of [scanBtn, fullBtn]) x.disabled = s.job.status === "running";
  bar.append(
    button("Refresh discovery", () => render()),
    scanBtn,
    fullBtn,
    next
  );

  if(s.workflow.pending){
    const resume=el("div",undefined,"proposal");
    resume.append(el("strong","Changes waiting for review"),button("Resume review",()=>navigate("Review"),"primary"));
    c.prepend(resume);
  }
  const j = s.job.status === "running" ? card("Processing job") : c;
  j.append(el("p", "Status: " + s.job.status + (s.job.phase ? " · " + s.job.phase : "")));
  if (s.job.message) j.append(el("p", s.job.message, "muted"));
  if (s.job.status === "running") {
    const meter = el("progress");
    meter.setAttribute("aria-label", s.job.phase || "Processing workbooks");
    if (s.job.total > 0) {
      meter.max = s.job.total;
      meter.value = s.job.current || 0;
      j.append(el("p", meter.value + " of " + meter.max + " in this stage"));
    }
    j.append(meter, button("Cancel scan", async () => {
      await api("/api/cancel", {});
      notice("Cancellation requested; stopping at next safe boundary.");
    }));
    return;
  }

  // Read-only discovery preview
  scanBtn.disabled = fullBtn.disabled = true;
  let disc;
  try { disc = await api("/api/discover"); }
  catch (err) {
    if (seq === sequence) c.append(el("p", "Discovery failed. Refresh to retry. " + err.message));
    return;
  }
  if (seq !== sequence) return;
  const unavailable = disc.files.some(f => f.status === "SOURCE_UNAVAILABLE");
  const noScan = unavailable || (!disc.files.length && !s.approved_run);
  scanBtn.disabled = fullBtn.disabled = noScan;
  if (unavailable) c.append(el("p", "Reconnect unavailable source folders before scanning. Prior records are retained."));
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
    dCard.append(el("p", "Check workbooks to include them in scans. Saving changes future scans. Review any removal of approved records separately.", "muted"));
    let saveSelection, pending=false;
    const updatePending=ids=>{
      pending=ids.size!==initial.size||[...ids].some(id=>!initial.has(id));
      scanBtn.disabled=fullBtn.disabled=pending||noScan;
      next.disabled=pending||!canContinue;
      if(saveSelection)saveSelection.disabled=!pending;
      if(pending)notice("Save the file selection before scanning.");
      else if($("notice").textContent==="Save the file selection before scanning.")notice("");
    };
    const grid=window.NmdcGrid.create(host, {
      label:"discovered workbooks",facets:["status","group"],rows:disc.files,rowId:r=>r.id,canCheck:eligible,initialChecked:[...initial],reorderable:true,
      columns:[
        {key:"filename",label:"Workbook"},{key:"project",label:"Project"},{key:"group",label:"Main group"},
        {key:"modified",label:"Modified date"},{key:"status",label:"Status"},{key:"approved_rows",label:"Approved events"},{key:"relative_path",label:"Relative path"}
      ],
      onCheckedChange:updatePending,
      onDeleteKey:(ids,g)=>{
        const visible=new Set(g.visibleRows().map(row=>row.id));
        g.setChecked([...g.getChecked()].filter(id=>!visible.has(id)||!ids.has(id)));
      },
      renderDetail:(detail,r)=>detail.append(el("p",r.source_root+" / "+r.relative_path),el("p",r.reason||"Ready"),
        button("Inspect workbook",()=>openDrawer(r.filename,[
          el("h3",r.status),el("p",r.reason||"Ready"),el("p",r.source_root+" / "+r.relative_path),
          el("p","Project "+r.project+" · "+r.group),el("p","Modified "+r.modified),
          el("p",r.approved_rows+" approved events")])) )
    });
    saveSelection=button("Save file selection",async()=>{
      const checked=grid.getChecked();
      const choices=disc.files.filter(r=>eligible(r)&&checked.has(r.id)!==initial.has(r.id)).map(r=>({source:r.relative_path,include:checked.has(r.id),note:checked.has(r.id)?"":"Excluded using Files table; review existing contributions separately."}));
      host.inert=actions.inert=true;
      try {
        await api("/api/source-choice",{choices});
        if(seq===sequence){notice("File selection saved. Run scan to stage the proposal.");await render();}
      } finally { host.inert=actions.inert=false; }
    },"primary");
    saveSelection.disabled=true;
    function setVisible(include, selectedOnly) {
      const checked=grid.getChecked(), selected=grid.getHighlighted();
      for(const row of grid.visibleRows()) {
        if(eligible(row)&&(!selectedOnly||selected.has(row.id))) {
          if(include)checked.add(row.id);else checked.delete(row.id);
        }
      }
      grid.setChecked(checked);
    }
    actions.append(button("Include selected",()=>setVisible(true,true)),
      button("Exclude selected",()=>setVisible(false,true)),
      button("Clear visible",()=>setVisible(false,false)),
      button("Invert visible",()=>grid.invertChecked()),saveSelection);
  } else {
    dCard.append(el("p", "No workbooks found. Check the locations in Source folders.", "muted"));
  }

  // Coverage verification summary
  let cov = null;
  try { cov = await api("/api/coverage"); }
  catch (err) {
    if (seq === sequence) card("Coverage unknown").append(el("p", "Could not verify coverage. " + err.message));
  }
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
    if(cov.issues && s.workflow?.stages.find(stage=>stage.id==="Review")?.status==="ready")
      covCard.append(button("Review extraction issues",()=>{reviewTab="issues";return navigate("Review");}));
    for(const w of cov.workbooks.filter(x=>x.flags?.length || x.worksheets?.some(s=>s.issues?.length))){
      const details=el("details");details.append(el("summary",w.source_file+" — "+w.coverage_status));
      const rows=w.worksheets.flatMap(s=>(s.issues||[]).map(i=>({Worksheet:s.worksheet,Cell:i.cell,Row:i.row,Code:i.code,Expected:i.expected,Actual:i.actual})));
      if(rows.length)table(details,rows,["Worksheet","Cell","Row","Code","Expected","Actual"]);
      if(w.flags?.length)table(details,w.flags,["Flag Code","Worksheet Name","Source Cell","Expected","Actual","Affected Count","Recommended User Action"]);
      covCard.append(details);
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

let advancedColumn=null;
async function renderGrouping(s,seq){
  const [original,studio]=await Promise.all([api("/api/custom-fields"),api("/api/classification/studio")]);
  if(seq!==sequence)return;
  const root=el("div",undefined,"grouping");content.append(root);
  const clone=x=>JSON.parse(JSON.stringify(x));
  const key=x=>x.trim().toLowerCase();
  function newRule(){
    return {"Enabled?":true,"Field Name":"","Keyword / Pattern":"","Result":"","Match Type":"CONTAINS","Priority":"10","Notes":""};
  }
  function edit(index=-1,name="",examples=[]){
    const field=original.fields[index];
    groupEdit={original,index,field:field?clone(field):{"Enabled?":true,"Field Name":name,"Search In":"Document Title","Match Behavior":"FIRST","Separator":" | ","Notes":""},
      rules:field?clone(original.mappings.filter(m=>key(m["Field Name"])===key(field["Field Name"]))):examples.map(([word,value])=>({...newRule(),"Keyword / Pattern":word,Result:value}))};
    if(!groupEdit.rules.length)groupEdit.rules.push(newRule());
    draw();
  }
  function advanced(id){
    advancedColumn=id;classTab="studio";return render();
  }
  function home(){
    const intro=card("",root);intro.classList.add("group-intro");
    const copy=el("div");
    copy.append(el("h2","My columns"),el("p","Group documents by the words in their titles, numbers or file names. Your columns also appear in Excel."));
    intro.append(copy,button("+ Add column",()=>edit(),"primary"));
    if(s.settings.requires_rescan){
      const canScan=s.workflow.stages.some(x=>x.id==="Files"&&x.accessible);
      root.append(button(canScan?"Update index to apply saved changes":"Choose source folders",()=>navigate(canScan?"Files":"Dashboard")));
    }
    const list=card("",root);
    function item(name,hint,fn){
      const line=el("div",undefined,"group-item"),label=el("div");
      label.append(el("strong",name),el("div",hint,"muted"));
      const change=button("Edit",fn);change.setAttribute("aria-label","Edit "+name);
      line.append(label,change);list.append(line);
    }
    original.fields.forEach((f,i)=>{
      const name=f["Field Name"],entries=original.mappings.filter(m=>key(m["Field Name"])===key(name)&&m["Enabled?"]);
      item(name,(f["Enabled?"]?f["Search In"]:"Disabled")+" · "+[...new Set(entries.map(m=>m.Result||m["Keyword / Pattern"]))].slice(0,5).join(" / "),()=>edit(i));
    });
    for(const f of studio.studio.fields)item(f.heading||f.name,"Advanced column"+(f.include_excel===false?" · Excluded from Excel":""),()=>advanced(f.id));
    if(!list.children.length)list.remove();
    const ideas=card("Start with an example",root);
    const tiles=el("div",undefined,"column-ideas");ideas.append(tiles);
    for(const [name,pairs] of [["Work type",[["lifting","Lifting"],["installation","Installation"],["survey","Survey"]]],["Asset",[["pipeline","Pipeline"],["cable","Cable"],["jacket","Jacket"]]],["Deliverable",[["drawing","Drawing"],["procedure","Procedure"],["report","Report"]]]]){
      const tile=button("",()=>edit(-1,name,pairs));tile.append(el("strong",name),el("span",pairs.map(x=>x[1]).join(" · "),"muted"));tiles.append(tile);
    }
    const more=el("details");more.append(el("summary","More options"),button("Advanced columns",()=>advanced(null)),button("Previous versions",()=>{classTab="history";return render();}));
    root.append(more);
  }
  function draw(){
    root.replaceChildren();
    if(!groupEdit){home();return;}
    const state=groupEdit,{field,rules,index}=state;
    const layout=el("div",undefined,"group-layout");root.append(layout);
    const form=card(index<0?"Add a grouping column":"Edit grouping column",layout);
    const preview=card("Preview",layout);
    let version=0;
    const feedback=el("p",undefined,"muted");feedback.setAttribute("role","status");
    const result=el("div");preview.append(feedback,result);
    function changed(){version++;result.replaceChildren();feedback.textContent="Preview to check which documents match.";}
    changed();
    function input(obj,k,hint,label){
      const x=el("input");x.placeholder=hint;x.value=obj[k];x.setAttribute("aria-label",label);
      x.oninput=()=>{obj[k]=x.value;changed();};return x;
    }
    function control(label,x,where=form){
      const wrap=el("label",label,"group-control");wrap.append(x);where.append(wrap);
    }
    const name=input(field,"Field Name","e.g. Work type","Column name");control("Column name",name);
    const sources=["Document Title","Document No.","Company Document No.","Source File","Source Sheet","ALL TEXT"];
    const source=field["Search In"];
    if(!sources.includes(source))sources.push(source);
    control("Look in",select(sources.map(v=>[v,v==="ALL TEXT"?"All text":v]),source,v=>{field["Search In"]=v;changed();}));
    const labels=el("div",undefined,"group-pair");labels.append(el("strong","If text contains"),el("strong","Use this group"));form.append(labels);
    rules.forEach((r,i)=>{
      const line=el("div",undefined,"group-pair");
      const remove=button("×",()=>{rules.splice(i,1);draw();});remove.setAttribute("aria-label","Remove match "+(i+1));
      line.append(input(r,"Keyword / Pattern","e.g. lifting","Find text "+(i+1)),input(r,"Result","e.g. Lifting","Group name "+(i+1)),remove);
      form.append(line);
      if(r["Match Type"]!=="CONTAINS"||!r["Enabled?"])form.append(el("span",r["Enabled?"]?r["Match Type"]:"Match disabled","muted"));
    });
    form.append(button("+ Add match",()=>{rules.push(newRule());draw();root.querySelectorAll(".group-pair input")[rules.length*2-2].focus();}));
    const options=el("details");options.append(el("summary","Matching options"));
    control("When several groups match",select([["FIRST","First match"],["ALL UNIQUE","All matching groups"]],field["Match Behavior"],v=>{field["Match Behavior"]=v;changed();}),options);
    control("Separate groups with",input(field,"Separator"," | ","Group separator"),options);
    function enabled(obj,label,where){
      const check=el("input");check.type="checkbox";check.checked=obj["Enabled?"];check.onchange=()=>{obj["Enabled?"]=check.checked;changed();};
      const l=el("label"," "+label);l.prepend(check);where.append(l);
    }
    enabled(field,"Use this column",options);
    rules.forEach((r,i)=>{
      const line=el("div",undefined,"group-rule");enabled(r,"Match "+(i+1),line);
      const type=select(["CONTAINS","ALL TERMS","EXACT","WILDCARD"].map(k=>[k,k]),r["Match Type"],v=>{r["Match Type"]=v;changed();});
      type.setAttribute("aria-label","Match type "+(i+1));line.append(type,input(r,"Priority","Priority","Priority "+(i+1)));options.append(line);
    });
    options.append(el("p","Lower priority numbers run first. Equal priorities follow the order above.","muted"));form.append(options);
    function build(remove=false){
      const config=clone(state.original),old=config.fields[index]?.["Field Name"],title=field["Field Name"].trim();
      if(!remove&&(!title||!rules.length||rules.some(r=>!r["Keyword / Pattern"].trim())))throw Error("Enter a column name and text for each match.");
      if(old){
        config.mappings=config.mappings.filter(m=>key(m["Field Name"])!==key(old));
        for(const f of config.fields){
          const parts=f["Search In"].split(/([;,])/);
          if(!parts.some(x=>key(x)===key(old)))continue;
          if(remove||/[;,]/.test(title))throw Error("Update the dependent column "+f["Field Name"]+" first.");
          f["Search In"]=parts.map(x=>key(x)===key(old)?title:x).join("");
        }
      }
      if(remove)config.fields.splice(index,1);
      else{
        config.fields[index<0?config.fields.length:index]={...field,"Field Name":title};
        config.mappings.push(...rules.map(r=>({...r,"Field Name":title})));
      }
      return config;
    }
    const bar=toolbar(form);
    async function save(remove=false){
      const config=build(remove);
      if(remove&&!confirm("Remove this grouping column and its matches?"))return;
      await api("/api/grouping-save",{original:state.original,config});
      if(groupEdit!==state)return;
      groupEdit=null;
      registerState.run="";
      if(page!=="Classification")return;
      await render();
      notice((remove?"Column removed.":"Column saved.")+(currentStatus.settings.requires_rescan?" Update the index and approve the changes.":""));
    }
    const run=button("Preview matches",async()=>{
      const ticket=++version,config=build();
      feedback.textContent="Checking documents…";
      try{
        const r=await api("/api/grouping-preview",{config,name:field["Field Name"].trim()});
        if(version!==ticket)return;
        feedback.textContent=r.total?r.matched.toLocaleString()+" of "+r.total.toLocaleString()+" documents matched":"Scan registers to preview your groups. You can save the column now.";
        result.replaceChildren();
        for(const [group,n] of r.groups){
          const pair=el("div",undefined,"group-item");pair.append(el("strong",group),el("span",n.toLocaleString()));result.append(pair);
        }
        if(r.samples.length)result.append(el("h4","Example documents"));
        for(const [no,title,value] of r.samples){
          const sample=el("div",undefined,"group-sample");sample.append(el("strong",value),el("div",no+" · "+title,"muted"));result.append(sample);
        }
      }catch(e){if(version===ticket)feedback.textContent=e.message;}
    });
    bar.append(run,button("Save column",()=>save(),"primary"),button("Cancel",()=>{groupEdit=null;return render();}));
    if(index>=0)bar.append(button("Remove column",()=>save(true)));
    if(!field["Field Name"])name.focus();
  }
  draw();
}

async function renderClassification(s, seq) {
  renderStepper();
  if(classTab==="columns")return renderGrouping(s,seq);
  if(!wizardState)content.append(button("← My columns",()=>{classTab="columns";return render();}));

  if (classTab === "studio") {
    // The summary endpoint evaluates every classification across the index.
    // Reuse the original config while editing and recheck it before saving.
    const data = wizardState ? {studio:wizardState.base} : await api("/api/classification/studio");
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
      wizardState = {step, maxStep:field ? 6 : 1, selectedRule:0, base:st, studio:clone(st),
        field:field ? clone(field) : {id:"fld-"+Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,7),
          name:"",heading:"",method:"conditional_rules",search_fields:["Document Title"],requirement:"optional",
          enabled:true,include_excel:true,position:100,blank_display:"",rules:[newRule()]}};
      rerender();
    };
    function dependents(field) {
      const heading=field.heading||field.name;
      return st.fields.filter(other=>{
        if(other.id===field.id)return false;
        const conditions=[...(other.applicability_conditions||[]),
          ...(other.rules||[]).flatMap(r=>[...(r.conditions||[]),...(r.exclusions||[])])];
        return other.depends_on?.includes(field.id)||other.search_fields?.includes(heading)||
          other.source_field===heading||conditions.some(cond=>cond.field===heading);
      }).map(other=>other.name);
    }
    if (!wizardState) {
      const layout=el("div",undefined,"studio-layout");content.append(layout);
      const rail=card("Fields",layout), workspace=card("",layout);
      rail.classList.add("studio-rail");workspace.classList.add("studio-work");
      const add=button("+ New field",()=>openWizard(null),"primary");
      add.setAttribute("aria-label","+ Add Classification (6-stage wizard)");
      add.title="Add classification in six steps";
      rail.append(add);
      const lists=el("details");lists.append(el("summary","Search lists ("+(st.search_lists?.length||0)+")"));
      for(const list of st.search_lists||[]){
        lists.append(button(list.name+" · "+list.items.length,()=>{
          openWizard(null);wizardState.field.method="search_list";wizardState.field.search_list_id=list.id;
        }));
      }
      lists.append(button("Use a new list",()=>{openWizard(null);wizardState.field.method="search_list";}));
      rail.append(lists);
      const summaries = new Map((data.summaries || []).map(x => [x.field_id,x]));
      const rows = st.fields.map(f => {
        const summary=summaries.get(f.id);
        return {...f, found:summary?.found??"—", review:summary?.blocking_count??"—",
          blanks:summary?.valid_blanks??"—", conflicts:summary?.conflicts??"—",
          progress:summary&&data.document_count?summary.completion_pct:null,
          heading:f.include_excel===false?"Excluded":f.heading||f.name};
      }).sort((a,b)=>(a.position??100)-(b.position??100));

      const choices=new Map();
      function railGroup(title,fields){
        rail.append(el("h4",title));
        for(const field of fields){
          const pick=button(field.name,()=>showField(field));
          if(field.review>0)pick.append(el("span",field.review+" blocking","studio-issue"));
          choices.set(field,pick);rail.append(pick);
        }
      }

      railGroup("Your classifications",rows);
      if(!rows.length)rail.append(el("p","Add a field to detect vessel names, work types or other values.","muted"));
      const initialField=advancedColumn;advancedColumn=null;
      let ticket=0;
      async function showField(row){
        const request=++ticket;
        for(const [item,pick] of choices)pick.setAttribute("aria-pressed",String(item===row));
        const field=st.fields.find(x=>x.id===row.id);
        workspace.replaceChildren(el("h3",field.name));
        const detail=el("div");workspace.append(detail);
        {
          const summary=summaries.get(row.id);
          detail.append(el("span",(methods.find(m=>m[0]===field.method)?.[1]||field.method)+" · "+(field.requirement||"optional"),"muted"));
          if(summary&&data.document_count){
            const line=toolbar(detail), progress=el("progress");
            progress.max=data.document_count;progress.value=summary.found+summary.valid_blanks;
            progress.setAttribute("aria-label",field.name+" resolved documents");
            line.append(progress,el("span",progress.value+" / "+progress.max+" resolved · "+summary.missing_required+" missing required · "+summary.conflicts+" conflicts · "+summary.stale_decisions+" stale decisions"));
          }
          const actions=toolbar(detail);
          actions.append(button("Review values",()=>openWizard(field,5),"primary"),
            button("Edit detection",()=>openWizard(field,3)),button("Edit Excel output",()=>openWizard(field,6)),
            button("Duplicate",()=>{const copy=clone(field);copy.id="fld-"+Date.now().toString(36);copy.name+=" copy";copy.heading=copy.name;openWizard(copy,1);}),
            button("Remove field",async()=>{
              const links=dependents(field);
              if(links.length)throw Error("Change dependent fields before removing "+field.name+" · "+links.join(", "));
              if(!confirm("Remove "+field.name+" and its draft decisions? The approved version stays unchanged."))return;
              const draft=clone(st);draft.fields=draft.fields.filter(x=>x.id!==field.id);
              if(draft.decisions)delete draft.decisions[field.id];
              const saved=await api("/api/classification/studio",draft);
              await render();
              if(page!=="Classification"||classTab!=="studio")return;
              const banner=el("div",undefined,"toolbar");
              banner.append(el("span",field.name+" removed from the draft."),button("Undo removal",async()=>{
                const current=await api("/api/classification/studio");
                if(JSON.stringify(current.studio)!==JSON.stringify(saved))throw Error("The draft has changed. Undo would overwrite newer edits.");
                await api("/api/classification/studio",st);await render();
              }));
              content.prepend(banner);
            }));
        }
        if(!data.document_count){
          workspace.append(el("p","Scan your registers to see how documents are classified.","muted"),button("Go to Files",()=>navigate("Files")));return;
        }
        if(field.enabled===false){workspace.append(el("p","This field is disabled."));return;}
        const panel=el("div","Loading document values…","studio-panel");workspace.append(panel);
        // Use the same proposal as the wizard, including before first approval.
        let result;
        try{result=await api("/api/classification/preview",{field});}
        catch(e){panel.textContent=e.message;return;}
        if(request!==ticket||seq!==sequence)return;
        const docs=result.rows;
        const missing=docs.filter(r=>r.blocking||r.status==="BLANK"||r.status==="FOUND"&&String(r.value).toUpperCase()==="UNCLASSIFIED");
        const views=[["map","Visual map"],["fix","Fix missing ("+missing.length+")"],["docs","All documents"],["excel","Excel preview"]];
        const body=el("div");
        function view(key,filtered=null,title=""){
          panel.replaceChildren();body.replaceChildren();
          tabsBar(panel,views,key,v=>view(v));panel.append(body);
          if(key==="map"){
            const groups=new Map();
            for(const doc of docs){
              const value=doc.status==="VALID_BLANK"?"Valid blank":doc.value||"Unassigned";
              if(!groups.has(value))groups.set(value,[]);
              groups.get(value).push(doc);
            }
            const bar=toolbar(body);
            bar.append(el("span",docs.length.toLocaleString()+" documents · Select a bar to see the matching rows.","muted"));
            bar.append(button("Hierarchy tree",()=>{openWizard(field,5);wizardState.previewGroup="hierarchy";}));
            const chart=el("div",undefined,"studio-bars");body.append(chart);
            const ranked=[...groups].sort((a,b)=>b[1].length-a[1].length||a[0].localeCompare(b[0]));
            if(ranked.length>50)bar.append(el("span","Top 50 of "+ranked.length+" groups","muted"));
            for(const [value,members] of ranked.slice(0,50)){
              const item=button("",()=>view("docs",members,value),"studio-bar");
              const meter=el("progress");meter.max=docs.length;meter.value=members.length;
              meter.setAttribute("aria-hidden","true");
              item.append(el("span",value),meter,el("span",members.length.toLocaleString()+" · "+(100*members.length/docs.length).toFixed(1)+"%"));
              chart.append(item);
            }
            return;
          }
          const excel=key==="excel";
          if(excel){
            if(field.include_excel===false){body.append(el("p","Excluded from standard Excel output. Use Edit Excel output to include this column."));return;}
            body.append(el("p","Column preview · "+(field.heading||field.name)+" · Export uses approved values only.","muted"));
          }
          const source=filtered||(key==="fix"?missing:docs);
          if(filtered)body.append(button(title+" ×",()=>view("docs")));
          if(key==="fix"&&source.length)body.append(button("Review unresolved values",()=>{
            openWizard(field,5);wizardState.unresolvedOnly=true;
          },"primary"));
          if(!source.length){body.append(el("p","No matching documents."));return;}
          const tools=toolbar(body), search=el("input"), count=el("span","","muted"), grid=el("div");
          search.type="search";search.placeholder="Search documents…";search.setAttribute("aria-label","Search classified documents");
          let offset=0,matches=source;
          const prev=button("Previous",()=>{offset-=50;draw();}),next=button("Next",()=>{offset+=50;draw();});
          tools.append(search,count,prev,next);body.append(grid);
          search.oninput=()=>{
            const term=search.value.trim().toLowerCase();
            matches=term?source.filter(r=>[r.document_no,r.document_title,r.project_no,r.value].some(v=>String(v).toLowerCase().includes(term))):source;
            offset=0;draw();
          };
          function draw(){
            grid.replaceChildren();
            count.textContent=matches.length?(offset+1)+"–"+Math.min(offset+50,matches.length)+" of "+matches.length:"No matches";
            prev.disabled=!offset;next.disabled=offset+50>=matches.length;
            const col=excel?(field.heading||field.name):"Value";
            const records=matches.slice(offset,offset+50).map(r=>({"Project No.":r.project_no,"Document No.":r.document_no,
              "Document Title":r.document_title,[col]:r.value,...(excel?{}:{"Status":r.status.replaceAll("_"," ")})}));
            table(grid,records,["Project No.","Document No.","Document Title",col,...(excel?[]:["Status"])]);
          }
          draw();
        }
        view("map");
      }
      if(rows.length)await showField(rows.find(r=>r.id===initialField)||rows.find(r=>r.review>0)||rows[0]);
      else workspace.append(el("h3","Advanced grouping"),el("p","Choose New field for search lists, multiple conditions, formulas or manual assignments."));
      if(rows.length){
        const overview=el("details");overview.append(el("summary","Compare all classifications"));content.append(overview);
        window.NmdcGrid.create(overview,{rows,rowId:r=>r.id,selectable:false,reorderable:true,label:"Classification fields",
          columns:[{key:"name",label:"Classification"},{key:"progress",label:"Resolved",render:r=>r.progress===null?"—":r.progress+"%"},
            {key:"found",label:"Found"},{key:"review",label:"Blocking"},{key:"conflicts",label:"Conflicts"},
            {key:"blanks",label:"Valid blanks"},{key:"heading",label:"Excel heading"}],
          onRowSelect:r=>showField(r)});
      }
      return;
    }

    const state=wizardState, f=state.field, draft=state.studio;
    const w=card("Classification Wizard — Step "+state.step+" of 6");
    if(f.name)w.append(el("strong",f.name));
    w.append(el("p",["Name the new column.","Choose how to populate this column.","Set up detection and check matches.",
      "Decide which blank values should block approval.","Check proposed changes and resolve blocking documents.","Choose the heading and position in Excel."][state.step-1],"muted"));
    draft.search_lists ||= [];draft.decisions ||= {};f.rules ||= [];
    const stages=["1. Define","2. Detection","3. Configure","4. Requirements","5. Preview & Review","6. Excel Output"];
    const nav=tabsBar(w,stages.map((label,i)=>[String(i+1),label]),String(state.step),v=>{state.step=Number(v);rerender();});
    [...nav.children].forEach((b,i)=>{b.disabled=i+1>state.maxStep; if(b.disabled)b.title="Complete earlier steps first.";});
    function textInput(parent,label,value,onChange,placeholder="") {
      const inp=el("input");inp.setAttribute("aria-label",label);inp.value=value??"";inp.placeholder=placeholder||label;inp.oninput=()=>onChange(inp.value);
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
    function splitTerms(value) {
      const terms=Array.isArray(value)?value:String(value||"").split(/[,;\r\n]+/);
      return [...new Set(terms.map(x=>x.trim()).filter(Boolean))];
    }
    function conditionEditor(parent,conditions,title,optional=false) {
      const host=optional?el("details"):el("div");
      if(optional){host.append(el("summary",title));host.open=conditions.length>0;}else host.append(el("h4",title));
      parent.append(host);
      conditions.forEach((cond,i)=>{
        const line=toolbar(host);
        line.append(select(options,cond.field||"Document Title",v=>cond.field=v),
          select(operators,cond.operator||"CONTAINS_ANY",v=>cond.operator=v));
        const inp=el("textarea");inp.rows=2;inp.placeholder="Keywords (comma separated)";
        inp.setAttribute("aria-label",title+" · terms "+(i+1));
        inp.value=splitTerms(cond.terms).join(", ");
        line.append(inp,button("Remove condition",()=>{conditions.splice(i,1);rerender();}));
        const terms=toolbar(host);
        function drawTerms(){
          const items=splitTerms(inp.value);
          terms.replaceChildren();
          if(!items.length)return;
          terms.append(el("span",items.length+" terms · Click to remove","muted"));
          for(const item of items.slice(0,20)){
            const remove=button(item+" ×",()=>{
              inp.value=items.filter(x=>x!==item).join(", ");
              inp.dispatchEvent(new Event("input",{bubbles:true}));inp.focus();
            });
            remove.setAttribute("aria-label","Remove term "+item);
            terms.append(remove);
          }
          if(items.length>20)terms.append(el("span","Edit remaining terms in the text box.","muted"));
        }
        inp.oninput=()=>{cond.terms=splitTerms(inp.value);drawTerms();};
        drawTerms();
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
        check.setAttribute("aria-label","Enable rule "+(i+1));
        const n=(r.conditions||[]).reduce((a,c)=>a+splitTerms(c.terms).length,0);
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
        const rule=f.rules[state.selectedRule],cells=body.rows[state.selectedRule]?.cells;
        if(rule&&cells){
          if(!combined)cells[1].textContent=rule.assigned_value||"(Not set)";
          cells[2].textContent=String((rule.conditions||[]).reduce((a,c)=>a+splitTerms(c.terms).length,0));
        }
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
        parent.append(button("Duplicate list",()=>{
          const copy=clone(list);copy.id="list-"+Date.now().toString(36);copy.name+=" copy";
          draft.search_lists.push(copy);f.search_list_id=copy.id;rerender();
        }));
        const others=draft.fields.filter(x=>x.id!==f.id&&x.search_list_id===list.id).map(x=>x.name);
        if(others.length)parent.append(el("p","Also used by "+others.join(", ")+". Duplicate before editing to keep those fields unchanged."));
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
      let previewRequest=0;
      const runPreview=async()=>{
        const current=++previewRequest;
        const res=await api("/api/classification/preview",{field:f,studio:draft});
        if(current!==previewRequest||seq!==sequence)return;
        prevBox.replaceChildren(el("p","Matched: "+res.found+" / "+res.rows.length+" · Required scope: "+(f.requirement==="optional"?0:res.applicable)+" · Missing required: "+res.missing_required+" · Valid blanks: "+res.valid_blanks+" · Conflicts: "+res.conflicts+" · Stale: "+res.stale_decisions));
        const allRows=res.rows||[];
        if(!allRows.length){
          prevBox.append(el("p","No documents to preview. Run a scan from Update index or switch to Update Existing Index to review approved records."));
          return;
        }
        const impact=res.impact_counts||{};
        prevBox.append(el("p","Impact versus approved index: "+Object.entries(impact).map(([k,v])=>k.replaceAll("_"," ")+": "+v).join(" · "),"muted"));
        const groupBar=toolbar(prevBox), filterBox=el("div"),host=el("div");
        prevBox.append(filterBox,host);
        const groupFields=[["source_family","Source family"],["project_no","Project"],["discipline","Discipline"],["category","Category"],["subcategory","Subcategory"],["value","Proposed value"],["status","Review status"],["impact","Change impact"]];
        const hierarchy=["source_family","project_no","discipline","category","subcategory"];
        let visibleRows=allRows,groupKey=state.previewGroup||"status",groupValue=state.previewValue??null,groupPath=state.previewPath||[];
        let dragging=null;
        const groupSelect=select([["hierarchy","Classification hierarchy"],...groupFields],groupKey,v=>{groupKey=v;groupValue=null;groupPath=[];state.previewGroup=v;state.previewValue=null;state.previewPath=[];drawGroups();applyFilter();});
        groupBar.append(el("label","Group by"),groupSelect,button("Show all",()=>{state.blockingOnly=false;state.unresolvedOnly=false;updateBlockers();grid.setFilter("");groupValue=null;groupPath=[];state.previewValue=null;state.previewPath=[];drawGroups();applyFilter();}));
        const blockers=button("Blocking only ("+res.blocking_count+")",()=>{
          state.unresolvedOnly=false;state.blockingOnly=!state.blockingOnly;
          updateBlockers();applyFilter();
        });
        function updateBlockers(){
          blockers.setAttribute("aria-pressed",String(!!state.blockingOnly));
          blockers.classList.toggle("primary",!!state.blockingOnly);
        }
        updateBlockers();groupBar.append(blockers);
        const grid=window.NmdcGrid.create(host,{rows:[],rowId:r=>r.doc_key,reorderable:true,label:"Proposed classifications",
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
          if(state.unresolvedOnly)visibleRows=visibleRows.filter(r=>r.blocking||r.status==="BLANK"||r.status==="FOUND"&&String(r.value).toUpperCase()==="UNCLASSIFIED");
          if(state.blockingOnly)visibleRows=visibleRows.filter(row=>row.blocking);
          grid.setRows(visibleRows);grid.setChecked([]);
          count.textContent=visibleRows.length+" of "+allRows.length+" documents"+(state.unresolvedOnly?" · unresolved only":"");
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
      if(st.fields.some(field=>field.id===f.id))runPreview().catch(e=>notice(e.message));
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
      const index=draft.fields.findIndex(x=>x.id===f.id);
      const original=st.fields.find(x=>x.id===f.id);
      if(original&&(original.heading||original.name)!==(f.heading||f.name)){
        const links=dependents(original);
        if(links.length)throw Error("Change dependent fields before renaming this heading · "+links.join(", "));
      }
      const current=await api("/api/classification/studio");
      if(seq!==sequence||wizardState!==state)return;
      if(JSON.stringify(current.studio)!==JSON.stringify(state.base))throw Error("Classification settings changed during editing. Cancel the wizard and reopen the latest draft.");
      if(index<0)draft.fields.push(f);else draft.fields[index]=f;
      await api("/api/classification/studio",draft);wizardState=null;
      notice("Classification saved as draft. Rescan and approve before Excel output changes.");await render();
    },"primary"));
    wBar.append(button("Cancel Wizard",()=>{wizardState=null;rerender();}));
    return;
  }

  const versions = (await api("/api/config-history")).filter(x=>x.kind==="custom_fields");
  if (seq !== sequence) return;
  const recovery = card("Previous grouping columns");
  if (!versions.length) recovery.append(el("p", "No previous configuration versions yet."));
  for (const v of versions) {
    const line = toolbar(recovery);
    line.append(
      el("span", v.kind + " · " + new Date(v.modified * 1000).toLocaleString()),
      button("Restore this configuration", async () => {
        if (!confirm("Restore this previous configuration version? Current configuration will be retained in history.")) return;
        await api("/api/config-restore", { id: v.id, confirm: true });
        await render();
        registerState.run="";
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
    const done=card("No pending proposal");
    const ready=s.approved_run && s.settings.workflow_mode!=="new" && !s.settings.requires_rescan;
    done.append(el("p",ready?"Your index is ready. Open Documents to check revisions or export to Excel.":"Scan source workbooks to prepare a proposal."),
      ready?button("View documents",()=>navigate("Documents"),"primary"):button("Open files",()=>navigate("Files"),"primary"));
    return;
  }

  const imp=card("What will change");imp.title=r.run;
  const summary=el("p"), state=el("p"), breakdown=el("details"), totals=el("div");
  state.setAttribute("role","status");
  breakdown.append(el("summary","Affected events by main group"),totals);
  imp.append(summary,state,breakdown);
  const byFile=new Map(r.files.map(f=>[f["Source File"],f]));
  const classificationFiles=new Set(r.exception_groups.filter(g=>g.category==="CLASSIFICATION").flatMap(g=>g.files));
  function updateImpact() {
    const groups=new Map();
    let accepted=0, removed=0, needNotes=0, blocked=0, pending=0;
    for(const f of r.files) {
      const accept=f["Accept Update?"], removal=f["Change Type"]==="REMOVED";
      if(accept) {if(removal) removed++; else accepted++;}
      if(f["Has Blocker"]) {blocked++;if(accept)pending++;}
      if(((accept&&removal)||(!accept&&f["Has Blocker"]))&&!f["Owner Note"]?.trim())needNotes++;
      const prior=f["Prior events by group"], proposal=f["Proposed events by group"];
      for(const key of new Set([...Object.keys(prior),...Object.keys(proposal)])) {
        const row=groups.get(key)||{Group:key,Prior:0,Proposed:0,"After choices":0};
        row.Prior+=prior[key]||0;
        row.Proposed+=proposal[key]||0;
        row["After choices"]+=(accept?proposal[key]:prior[key])||0;
        groups.set(key,row);
      }
    }
    summary.textContent=accepted+" accepted · "+(r.files.length-accepted-removed)+" deferred · "+removed+" removals · "+blocked+" blocked files";
    totals.replaceChildren();
    if(groups.size)table(totals,[...groups.values()],["Group","Prior","Proposed","After choices"]);
    else totals.append(el("p","No affected events."));
    const reasons=[];
    if(s.settings.requires_rescan)reasons.push("Rescan after source or configuration changes.");
    if(r.impact.unassigned_blockers.length)reasons.push("Correct issues outside the affected files and rescan.");
    if(pending)reasons.push("Uncheck "+pending+" blocked file(s) before approval.");
    if(needNotes)reasons.push("Enter an owner note for "+needNotes+" removal or blocked deferral decision(s).");
    if(flagDirty)reasons.push("Save flag decisions.");
    if(dirty||!r.saved)reasons.push("Save file choices before approval.");
    approve.disabled=!!reasons.length;
    approve.title=reasons.join(" ");
    state.textContent=(dirty||flagDirty?"Unsaved changes":r.saved?"Choices saved":"Awaiting review")+(reasons.length?" · "+approve.title:"");
  }

  const tabs=tabsBar(content, [
    ["decisions", "File Decisions (" + r.files.length + ")"],
    ["issues", "Extraction Issues & Flags (" + r.flags.length + ")"],
  ], reviewTab, switchTab);
  function switchTab(id) {
    reviewTab=id;
    c.hidden=id!=="decisions";
    for(const panel of content.querySelectorAll(".issue-panel"))panel.hidden=id!=="issues";
    [...tabs.children].forEach((tab,i)=>{
      const active=(i===0)===(id==="decisions");
      tab.classList.toggle("active",active);
      tab.setAttribute("aria-pressed",String(active));
    });
  }
  const c = card("Affected files");
  switchTab(reviewTab);
  const bar = toolbar(c);
  const approve = button("Approve saved choices", async () => {
    await flagQueue;
    if (dirty || flagDirty) throw Error("Save changes before approving.");
    if (!confirm("Approve run "+r.run+"?\n"+summary.textContent+"\nOnly accepted changes will be applied.")) return;
    await api("/api/approve", { run: r.run, draft_version: r.draft_version, flag_version: r.flag_version });
    await render();
  }, "primary");
  updateImpact();

  const save = button("Save file choices", async () => {
    await draftQueue;
    await api("/api/save-choices", { run: r.run, files: r.files, draft_version: r.draft_version });
    dirty = false;
    lastDraftError = "";
    await render();
  }, "primary");

  function persistDraft() {
    dirty = true;
    updateImpact();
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

  {
    const filters=toolbar(c);
    const options=[
      ["all","All affected files"],["NEW","New files"],["CHANGED","Changed files"],["REMOVED","Removals"],
      ["classification","Classification issues"],["blocked","Blocked files"],["deferred","Deferred files"]
    ];
    const scope=select(options,"all",()=>grid.setRows(filteredFiles()));
    scope.setAttribute("aria-label","Filter file decisions");
    filters.append(scope, el("span","Defer to keep prior records or skip a new file. Blocked deferrals require a note.","muted"));
    function filteredFiles() {
      return r.files.filter(f=>{
        if(scope.value==="all")return true;
        if(scope.value==="blocked")return f["Has Blocker"];
        if(scope.value==="classification")return classificationFiles.has(f["Source File"]);
        if(scope.value==="deferred")return !f["Accept Update?"];
        return f["Change Type"]===scope.value;
      });
    }
    function bulk({highlighted,visibleRows,api:g},accept){
      let changed=false;
      for(const f of visibleRows){
        if(!highlighted.has(f["Source File"])||(accept&&!f["Eligible For Bulk Accept"]))continue;
        if(f["Accept Update?"]!==accept){ f["Accept Update?"]=accept; changed=true; }
      }
      if(changed){persistDraft();g.setRows(filteredFiles());}
      else notice("Select visible files eligible for this change.");
    }
    const host=el("div");c.append(host);
    const grid=window.NmdcGrid.create(host,{label:"affected files",rows:r.files,rowId:f=>f["Source File"],selectable:false,reorderable:true,initialActiveId:r.files[0]?.["Source File"],
      columns:[
        {key:"Accept Update?",label:"Accept",render:f=>{
          const cb=el("input");cb.type="checkbox";cb.checked=!!f["Accept Update?"];
          cb.setAttribute("aria-label","Accept update "+f["Source File"]);
          cb.disabled=!!f["Has Blocker"]&&!cb.checked;
          if(cb.disabled)cb.title="Correct this issue or defer with a note.";
          cb.onclick=e=>e.stopPropagation();
          cb.onchange=()=>{
            if(cb.checked&&f["Has Blocker"]){cb.checked=false;notice("Resolve the blocking issue or defer this file.");return;}
            if(cb.checked&&f["Change Type"]==="REMOVED"){
              const note=prompt("Confirm intentional removal and enter the reason","");
              if(!note?.trim()){cb.checked=false;return;}
              f["Owner Note"]=note;
            }
            f["Accept Update?"]=cb.checked;persistDraft();
            if(f["Has Blocker"]||f["Change Type"]==="REMOVED"||scope.value==="deferred")grid.setRows(filteredFiles());
          };return cb;
        }},
        {key:"Source File",label:"Workbook"},{key:"Project No.",label:"Project"},
        {key:"Change Type",label:"Change"},{key:"Prior events",label:"Prior"},{key:"Proposed events",label:"Proposed"},
        {key:"Has Blocker",label:"Status",render:f=>f["Has Blocker"]?el("span","Blocked","badge err"):f["Change Type"]==="REMOVED"?el("span","Confirm removal","badge warn"):el("span","Eligible","badge ok")},
        {key:"Owner Note",label:"Owner note",render:f=>{
          const note=el("input");note.placeholder="Owner note";note.value=f["Owner Note"]||"";
          note.setAttribute("aria-label","Owner note for "+f["Source File"]);
          note.onclick=e=>e.stopPropagation();note.oninput=()=>{f["Owner Note"]=note.value;persistDraft();};return note;
        }},
        {key:"Added",label:"Added"},{key:"Modified",label:"Modified"},{key:"Removed",label:"Removed"}
      ],
      bulkActions:[
        {label:"Accept selected eligible",onClick:ctx=>bulk(ctx,true)},
        {label:"Defer selected",onClick:ctx=>bulk(ctx,false)}
      ],
      renderDetail:(detail,f)=>{
        detail.append(el("p",f["Source File"]+" · "+f["Change Type"]+(f["Has Blocker"]?" · Blocking issue":"")));
        if(f["Has Blocker"])detail.append(button("Inspect file issues",()=>{
          switchTab("issues");issueSearch.value=f["Source File"];cause.value="";filterIssues();
        }));
        if(f["Change Type"]==="REMOVED")detail.append(el("p","Keep unchecked to retain prior approved records. Checking requires an explicit removal reason.","muted"));
        const panel=el("details"), body=el("div");let pg=0;
        panel.append(el("summary","Inspect record differences"),body);
        async function draw(){
          const data=await api("/api/review-details?"+new URLSearchParams({run:r.run,source:f["Source File"],page:pg}));
          body.replaceChildren(el("p",data.count+" changed records"));
          if(data.count>50){
            const back=button("Previous differences",()=>{pg--;return draw();});
            const next=button("Next differences",()=>{pg++;return draw();});
            back.disabled=pg===0;next.disabled=(pg+1)*50>=data.count;
            toolbar(body).append(back,el("span","Page "+(pg+1)+" of "+Math.ceil(data.count/50)),next);
          }
          for(const change of data.rows){
            const item=el("details");item.append(el("summary",change.type+" · "+change.identity));
            table(item,change.fields.map(k=>({Field:k,Before:change.before?.[k]??"",After:change.after?.[k]??""})),["Field","Before","After"]);
            const evidence=change.after||change.before||{};item.append(el("p",(evidence["Source File"]||"")+" · "+(evidence["Source Sheet"]||"")+" · Row "+(evidence["Source Row"]||"")));
            item.append(el("p",["Document No.","Revision","Event Date","Source Cell"].map(k=>k+" "+(evidence[k]||"—")).join(" · ")));
            body.append(item);
          }
        }
        panel.ontoggle=()=>{if(panel.open)draw().catch(e=>notice(e.message));};detail.append(panel);
      }});
  }

  // Review flags & Extraction Issues subview (always accessible in Review)
  const flags = card("Issues to check");
  const decisions=el("details",undefined,"extra-actions");
  decisions.append(el("summary","More actions"),...Array.from(bar.children).slice(3));
  bar.append(decisions);
  imp.append(bar);
  if(r.impact.parser_reports.length)flags.append(el("p","Parser reports created for this proposal: "+r.impact.parser_reports.join(", ")+". Recheck the extraction after a fix.","muted"));
  const chosen = new Set();
  const issueBar=toolbar(flags), issueSearch=el("input"), issueCount=el("span",undefined,"muted");
  issueSearch.type="search";issueSearch.placeholder="Filter by file, cell or message";
  issueSearch.setAttribute("aria-label","Search review flags");
  const cause=select([["","All causes"],...r.exception_groups.map(g=>[g.code,g.category+" · "+g.code+" ("+g.count+")"])],"",filterIssues);
  cause.setAttribute("aria-label","Filter by issue cause");
  const issueList=el("div"), items=[];
  let issuePage=0;
  const prev=button("Previous flags",()=>{issuePage--;drawIssues();});
  const next=button("Next flags",()=>{issuePage++;drawIssues();});
  function filterIssues() {
    issuePage=0;drawIssues();
  }
  function drawIssues() {
    const needle=issueSearch.value.trim().toLowerCase();
    const hits=items.filter(item=>(!cause.value||item.code===cause.value)&&item.search.includes(needle));
    const pages=Math.max(1,Math.ceil(hits.length/10));
    prev.hidden=next.hidden=pages===1;
    prev.disabled=issuePage===0;next.disabled=issuePage+1>=pages;
    issueList.replaceChildren(...hits.slice(issuePage*10,issuePage*10+10).map(i=>i.line));
    issueCount.textContent=hits.length+" matching · "+chosen.size+" selected across pages"+(pages>1?" · Page "+(issuePage+1)+" of "+pages:"");
  }
  issueSearch.oninput=filterIssues;
  issueBar.append(issueSearch,cause,prev,next,issueCount,button("Clear selection",()=>{
    for(const item of items)item.cb.checked=false;
    chosen.clear();drawIssues();
  }));
  if(classificationFiles.size)issueBar.append(button("Open grouping columns",()=>navigate("Classification")));
  flags.append(issueList);
  function editFlag(f) {
    flagDirty = true;
    updateImpact();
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
    cb.onchange = () => {
      if(cb.checked)chosen.add(f["Flag ID"]);else chosen.delete(f["Flag ID"]);
      drawIssues();
    };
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
      el("p", "Expected: "+(f.Expected??"Unknown")+" · Actual: "+(f.Actual??"Unknown")+" · Affected: "+(f["Affected Count"]??"Unknown"),"muted"),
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
    line.querySelectorAll("select").forEach((sel,i)=>sel.setAttribute("aria-label",(i?"Resolution status ":"Decision ")+f["Flag Code"]+" "+f["Source File"]));
    items.push({line,cb,id:f["Flag ID"],code:f["Flag Code"],search:Object.values(f).join(" ").toLowerCase()});
  }
  drawIssues();
  if(!r.flags.length){
    issueBar.hidden=true;
    flags.append(el("p","No flags recorded for this proposal."));
  }

  const note = el("input");
  note.placeholder = "Expected correction / owner comment";
  const actions=toolbar(flags);
  actions.append(
    button("Save flag decisions", async () => {
      await draftQueue;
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
      const visibleIDs=new Set(items.filter(item=>item.line.isConnected).map(item=>item.id));
      if([...chosen].some(id=>!visibleIDs.has(id))&&!confirm("Include all "+chosen.size+" selected issues, including those outside the current page or filter?"))return;
      await draftQueue;
      const result = await api("/api/report", { run: r.run, flag_version: r.flag_version, ids: [...chosen], comment: note.value });
      await render();
      notice("Report created: " + result.fix_request_folder + " · Issues remain open until corrected and rescanned.");
    }),
    button("Retry after fix (full rescan)", async () => {
      await flagQueue;
      if (dirty || flagDirty) throw Error("Save choices and flag decisions first.");
      await api("/api/scan", { full: true });
      await navigate("Files");
    })
  );

  // Manual extraction issue entry (R18)
  const manualCard = el("details",undefined,"card");manualCard.append(el("summary","Report missing data"));content.append(manualCard);
  for(const panel of [flags,manualCard]){
    panel.classList.add("issue-panel");panel.hidden=reviewTab!=="issues";
  }
  const mSrc = el("input"); mSrc.placeholder = "Source workbook filename";
  const mSheet = el("input"); mSheet.placeholder = "Worksheet name";
  const mLoc = el("input"); mLoc.placeholder = "Row / cell location";
  const mExp = el("input"); mExp.placeholder = "Expected extraction result";
  const mAct = el("input"); mAct.placeholder = "Actual observed result";
  const sources=el("datalist");sources.id="proposal-source-files";
  for(const source of byFile.keys()) {const option=el("option");option.value=source;sources.append(option);}
  mSrc.setAttribute("list",sources.id);
  manualCard.append(sources);
  for(const field of [mSrc,mSheet,mLoc,mExp,mAct])field.setAttribute("aria-label",field.placeholder);
  toolbar(manualCard).append(mSrc, mSheet, mLoc, mExp, mAct, button("Add manual extraction issue", async () => {
    if(dirty||flagDirty)throw Error("Save choices and flag decisions before adding evidence.");
    await api("/api/review/manual-issue", {
      run: r.run, source_file: mSrc.value, worksheet: mSheet.value, location: mLoc.value, expected: mExp.value, actual: mAct.value,
    });
    reviewTab="issues";
    notice("Manual extraction issue added. Review deferred files and save choices again.");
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
    const msCard = card("Standard Multi-Sheet Excel");
    msCard.append(el("p","This workbook includes every approved document, revision and transaction. Browse filters apply only to the single-table downloads below.","muted"));

    const expCheck=el("input");expCheck.type="checkbox";
    const expLabel=el("label"," Include optional macro-free DOCUMENT EXPLORER sheet");expLabel.prepend(expCheck);
    const planBox=el("div"),columnsBox=el("div"),profileBar=el("div");
    profileBar.className="toolbar";
    let latestPlan=null,selected=null,schema=null,planVersion=0;
    const openSheets=new Set();
    const profileSelect=select([["","Default columns"],...Object.keys(s.settings.multisheet_profiles||{}).map(n=>[n,n])],s.settings.last_multisheet_profile||"",async v=>{
      const stored=s.settings.multisheet_profiles?.[v];
      expCheck.checked=!!stored?.explorer;
      await loadSchema(v).catch(e=>notice(e.message));
    });
    const keys=[["INDEX","index_fields","index_rows"],["REVISION HISTORY","revision_fields","revision_rows"],["TRANSACTION HISTORY","transaction_fields","transaction_rows"]];
    function clearPlan(){planVersion++;latestPlan=null;planBox.replaceChildren(el("p","Preview the current column selection before generating.","muted"));download.disabled=true;}
    function params(){return new URLSearchParams({explorer:expCheck.checked?"1":"0",columns:JSON.stringify(selected)});}
    function drawColumns(){
      columnsBox.replaceChildren();
      for(const [title,key] of keys){
        const d=el("details");d.append(el("summary",title+" — "+selected[key].length+" columns"));
        d.open=openSheets.has(key);
        d.ontoggle=()=>{if(d.isConnected){if(d.open)openSheets.add(key);else openSheets.delete(key);}};
        const required=new Set(schema.mandatory_columns[key]);
        const ordered=[...selected[key],...schema.available_columns[key].filter(x=>!selected[key].includes(x))];
        for(const field of ordered){
          const line=el("div",undefined,"toolbar"),check=el("input");check.type="checkbox";check.checked=selected[key].includes(field);check.disabled=required.has(field);
          const label=el("label",field+(required.has(field)?" (required)":""));label.prepend(check);line.append(label);
          check.onchange=()=>{selected[key]=check.checked?[...selected[key],field]:selected[key].filter(x=>x!==field);clearPlan();drawColumns();};
          for(const [direction,text] of [[-1,"↑"],[1,"↓"]]){
            const move=button(text,()=>{const i=selected[key].indexOf(field),j=i+direction;if(i<0||j<0||j>=selected[key].length)return;[selected[key][i],selected[key][j]]=[selected[key][j],selected[key][i]];clearPlan();drawColumns();});
            move.disabled=!check.checked||(selected[key].indexOf(field)+direction<0)||(selected[key].indexOf(field)+direction>=selected[key].length);
            move.setAttribute("aria-label","Move "+field+(direction<0?" up":" down"));
            line.append(move);
          }d.append(line);
        }columnsBox.append(d);
      }
    }
    async function loadSchema(profile=""){
      clearPlan();const p=new URLSearchParams({explorer:expCheck.checked?"1":"0"});if(profile)p.set("profile",profile);
      const version=planVersion;
      preview.disabled=true;
      columnsBox.replaceChildren(el("p","Loading approved columns…","muted"));
      const next=await api("/api/export-multisheet-plan?"+p);
      if(seq!==sequence || version!==planVersion)return;
      schema=next;
      preview.disabled=false;
      selected=Object.fromEntries(keys.map(([,key])=>[key,[...schema[key]]]));
      drawColumns();
      if(profile){const changes=Object.values(schema.unselected_columns||{}).flat(),missing=Object.values(schema.missing_profile_columns||{}).flat();if(changes.length||missing.length)columnsBox.prepend(el("p","Profile review: "+changes.length+" available unselected columns; "+missing.length+" unavailable saved columns.","muted"));}
    }
    const preview=button("Preview workbook",async()=>{
      clearPlan();
      planBox.replaceChildren(el("p","Checking workbook capacity and preparing sample rows…","muted"));
      const version=planVersion;
      const next=await api("/api/export-multisheet-plan?"+params());
      if(seq!==sequence || version!==planVersion)return;
      latestPlan=next;
      planBox.replaceChildren(el("p","Snapshot: "+latestPlan.run+" · Documents: "+latestPlan.index_rows+" · Revisions: "+latestPlan.revision_rows+" · Transactions: "+latestPlan.transaction_rows+" · "+(latestPlan.preflight.blocked?"Blocked":latestPlan.preflight.fits_single_workbook?"Single workbook":"Partition required")));
      for(const [title,key,rows] of keys){const d=el("details");d.append(el("summary",title+" — first five rows"));table(d,latestPlan.sample[rows],latestPlan[key]);planBox.append(d);}
      const capacity=el("details");
      capacity.append(el("summary","Workbook capacity"));
      const limits=Object.entries(latestPlan.preflight.sheets).map(([Sheet,x])=>({
        Sheet, Rows:x.rows.toLocaleString()+" / "+x.row_limit.toLocaleString(),
        Columns:x.columns.toLocaleString()+" / "+x.column_limit.toLocaleString(),
        Hyperlinks:x.native_links.toLocaleString()+" / "+x.link_limit.toLocaleString()
      }));
      table(capacity,limits,["Sheet","Rows","Columns","Hyperlinks"]);
      planBox.append(capacity);
      for(const reason of latestPlan.preflight.reasons)planBox.append(el("p",reason,"badge warn"));
      for(const [label,records,fields] of [
        ["Revision chronology warnings",latestPlan.ambiguity_flags,["Document No.","revisions","selected","reason","Global_Document_Key"]],
        ["Transaction links kept as text",latestPlan.exceptions,["field","target","source","worksheet","cell","reason"]],
        ["Transaction dates kept as text",latestPlan.date_exceptions,["field","value","source","worksheet","cell","reason"]]
      ]){
        if(!records?.length)continue;
        const issues=el("details");
        issues.append(el("summary",label+" · "+records.length+(records.length>100?" (first 100)":"")));
        table(issues,records.slice(0,100),fields);
        planBox.append(issues);
      }
      download.disabled=latestPlan.preflight.blocked;
    });
    const download=button("Save workbook",async()=>{
      if(!latestPlan)throw Error("Preview current columns before generating.");
      const p=params();p.set("run",latestPlan.run);p.set("preview",latestPlan.preview);
      let filename="NMDC_DOCUMENT_INDEX.xlsx";
      if(!latestPlan.preflight.fits_single_workbook){if(!confirm("Confirm partitioned workbook ZIP with Master Directory?"))return;p.set("partition","confirmed");filename="NMDC_DOCUMENT_INDEX_PARTS.zip";}
      download.disabled=true;
      notice("Generating the approved workbook…");
      try {
      const blob=await api("/api/export-multisheet?"+p,undefined,true);
      const saved=await window.nmdcDesktopSaveDownload(blob,filename);
      if(saved.status==="cancelled"){notice("Export save cancelled. No file was written.");return;}
      if(saved.status!=="completed")throw Error(saved.error||"Export save failed.");
      notice("Saved "+saved.filename+"."+(saved.error?" "+saved.error:""));
      if(saved.receipt){const actions=toolbar(planBox);if(filename.endsWith(".xlsx"))actions.append(button("Open Excel",()=>window.nmdcDesktopOpenDelivered(saved.receipt,"open")));actions.append(button("Show folder",()=>window.nmdcDesktopOpenDelivered(saved.receipt,"folder")));}
      } finally {
        download.disabled=!latestPlan || latestPlan.preflight.blocked;
      }
    },"primary");
    expCheck.onchange=()=>{if(preview.disabled)loadSchema(profileSelect.value).catch(e=>notice(e.message));else clearPlan();};download.disabled=true;
    profileBar.append(el("span","Select information"),profileSelect,button("Save profile",async()=>{
      if(preview.disabled)throw Error("Wait until the selected profile has loaded.");
      const name=prompt("Multi-sheet export profile name",profileSelect.value);if(!name)return;
      await api("/api/multisheet-profile",{name,columns:selected,explorer:expCheck.checked});notice("Profile saved.");await render();
    }));
    const steps=el("div",undefined,"toolbar");
    steps.append(preview,download);
    const custom=el("details");
    custom.append(el("summary","Choose columns and saved layouts"),profileBar,expLabel,columnsBox);
    msCard.append(custom,steps,planBox);
    if(s.settings.last_multisheet_profile)expCheck.checked=!!s.settings.multisheet_profiles?.[s.settings.last_multisheet_profile]?.explorer;
    await loadSchema(s.settings.last_multisheet_profile||"");

    if(seq!==sequence)return;
    // Classic single-table XLSX / CSV / JSON export (preserved for backward compatibility)
    const single=el("details",undefined,"card");
    single.append(el("summary","Export a filtered table instead"));content.append(single);
    const c=el("div");single.append(c);
    if(Object.keys(filters).length)c.append(el("p","Active column filters: "+Object.entries(filters).map(([k,v])=>k+" = "+v.join(", ")).join(" · ")+". Change these in Browse Consolidated Index.","muted"));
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
    const picker=toolbar(uCard);
    pathInp.setAttribute("aria-label","Workbook path");
    picker.append(pathInp);
    if(window.chrome?.webview) picker.append(button("Browse for workbook…",async()=>{
      const result=await window.nmdcDesktopSelection("/api/pick-workbook",{});
      if(result.selected_path){clearPreview();pathInp.value=result.selected_path;}
    }));
    const policies=toolbar(uCard);
    policies.append(el("label","Conflict policy"),polSel,el("label","Delivery method"),modeSel);
    uCard.append(uBar,infoBox);
    return;
  }

  // Browse Consolidated Index subtab
  const c = card("Approved index");
  c.append(el("p","Open History on any row to see all revisions and transactions for that document, even when this list is filtered.","muted"));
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
      scope = view.scope; query = view.query; column = view.column; sort = view.sort; desc = view.desc; group = view.group; filters = {...view.filters}; indexColumns = [...view.columns]; columns = []; offset = 0;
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
  if(rows.length===500) c.append(el("p","Showing the latest 500 operations. Filters and export apply to this window.","muted"));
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
    controls.append(button("Export filtered history",async()=>{
      const keys=["at","operation","ref","description","status","historical_export_path","Note"];
      const rows=grid.visibleRows();
      if(!rows.length) throw Error("No matching history to export.");
      const blob=await api("/api/export-history",{
        indices:rows.map(r=>Number(r._rowId.slice(2))),
        displayed:rows.map(r=>keys.map(k=>String(r[k]||"")))
      },true);
      const result=await window.nmdcDesktopSaveDownload(blob,"NMDC_History.csv");
      if(result.status==="completed") notice(result.error||"Exported "+rows.length+" operations.");
      else if(result.status!=="cancelled") throw Error(result.error||"History export failed.");
    }));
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
  if (page !== "Dashboard" || s.job.status === "running") {
    const workflow = await api("/api/workflow");
    if (seq !== sequence) return;
    currentStatus.workflow = s.workflow = workflow;
  }
  if (seq !== sequence) return;
  content.replaceChildren();

  if (page === "Documents") return renderDocuments(s,seq);
  if (page === "Dashboard") return renderDashboard(s, seq);
  if (page === "Files") return renderFiles(s, seq);
  if (page === "Classification") return renderClassification(s, seq);
  if (page === "Review") return renderReview(s, seq);
  if (page === "Results") return renderResults(s, seq);
  if (page === "History") return renderHistory(s, seq);
  if (page === "Settings") return renderSettings(s, seq);
}

    function showHistory(row,run){
      const dialog=el("dialog");
      dialog.id="document-history";
      dialog.setAttribute("aria-label","Document history");
      const header=toolbar(dialog);
      header.append(button("Close",()=>dialog.close()),el("h3","Project "+row["Project No."]+" · "+row["Document No."]));
      const body=el("div");
      dialog.append(el("p",row["Document Title"]),body);
      dialog.onclose=()=>dialog.remove();
      content.append(dialog);
      dialog.showModal();
      let ticket=0;
      async function display(selected="",page=0){
        const current=++ticket;
        body.replaceChildren(el("p","Loading approved history…","muted"));
        try{
          const args=new URLSearchParams({run,document:row["Global Document Key"]||row.Global_Document_Key||"",
            revision:row["Revision Key"]||"", selected, page});
          const data=await api("/api/document-history?"+args);
          if(!dialog.open || current!==ticket)return;
          const doc=data.document;
          body.replaceChildren(el("h3",data.revisions.length+" revisions · "+doc["Event Count"]+" transactions · Latest revision "+(doc["Latest Revision"]||"unrecorded")));
          for(const warning of data.warnings)body.append(el("p",warning.reason,"badge warn"));
          const revs=el("div");
          body.append(revs);
          table(revs,data.revisions.map(x=>({...x,"Document Link":x["Document Link"]||"Unavailable"})),
            ["Revision","Latest Event Date","Latest Event Status","Revision Event Count","Document Link","Source File","Source Sheet","Source Cell"]);
          for(const [i,tr] of Array.from(revs.querySelectorAll("tbody tr")).entries()){
            const rev=data.revisions[i];
            const choose=button(rev.Revision || "Unlabelled",()=>display(rev.Revision_Key));
            choose.setAttribute("aria-pressed",String(rev.Revision_Key===selected));
            if(rev.Revision_Key===selected)tr.classList.add("is-selected");
            tr.cells[0].replaceChildren(choose);
          }
          const controls=toolbar(body);
          const back=button("Previous transactions",()=>display(selected,page-1));
          const more=button("Next transactions",()=>display(selected,page+1));
          back.disabled=page===0;
          more.disabled=(page+1)*100>=data.count;
          const all=button("All revisions",()=>display());
          all.disabled=!selected;
          controls.append(all,el("strong","Transactions "+(page*100+1)+"–"+(page*100+data.events.length)+" of "+data.count));
          if(data.count>100)controls.append(back,more);
          table(body,data.events,["Revision","Event Date","Event Type","Event Reference","Event Status","Source File","Source Sheet","Source Cell","Source Row"]);
        }catch(error){body.replaceChildren(el("p",error.message));}
      }
      display();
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
  const previous = button("Previous", () => { offset = Math.max(0, offset - 1); return loadRows(c, seq, null, isExportMode); });
  const next = button("Next", () => { offset++; return loadRows(c, seq, null, isExportMode); });
  previous.disabled = offset === 0;
  next.disabled = (offset + 1) * 100 >= r.count;
  bar.append(el("span", r.count.toLocaleString() + " matching records"), previous,
    el("span", "Page " + (offset + 1) + " of " + Math.max(1, Math.ceil(r.count / 100)), "muted"), next);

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
    indexColumns = indexColumns.filter(k => fields.includes(k));
    if (!indexColumns.length) indexColumns = [...fields];
    const picker = el("details");
    const summary = el("summary");
    const choices = el("div", undefined, "fields");
    const results = el("div");
    picker.append(summary, choices);
    out.append(picker, results);
    function drawIndex(){
      summary.textContent = "Visible columns · " + indexColumns.length + " of " + fields.length;
      results.replaceChildren();
      if (!r.rows.length) {
        results.append(el("p", query || Object.keys(filters).length ? "No matches. Change the search or reset filters." : "No approved records to display.", "muted"));
        return;
      }
      table(results, r.rows, indexColumns, k => {
        desc = sort === k ? !desc : false; sort = k; offset = 0;
        loadRows(c, seq, null, false).catch(e => notice(e.message));
      });
      const grid = results.querySelector("table");
      for(const [i,h] of Array.from(grid.tHead.rows[0].cells).entries()){
        const key=indexColumns[i];
        h.tabIndex=0;
        if(key===sort){
          h.setAttribute("aria-sort",desc?"descending":"ascending");
          h.append(desc?" ↓":" ↑");
        }
        h.onkeydown=e=>{if(e.key==="Enter" || e.key===" "){e.preventDefault();h.click();}};
      }
      grid.tHead.rows[0].prepend(el("th","Document"));
      for(const [i,tr] of Array.from(grid.tBodies[0].rows).entries()){
        const cell=el("td");
        const row=r.rows[i];
        const open=button("History",()=>showHistory(row,r.run));
        open.title="Revisions and transactions for "+(row["Document No."]||"this document");
        cell.append(open);
        tr.prepend(cell);
      }
    }
    for(const field of fields){
      const label=el("label"," "+field);
      const check=el("input");
      check.type="checkbox";
      check.checked=indexColumns.includes(field);
      check.onchange=()=>{
        if(!check.checked && indexColumns.length===1){
          check.checked=true;
          notice("Keep at least one visible column.");
          return;
        }
        indexColumns=check.checked?[...indexColumns,field]:indexColumns.filter(k=>k!==field);
        drawIndex();
      };
      label.prepend(check);
      choices.append(label);
    }
    drawIndex();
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
  const settings=el("details");
  settings.append(el("summary","Choose download columns"), choices);
  out.append(settings);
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
$("toggle-sidebar").onclick = () => {
  const collapsed=document.body.classList.toggle("sidebar-collapsed");
  const toggle=$("toggle-sidebar");
  toggle.textContent=collapsed?"»":"«";
  toggle.title=collapsed?"Expand sidebar":"Collapse sidebar";
  toggle.setAttribute("aria-label",toggle.title);
  toggle.setAttribute("aria-expanded",String(!collapsed));
};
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
    if (["Documents","Dashboard","Files"].includes(page) && before === "running") await render();
  } catch (e) { notice(e.message); }
}, 3000);

function resizeGrip(handle,key,start,min,max){
  const apply=value=>{
    const width=Math.min(max(),Math.max(min,value));
    document.documentElement.style.setProperty("--"+key,width+"px");
    localStorage.setItem(key,String(width));
  };
  apply(Number(localStorage.getItem(key))||start);
  handle.ondblclick=()=>apply(start);
  handle.onpointerdown=e=>handle.setPointerCapture(e.pointerId);
  handle.onpointermove=e=>{
    if(handle.hasPointerCapture(e.pointerId))apply(key==="sidebar-w"?e.clientX:innerWidth-e.clientX);
  };
}
resizeGrip($("sidebar-resizer"),"sidebar-w",224,175,()=>360);
function openDrawer(title,nodes){
  const dialog=el("dialog",undefined,"inspector");
  dialog.setAttribute("aria-label",title);
  const grip=el("div",undefined,"grip");
  dialog.append(grip,button("Close",()=>dialog.close()),el("h2",title),...nodes);
  document.body.append(dialog);
  resizeGrip(grip,"drawer-w",460,340,()=>innerWidth*.85);
  dialog.onclose=()=>dialog.remove();
  dialog.showModal();
}
$("theme-toggle").onclick=async()=>{
  try{
    const prefs=currentStatus.settings;
    await api("/api/preferences",{theme:prefs.theme==="dark"?"light":"dark",density:prefs.density||"comfortable"});
    await status();
    if(page==="Settings")await render();
  }catch(e){notice(e.message);}
};
$("quick-jump").onclick=()=>{
  const dialog=el("dialog",undefined,"jump");
  dialog.setAttribute("aria-label","Quick jump");
  const input=el("input");input.type="search";input.placeholder="Find a workspace…";
  const list=el("div");
  dialog.append(input,list,button("Close",()=>dialog.close()));
  input.oninput=()=>{
    list.replaceChildren();
    for(const nav of document.querySelectorAll("nav button[data-page]")){
      if(!(nav.dataset.page+" "+nav.textContent).toLowerCase().includes(input.value.trim().toLowerCase()))continue;
      const pick=button(nav.getAttribute("aria-label"),()=>{dialog.close();nav.click();});
      pick.disabled=nav.disabled;pick.title=nav.title;list.append(pick);
    }
  };
  input.onkeydown=e=>{if(e.key==="Enter")list.querySelector("button:enabled")?.click();};
  input.oninput();dialog.onclose=()=>dialog.remove();
  document.body.append(dialog);dialog.showModal();
};
document.addEventListener("keydown",e=>{
  if(e.ctrlKey&&e.key.toLowerCase()==="k"&&!document.querySelector("dialog[open]")){
    e.preventDefault();$("quick-jump").click();
  }
});
navigate("Documents").catch(e => notice(e.message));

// The approved register is a read-only projection of the Excel INDEX.
let registerState={run:"",q:"",filters:{},sort:"Document No.",desc:false,page:0,selected:""};
async function renderDocuments(s,seq){
  renderStepper(s.workflow);
  const pending=s.workflow.pending;
  const hasSources=s.workflow.stages.find(st=>st.id==="Files").accessible;
  const running=s.job.status==="running";
  const prior=s.approved_run&&s.settings.workflow_mode==="new";
  if(!s.approved_run||prior){
    const start=card("");
    start.classList.add("welcome");
    const title=running?"Scanning your registers":pending?"Review the proposed index":hasSources?"Choose the registers to scan":"Build your document index";
    start.append(el("small","NMDC   /   DOCUMENT CONTROL"),el("h2",title));
    start.append(el("p",running?s.job.phase||"Preparing files":pending?"Check the extracted documents and any missing information. Only approved changes enter your index.":hasSources?"Select the Excel files to include. You can review all changes before approving them.":"Choose a folder containing Excel registers. The app reads the files without changing them."));
    const line=toolbar(start);
    if(running||pending||hasSources){
      line.append(button(running?"View scan":pending?"Review changes":"Choose files",()=>navigate(running?"Files":pending?"Review":"Files"),"primary"));
    }else{
      line.append(button("Choose source folder",async()=>{
        const result=await api("/api/source-roots",{action:"add"});
        if(!result.cancelled)await navigate("Files");
      },"primary"));
    }
    if(!running)line.append(button("Manage source folders",()=>navigate("Dashboard")));
    if(prior&&!pending&&!running)line.append(button("Return to approved index",async()=>{
      await api("/api/workflow-mode",{mode:"update"});await render();
    }));
    const guide=el("div",undefined,"journey");
    for(const [i,title,hint] of [["01","Choose files","Select one or more registers."],["02","Review changes","Resolve issues or defer files."],["03","Use your index","Search, inspect revisions or export to Excel."]]){
      const part=el("div");part.append(el("small",i),el("h3",title),el("p",hint));guide.append(part);
    }
    start.append(guide);
    return;
  }
  if(registerState.run!==s.approved_run)registerState={run:s.approved_run,q:"",filters:{},sort:"Document No.",desc:false,page:0,selected:""};
  const state=registerState;
  const top=el("div",undefined,"register-head");
  const lead=el("div");
  const count=el("strong","Loading documents…");count.setAttribute("role","status");
  lead.append(count,el("span",pending?"Approved version · new changes are waiting":running?"Scanning · showing approved records":"Latest approved revision per document","muted"));
  top.append(lead,button(running?"View scan":pending?"Review changes":"Update index",()=>navigate(pending?"Review":hasSources?"Files":"Dashboard")),
    button("Export to Excel",()=>{resultsTab="generate";return navigate("Results");},"primary"));
  content.append(top);
  const box=el("div",undefined,"register-body"),left=el("div",undefined,"register-list"),detail=el("div",undefined,"record");
  const tools=el("div",undefined,"find-doc"),search=el("input");
  search.type="search";search.placeholder="Search document number, title or keyword";search.value=state.q;
  search.setAttribute("aria-label","Find a document");
  const facets=el("div",undefined,"register-filters");
  const host=el("div",undefined,"doc-scroll"),pager=el("div",undefined,"doc-pages");
  tools.append(search,facets);
  left.append(tools,host,pager);box.append(left,detail);content.append(box);
  let request=0, ticket=0, delay;
  const reset=button("Clear",()=>{state.filters={};search.value=state.q="";facets.replaceChildren();reload();});
  function reload(){state.page=0;state.selected="";fetchRows();}
  search.oninput=()=>{
    state.q=search.value.trim();state.page=0;state.selected="";
    clearTimeout(delay);request++;delay=setTimeout(fetchRows,180);
  };
  async function fetchRows(){
    const req=++request;
    const args=new URLSearchParams({q:state.q,filters:JSON.stringify(state.filters),sort:state.sort,desc:state.desc?"1":"0",page:state.page});
    try{
      const data=await api("/api/register?"+args);
      if(seq!==sequence||req!==request)return;
      if(state.run!==data.run)return render();
      if(!facets.children.length){
        for(const [key,label] of [["Project No.","All projects"],["Source Family","All groups"],["Discipline","All disciplines"],...(state.filters.Category?[["Category","All categories"]]:[]),...data.columns.map(k=>[k,"All · "+k])]){
          const options=data.facets[key];
          if(!options.length)continue;
          const pick=select([["",label],...options.map(v=>[v,v])],state.filters[key]?.[0]||"",v=>{
            if(v)state.filters[key]=[v];else delete state.filters[key];reload();
          });
          pick.setAttribute("aria-label",label);facets.append(pick);
        }
        facets.append(reset);
      }
      count.textContent=(data.count===data.total?"":data.count.toLocaleString()+" of ")+data.total.toLocaleString()+(data.total===1?" document":" documents");
      host.replaceChildren();pager.replaceChildren();detail.replaceChildren();ticket++;
      if(!data.rows.length){
        host.append(el("h3","No matching documents"),button("Clear search and filters",()=>reset.click()));
        detail.append(el("p","Try another document number or remove a filter."));return;
      }
      const grid=el("table"),head=grid.createTHead().insertRow(),body=grid.createTBody();
      for(const [key,label] of [["Document No.","Document"],["Project No.","Project"],["Latest Revision","Rev"],["Latest Event Date","Last event"]]){
        const th=el("th");
        const active=state.sort===key;
        th.append(button(label+(active?(state.desc?" ↓":" ↑"):""),()=>{state.desc=active&&!state.desc;state.sort=key;reload();}));
        if(active)th.setAttribute("aria-sort",state.desc?"descending":"ascending");
        head.append(th);
      }
      host.append(grid);host.scrollTop=0;
      for(const row of data.rows){
        const tr=body.insertRow(),cell=tr.insertCell();
        const title=button(row["Document No."]||"No document number",()=>choose(tr,row,data.columns),"doc-number");
        const subtitle=el("span",row["Document Title"]||"Untitled");
        cell.append(title,subtitle);cell.title=subtitle.textContent;
        tr.insertCell().textContent=row["Project No."]||"—";
        tr.insertCell().append(el("span",row["Latest Revision"]||"—","rev"));
        tr.insertCell().textContent=row["Latest Event Date"]||"—";
        tr.onclick=e=>{if(!title.contains(e.target))choose(tr,row,data.columns);};
        title.onkeydown=e=>{
          if(["ArrowUp","ArrowDown"].includes(e.key)){
            e.preventDefault();
            const next=body.rows[tr.sectionRowIndex+(e.key==="ArrowUp"?-1:1)]?.querySelector("button");
            if(next){next.focus();next.click();}
          }
        };
      }
      const index=Math.max(0,data.rows.findIndex(r=>r.Global_Document_Key===state.selected));
      choose(body.rows[index],data.rows[index],data.columns);
      const prev=button("Previous",()=>{prev.disabled=next.disabled=true;state.page--;fetchRows();}),next=button("Next",()=>{prev.disabled=next.disabled=true;state.page++;fetchRows();});
      prev.disabled=state.page===0;next.disabled=(state.page+1)*100>=data.count;
      pager.append(el("span",(state.page*100+1)+"–"+(state.page*100+data.rows.length)+" of "+data.count.toLocaleString()),prev,next);
    }catch(e){if(seq===sequence&&req===request){count.textContent="Register unavailable";notice(e.message);}}
  }
  async function choose(tr,row,groupColumns){
    const id=++ticket;
    host.querySelector(".chosen")?.classList.remove("chosen");tr.classList.add("chosen");
    state.selected=row.Global_Document_Key;
    detail.replaceChildren(el("small","DOCUMENT DETAILS"),el("h2",row["Document No."]||"Unnumbered"),el("p",row["Document Title"]));
    detail.scrollTop=0;
    const meta=el("dl");
    for(const [k,v] of [["Project",row["Project No."]],["Group",row["Source Family"]],["Discipline",row.Discipline],["Last status",row["Latest Event Status"]]]){
      if(v)meta.append(el("dt",k),el("dd",v));
    }
    for(const k of groupColumns)meta.append(el("dt",k),el("dd",row[k]||"—"));
    detail.append(meta,el("h3","Revisions"),el("span","Select a revision to inspect its transactions.","muted"));
    const revs=el("div",undefined,"revision-list"),events=el("div");
    detail.append(revs,events);
    const link=button("Full history",()=>showHistory(row,state.run));
    detail.append(link);
    const source=el("details");source.append(el("summary","Source and links"));
    for(const key of ["Source Workbook Path","Source Sheet","Source Cell","Document Link"]){
      if(!row[key])continue;
      source.append(el("p",key,"muted"),el("div",String(row[key])),button("Copy "+key.toLowerCase(),async()=>{
        await navigator.clipboard.writeText(String(row[key]));notice("Copied to clipboard.");
      }));
    }
    detail.append(source);
    let change=0;
    async function transactions(selected=""){
      const version=++change;
      try{
        const result=await api("/api/document-history?"+new URLSearchParams({run:state.run,document:row.Global_Document_Key,selected}));
        if(seq!==sequence||ticket!==id||version!==change)return;
        if(!selected&&!revs.childElementCount){
          for(const warning of result.warnings)revs.append(el("p",warning.reason,"badge warn"));
          for(const rev of result.revisions){
            const b=button(rev.Revision||"Unlabelled",()=>transactions(rev.Revision_Key));
            b.dataset.revision=rev.Revision_Key;revs.append(b);
          }
          revs.append(button("All",()=>transactions()));
        }
        for(const b of revs.querySelectorAll("button"))b.setAttribute("aria-pressed",String((b.dataset.revision||"")===selected));
        events.replaceChildren(el("h3","Transactions · "+result.count));
        for(const event of result.events.slice(0,4)){
          const line=el("div",undefined,"timeline-event");
          line.append(el("strong",[event["Event Date"],event["Event Type"]].filter(Boolean).join(" · ")||"Date unavailable"),
            el("div",["Rev "+(event.Revision||"—"),event["Event Reference"],event["Event Status"]].filter(Boolean).join(" · ")));
          events.append(line);
        }
        if(result.count>4)events.append(el("p","Showing the four most recent transactions.","muted"));
      }catch(e){if(id===ticket&&version===change)events.textContent=e.message;}
    }
    await transactions();
  }
  await fetchRows();
}
