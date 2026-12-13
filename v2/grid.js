"use strict";
// Shared compact professional data-grid (T01 / R03) reused across Sources, Files, Classification, Review, and History.
(() => {
  function createGrid(container, opts) {
    const rowId = opts.rowId || ((r, i) => String(r.id ?? i));
    let allRows = Array.isArray(opts.rows) ? [...opts.rows] : [];
    let columns = (opts.columns || []).map(c => ({ ...c }));
    let filterText = "";
    let sortKey = opts.sortKey || "";
    let sortDesc = !!opts.sortDesc;
    const canCheck = r => !opts.canCheck || opts.canCheck(r);
    const eligible = id => allRows.some((r,i) => rowId(r,i)===id && canCheck(r));
    let checked = new Set((opts.initialChecked || []).filter(eligible));
    let activeId = opts.initialActiveId ?? null;
    let highlighted = new Set(activeId === null ? [] : [activeId]);
    let anchorIndex = allRows.findIndex((r,i)=>rowId(r,i)===activeId);
    const undoStack = [], redoStack = [];
    const facets = new Map();

    const root = document.createElement("div");
    root.className = "nmdc-grid";
    root.tabIndex = 0;
    root.setAttribute("role", "region");
    root.setAttribute("aria-label", opts.label || "Data table");

    const topBar = document.createElement("div");
    topBar.className = "nmdc-grid-bar";
    const search = document.createElement("input");
    search.type = "search";
    search.placeholder = opts.searchPlaceholder || "Filter table…";
    search.setAttribute("aria-label", "Filter " + (opts.label || "table"));
    const countLabel = document.createElement("span");
    countLabel.className = "nmdc-grid-count";
    const bulkWrap = document.createElement("div");
    bulkWrap.className = "nmdc-grid-bulk";
    topBar.append(search, countLabel, bulkWrap);

    for(const key of opts.facets||[]){
      const values=new Set();facets.set(key,values);
      const toggle=document.createElement("button"), menu=document.createElement("div");
      const title=columns.find(c=>c.key===key).label;
      menu.id="filter-"+key;menu.popover="auto";menu.className="facet";
      toggle.popoverTargetElement=menu;
      toggle.textContent=title+" · All ▾";
      for(const value of [...new Set(allRows.map(r=>r[key]))].sort()){
        const label=document.createElement("label"),check=document.createElement("input");
        check.type="checkbox";
        check.onchange=()=>{
          if(check.checked)values.add(value);else values.delete(value);
          toggle.textContent=title+" · "+([...values].join(", ")||"All")+" ▾";
          draw();
        };
        label.append(check,value||"Unspecified");menu.append(label);
      }
      menu.addEventListener("beforetoggle",e=>{
        toggle.setAttribute("aria-expanded",String(e.newState==="open"));
        const rect=toggle.getBoundingClientRect();
        menu.style.top=Math.max(8,Math.min(rect.bottom+4,innerHeight-260))+"px";
        menu.style.left=Math.max(8,Math.min(rect.left,innerWidth-250))+"px";
      });
      topBar.append(toggle,menu);
    }
    if(facets.size){
      const clear=document.createElement("button");
      clear.textContent="Reset filters";
      clear.onclick=()=>{
        for(const values of facets.values())values.clear();
        topBar.querySelectorAll(".facet input").forEach(i=>i.checked=false);
        topBar.querySelectorAll(".facet").forEach(menu=>{
          const b=menu.previousElementSibling;b.textContent=b.textContent.split(" · ")[0]+" · All ▾";
        });
        search.value=filterText="";draw();
      };
      topBar.append(clear);
    }
    const wrap = document.createElement("div");
    wrap.className = "scroll";
    const table = document.createElement("table");
    const thead = document.createElement("thead");
    const tbody = document.createElement("tbody");
    table.append(thead, tbody);
    wrap.append(table);

    const detail = document.createElement("div");
    detail.className = "nmdc-grid-detail";
    root.append(topBar, wrap, detail);
    container.append(root);

    function visibleRows() {
      let rows = allRows;
      for(const [key,values] of facets) if(values.size) rows=rows.filter(row=>values.has(row[key]));
      if (filterText) {
        const needle = filterText.toLowerCase();
        rows = rows.filter(r =>
          columns.some(c => String(r[c.key] ?? "").toLowerCase().includes(needle))
        );
      }
      if (sortKey) {
        rows = [...rows].sort((a, b) => {
          const av = a[sortKey] ?? "";
          const bv = b[sortKey] ?? "";
          const cmp = typeof av === "number" && typeof bv === "number"
            ? av - bv
            : String(av).localeCompare(String(bv), undefined, { numeric: true, sensitivity: "base" });
          return sortDesc ? -cmp : cmp;
        });
      }
      return rows;
    }

    function pushUndo() {
      redoStack.length=0;
      undoStack.push(new Set(checked));
      if (undoStack.length > 30) undoStack.shift();
    }

    function notifySelection() {
      if (typeof opts.onCheckedChange === "function") opts.onCheckedChange(new Set(checked));
    }

    function renderDetail(rows) {
      detail.replaceChildren();
      if (typeof opts.renderDetail !== "function") return;
      const row = rows.find((r, i) => rowId(r, i) === activeId);
      if (!row) return;
      opts.renderDetail(detail, row);
    }

    function draw() {
      const rows = visibleRows();
      const visIds = rows.map((r, i) => rowId(r, i));
      const checkableIds = rows.map((r,i)=>canCheck(r)?visIds[i]:null).filter(id=>id!==null);
      const allChecked = checkableIds.length > 0 && checkableIds.every(id => checked.has(id));
      const someChecked = checkableIds.some(id => checked.has(id));

      countLabel.textContent = `${rows.length} shown · ${checked.size} included · ${highlighted.size} selected`;

      bulkWrap.replaceChildren();
      if (opts.selectable !== false) {
        const undoBtn = document.createElement("button");
        undoBtn.type = "button";
        undoBtn.textContent = "Undo";
        undoBtn.disabled = undoStack.length === 0;
        undoBtn.onclick = () => {
          if (!undoStack.length) return;
          redoStack.push(new Set(checked)); checked = undoStack.pop();
          notifySelection();
          draw();
        };
        const redo=document.createElement("button");
        redo.textContent="Redo";redo.disabled=!redoStack.length;
        redo.onclick=()=>{
          if(!redoStack.length)return;
          undoStack.push(new Set(checked));checked=redoStack.pop();notifySelection();draw();
        };
        bulkWrap.append(undoBtn,redo);
      }
      for (const act of (opts.bulkActions || [])) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.textContent = act.label;
        if (act.primary) btn.className = "primary";
        btn.onclick = () => act.onClick({
          checked: new Set(checked),
          highlighted: new Set(highlighted),
          visibleRows: rows,
          api,
        });
        bulkWrap.append(btn);
      }

      thead.replaceChildren();
      const hr = document.createElement("tr");
      if (opts.selectable !== false) {
        const thChk = document.createElement("th");
        thChk.className = "nmdc-grid-chk";
        const master = document.createElement("input");
        master.type = "checkbox";
        master.checked = allChecked;
        master.indeterminate = !allChecked && someChecked;
        master.setAttribute("aria-label", "Include all visible rows");
        master.onchange = () => {
          pushUndo();
          if (master.checked) checkableIds.forEach(id => checked.add(id));
          else checkableIds.forEach(id => checked.delete(id));
          notifySelection();
          draw();
        };
        thChk.append(master);
        hr.append(thChk);
      }
      columns.forEach((col, colIdx) => {
        const th = document.createElement("th");
        th.textContent = col.label + (sortKey === col.key ? (sortDesc ? " ▼" : " ▲") : "");
        if (col.width) th.style.width = col.width;
        th.onclick = () => {
          if (sortKey === col.key) sortDesc = !sortDesc;
          else { sortKey = col.key; sortDesc = false; }
          draw();
        };
        if (opts.reorderable) {
          th.draggable = true;
          th.ondragstart = ev => ev.dataTransfer?.setData("application/x-nmdc-column", String(colIdx));
          th.ondragover = ev => { if(Array.from(ev.dataTransfer?.types||[]).includes("application/x-nmdc-column"))ev.preventDefault(); };
          th.ondrop = ev => {
            ev.preventDefault();
            const raw=ev.dataTransfer?.getData("application/x-nmdc-column");
            if(raw==null||raw==="")return;
            const from = Number(raw);
            if (!Number.isInteger(from) || from === colIdx || from < 0 || from >= columns.length) return;
            const [moved] = columns.splice(from, 1);
            columns.splice(colIdx, 0, moved);
            draw();
          };
        }
        hr.append(th);
      });
      thead.append(hr);

      tbody.replaceChildren();
      rows.forEach((row, idx) => {
        const id = rowId(row, idx);
        const tr = document.createElement("tr");
        tr.dataset.rowId = id;
        if (typeof opts.onRowDrag === "function" && canCheck(row)) {
          tr.draggable = true;
          tr.ondragstart = ev => {
            const visibleIds = new Set(visIds);
            const group = checked.has(id) ? checked : highlighted.has(id) ? highlighted : new Set([id]);
            opts.onRowDrag(ev, [...group].filter(k=>visibleIds.has(k)&&eligible(k)));
          };
          tr.ondragend = ev => { if (opts.onRowDragEnd) opts.onRowDragEnd(ev); };
        }
        if (highlighted.has(id)) tr.classList.add("is-selected");
        if (activeId === id) tr.classList.add("is-active");
        if (opts.selectable !== false) {
          const tdChk = document.createElement("td");
          tdChk.className = "nmdc-grid-chk";
          const cb = document.createElement("input");
          cb.type = "checkbox";
          cb.checked = checked.has(id);
          cb.disabled = !canCheck(row);
          cb.setAttribute("aria-label", "Include row " + id);
          cb.onclick = ev => {
            ev.stopPropagation();
            pushUndo();
            if (ev.shiftKey && anchorIndex >= 0) {
              const lo = Math.min(anchorIndex, idx);
              const hi = Math.max(anchorIndex, idx);
              const targetState = cb.checked;
              for (let j = lo; j <= hi; j++) {
                const rid = visIds[j];
                if (!canCheck(rows[j])) continue;
                if (targetState) checked.add(rid); else checked.delete(rid);
              }
            } else {
              if (cb.checked) checked.add(id); else checked.delete(id);
            }
            anchorIndex = idx;
            notifySelection();
            draw();
          };
          tdChk.append(cb);
          tr.append(tdChk);
        }
        for (const col of columns) {
          const td = document.createElement("td");
          const val = col.render ? col.render(row) : String(row[col.key] ?? "");
          if (val && typeof val === "object" && val.nodeType) td.append(val);
          else { td.textContent = val; td.title = val; }
          tr.append(td);
        }
        tr.onclick = ev => {
          if (ev.shiftKey && anchorIndex >= 0) {
            const lo = Math.min(anchorIndex, idx);
            const hi = Math.max(anchorIndex, idx);
            if (!ev.ctrlKey && !ev.metaKey) highlighted.clear();
            for (let j = lo; j <= hi; j++) highlighted.add(visIds[j]);
          } else if (ev.ctrlKey || ev.metaKey) {
            if (highlighted.has(id)) highlighted.delete(id);
            else highlighted.add(id);
            anchorIndex = idx;
          } else {
            highlighted = new Set([id]);
            anchorIndex = idx;
          }
          activeId = id;
          if (typeof opts.onRowSelect === "function") opts.onRowSelect(row, new Set(highlighted));
          draw();
        };
        tbody.append(tr);
      });

      renderDetail(rows);
    }

    search.oninput = () => { filterText = search.value.trim(); draw(); };

    root.addEventListener("keydown", ev => {
      if (ev.target === search || ["INPUT","TEXTAREA","SELECT","BUTTON"].includes(ev.target?.tagName)) return;
      const rows = visibleRows();
      const visIds = rows.map((r, i) => rowId(r, i));
      if (!visIds.length) return;
      if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "a") {
        ev.preventDefault();
        highlighted = new Set(visIds);
        draw();
        return;
      }
      if (ev.key === "ArrowDown" || ev.key === "ArrowUp") {
        ev.preventDefault();
        const cur = Math.max(0, visIds.indexOf(activeId));
        const next = ev.key === "ArrowDown" ? Math.min(visIds.length - 1, cur + 1) : Math.max(0, cur - 1);
        activeId = visIds[next];
        if (!ev.shiftKey) highlighted = new Set([activeId]);
        else highlighted.add(activeId);
        anchorIndex = next;
        draw();
        return;
      }
      if (ev.key === " " && opts.selectable !== false && activeId && eligible(activeId)) {
        ev.preventDefault();
        pushUndo();
        if (checked.has(activeId)) checked.delete(activeId);
        else checked.add(activeId);
        notifySelection();
        draw();
        return;
      }
      if (ev.key === "Delete" && typeof opts.onDeleteKey === "function") {
        ev.preventDefault();
        const targets = highlighted.size ? new Set(highlighted) : (activeId ? new Set([activeId]) : new Set());
        if (targets.size) opts.onDeleteKey(targets, api);
      }
    });

    const api = {
      setRows(nextRows) { allRows = Array.isArray(nextRows) ? [...nextRows] : []; draw(); },
      getChecked() { return new Set(checked); },
      getHighlighted() { return new Set(highlighted); },
      getColumns() { return columns.map(c => c.key); },
      reorderColumn(from, to) {
        if (from < 0 || from >= columns.length || to < 0 || to >= columns.length) return;
        const [moved] = columns.splice(from, 1);
        columns.splice(to, 0, moved);
        draw();
      },
      setChecked(ids) { pushUndo(); checked = new Set([...ids].filter(eligible)); notifySelection(); draw(); },
      invertChecked() {
        pushUndo();
        const rows = visibleRows();
        rows.forEach((r, i) => {
          const id = rowId(r, i);
          if (!canCheck(r)) return;
          if (checked.has(id)) checked.delete(id); else checked.add(id);
        });
        notifySelection();
        draw();
      },
      undo() {
        if (!undoStack.length) return false;
        redoStack.push(new Set(checked)); checked = undoStack.pop();
        notifySelection();
        draw();
        return true;
      },
      setFilter(text) { filterText = String(text || "").trim(); search.value = filterText; draw(); },
      sortBy(key, desc = false) { sortKey = key; sortDesc = desc; draw(); },
      visibleRows,
      root,
    };

    draw();
    return api;
  }

  window.NmdcGrid = { create: createGrid };
})();
