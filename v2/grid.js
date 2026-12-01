"use strict";
// Shared REV04.5 compact Explorer data-grid (T01 / R03 / NMDC-UX-REV04.5)
// Supports tri-state header checkbox (Option C: all filtered items), vertical multi-select filter popovers,
// active filter chips, Undo + Redo stacks, column sorting/reordering, and full keyboard navigation.
(() => {
  function createGrid(container, opts) {
    const rowId = opts.rowId || ((r, i) => String(r.id ?? i));
    let allRows = Array.isArray(opts.rows) ? [...opts.rows] : [];
    let columns = (opts.columns || []).map(c => ({ ...c }));
    let filterText = "";
    let searchInKeys = new Set(columns.map(c => c.key));
    const facetDefs = Array.isArray(opts.facetFilters) ? opts.facetFilters : [];
    const facetState = new Map(facetDefs.map(f => [f.key, new Set()]));
    let sortKey = opts.sortKey || "";
    let sortDesc = !!opts.sortDesc;
    let checked = new Set(opts.initialChecked || []);
    let highlighted = new Set();
    let activeId = null;
    let anchorIndex = -1;
    let openPopKey = null;
    const undoStack = [];
    const redoStack = [];

    const root = document.createElement("div");
    root.className = "nmdc-grid";
    root.tabIndex = 0;
    root.setAttribute("role", "region");
    root.setAttribute("aria-label", opts.label || "Data table");

    // Row 1: Compact Top Action Bar
    const topBar = document.createElement("div");
    topBar.className = "nmdc-grid-bar";
    const bulkWrap = document.createElement("div");
    bulkWrap.className = "nmdc-grid-bulk";
    const countLabel = document.createElement("span");
    countLabel.className = "nmdc-grid-count";
    topBar.append(bulkWrap, countLabel);

    // Row 2: Recessed Search & Vertical Multi-Select Popover Filter Bar
    const filterBar = document.createElement("div");
    filterBar.className = "filter-bar";
    const search = document.createElement("input");
    search.type = "search";
    search.placeholder = opts.searchPlaceholder || "Filter table…";
    search.setAttribute("aria-label", "Filter " + (opts.label || "table"));
    const facetWrap = document.createElement("div");
    facetWrap.className = "nmdc-grid-bulk";
    filterBar.append(search, facetWrap);

    // Row 3: Active Filter Chips
    const chipBar = document.createElement("div");
    chipBar.className = "chip-bar";

    const wrap = document.createElement("div");
    wrap.className = "scroll";
    const table = document.createElement("table");
    const thead = document.createElement("thead");
    const tbody = document.createElement("tbody");
    table.append(thead, tbody);
    wrap.append(table);

    const detail = document.createElement("div");
    detail.className = "nmdc-grid-detail";
    root.append(topBar, filterBar, chipBar, wrap, detail);
    container.append(root);

    if (typeof document.addEventListener === "function") {
      document.addEventListener("click", ev => {
        if (!openPopKey) return;
        const target = ev.target;
        if (target && typeof target.closest === "function" && target.closest(".popover-wrap")) return;
        openPopKey = null;
        drawFilterControls();
      });
    }

    function visibleRows() {
      let rows = allRows;
      if (filterText) {
        const needle = filterText.toLowerCase();
        const keys = searchInKeys.size ? [...searchInKeys] : columns.map(c => c.key);
        rows = rows.filter(r =>
          keys.some(k => String(r[k] ?? "").toLowerCase().includes(needle))
        );
      }
      for (const def of facetDefs) {
        const chosen = facetState.get(def.key);
        if (chosen && chosen.size) {
          rows = rows.filter(r => chosen.has(String(r[def.key] ?? "")));
        }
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
      undoStack.push(new Set(checked));
      if (undoStack.length > 30) undoStack.shift();
      redoStack.length = 0;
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

    function buildPopover(key, triggerText, titleText, items, selectedSet, onToggle) {
      const wrapPop = document.createElement("div");
      wrapPop.className = "popover-wrap";
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "sm";
      btn.textContent = triggerText;
      btn.setAttribute("aria-haspopup", "true");
      btn.setAttribute("aria-expanded", String(openPopKey === key));
      btn.onclick = ev => {
        if (ev && typeof ev.stopPropagation === "function") ev.stopPropagation();
        openPopKey = openPopKey === key ? null : key;
        drawFilterControls();
      };
      const pop = document.createElement("div");
      pop.className = "popover" + (openPopKey === key ? " open" : "");
      const ttl = document.createElement("div");
      ttl.className = "popover-title";
      ttl.textContent = titleText;
      pop.append(ttl);
      for (const [val, lbl] of items) {
        const lab = document.createElement("label");
        lab.className = "check-opt";
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.checked = selectedSet.has(val);
        cb.onchange = () => onToggle(val, cb.checked);
        const sp = document.createElement("span");
        sp.textContent = lbl;
        lab.append(cb, sp);
        pop.append(lab);
      }
      wrapPop.append(btn, pop);
      return wrapPop;
    }

    function drawFilterControls() {
      facetWrap.replaceChildren();
      if (columns.length > 1) {
        facetWrap.append(buildPopover(
          "__search_in",
          `Search in · ${searchInKeys.size} ▾`,
          "Search inside columns",
          columns.map(c => [c.key, c.label]),
          searchInKeys,
          (val, on) => {
            if (on) searchInKeys.add(val); else searchInKeys.delete(val);
            draw();
          }
        ));
      }
      for (const def of facetDefs) {
        const uniq = [...new Set(allRows.map(r => String(r[def.key] ?? "")).filter(Boolean))].sort();
        if (!uniq.length) continue;
        const chosen = facetState.get(def.key);
        facetWrap.append(buildPopover(
          def.key,
          `${def.label}${chosen.size ? ` · ${chosen.size}` : " · All"} ▾`,
          `Filter by ${def.label}`,
          uniq.map(v => [v, v]),
          chosen,
          (val, on) => {
            if (on) chosen.add(val); else chosen.delete(val);
            draw();
          }
        ));
      }

      // Active filter chips
      chipBar.replaceChildren();
      const chips = [];
      if (filterText) {
        chips.push({ label: `Search: "${filterText}"`, clear: () => { filterText = ""; search.value = ""; draw(); } });
      }
      for (const def of facetDefs) {
        const chosen = facetState.get(def.key);
        for (const v of chosen) {
          chips.push({ label: `${def.label}: ${v}`, clear: () => { chosen.delete(v); draw(); } });
        }
      }
      if (chips.length) {
        for (const c of chips) {
          const pill = document.createElement("span");
          pill.className = "filter-chip";
          pill.textContent = c.label + " ";
          const x = document.createElement("button");
          x.type = "button";
          x.textContent = "✕";
          x.setAttribute("aria-label", "Remove " + c.label);
          x.onclick = c.clear;
          pill.append(x);
          chipBar.append(pill);
        }
        const clearAll = document.createElement("button");
        clearAll.type = "button";
        clearAll.className = "ghost sm";
        clearAll.textContent = "Clear all";
        clearAll.onclick = () => {
          filterText = "";
          search.value = "";
          for (const s of facetState.values()) s.clear();
          draw();
        };
        chipBar.append(clearAll);
        chipBar.style.display = "flex";
      } else {
        chipBar.style.display = "none";
      }
    }

    function draw() {
      const rows = visibleRows();
      const visIds = rows.map((r, i) => rowId(r, i));
      const incFiltered = visIds.filter(id => checked.has(id)).length;
      const allChecked = visIds.length > 0 && incFiltered === visIds.length;
      const someChecked = incFiltered > 0 && !allChecked;

      countLabel.textContent = `${rows.length} shown · ${incFiltered} / ${rows.length} included · ${highlighted.size} selected`;

      bulkWrap.replaceChildren();
      if (opts.selectable !== false) {
        const selBtn = document.createElement("button");
        selBtn.type = "button";
        selBtn.className = "sm";
        selBtn.textContent = `Select matching (${visIds.length})`;
        selBtn.onclick = () => {
          pushUndo();
          visIds.forEach(id => checked.add(id));
          notifySelection();
          draw();
        };

        const deselBtn = document.createElement("button");
        deselBtn.type = "button";
        deselBtn.className = "sm";
        deselBtn.textContent = "Deselect matching";
        deselBtn.onclick = () => {
          pushUndo();
          visIds.forEach(id => checked.delete(id));
          notifySelection();
          draw();
        };

        const invBtn = document.createElement("button");
        invBtn.type = "button";
        invBtn.className = "sm";
        invBtn.textContent = "Invert";
        invBtn.onclick = () => api.invertChecked();

        const undoBtn = document.createElement("button");
        undoBtn.type = "button";
        undoBtn.className = "sm";
        undoBtn.textContent = "Undo";
        undoBtn.disabled = undoStack.length === 0;
        undoBtn.onclick = () => api.undo();

        const redoBtn = document.createElement("button");
        redoBtn.type = "button";
        redoBtn.className = "sm";
        redoBtn.textContent = "Redo";
        redoBtn.disabled = redoStack.length === 0;
        redoBtn.onclick = () => api.redo();

        bulkWrap.append(selBtn, deselBtn, invBtn, undoBtn, redoBtn);
      }
      for (const act of (opts.bulkActions || [])) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = act.primary ? "primary sm" : "sm";
        btn.textContent = act.label;
        btn.onclick = () => act.onClick({
          checked: new Set(checked),
          highlighted: new Set(highlighted),
          visibleRows: rows,
          api,
        });
        bulkWrap.append(btn);
      }

      drawFilterControls();

      thead.replaceChildren();
      const hr = document.createElement("tr");
      if (opts.selectable !== false) {
        const thChk = document.createElement("th");
        thChk.className = "nmdc-grid-chk";
        const master = document.createElement("input");
        master.type = "checkbox";
        master.checked = allChecked;
        master.indeterminate = someChecked;
        master.title = "Select or deselect all filtered rows";
        master.setAttribute("aria-label", "Include all visible rows");
        master.onchange = () => {
          pushUndo();
          if (master.checked) visIds.forEach(id => checked.add(id));
          else visIds.forEach(id => checked.delete(id));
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
          th.ondragstart = ev => ev.dataTransfer?.setData("text/plain", String(colIdx));
          th.ondragover = ev => ev.preventDefault();
          th.ondrop = ev => {
            ev.preventDefault();
            const from = Number(ev.dataTransfer?.getData("text/plain"));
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
        if (highlighted.has(id)) tr.classList.add("is-selected");
        if (activeId === id) tr.classList.add("is-active");
        if (opts.selectable !== false) {
          const tdChk = document.createElement("td");
          tdChk.className = "nmdc-grid-chk";
          const cb = document.createElement("input");
          cb.type = "checkbox";
          cb.checked = checked.has(id);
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
      if (ev.target === search) return;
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
      if (ev.key === " " && opts.selectable !== false && activeId) {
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
      setChecked(ids) { pushUndo(); checked = new Set(ids); notifySelection(); draw(); },
      invertChecked() {
        pushUndo();
        const rows = visibleRows();
        rows.forEach((r, i) => {
          const id = rowId(r, i);
          if (checked.has(id)) checked.delete(id); else checked.add(id);
        });
        notifySelection();
        draw();
      },
      undo() {
        if (!undoStack.length) return false;
        redoStack.push(new Set(checked));
        checked = undoStack.pop();
        notifySelection();
        draw();
        return true;
      },
      redo() {
        if (!redoStack.length) return false;
        undoStack.push(new Set(checked));
        checked = redoStack.pop();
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
