/**
 * Lossless Excel (.xlsx / .xlsm) spreadsheet editor mounted inside Office Studio.
 */

import { XlsxWorkbook, colIndexToLetters, formatCellRef } from "./ooxml/xlsx-model.mjs";

const MAX_UNDO = 50;

export async function mountXlsxEditor(container, { bytes, fileType, readOnly, initialSheetIndex = 0, onDirty, onSaveRequest }) {
  const wb = await XlsxWorkbook.load(bytes);

  container.innerHTML = `
    <div class="editor-root xlsx-root">
      <header class="toolbar">
        <span class="badge badge-xlsx">${String(fileType || "XLSX").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="meta" class="meta-text">0 시트</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">${readOnly ? "읽기 전용" : "저장됨"}</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="undo" class="btn btn-icon" title="실행 취소 (Ctrl+Z)" disabled>↶</button>
          <button data-act="redo" class="btn btn-icon" title="다시 실행 (Ctrl+Shift+Z)" disabled>↷</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="row-add" class="btn" title="현재 행 위에 삽입">+ 행 삽입</button>
          <button data-act="row-del" class="btn btn-danger" title="현재 행 삭제">− 행 삭제</button>
          <button data-act="clear-cell" class="btn" title="셀 비우기 (Delete)">셀 지우기</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="align-l" class="btn btn-icon" title="셀 왼쪽 정렬">좌</button>
          <button data-act="align-c" class="btn btn-icon" title="셀 가운데 정렬">중</button>
          <button data-act="align-r" class="btn btn-icon" title="셀 오른쪽 정렬">우</button>
          <button data-act="valign-t" class="btn btn-icon" title="셀 위쪽 맞춤">상</button>
          <button data-act="valign-c" class="btn btn-icon" title="셀 세로 중앙">중</button>
          <button data-act="valign-b" class="btn btn-icon" title="셀 아래쪽 맞춤">하</button>
        </div>
        <span class="spacer"></span>
        <button data-act="find" class="btn" title="검색 (Ctrl+F)">검색</button>
        <button data-act="save" class="btn btn-primary" title="저장 (Ctrl+S)">저장</button>
      </header>

      <div class="formula-bar">
        <span data-role="cell-ref" class="cell-ref-box">A1</span>
        <span class="fx-label">fx</span>
        <input data-role="formula-input" class="formula-input" type="text" placeholder="값 또는 수식(=SUM(A1:A5)) 입력 후 Enter…" />
      </div>

      <div data-role="search-bar" class="search-bar" hidden>
        <input data-role="search-input" class="search-input" type="text" placeholder="모든 시트 셀 검색…" />
        <span data-role="search-count" class="meta-text">0건</span>
        <button data-act="search-prev" class="btn btn-icon">‹</button>
        <button data-act="search-next" class="btn btn-icon">›</button>
        <span class="spacer"></span>
        <button data-act="search-close" class="btn btn-icon">✕</button>
      </div>

      <main data-role="grid-wrap" class="xlsx-grid-wrap"></main>

      <footer class="sheet-tabs-bar">
        <div data-role="sheet-tabs" class="sheet-tabs"></div>
        <button data-act="sheet-add" class="btn" title="새 시트 추가">+ 시트</button>
        <button data-act="sheet-del" class="btn btn-danger" title="현재 시트 삭제">시트 삭제</button>
      </footer>
    </div>
  `;

  const rootEl = container.querySelector(".xlsx-root");
  const qRole = (r) => rootEl.querySelector(`[data-role="${r}"]`);
  const qAct = (a) => rootEl.querySelector(`[data-act="${a}"]`);

  const metaEl = qRole("meta");
  const savePillEl = qRole("save-pill");
  const cellRefEl = qRole("cell-ref");
  const formulaInputEl = qRole("formula-input");
  const gridWrapEl = qRole("grid-wrap");
  const sheetTabsEl = qRole("sheet-tabs");
  const searchBarEl = qRole("search-bar");
  const searchInputEl = qRole("search-input");
  const searchCountEl = qRole("search-count");

  const st = {
    sheetIndex: Math.max(0, Math.min(initialSheetIndex, Math.max(0, wb.sheetCount - 1))),
    selRow: 0,
    selCol: 0,
    undoStack: [],
    redoStack: [],
    searchMatches: [],
    searchIndex: -1,
    activeCellInput: null,
  };

  function setSaveState(kind, label) {
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function pushUndo() {
    st.undoStack.push(wb.captureXmlSnapshot());
    if (st.undoStack.length > MAX_UNDO) st.undoStack.shift();
    st.redoStack.length = 0;
  }

  function mutate(fn) {
    if (readOnly) return null;
    commitInlineCell(true);
    pushUndo();
    const res = fn();
    if (res === false || res === -1) {
      st.undoStack.pop();
      return res;
    }
    render();
    onDirty();
    return res;
  }

  function undo() {
    if (readOnly || !st.undoStack.length) return;
    commitInlineCell(true);
    st.redoStack.push(wb.captureXmlSnapshot());
    wb.restoreXmlSnapshot(st.undoStack.pop());
    st.sheetIndex = Math.max(0, Math.min(st.sheetIndex, wb.sheetCount - 1));
    render();
    onDirty();
  }

  function redo() {
    if (readOnly || !st.redoStack.length) return;
    commitInlineCell(true);
    st.undoStack.push(wb.captureXmlSnapshot());
    wb.restoreXmlSnapshot(st.redoStack.pop());
    st.sheetIndex = Math.max(0, Math.min(st.sheetIndex, wb.sheetCount - 1));
    render();
    onDirty();
  }

  function commitInlineCell(apply = true) {
    const active = st.activeCellInput;
    if (!active) return;
    st.activeCellInput = null;
    const { input, row, col, initialRaw } = active;
    const nextVal = input.value;
    if (apply && nextVal !== initialRaw) {
      pushUndo();
      wb.setCellValue(st.sheetIndex, row, col, nextVal);
      render();
      onDirty();
    } else {
      render();
    }
  }

  function openInlineCell(td, row, col, initialRaw) {
    if (readOnly) return;
    commitInlineCell(true);
    const input = document.createElement("input");
    input.className = "xlsx-cell-input";
    input.value = initialRaw;
    input.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Enter") {
        e.preventDefault();
        commitInlineCell(true);
        selectCell(row + 1, col);
      } else if (e.key === "Tab") {
        e.preventDefault();
        commitInlineCell(true);
        selectCell(row, col + (e.shiftKey ? -1 : 1));
      } else if (e.key === "Escape") {
        e.preventDefault();
        commitInlineCell(false);
      }
    });
    input.addEventListener("blur", () => commitInlineCell(true));
    td.textContent = "";
    td.appendChild(input);
    st.activeCellInput = { input, row, col, initialRaw };
    input.focus();
    input.select();
  }

  function selectCell(r, c) {
    const data = wb.getSheetData(st.sheetIndex);
    if (!data) return;
    st.selRow = Math.max(0, Math.min(r, data.rowCount - 1));
    st.selCol = Math.max(0, Math.min(c, data.colCount - 1));
    const cell = data.cells.get(`${st.selRow},${st.selCol}`);
    cellRefEl.textContent = formatCellRef(st.selRow, st.selCol);
    formulaInputEl.value = cell?.raw || "";
    for (const td of gridWrapEl.querySelectorAll("td.selected")) td.classList.remove("selected");
    const target = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
    if (target) {
      target.classList.add("selected");
      target.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    }
  }

  function render() {
    metaEl.textContent = `${wb.sheetCount} 시트`;
    qAct("undo").disabled = readOnly || st.undoStack.length === 0;
    qAct("redo").disabled = readOnly || st.redoStack.length === 0;
    qAct("save").disabled = readOnly;
    qAct("row-add").disabled = readOnly;
    qAct("row-del").disabled = readOnly;
    qAct("clear-cell").disabled = readOnly;
    qAct("sheet-add").disabled = readOnly;
    qAct("sheet-del").disabled = readOnly || wb.sheetCount <= 1;
    formulaInputEl.readOnly = readOnly;

    // Sheet tabs
    sheetTabsEl.textContent = "";
    wb.sheets.forEach((sh, idx) => {
      const btn = document.createElement("button");
      btn.className = "sheet-tab";
      if (idx === st.sheetIndex) btn.classList.add("active");
      btn.textContent = sh.name;
      btn.addEventListener("click", () => {
        if (idx === st.sheetIndex) return;
        commitInlineCell(true);
        st.sheetIndex = idx;
        st.selRow = 0;
        st.selCol = 0;
        render();
      });
      btn.addEventListener("dblclick", () => {
        if (readOnly) return;
        const nextName = prompt("새 시트 이름:", sh.name);
        if (nextName && nextName.trim() !== sh.name) {
          mutate(() => wb.renameSheet(idx, nextName.trim()));
        }
      });
      sheetTabsEl.appendChild(btn);
    });

    const data = wb.getSheetData(st.sheetIndex);
    if (!data) {
      gridWrapEl.innerHTML = `<div class="status-view">시트를 불러올 수 없습니다.</div>`;
      return;
    }

    // Build merge lookup
    const mergeMaster = new Map();
    const mergeHidden = new Set();
    for (const m of data.merges) {
      mergeMaster.set(`${m.r0},${m.c0}`, { rowSpan: m.r1 - m.r0 + 1, colSpan: m.c1 - m.c0 + 1 });
      for (let r = m.r0; r <= m.r1; r++) {
        for (let c = m.c0; c <= m.c1; c++) {
          if (r !== m.r0 || c !== m.c0) mergeHidden.add(`${r},${c}`);
        }
      }
    }

    const hitSet = new Set(
      st.searchMatches.filter((m) => m.sheetIndex === st.sheetIndex).map((m) => `${m.row},${m.col}`),
    );

    const table = document.createElement("table");
    table.className = "xlsx-grid";

    // Header row with drag-to-resize column handles
    const thead = document.createElement("thead");
    const htr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "xlsx-corner";
    htr.appendChild(corner);
    const visibleRows = Math.min(400, data.rowCount);
    const visibleCols = Math.min(60, data.colCount);
    for (let c = 0; c < visibleCols; c++) {
      const th = document.createElement("th");
      th.className = "xlsx-col-hdr";
      const wPx = data.colWidthsPx?.get(c) || 104;
      th.style.width = `${wPx}px`;
      th.style.minWidth = `${wPx}px`;
      th.textContent = colIndexToLetters(c);
      if (!readOnly) {
        const resizer = document.createElement("div");
        resizer.className = "xlsx-col-resizer";
        resizer.addEventListener("pointerdown", (e) => {
          e.preventDefault();
          e.stopPropagation();
          const startX = e.clientX;
          const startW = th.offsetWidth || wPx;
          let nextW = startW;
          const onMove = (ev) => {
            nextW = Math.max(36, startW + (ev.clientX - startX));
            th.style.width = `${nextW}px`;
            th.style.minWidth = `${nextW}px`;
          };
          const onUp = () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
            if (Math.abs(nextW - startW) >= 2) {
              mutate(() => wb.setColWidth(st.sheetIndex, c, nextW));
            }
          };
          window.addEventListener("pointermove", onMove);
          window.addEventListener("pointerup", onUp);
        });
        th.appendChild(resizer);
      }
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");

    for (let r = 0; r < visibleRows; r++) {
      const tr = document.createElement("tr");
      const hPx = data.rowHeightsPx?.get(r) || 24;
      tr.style.height = `${hPx}px`;
      const rth = document.createElement("th");
      rth.className = "xlsx-row-hdr";
      rth.textContent = String(r + 1);
      if (!readOnly) {
        const rResizer = document.createElement("div");
        rResizer.className = "xlsx-row-resizer";
        rResizer.addEventListener("pointerdown", (e) => {
          e.preventDefault();
          e.stopPropagation();
          const startY = e.clientY;
          const startH = tr.offsetHeight || hPx;
          let nextH = startH;
          const onMove = (ev) => {
            nextH = Math.max(18, startH + (ev.clientY - startY));
            tr.style.height = `${nextH}px`;
          };
          const onUp = () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
            if (Math.abs(nextH - startH) >= 2) {
              mutate(() => wb.setRowHeight(st.sheetIndex, r, nextH));
            }
          };
          window.addEventListener("pointermove", onMove);
          window.addEventListener("pointerup", onUp);
        });
        rth.appendChild(rResizer);
      }
      tr.appendChild(rth);

      for (let c = 0; c < visibleCols; c++) {
        const key = `${r},${c}`;
        if (mergeHidden.has(key)) continue;
        const td = document.createElement("td");
        td.className = "xlsx-cell";
        td.dataset.r = String(r);
        td.dataset.c = String(c);
        const span = mergeMaster.get(key);
        if (span) {
          if (span.rowSpan > 1) td.rowSpan = span.rowSpan;
          if (span.colSpan > 1) td.colSpan = span.colSpan;
        }
        const cell = data.cells.get(key);
        if (cell) {
          td.textContent = cell.display;
          if (cell.style?.fill) td.style.background = cell.style.fill;
          if (cell.style?.font?.bold) td.style.fontWeight = "700";
          if (cell.style?.font?.italic) td.style.fontStyle = "italic";
          if (cell.style?.font?.color) td.style.color = cell.style.font.color;
          if (cell.style?.align) td.style.textAlign = cell.style.align;
          else if (/^-?\d+(\.\d+)?%?$/.test(cell.display)) td.style.textAlign = "right";
          if (cell.style?.valign) {
            td.style.verticalAlign = cell.style.valign === "top" ? "top" : cell.style.valign === "bottom" ? "bottom" : "middle";
          }
        }
        if (r === st.selRow && c === st.selCol) td.classList.add("selected");
        if (hitSet.has(key)) td.classList.add("pptx-search-hit");

        td.addEventListener("click", () => {
          commitInlineCell(true);
          selectCell(r, c);
        });
        td.addEventListener("dblclick", () => {
          selectCell(r, c);
          openInlineCell(td, r, c, cell?.raw || "");
        });
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    gridWrapEl.textContent = "";
    gridWrapEl.appendChild(table);

    const curCell = data.cells.get(`${st.selRow},${st.selCol}`);
    cellRefEl.textContent = formatCellRef(st.selRow, st.selCol);
    if (document.activeElement !== formulaInputEl) {
      formulaInputEl.value = curCell?.raw || "";
    }
  }

  formulaInputEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, formulaInputEl.value));
      selectCell(st.selRow + 1, st.selCol);
    } else if (e.key === "Escape") {
      formulaInputEl.blur();
      render();
    }
  });

  qAct("undo").addEventListener("click", undo);
  qAct("redo").addEventListener("click", redo);
  qAct("save").addEventListener("click", () => { commitInlineCell(true); onSaveRequest(); });
  qAct("row-add").addEventListener("click", () => mutate(() => wb.insertRow(st.sheetIndex, st.selRow)));
  qAct("row-del").addEventListener("click", () => mutate(() => wb.deleteRow(st.sheetIndex, st.selRow)));
  qAct("clear-cell").addEventListener("click", () => mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, "")));
  qAct("align-l").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { horizontal: "left" })));
  qAct("align-c").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { horizontal: "center" })));
  qAct("align-r").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { horizontal: "right" })));
  qAct("valign-t").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { vertical: "top" })));
  qAct("valign-c").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { vertical: "center" })));
  qAct("valign-b").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { vertical: "bottom" })));
  qAct("sheet-add").addEventListener("click", () => {
    const idx = mutate(() => wb.addSheet());
    if (typeof idx === "number" && idx >= 0) { st.sheetIndex = idx; st.selRow = 0; st.selCol = 0; render(); }
  });
  qAct("sheet-del").addEventListener("click", () => {
    if (mutate(() => wb.deleteSheet(st.sheetIndex))) {
      st.sheetIndex = Math.min(st.sheetIndex, wb.sheetCount - 1);
      render();
    }
  });

  function jumpSearch(idx) {
    const m = st.searchMatches[idx];
    if (!m) return;
    st.searchIndex = idx;
    searchCountEl.textContent = `${idx + 1} / ${st.searchMatches.length}`;
    if (m.sheetIndex !== st.sheetIndex) st.sheetIndex = m.sheetIndex;
    st.selRow = m.row;
    st.selCol = m.col;
    render();
    selectCell(m.row, m.col);
  }
  qAct("find").addEventListener("click", () => {
    searchBarEl.hidden = !searchBarEl.hidden;
    if (!searchBarEl.hidden) { searchInputEl.focus(); searchInputEl.select(); }
    else { st.searchMatches = []; st.searchIndex = -1; render(); }
  });
  qAct("search-close").addEventListener("click", () => { searchBarEl.hidden = true; st.searchMatches = []; st.searchIndex = -1; render(); });
  searchInputEl.addEventListener("input", () => {
    st.searchMatches = wb.search(searchInputEl.value);
    st.searchIndex = st.searchMatches.length ? 0 : -1;
    searchCountEl.textContent = st.searchMatches.length ? `1 / ${st.searchMatches.length}` : "0건";
    if (st.searchIndex >= 0) jumpSearch(0);
    else render();
  });
  qAct("search-next").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex + 1) % st.searchMatches.length); });
  qAct("search-prev").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex - 1 + st.searchMatches.length) % st.searchMatches.length); });

  const onKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const inInput = document.activeElement && ["INPUT", "TEXTAREA"].includes(document.activeElement.tagName);
    if (mod && e.key.toLowerCase() === "s") { e.preventDefault(); commitInlineCell(true); onSaveRequest(); return; }
    if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); searchBarEl.hidden = false; searchInputEl.focus(); return; }
    if (inInput) return;
    if (mod && e.key.toLowerCase() === "z") { e.preventDefault(); if (e.shiftKey) redo(); else undo(); return; }
    if (mod && e.key.toLowerCase() === "y") { e.preventDefault(); redo(); return; }

    if (e.key === "ArrowUp") { e.preventDefault(); selectCell(st.selRow - 1, st.selCol); }
    else if (e.key === "ArrowDown") { e.preventDefault(); selectCell(st.selRow + 1, st.selCol); }
    else if (e.key === "ArrowLeft") { e.preventDefault(); selectCell(st.selRow, st.selCol - 1); }
    else if (e.key === "ArrowRight") { e.preventDefault(); selectCell(st.selRow, st.selCol + 1); }
    else if (e.key === "Tab") { e.preventDefault(); selectCell(st.selRow, st.selCol + (e.shiftKey ? -1 : 1)); }
    else if (e.key === "Delete" || e.key === "Backspace") {
      if (!readOnly) { e.preventDefault(); mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, "")); }
    } else if (e.key === "Enter" && !readOnly) {
      e.preventDefault();
      const td = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
      const cell = wb.getSheetData(st.sheetIndex)?.cells.get(`${st.selRow},${st.selCol}`);
      if (td) openInlineCell(td, st.selRow, st.selCol, cell?.raw || "");
    }
  };
  window.addEventListener("keydown", onKeyDown);

  render();

  return {
    kind: "xlsx",
    getState: () => ({ sheetIndex: st.sheetIndex }),
    setSaveState,
    commitPendingEdits: () => commitInlineCell(true),
    exportBytes: () => wb.exportBytes(),
    dispose: () => {
      commitInlineCell(false);
      window.removeEventListener("keydown", onKeyDown);
    },
  };
}
