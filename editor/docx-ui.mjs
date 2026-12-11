/**
 * Lossless Word (.docx / .docm) viewer & editor mounted inside Office Studio.
 */

import { DocxDocument } from "./ooxml/docx-model.mjs";
import { resolveCssFont } from "./render.mjs";

const MAX_UNDO = 50;

export async function mountDocxEditor(container, { bytes, fileType, readOnly, onDirty, onSaveRequest }) {
  const docModel = await DocxDocument.load(bytes);

  container.innerHTML = `
    <div class="editor-root docx-root">
      <header class="toolbar">
        <span class="badge badge-docx">${String(fileType || "DOCX").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="meta" class="meta-text">0 문단</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">${readOnly ? "읽기 전용" : "저장됨"}</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="undo" class="btn btn-icon" title="실행 취소 (Ctrl+Z)" disabled>↶</button>
          <button data-act="redo" class="btn btn-icon" title="다시 실행 (Ctrl+Shift+Z)" disabled>↷</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <select data-role="heading-select" class="select-ctrl" title="문단 스타일">
            <option value="0">본문</option>
            <option value="1">제목 1</option>
            <option value="2">제목 2</option>
            <option value="3">제목 3</option>
          </select>
          <input data-role="font-size" class="size-input" type="number" min="7" max="72" step="1" value="11" title="글자 크기(pt)" />
          <button data-act="bold" class="btn btn-icon" title="굵게"><b>B</b></button>
          <button data-act="italic" class="btn btn-icon" title="기울임"><i>I</i></button>
          <button data-act="underline" class="btn btn-icon" title="밑줄"><u>U</u></button>
          <button data-act="align-l" class="btn btn-icon" title="왼쪽 정렬">좌</button>
          <button data-act="align-c" class="btn btn-icon" title="가운데 정렬">중</button>
          <button data-act="align-r" class="btn btn-icon" title="오른쪽 정렬">우</button>
          <label class="color-chip" title="글자색">글자<input data-role="color-text" type="color" value="#1c1c1e" /></label>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="add-p" class="btn">+ 문단</button>
          <button data-act="add-tbl" class="btn">+ 표</button>
          <button data-act="tbl-add-row" class="btn" hidden>+ 행</button>
          <button data-act="tbl-del-row" class="btn" hidden>− 행</button>
          <button data-act="del-block" class="btn btn-danger">삭제</button>
        </div>
        <span class="spacer"></span>
        <div class="toolbar-group">
          <button data-act="find" class="btn" title="검색 (Ctrl+F)">검색</button>
          <button data-act="outline" class="btn active" title="목차 토글">목차</button>
          <button data-act="zoom-out" class="btn btn-icon">−</button>
          <button data-act="zoom-reset" class="btn">100%</button>
          <button data-act="zoom-in" class="btn btn-icon">+</button>
        </div>
        <div class="divider"></div>
        <button data-act="save" class="btn btn-primary" title="저장 (Ctrl+S)">저장</button>
      </header>

      <div data-role="search-bar" class="search-bar" hidden>
        <input data-role="search-input" class="search-input" type="text" placeholder="문서 텍스트 및 표 검색…" />
        <span data-role="search-count" class="meta-text">0건</span>
        <button data-act="search-prev" class="btn btn-icon">‹</button>
        <button data-act="search-next" class="btn btn-icon">›</button>
        <span class="spacer"></span>
        <button data-act="search-close" class="btn btn-icon">✕</button>
      </div>

      <div class="workspace">
        <aside data-role="outline-rail" class="outline-rail">
          <div class="rail-header"><span class="meta-text">문서 목차</span></div>
          <div data-role="outline-list" class="outline-list"></div>
        </aside>
        <main data-role="doc-viewport" class="canvas-viewport doc-viewport">
          <article data-role="doc-page" class="docx-page"></article>
        </main>
      </div>
    </div>
  `;

  const rootEl = container.querySelector(".docx-root");
  const qRole = (r) => rootEl.querySelector(`[data-role="${r}"]`);
  const qAct = (a) => rootEl.querySelector(`[data-act="${a}"]`);

  const metaEl = qRole("meta");
  const savePillEl = qRole("save-pill");
  const headingSelectEl = qRole("heading-select");
  const fontSizeEl = qRole("font-size");
  const colorTextEl = qRole("color-text");
  const searchBarEl = qRole("search-bar");
  const searchInputEl = qRole("search-input");
  const searchCountEl = qRole("search-count");
  const outlineRailEl = qRole("outline-rail");
  const outlineListEl = qRole("outline-list");
  const pageEl = qRole("doc-page");

  const st = {
    selectedBlock: 0,
    zoom: 1,
    undoStack: [],
    redoStack: [],
    searchMatches: [],
    searchIndex: -1,
    activeEditor: null,
  };

  function setSaveState(kind, label) {
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function pushUndo() {
    st.undoStack.push(docModel.captureXmlSnapshot());
    if (st.undoStack.length > MAX_UNDO) st.undoStack.shift();
    st.redoStack.length = 0;
  }

  function mutate(fn) {
    if (readOnly) return null;
    closeActiveEditor(true);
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
    closeActiveEditor(true);
    st.redoStack.push(docModel.captureXmlSnapshot());
    docModel.restoreXmlSnapshot(st.undoStack.pop());
    render();
    onDirty();
  }

  function redo() {
    if (readOnly || !st.redoStack.length) return;
    closeActiveEditor(true);
    st.undoStack.push(docModel.captureXmlSnapshot());
    docModel.restoreXmlSnapshot(st.redoStack.pop());
    render();
    onDirty();
  }

  function closeActiveEditor(commit = true) {
    const active = st.activeEditor;
    if (!active) return;
    st.activeEditor = null;
    const { el, initialText, onCommit } = active;
    const nextText = el.value;
    if (commit && nextText !== initialText) onCommit(nextText);
    else render();
  }

  function openBlockEditor(blockIndex, targetEl, initialText, onCommit) {
    if (readOnly) return;
    closeActiveEditor(true);
    const ta = document.createElement("textarea");
    ta.className = "docx-inline-editor";
    ta.value = initialText;
    ta.rows = Math.max(2, initialText.split("\n").length);
    ta.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { e.preventDefault(); closeActiveEditor(false); }
      else if ((e.ctrlKey || e.metaKey) && e.key === "Enter") { e.preventDefault(); closeActiveEditor(true); }
    });
    ta.addEventListener("blur", () => closeActiveEditor(true));
    targetEl.textContent = "";
    targetEl.appendChild(ta);
    st.activeEditor = { el: ta, initialText, onCommit };
    ta.focus();
  }

  function renderParagraphRuns(target, block) {
    if (block.runs.length === 0 && block.images.length === 0) {
      target.innerHTML = `<span class="docx-empty-hint">&nbsp;</span>`;
      return;
    }
    for (const r of block.runs) {
      const span = document.createElement("span");
      span.textContent = r.text;
      const { fontFamily, fontWeight } = resolveCssFont(r.fontFamily, r.bold);
      span.style.fontFamily = fontFamily;
      span.style.fontWeight = String(fontWeight);
      span.style.fontSize = `${r.fontSizePt * (96 / 72)}px`;
      if (r.italic) span.style.fontStyle = "italic";
      const decos = [];
      if (r.underline) decos.push("underline");
      if (r.strike) decos.push("line-through");
      if (decos.length) span.style.textDecoration = decos.join(" ");
      span.style.color = r.color;
      if (r.highlight) span.style.background = r.highlight;
      target.appendChild(span);
    }
    for (const imgInfo of block.images) {
      const img = document.createElement("img");
      img.className = "docx-img";
      if (imgInfo.widthPx > 0) img.style.maxWidth = `${imgInfo.widthPx}px`;
      void docModel.getMediaUrl(imgInfo.mediaPath).then((url) => { if (url) img.src = url; });
      target.appendChild(img);
    }
  }

  function render() {
    const blocks = docModel.getBlocks();
    if (st.selectedBlock >= blocks.length) st.selectedBlock = Math.max(0, blocks.length - 1);
    metaEl.textContent = `${blocks.length} 블록`;
    qAct("undo").disabled = readOnly || st.undoStack.length === 0;
    qAct("redo").disabled = readOnly || st.redoStack.length === 0;
    qAct("save").disabled = readOnly;
    qAct("add-p").disabled = readOnly;
    qAct("add-tbl").disabled = readOnly;
    qAct("del-block").disabled = readOnly || blocks.length <= 1;

    const selBlock = blocks[st.selectedBlock] || null;
    const isPara = selBlock?.kind === "paragraph";
    const isTbl = selBlock?.kind === "table";
    qAct("tbl-add-row").hidden = !isTbl;
    qAct("tbl-del-row").hidden = !isTbl;
    headingSelectEl.disabled = readOnly || !isPara;
    fontSizeEl.disabled = readOnly || !isPara;
    colorTextEl.disabled = readOnly || !isPara;
    for (const a of ["bold", "italic", "underline", "align-l", "align-c", "align-r"]) {
      qAct(a).disabled = readOnly || !isPara;
    }
    if (isPara) {
      headingSelectEl.value = String(Math.min(3, selBlock.headingLevel || 0));
      const firstRun = selBlock.runs[0];
      fontSizeEl.value = String(Math.round(firstRun?.fontSizePt || 11));
      qAct("bold").classList.toggle("active", Boolean(firstRun?.bold));
      qAct("italic").classList.toggle("active", Boolean(firstRun?.italic));
      qAct("underline").classList.toggle("active", Boolean(firstRun?.underline));
      if (firstRun?.color && /^#[0-9a-fA-F]{6}$/.test(firstRun.color)) colorTextEl.value = firstRun.color;
    }

    // Outline
    outlineListEl.textContent = "";
    const outline = docModel.getOutline();
    if (outline.length === 0) {
      outlineListEl.innerHTML = `<div class="meta-text" style="padding:8px;">제목 스타일이 없습니다</div>`;
    } else {
      for (const item of outline) {
        const btn = document.createElement("button");
        btn.className = `outline-item outline-lvl-${Math.min(4, item.level)}`;
        btn.textContent = item.text;
        btn.addEventListener("click", () => {
          st.selectedBlock = item.blockIndex;
          render();
          pageEl.querySelector(`[data-block-index="${item.blockIndex}"]`)?.scrollIntoView?.({ behavior: "smooth", block: "center" });
        });
        outlineListEl.appendChild(btn);
      }
    }

    // Search hits
    const hitSet = new Set(st.searchMatches.map((m) => m.blockIndex));

    // Page blocks
    pageEl.textContent = "";
    pageEl.style.transform = st.zoom === 1 ? "" : `scale(${st.zoom})`;
    pageEl.style.transformOrigin = "top center";

    for (const block of blocks) {
      if (block.kind === "paragraph") {
        const pDiv = document.createElement("div");
        pDiv.className = "docx-block docx-p";
        if (block.headingLevel > 0) pDiv.classList.add(`docx-h${Math.min(3, block.headingLevel)}`);
        if (block.blockIndex === st.selectedBlock) pDiv.classList.add("selected");
        if (hitSet.has(block.blockIndex)) pDiv.classList.add("pptx-search-hit");
        pDiv.dataset.blockIndex = String(block.blockIndex);
        pDiv.style.textAlign = block.align === "center" ? "center" : block.align === "right" ? "right" : block.align === "both" ? "justify" : "left";
        if (block.indentLeftPx > 0) pDiv.style.paddingLeft = `${Math.min(180, block.indentLeftPx)}px`;
        if (block.listLevel >= 0 && block.plainText.trim()) {
          const bul = document.createElement("span");
          bul.className = "docx-bullet";
          bul.textContent = "• ";
          pDiv.appendChild(bul);
        }
        renderParagraphRuns(pDiv, block);
        pDiv.addEventListener("click", () => {
          if (st.selectedBlock !== block.blockIndex) { st.selectedBlock = block.blockIndex; render(); }
        });
        pDiv.addEventListener("dblclick", (e) => {
          e.stopPropagation();
          st.selectedBlock = block.blockIndex;
          openBlockEditor(block.blockIndex, pDiv, block.plainText, (txt) => mutate(() => docModel.updateParagraphText(block.blockIndex, txt)));
        });
        pageEl.appendChild(pDiv);
      } else if (block.kind === "table") {
        const wrap = document.createElement("div");
        wrap.className = "docx-block docx-tbl-wrap";
        if (block.blockIndex === st.selectedBlock) wrap.classList.add("selected");
        if (hitSet.has(block.blockIndex)) wrap.classList.add("pptx-search-hit");
        wrap.dataset.blockIndex = String(block.blockIndex);
        wrap.addEventListener("click", () => {
          if (st.selectedBlock !== block.blockIndex) { st.selectedBlock = block.blockIndex; render(); }
        });

        const tbl = document.createElement("table");
        tbl.className = "docx-table";
        block.rows.forEach((row, rIdx) => {
          const tr = document.createElement("tr");
          row.cells.forEach((cell, cIdx) => {
            if (cell.vMergeContinue) return;
            const td = document.createElement("td");
            if (cell.gridSpan > 1) td.colSpan = cell.gridSpan;
            if (cell.fill) td.style.background = cell.fill;
            td.textContent = cell.plainText;
            td.addEventListener("dblclick", (e) => {
              e.stopPropagation();
              st.selectedBlock = block.blockIndex;
              openBlockEditor(block.blockIndex, td, cell.plainText, (txt) => mutate(() => docModel.updateTableCellText(block.blockIndex, rIdx, cIdx, txt)));
            });
            tr.appendChild(td);
          });
          tbl.appendChild(tr);
        });
        wrap.appendChild(tbl);
        pageEl.appendChild(wrap);
      }
    }
  }

  const patchPara = (patch) => mutate(() => docModel.updateParagraphStyle(st.selectedBlock, patch));
  qAct("undo").addEventListener("click", undo);
  qAct("redo").addEventListener("click", redo);
  qAct("save").addEventListener("click", () => { closeActiveEditor(true); onSaveRequest(); });
  headingSelectEl.addEventListener("change", () => patchPara({ headingLevel: Number(headingSelectEl.value) }));
  fontSizeEl.addEventListener("change", () => { if (Number.isFinite(Number(fontSizeEl.value))) patchPara({ fontSizePt: Number(fontSizeEl.value) }); });
  qAct("bold").addEventListener("click", () => patchPara({ bold: !qAct("bold").classList.contains("active") }));
  qAct("italic").addEventListener("click", () => patchPara({ italic: !qAct("italic").classList.contains("active") }));
  qAct("underline").addEventListener("click", () => patchPara({ underline: !qAct("underline").classList.contains("active") }));
  qAct("align-l").addEventListener("click", () => patchPara({ align: "left" }));
  qAct("align-c").addEventListener("click", () => patchPara({ align: "center" }));
  qAct("align-r").addEventListener("click", () => patchPara({ align: "right" }));
  colorTextEl.addEventListener("change", () => patchPara({ color: colorTextEl.value }));

  qAct("add-p").addEventListener("click", () => {
    const idx = mutate(() => docModel.insertParagraph(st.selectedBlock, { text: "새 문단" }));
    if (typeof idx === "number" && idx >= 0) { st.selectedBlock = idx; render(); }
  });
  qAct("add-tbl").addEventListener("click", () => {
    const idx = mutate(() => docModel.insertTable(st.selectedBlock, { rows: 3, cols: 3 }));
    if (typeof idx === "number" && idx >= 0) { st.selectedBlock = idx; render(); }
  });
  qAct("tbl-add-row").addEventListener("click", () => mutate(() => docModel.addTableRow(st.selectedBlock)));
  qAct("tbl-del-row").addEventListener("click", () => mutate(() => docModel.deleteTableRow(st.selectedBlock)));
  qAct("del-block").addEventListener("click", () => mutate(() => docModel.deleteBlock(st.selectedBlock)));

  qAct("outline").addEventListener("click", () => {
    const show = outlineRailEl.hidden;
    outlineRailEl.hidden = !show;
    qAct("outline").classList.toggle("active", show);
  });
  qAct("zoom-in").addEventListener("click", () => { st.zoom = Math.min(2, st.zoom + 0.15); render(); qAct("zoom-reset").textContent = `${Math.round(st.zoom * 100)}%`; });
  qAct("zoom-out").addEventListener("click", () => { st.zoom = Math.max(0.6, st.zoom - 0.15); render(); qAct("zoom-reset").textContent = `${Math.round(st.zoom * 100)}%`; });
  qAct("zoom-reset").addEventListener("click", () => { st.zoom = 1; render(); qAct("zoom-reset").textContent = "100%"; });

  function jumpSearch(idx) {
    const m = st.searchMatches[idx];
    if (!m) return;
    st.searchIndex = idx;
    searchCountEl.textContent = `${idx + 1} / ${st.searchMatches.length}`;
    st.selectedBlock = m.blockIndex;
    render();
    pageEl.querySelector(`[data-block-index="${m.blockIndex}"]`)?.scrollIntoView?.({ behavior: "smooth", block: "center" });
  }
  qAct("find").addEventListener("click", () => {
    searchBarEl.hidden = !searchBarEl.hidden;
    if (!searchBarEl.hidden) { searchInputEl.focus(); searchInputEl.select(); }
    else { st.searchMatches = []; st.searchIndex = -1; render(); }
  });
  qAct("search-close").addEventListener("click", () => { searchBarEl.hidden = true; st.searchMatches = []; st.searchIndex = -1; render(); });
  searchInputEl.addEventListener("input", () => {
    st.searchMatches = docModel.search(searchInputEl.value);
    st.searchIndex = st.searchMatches.length ? 0 : -1;
    searchCountEl.textContent = st.searchMatches.length ? `1 / ${st.searchMatches.length}` : "0건";
    if (st.searchIndex >= 0) jumpSearch(0);
    else render();
  });
  qAct("search-next").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex + 1) % st.searchMatches.length); });
  qAct("search-prev").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex - 1 + st.searchMatches.length) % st.searchMatches.length); });

  const onKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const inInput = document.activeElement && ["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement.tagName);
    if (mod && e.key.toLowerCase() === "s") { e.preventDefault(); closeActiveEditor(true); onSaveRequest(); return; }
    if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); searchBarEl.hidden = false; searchInputEl.focus(); return; }
    if (inInput) return;
    if (mod && e.key.toLowerCase() === "z") { e.preventDefault(); if (e.shiftKey) redo(); else undo(); }
    else if (mod && e.key.toLowerCase() === "y") { e.preventDefault(); redo(); }
  };
  window.addEventListener("keydown", onKeyDown);

  render();

  return {
    kind: "docx",
    getState: () => ({}),
    setSaveState,
    commitPendingEdits: () => closeActiveEditor(true),
    exportBytes: () => docModel.exportBytes(),
    dispose: () => {
      closeActiveEditor(false);
      window.removeEventListener("keydown", onKeyDown);
      docModel.dispose();
    },
  };
}
