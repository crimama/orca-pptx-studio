/**
 * Rich WYSIWYG PPTX editor view mounted inside Office Studio's unified shell.
 * Supports multi-select (Shift/Cmd-click, marquee drag, Ctrl+A), batch move/align/style/copy/paste,
 * direct table column/row resizing, in-cell alignment/styling, and line spacing.
 */

import { PptxDeck, txBodyPlainText } from "./ooxml/model.mjs";
import { emuToPx, pxToEmu } from "./ooxml/xml-util.mjs";
import { findElementByPath, renderSlideSurface, resolveCssFont } from "./render.mjs";

const MAX_UNDO = 50;

function toHexInput(cssColor, fallback = "#1c1c1e") {
  if (!cssColor) return fallback;
  if (/^#[0-9a-fA-F]{6}$/.test(cssColor)) return cssColor;
  const m = String(cssColor).match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (m) {
    const h = (n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, "0");
    return `#${h(m[1])}${h(m[2])}${h(m[3])}`;
  }
  return fallback;
}

function readImageDimensions(blobUrl) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth || 400, height: img.naturalHeight || 300 });
    img.onerror = () => resolve({ width: 400, height: 300 });
    img.src = blobUrl;
  });
}

export async function mountPptxEditor(container, { bytes, fileType, readOnly, initialSlideIndex = 0, onDirty, onSaveRequest }) {
  const deck = await PptxDeck.load(bytes);

  container.innerHTML = `
    <div class="editor-root pptx-root">
      <header class="toolbar">
        <span class="badge badge-pptx">${String(fileType || "PPTX").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="slide-counter" class="meta-text">0 / 0</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">${readOnly ? "읽기 전용" : "저장됨"}</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="undo" class="btn btn-icon" title="실행 취소 (Ctrl+Z)" disabled>↶</button>
          <button data-act="redo" class="btn btn-icon" title="다시 실행 (Ctrl+Shift+Z)" disabled>↷</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="add-text" class="btn" title="텍스트 상자 추가">+ 텍스트</button>
          <select data-role="shape-picker" class="select-ctrl" title="도형 추가">
            <option value="">+ 도형…</option>
            <option value="rect">사각형</option>
            <option value="roundRect">둥근 사각형</option>
            <option value="ellipse">원 / 타원</option>
            <option value="triangle">삼각형</option>
            <option value="diamond">마름모</option>
            <option value="rightArrow">오른쪽 화살표</option>
            <option value="leftArrow">왼쪽 화살표</option>
            <option value="downArrow">아래 화살표</option>
            <option value="chevron">셰브론</option>
            <option value="hexagon">육각형</option>
          </select>
          <button data-act="add-arrow" class="btn" title="화살표 선 추가">+ 화살표</button>
          <button data-act="add-table" class="btn" title="3×3 표 추가">+ 표</button>
          <button data-act="add-image" class="btn" title="이미지 파일 삽입">+ 이미지</button>
          <input data-role="image-input" type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/svg+xml" hidden />
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <label class="color-chip" title="슬라이드 배경색">배경<input data-role="slide-bg" type="color" value="#ffffff" /></label>
          <button data-act="slide-bg-reset" class="btn" title="기본 테마 배경으로 되돌리기">초기화</button>
        </div>
        <span class="spacer"></span>
        <div class="toolbar-group">
          <button data-act="find" class="btn" title="검색 (Ctrl+F)">검색</button>
          <button data-act="notes" class="btn" title="발표자 노트">노트</button>
          <button data-act="rail" class="btn active" title="슬라이드 목록">목록</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="zoom-out" class="btn btn-icon" title="축소">−</button>
          <button data-act="zoom-fit" class="btn" title="맞춤">맞춤</button>
          <button data-act="zoom-in" class="btn btn-icon" title="확대">+</button>
        </div>
        <div class="divider"></div>
        <button data-act="present" class="btn" title="발표 모드 (F5)">발표</button>
        <button data-act="save" class="btn btn-primary" title="저장 (Ctrl+S)">저장</button>
      </header>

      <div data-role="format-bar" class="toolbar toolbar-sub" hidden>
        <span data-role="sel-label" class="meta-text">선택됨</span>
        <div class="divider"></div>

        <div data-role="text-group" class="toolbar-group">
          <select data-role="font-family" class="select-ctrl select-font" title="글꼴">
            <option value="">글꼴</option>
            <option value="NanumSquare">나눔스퀘어</option>
            <option value="NanumSquare Bold">나눔스퀘어 Bold</option>
            <option value="NanumSquare ExtraBold">나눔스퀘어 ExtraBold</option>
            <option value="Noto Sans CJK KR">Noto Sans KR</option>
            <option value="Malgun Gothic">맑은 고딕</option>
            <option value="Arial">Arial</option>
            <option value="Georgia">Georgia</option>
          </select>
          <button data-act="font-dec" class="btn btn-icon" title="글자 작게">A−</button>
          <input data-role="font-size" class="size-input" type="number" min="6" max="144" step="1" title="글자 크기(pt)" />
          <button data-act="font-inc" class="btn btn-icon" title="글자 크게">A+</button>
          <select data-role="line-height" class="select-ctrl" title="줄간격">
            <option value="">줄간격</option>
            <option value="0.9">0.9×</option>
            <option value="1">1.0×</option>
            <option value="1.15">1.15×</option>
            <option value="1.25">1.25×</option>
            <option value="1.4">1.4×</option>
            <option value="1.5">1.5×</option>
            <option value="1.75">1.75×</option>
            <option value="2">2.0×</option>
          </select>
          <button data-act="bold" class="btn btn-icon" title="굵게"><b>B</b></button>
          <button data-act="italic" class="btn btn-icon" title="기울임"><i>I</i></button>
          <button data-act="underline" class="btn btn-icon" title="밑줄"><u>U</u></button>
          <button data-act="strike" class="btn btn-icon" title="취소선"><s>S</s></button>
          <button data-act="bullet" class="btn btn-icon" title="글머리 기호 토글">•</button>
          <button data-act="align-l" class="btn btn-icon" title="가로 왼쪽 정렬">좌</button>
          <button data-act="align-c" class="btn btn-icon" title="가로 가운데 정렬">중</button>
          <button data-act="align-r" class="btn btn-icon" title="가로 오른쪽 정렬">우</button>
          <button data-act="align-j" class="btn btn-icon" title="양쪽 맞춤">양</button>
          <button data-act="valign-t" class="btn btn-icon" title="세로 위쪽 맞춤">상</button>
          <button data-act="valign-c" class="btn btn-icon" title="세로 중앙 맞춤">중</button>
          <button data-act="valign-b" class="btn btn-icon" title="세로 아래쪽 맞춤">하</button>
          <label class="color-chip" title="글자색">글자<input data-role="color-text" type="color" value="#1c1c1e" /></label>
          <div class="divider"></div>
        </div>

        <div data-role="shape-group" class="toolbar-group">
          <label class="color-chip" title="채우기색">채우기<input data-role="color-fill" type="color" value="#ffffff" /></label>
          <button data-act="nofill" class="btn" title="채우기 없음">투명</button>
          <select data-role="fill-opacity" class="select-ctrl" title="불투명도">
            <option value="1">100%</option>
            <option value="0.8">80%</option>
            <option value="0.5">50%</option>
            <option value="0.25">25%</option>
          </select>
          <label class="color-chip" title="테두리색">선<input data-role="color-stroke" type="color" value="#333333" /></label>
          <select data-role="stroke-width" class="select-ctrl" title="선 굵기">
            <option value="1">1pt</option>
            <option value="2">2pt</option>
            <option value="3">3pt</option>
            <option value="5">5pt</option>
          </select>
          <select data-role="stroke-dash" class="select-ctrl" title="선 종류">
            <option value="solid">실선</option>
            <option value="dash">파선</option>
            <option value="sysDot">점선</option>
          </select>
          <button data-act="nostroke" class="btn" title="테두리 없음">선없음</button>
          <button data-act="rotate-cw" class="btn" title="15° 회전">↻15°</button>
          <button data-act="rotate-0" class="btn" title="회전 초기화">0°</button>
          <div class="divider"></div>
        </div>

        <div data-role="table-group" class="toolbar-group" hidden>
          <label class="color-chip" title="선택 셀 배경색">셀배경<input data-role="cell-fill" type="color" value="#ffffff" /></label>
          <button data-act="cell-nofill" class="btn" title="셀 배경 투명">투명</button>
          <label class="color-chip" title="선택 열 너비(px)">열W<input data-role="cell-col-w" class="size-input" type="number" min="24" max="1200" step="10" /></label>
          <label class="color-chip" title="선택 행 높이(px)">행H<input data-role="cell-row-h" class="size-input" type="number" min="18" max="600" step="4" /></label>
          <button data-act="tbl-add-row" class="btn">+ 행</button>
          <button data-act="tbl-del-row" class="btn">− 행</button>
          <button data-act="tbl-add-col" class="btn">+ 열</button>
          <button data-act="tbl-del-col" class="btn">− 열</button>
          <div class="divider"></div>
        </div>

        <div data-role="multi-align-group" class="toolbar-group" hidden>
          <button data-act="align-obj-l" class="btn" title="왼쪽 맞춤">⇤좌</button>
          <button data-act="align-obj-ch" class="btn" title="가로 중앙 맞춤">↔중</button>
          <button data-act="align-obj-r" class="btn" title="오른쪽 맞춤">우⇥</button>
          <button data-act="align-obj-t" class="btn" title="위쪽 맞춤">⇡상</button>
          <button data-act="align-obj-cv" class="btn" title="세로 중앙 맞춤">↕중</button>
          <button data-act="align-obj-b" class="btn" title="아래쪽 맞춤">하⇣</button>
          <button data-act="dist-h" class="btn" title="가로 균등 분배 (3개 이상)">가로분배</button>
          <button data-act="dist-v" class="btn" title="세로 균등 분배 (3개 이상)">세로분배</button>
          <div class="divider"></div>
        </div>

        <div class="toolbar-group">
          <button data-act="center-h" class="btn" title="슬라이드 가로 중앙">↔중앙</button>
          <button data-act="center-v" class="btn" title="슬라이드 세로 중앙">↕중앙</button>
          <button data-act="z-forward" class="btn" title="앞으로">앞</button>
          <button data-act="z-backward" class="btn" title="뒤로">뒤</button>
          <button data-act="z-front" class="btn" title="맨 앞으로">맨앞</button>
          <button data-act="z-back" class="btn" title="맨 뒤로">맨뒤</button>
          <button data-act="dup-el" class="btn" title="복제 (Ctrl+D)">복제</button>
          <button data-act="del-el" class="btn btn-danger" title="삭제 (Delete)">삭제</button>
        </div>
      </div>

      <div data-role="search-bar" class="search-bar" hidden>
        <input data-role="search-input" class="search-input" type="text" placeholder="슬라이드 텍스트·표·노트 검색…" />
        <span data-role="search-count" class="meta-text">0건</span>
        <button data-act="search-prev" class="btn btn-icon">‹</button>
        <button data-act="search-next" class="btn btn-icon">›</button>
        <span class="spacer"></span>
        <button data-act="search-close" class="btn btn-icon">✕</button>
      </div>

      <div class="workspace">
        <aside data-role="slide-rail" class="slide-rail">
          <div class="rail-header">
            <span class="meta-text">슬라이드</span>
            <button data-act="slide-add" class="btn">+ 새 슬라이드</button>
          </div>
          <div data-role="rail-list" class="rail-list"></div>
          <div class="rail-actions">
            <button data-act="slide-up" class="btn btn-icon" title="위로">↑</button>
            <button data-act="slide-down" class="btn btn-icon" title="아래로">↓</button>
            <button data-act="slide-dup" class="btn" title="복제">복제</button>
            <button data-act="slide-hide" class="btn" title="숨김">숨김</button>
            <button data-act="slide-del" class="btn btn-danger" title="삭제">삭제</button>
          </div>
        </aside>

        <section class="center-col">
          <main data-role="canvas-viewport" class="canvas-viewport">
            <div data-role="slide-stage" class="slide-stage"></div>
          </main>
          <footer data-role="notes-panel" class="notes-panel" hidden>
            <div class="notes-header">
              <span>발표자 노트</span>
              <span>수정 시 자동 반영됩니다</span>
            </div>
            <textarea data-role="notes-textarea" class="notes-textarea" placeholder="이 슬라이드의 발표자 노트를 입력하세요…"></textarea>
          </footer>
        </section>
      </div>

      <div class="present-hud">
        <button data-act="present-prev" class="btn btn-icon">‹</button>
        <span data-role="present-counter">1 / 1</span>
        <button data-act="present-next" class="btn btn-icon">›</button>
        <button data-act="present-exit" class="btn">종료 (Esc)</button>
      </div>
    </div>
  `;

  const rootEl = container.querySelector(".pptx-root");
  const qRole = (r) => rootEl.querySelector(`[data-role="${r}"]`);
  const qAct = (a) => rootEl.querySelector(`[data-act="${a}"]`);

  const slideCounterEl = qRole("slide-counter");
  const savePillEl = qRole("save-pill");
  const formatBarEl = qRole("format-bar");
  const selLabelEl = qRole("sel-label");
  const textGroupEl = qRole("text-group");
  const shapeGroupEl = qRole("shape-group");
  const tableGroupEl = qRole("table-group");
  const multiAlignGroupEl = qRole("multi-align-group");
  const searchBarEl = qRole("search-bar");
  const searchInputEl = qRole("search-input");
  const searchCountEl = qRole("search-count");
  const slideRailEl = qRole("slide-rail");
  const railListEl = qRole("rail-list");
  const canvasViewportEl = qRole("canvas-viewport");
  const slideStageEl = qRole("slide-stage");
  const notesPanelEl = qRole("notes-panel");
  const notesTextareaEl = qRole("notes-textarea");
  const presentCounterEl = qRole("present-counter");
  const shapePickerEl = qRole("shape-picker");
  const imageInputEl = qRole("image-input");
  const slideBgInputEl = qRole("slide-bg");
  const fontFamilyEl = qRole("font-family");
  const fontSizeEl = qRole("font-size");
  const lineHeightEl = qRole("line-height");
  const colorTextEl = qRole("color-text");
  const colorFillEl = qRole("color-fill");
  const fillOpacityEl = qRole("fill-opacity");
  const colorStrokeEl = qRole("color-stroke");
  const strokeWidthEl = qRole("stroke-width");
  const strokeDashEl = qRole("stroke-dash");
  const cellFillEl = qRole("cell-fill");
  const cellColWEl = qRole("cell-col-w");
  const cellRowHEl = qRole("cell-row-h");

  const st = {
    slideIndex: Math.max(0, Math.min(initialSlideIndex, Math.max(0, deck.slideCount - 1))),
    /** @type {string[]} */
    selectedPaths: [],
    /** @type {{ elemPath: string, row: number, col: number } | null} */
    selectedCell: null,
    zoomMode: "fit",
    zoom: 1,
    currentScale: 1,
    presenting: false,
    undoStack: [],
    redoStack: [],
    activeInlineEditor: null,
    searchMatches: [],
    searchIndex: -1,
    clipboard: [],
  };

  const primaryPath = () => (st.selectedPaths.length > 0 ? st.selectedPaths[0] : null);

  function setSaveState(kind, label) {
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function updateButtons() {
    const editable = !readOnly;
    const count = deck.slideCount;
    qAct("undo").disabled = !editable || st.undoStack.length === 0;
    qAct("redo").disabled = !editable || st.redoStack.length === 0;
    qAct("save").disabled = !editable;
    for (const a of ["add-text", "add-arrow", "add-table", "add-image", "slide-bg-reset", "slide-add"]) {
      qAct(a).disabled = !editable;
    }
    shapePickerEl.disabled = !editable;
    slideBgInputEl.disabled = !editable;
    notesTextareaEl.readOnly = !editable;

    const label = count > 0 ? `${st.slideIndex + 1} / ${count}` : "0 / 0";
    slideCounterEl.textContent = label;
    presentCounterEl.textContent = label;
    qAct("slide-up").disabled = !editable || st.slideIndex <= 0;
    qAct("slide-down").disabled = !editable || st.slideIndex >= count - 1;
    qAct("slide-dup").disabled = !editable || count === 0;
    qAct("slide-hide").disabled = !editable || count === 0;
    qAct("slide-del").disabled = !editable || count <= 1;
  }

  function updateFormatBar(slideData) {
    if (!slideData || st.selectedPaths.length === 0 || readOnly) {
      formatBarEl.hidden = true;
      return;
    }
    const selectedEls = st.selectedPaths
      .map((p) => findElementByPath(slideData.elements, p))
      .filter(Boolean);
    if (selectedEls.length === 0) {
      formatBarEl.hidden = true;
      return;
    }

    formatBarEl.hidden = false;
    const multi = selectedEls.length > 1;
    const firstEl = selectedEls[0];
    const hasShape = selectedEls.some((e) => e.kind === "shape");
    const isSingleTable = selectedEls.length === 1 && firstEl.kind === "table";
    const activeCell =
      isSingleTable && st.selectedCell && st.selectedCell.elemPath === firstEl.path
        ? firstEl.table.rows[st.selectedCell.row]?.cells[st.selectedCell.col] || null
        : null;

    if (multi) {
      selLabelEl.textContent = `${selectedEls.length}개 선택됨`;
    } else if (activeCell) {
      selLabelEl.textContent = `표 셀 (${st.selectedCell.row + 1}행 ${st.selectedCell.col + 1}열)`;
    } else {
      selLabelEl.textContent = firstEl.name || firstEl.kind;
    }

    textGroupEl.hidden = !(hasShape || activeCell);
    shapeGroupEl.hidden = !(selectedEls.some((e) => e.kind === "shape" || e.kind === "connector" || e.kind === "picture"));
    tableGroupEl.hidden = !isSingleTable;
    multiAlignGroupEl.hidden = !multi;
    qAct("dist-h").disabled = selectedEls.length < 3;
    qAct("dist-v").disabled = selectedEls.length < 3;

    const txSource = activeCell ? activeCell.txBody : selectedEls.find((e) => e.kind === "shape")?.txBody;
    if (txSource) {
      const firstRun = txSource.paragraphs?.flatMap((p) => p.runs || []).find((r) => !r.isBreak);
      fontSizeEl.value = String(Math.round(firstRun?.fontSizePt || 16));
      qAct("bold").classList.toggle("active", Boolean(firstRun?.bold));
      qAct("italic").classList.toggle("active", Boolean(firstRun?.italic));
      qAct("underline").classList.toggle("active", Boolean(firstRun?.underline));
      qAct("strike").classList.toggle("active", Boolean(firstRun?.strike));
      qAct("bullet").classList.toggle("active", Boolean(txSource.paragraphs?.[0]?.bullet));
      colorTextEl.value = toHexInput(firstRun?.color, "#1c1c1e");
      fontFamilyEl.value = "";
      const lh = txSource.paragraphs?.[0]?.lineHeight;
      lineHeightEl.value = lh ? String(Number(lh.toFixed(2))) : "";
    }

    if (firstEl.fill?.color) colorFillEl.value = toHexInput(firstEl.fill.color, "#ffffff");
    if (firstEl.line?.color) colorStrokeEl.value = toHexInput(firstEl.line.color, "#333333");

    if (isSingleTable) {
      const colIdx = st.selectedCell?.col ?? 0;
      const rowIdx = st.selectedCell?.row ?? 0;
      const colEmu = firstEl.table.colWidthsEmu[colIdx] || 0;
      const rowEmu = firstEl.table.rows[rowIdx]?.heightEmu || 0;
      cellColWEl.value = colEmu ? String(Math.round(emuToPx(colEmu))) : "";
      cellRowHEl.value = rowEmu ? String(Math.round(emuToPx(rowEmu))) : "";
      cellFillEl.value = toHexInput(activeCell?.fill?.color, "#ffffff");
    }

    const singleTop = selectedEls.length === 1 && !String(firstEl.path).includes(".");
    for (const a of ["z-forward", "z-backward", "z-front", "z-back"]) {
      qAct(a).disabled = !singleTop;
    }
    const allTop = selectedEls.every((e) => !String(e.path).includes("."));
    qAct("dup-el").disabled = !allTop;
    qAct("center-h").disabled = multi;
    qAct("center-v").disabled = multi;
  }

  function pushUndo() {
    st.undoStack.push({
      xml: deck.captureXmlSnapshot(),
      slideIndex: st.slideIndex,
      selectedPaths: [...st.selectedPaths],
      selectedCell: st.selectedCell ? { ...st.selectedCell } : null,
    });
    if (st.undoStack.length > MAX_UNDO) st.undoStack.shift();
    st.redoStack.length = 0;
  }

  function mutate(fn, { refreshRail = false } = {}) {
    if (readOnly) return null;
    closeInlineEditor(true);
    pushUndo();
    const res = fn();
    if (res === false || res === null || res === -1) {
      st.undoStack.pop();
      return res;
    }
    renderActiveSlide();
    if (refreshRail) renderThumbnails();
    else refreshSingleThumbnail(st.slideIndex);
    updateButtons();
    onDirty();
    return res;
  }

  function undo() {
    if (readOnly || st.undoStack.length === 0) return;
    closeInlineEditor(true);
    st.redoStack.push({
      xml: deck.captureXmlSnapshot(),
      slideIndex: st.slideIndex,
      selectedPaths: [...st.selectedPaths],
      selectedCell: st.selectedCell ? { ...st.selectedCell } : null,
    });
    const prev = st.undoStack.pop();
    deck.restoreXmlSnapshot(prev.xml);
    st.slideIndex = Math.max(0, Math.min(prev.slideIndex, deck.slideCount - 1));
    st.selectedPaths = prev.selectedPaths || [];
    st.selectedCell = prev.selectedCell || null;
    renderAll();
    onDirty();
  }

  function redo() {
    if (readOnly || st.redoStack.length === 0) return;
    closeInlineEditor(true);
    st.undoStack.push({
      xml: deck.captureXmlSnapshot(),
      slideIndex: st.slideIndex,
      selectedPaths: [...st.selectedPaths],
      selectedCell: st.selectedCell ? { ...st.selectedCell } : null,
    });
    const next = st.redoStack.pop();
    deck.restoreXmlSnapshot(next.xml);
    st.slideIndex = Math.max(0, Math.min(next.slideIndex, deck.slideCount - 1));
    st.selectedPaths = next.selectedPaths || [];
    st.selectedCell = next.selectedCell || null;
    renderAll();
    onDirty();
  }

  function computeScale(w, h) {
    const pad = st.presenting ? 24 : 48;
    const availW = Math.max(200, canvasViewportEl.clientWidth - pad);
    const availH = Math.max(150, canvasViewportEl.clientHeight - pad);
    const fit = Math.min(availW / w, availH / h);
    if (st.zoomMode === "fit" || st.presenting) return Math.max(0.15, Math.min(st.presenting ? 4 : 2.5, fit));
    return Math.max(0.2, Math.min(3, st.zoom));
  }

  function applyScale() {
    const w = deck.slideWidthPx;
    const h = deck.slideHeightPx;
    const scale = computeScale(w, h);
    st.currentScale = scale;
    slideStageEl.style.width = `${Math.round(w * scale)}px`;
    slideStageEl.style.height = `${Math.round(h * scale)}px`;
    const surf = slideStageEl.querySelector(".pptx-slide-surface");
    if (surf) surf.style.transform = `scale(${scale})`;
  }

  function activeSearchHighlights() {
    const set = new Set();
    for (const m of st.searchMatches) {
      if (m.slideIndex === st.slideIndex && m.elemPath !== null) set.add(m.elemPath);
    }
    return set.size > 0 ? set : null;
  }

  function renderActiveSlide(hideTextForPath = null) {
    const slideData = deck.getSlideData(st.slideIndex);
    if (!slideData) return;
    slideStageEl.textContent = "";
    const surface = renderSlideSurface(document, deck, slideData, {
      interactive: !st.presenting,
      selectedPaths: st.presenting ? [] : st.selectedPaths,
      selectedCell: st.presenting ? null : st.selectedCell,
      highlightedPaths: activeSearchHighlights(),
      hideTextForPath,
    });
    slideStageEl.appendChild(surface);
    applyScale();
    if (slideData.background?.color) {
      slideBgInputEl.value = toHexInput(slideData.background.color, "#ffffff");
    }
    if (document.activeElement !== notesTextareaEl) {
      notesTextareaEl.value = slideData.notesText || "";
    }
    updateFormatBar(slideData);
    updateButtons();
  }

  function buildThumbCard(index) {
    const slideData = deck.getSlideData(index);
    const card = document.createElement("div");
    card.className = "thumb-card";
    card.dataset.slideIndex = String(index);
    if (index === st.slideIndex) card.classList.add("active");
    if (slideData?.hidden) card.classList.add("hidden-slide");

    const thumbW = 172;
    const thumbH = Math.round(thumbW * (deck.slideHeightPx / deck.slideWidthPx));
    const scale = thumbW / deck.slideWidthPx;
    const frame = document.createElement("div");
    frame.className = "thumb-frame";
    frame.style.width = `${thumbW}px`;
    frame.style.height = `${thumbH}px`;
    if (slideData) {
      const mini = renderSlideSurface(document, deck, slideData, { interactive: false });
      mini.style.transform = `scale(${scale})`;
      frame.appendChild(mini);
    }
    const meta = document.createElement("div");
    meta.className = "thumb-meta";
    meta.innerHTML = `<span>${index + 1}</span><span>${slideData?.hidden ? "숨김" : ""}</span>`;
    card.appendChild(frame);
    card.appendChild(meta);
    card.addEventListener("click", () => selectSlide(index));
    return card;
  }

  function renderThumbnails() {
    railListEl.textContent = "";
    for (let i = 0; i < deck.slideCount; i++) railListEl.appendChild(buildThumbCard(i));
    railListEl.querySelector(".thumb-card.active")?.scrollIntoView?.({ block: "nearest" });
  }

  function refreshSingleThumbnail(index) {
    const old = railListEl.querySelector(`.thumb-card[data-slide-index="${index}"]`);
    if (old) old.replaceWith(buildThumbCard(index));
  }

  function renderAll() {
    renderActiveSlide();
    renderThumbnails();
  }

  function selectSlide(index) {
    const clamped = Math.max(0, Math.min(index, deck.slideCount - 1));
    if (clamped === st.slideIndex && !st.activeInlineEditor) return;
    closeInlineEditor(true);
    st.slideIndex = clamped;
    st.selectedPaths = [];
    st.selectedCell = null;
    renderActiveSlide();
    for (const c of railListEl.querySelectorAll(".thumb-card")) {
      c.classList.toggle("active", Number(c.dataset.slideIndex) === st.slideIndex);
    }
    railListEl.querySelector(".thumb-card.active")?.scrollIntoView?.({ block: "nearest" });
  }

  /* Inline Text & Table Editing */
  function closeInlineEditor(commit = true) {
    const active = st.activeInlineEditor;
    if (!active) return;
    st.activeInlineEditor = null;
    const { textarea, initialText, onCommit } = active;
    const finalText = textarea.value;
    textarea.remove();
    if (commit && finalText !== initialText) onCommit(finalText);
    else renderActiveSlide();
  }

  function openInlineShapeEditor(elemPath) {
    if (readOnly || st.presenting) return;
    const slideData = deck.getSlideData(st.slideIndex);
    const el = slideData ? findElementByPath(slideData.elements, elemPath) : null;
    if (!el || el.kind !== "shape") return;

    closeInlineEditor(true);
    const initialText = txBodyPlainText(el.txBody);
    renderActiveSlide(elemPath);

    const surface = slideStageEl.querySelector(".pptx-slide-surface");
    if (!surface) return;
    const ta = document.createElement("textarea");
    ta.className = "inline-editor";
    ta.value = initialText;
    ta.style.left = `${emuToPx(el.xfrm.x)}px`;
    ta.style.top = `${emuToPx(el.xfrm.y)}px`;
    ta.style.width = `${Math.max(60, emuToPx(el.xfrm.cx))}px`;
    ta.style.height = `${Math.max(36, emuToPx(el.xfrm.cy))}px`;

    const pad = el.txBody?.paddingPx || { top: 4, right: 8, bottom: 4, left: 8 };
    ta.style.padding = `${pad.top}px ${pad.right}px ${pad.bottom}px ${pad.left}px`;
    const firstP = el.txBody?.paragraphs?.[0];
    const firstRun = el.txBody?.paragraphs?.flatMap((p) => p.runs || []).find((r) => !r.isBreak);
    const { fontFamily, fontWeight } = resolveCssFont(firstRun?.fontFamily, firstRun?.bold);
    ta.style.fontFamily = fontFamily;
    ta.style.fontWeight = String(fontWeight);
    ta.style.fontSize = `${(firstRun?.fontSizePt || 18) * (96 / 72)}px`;
    if (firstP?.lineHeight) ta.style.lineHeight = String(firstP.lineHeight);
    ta.style.textAlign = firstP?.align === "ctr" ? "center" : firstP?.align === "r" ? "right" : "left";

    ta.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { e.preventDefault(); closeInlineEditor(false); }
      else if ((e.ctrlKey || e.metaKey) && e.key === "Enter") { e.preventDefault(); closeInlineEditor(true); }
    });
    ta.addEventListener("blur", () => closeInlineEditor(true));

    surface.appendChild(ta);
    st.activeInlineEditor = {
      textarea: ta,
      initialText,
      onCommit: (txt) => mutate(() => deck.updateShapeText(st.slideIndex, elemPath, txt)),
    };
    ta.focus();
    ta.select();
  }

  function openInlineTableCellEditor(elemPath, rowIdx, colIdx, tdEl) {
    if (readOnly || st.presenting) return;
    const slideData = deck.getSlideData(st.slideIndex);
    const el = slideData ? findElementByPath(slideData.elements, elemPath) : null;
    const cell = el?.kind === "table" ? el.table.rows[rowIdx]?.cells[colIdx] : null;
    if (!cell) return;

    closeInlineEditor(true);
    const initialText = txBodyPlainText(cell.txBody);
    const surface = slideStageEl.querySelector(".pptx-slide-surface");
    if (!surface) return;
    const surfaceRect = surface.getBoundingClientRect();
    const tdRect = tdEl.getBoundingClientRect();
    const scale = st.currentScale || 1;

    const ta = document.createElement("textarea");
    ta.className = "inline-editor";
    ta.value = initialText;
    ta.style.left = `${(tdRect.left - surfaceRect.left) / scale}px`;
    ta.style.top = `${(tdRect.top - surfaceRect.top) / scale}px`;
    ta.style.width = `${Math.max(48, tdRect.width / scale)}px`;
    ta.style.height = `${Math.max(28, tdRect.height / scale)}px`;
    ta.style.padding = "4px 6px";
    const firstRun = cell.txBody?.paragraphs?.flatMap((p) => p.runs || []).find((r) => !r.isBreak);
    const { fontFamily, fontWeight } = resolveCssFont(firstRun?.fontFamily, firstRun?.bold);
    ta.style.fontFamily = fontFamily;
    ta.style.fontWeight = String(fontWeight);
    ta.style.fontSize = `${(firstRun?.fontSizePt || 13) * (96 / 72)}px`;

    ta.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { e.preventDefault(); closeInlineEditor(false); }
      else if ((e.ctrlKey || e.metaKey) && e.key === "Enter") { e.preventDefault(); closeInlineEditor(true); }
    });
    ta.addEventListener("blur", () => closeInlineEditor(true));

    surface.appendChild(ta);
    st.activeInlineEditor = {
      textarea: ta,
      initialText,
      onCommit: (txt) => mutate(() => deck.updateTableCellText(st.slideIndex, elemPath, rowIdx, colIdx, txt)),
    };
    ta.focus();
    ta.select();
  }

  /* Pointer Interactions: Multi-Select, Marquee, Drag-Move, 8-Handle Resize, Table Col/Row Resize */
  let activeDrag = null;
  let guideH = null;
  let guideV = null;
  let marqueeEl = null;

  function clearGuidesAndMarquee() {
    guideH?.remove();
    guideV?.remove();
    marqueeEl?.remove();
    guideH = null;
    guideV = null;
    marqueeEl = null;
  }

  function showSnapGuides(surface, snapX, snapY) {
    guideH?.remove();
    guideV?.remove();
    guideH = null;
    guideV = null;
    if (snapX !== null) {
      guideV = document.createElement("div");
      guideV.className = "snap-guide-v";
      guideV.style.left = `${snapX}px`;
      surface.appendChild(guideV);
    }
    if (snapY !== null) {
      guideH = document.createElement("div");
      guideH.className = "snap-guide-h";
      guideH.style.top = `${snapY}px`;
      surface.appendChild(guideH);
    }
  }

  slideStageEl.addEventListener("pointerdown", (e) => {
    if (st.presenting || st.activeInlineEditor || e.button !== 0) return;

    // 1. Table column divider drag
    const colResizer = e.target.closest?.("[data-table-col-resize]");
    if (colResizer && !readOnly) {
      e.preventDefault();
      e.stopPropagation();
      activeDrag = {
        mode: "table-col",
        elemPath: colResizer.dataset.elemPath,
        colIndex: Number(colResizer.dataset.tableColResize),
        startClientX: e.clientX,
        origLeftPx: parseFloat(colResizer.style.left) || 0,
        handleEl: colResizer,
        moved: false,
      };
      window.addEventListener("pointermove", onPointerMove);
      window.addEventListener("pointerup", onPointerUp);
      return;
    }

    // 2. Table row divider drag
    const rowResizer = e.target.closest?.("[data-table-row-resize]");
    if (rowResizer && !readOnly) {
      e.preventDefault();
      e.stopPropagation();
      const slideData = deck.getSlideData(st.slideIndex);
      const tblEl = findElementByPath(slideData?.elements || [], rowResizer.dataset.elemPath);
      const rIdx = Number(rowResizer.dataset.tableRowResize);
      const origHeightEmu = tblEl?.table?.rows[rIdx]?.heightEmu || 370840;
      activeDrag = {
        mode: "table-row",
        elemPath: rowResizer.dataset.elemPath,
        rowIndex: rIdx,
        startClientY: e.clientY,
        origTopPx: parseFloat(rowResizer.style.top) || 0,
        origHeightEmu,
        handleEl: rowResizer,
        moved: false,
      };
      window.addEventListener("pointermove", onPointerMove);
      window.addEventListener("pointerup", onPointerUp);
      return;
    }

    // 3. Single-element 8-direction resize handle
    const handleEl = e.target.closest?.(".pptx-handle");
    if (handleEl && st.selectedPaths.length === 1 && !readOnly) {
      e.preventDefault();
      const p = primaryPath();
      const slideData = deck.getSlideData(st.slideIndex);
      const el = slideData ? findElementByPath(slideData.elements, p) : null;
      if (!el || !el.editable) return;
      activeDrag = {
        mode: "resize",
        dir: handleEl.dataset.resizeDir,
        elemPath: p,
        startClientX: e.clientX,
        startClientY: e.clientY,
        origX: emuToPx(el.xfrm.x),
        origY: emuToPx(el.xfrm.y),
        origW: emuToPx(el.xfrm.cx),
        origH: emuToPx(el.xfrm.cy),
        moved: false,
      };
      window.addEventListener("pointermove", onPointerMove);
      window.addEventListener("pointerup", onPointerUp);
      return;
    }

    // 4. Click on an element (or table cell)
    const targetEl = e.target.closest?.("[data-elem-path]");
    const tdEl = e.target.closest?.("td[data-table-row]");

    if (!targetEl) {
      // Empty slide area: start marquee rubber-band multi-select
      if (!e.shiftKey && !(e.ctrlKey || e.metaKey) && (st.selectedPaths.length > 0 || st.selectedCell)) {
        st.selectedPaths = [];
        st.selectedCell = null;
        renderActiveSlide();
      }
      const surface = slideStageEl.querySelector(".pptx-slide-surface");
      if (!surface) return;
      const rect = surface.getBoundingClientRect();
      const scale = st.currentScale || 1;
      activeDrag = {
        mode: "marquee",
        surfaceRect: rect,
        startX: (e.clientX - rect.left) / scale,
        startY: (e.clientY - rect.top) / scale,
        additive: Boolean(e.shiftKey || e.ctrlKey || e.metaKey),
        moved: false,
      };
      window.addEventListener("pointermove", onPointerMove);
      window.addEventListener("pointerup", onPointerUp);
      return;
    }

    const elemPath = targetEl.dataset.elemPath;
    const isToggle = Boolean(e.shiftKey || e.ctrlKey || e.metaKey);

    if (isToggle) {
      st.selectedCell = null;
      if (st.selectedPaths.includes(elemPath)) {
        st.selectedPaths = st.selectedPaths.filter((p) => p !== elemPath);
      } else {
        st.selectedPaths = [...st.selectedPaths, elemPath];
      }
      renderActiveSlide();
    } else {
      const alreadyInMulti = st.selectedPaths.length > 1 && st.selectedPaths.includes(elemPath);
      if (tdEl) {
        st.selectedPaths = [elemPath];
        st.selectedCell = {
          elemPath,
          row: Number(tdEl.dataset.tableRow),
          col: Number(tdEl.dataset.tableCol),
        };
        renderActiveSlide();
      } else if (!alreadyInMulti) {
        st.selectedCell = null;
        if (st.selectedPaths.length !== 1 || st.selectedPaths[0] !== elemPath) {
          st.selectedPaths = [elemPath];
          renderActiveSlide();
        }
      }
    }

    if (readOnly || st.selectedPaths.length === 0) return;
    const slideData = deck.getSlideData(st.slideIndex);
    const items = st.selectedPaths
      .map((p) => findElementByPath(slideData?.elements || [], p))
      .filter((el) => el && el.editable)
      .map((el) => ({
        path: el.path,
        origX: emuToPx(el.xfrm.x),
        origY: emuToPx(el.xfrm.y),
        origW: emuToPx(el.xfrm.cx),
        origH: emuToPx(el.xfrm.cy),
      }));
    if (items.length === 0) return;

    activeDrag = {
      mode: "move",
      items,
      startClientX: e.clientX,
      startClientY: e.clientY,
      moved: false,
    };
    window.addEventListener("pointermove", onPointerMove);
    window.addEventListener("pointerup", onPointerUp);
  });

  function onPointerMove(e) {
    if (!activeDrag) return;
    const scale = st.currentScale || 1;
    const surface = slideStageEl.querySelector(".pptx-slide-surface");

    if (activeDrag.mode === "table-col") {
      const dx = (e.clientX - activeDrag.startClientX) / scale;
      if (!activeDrag.moved && Math.abs(dx) < 2) return;
      activeDrag.moved = true;
      activeDrag.deltaPx = dx;
      activeDrag.handleEl.style.left = `${activeDrag.origLeftPx + dx}px`;
      activeDrag.handleEl.classList.add("dragging");
      return;
    }

    if (activeDrag.mode === "table-row") {
      const dy = (e.clientY - activeDrag.startClientY) / scale;
      if (!activeDrag.moved && Math.abs(dy) < 2) return;
      activeDrag.moved = true;
      activeDrag.deltaPx = dy;
      activeDrag.handleEl.style.top = `${activeDrag.origTopPx + dy}px`;
      activeDrag.handleEl.classList.add("dragging");
      return;
    }

    if (activeDrag.mode === "marquee") {
      const curX = (e.clientX - activeDrag.surfaceRect.left) / scale;
      const curY = (e.clientY - activeDrag.surfaceRect.top) / scale;
      if (!activeDrag.moved && Math.hypot(curX - activeDrag.startX, curY - activeDrag.startY) < 4) return;
      activeDrag.moved = true;
      const x0 = Math.min(activeDrag.startX, curX);
      const y0 = Math.min(activeDrag.startY, curY);
      const w = Math.abs(curX - activeDrag.startX);
      const h = Math.abs(curY - activeDrag.startY);
      activeDrag.rect = { x0, y0, x1: x0 + w, y1: y0 + h };
      if (!marqueeEl && surface) {
        marqueeEl = document.createElement("div");
        marqueeEl.className = "marquee-box";
        surface.appendChild(marqueeEl);
      }
      if (marqueeEl) {
        marqueeEl.style.left = `${x0}px`;
        marqueeEl.style.top = `${y0}px`;
        marqueeEl.style.width = `${w}px`;
        marqueeEl.style.height = `${h}px`;
      }
      return;
    }

    const dx = (e.clientX - activeDrag.startClientX) / scale;
    const dy = (e.clientY - activeDrag.startClientY) / scale;
    if (!activeDrag.moved && Math.hypot(dx, dy) < 3) return;
    activeDrag.moved = true;

    if (activeDrag.mode === "move") {
      let effDx = dx;
      let effDy = dy;
      let snapX = null;
      let snapY = null;

      // Center snap based on combined bounding box
      const minX = Math.min(...activeDrag.items.map((i) => i.origX));
      const maxX = Math.max(...activeDrag.items.map((i) => i.origX + i.origW));
      const minY = Math.min(...activeDrag.items.map((i) => i.origY));
      const maxY = Math.max(...activeDrag.items.map((i) => i.origY + i.origH));
      const cxSlide = deck.slideWidthPx / 2;
      const cySlide = deck.slideHeightPx / 2;
      const boxCx = (minX + maxX) / 2 + dx;
      const boxCy = (minY + maxY) / 2 + dy;
      if (Math.abs(boxCx - cxSlide) < 6) {
        effDx = cxSlide - (minX + maxX) / 2;
        snapX = cxSlide;
      }
      if (Math.abs(boxCy - cySlide) < 6) {
        effDy = cySlide - (minY + maxY) / 2;
        snapY = cySlide;
      }

      activeDrag.effDx = effDx;
      activeDrag.effDy = effDy;

      if (surface) {
        showSnapGuides(surface, snapX, snapY);
        for (const item of activeDrag.items) {
          const domEl = surface.querySelector(`.pptx-el[data-elem-path="${item.path}"]`);
          const selBox = surface.querySelector(`.pptx-selection-box[data-elem-path="${item.path}"]`);
          for (const node of [domEl, selBox]) {
            if (!node) continue;
            node.style.left = `${item.origX + effDx}px`;
            node.style.top = `${item.origY + effDy}px`;
          }
        }
        const grp = surface.querySelector(".pptx-selection-group-bounds");
        if (grp) {
          grp.style.left = `${minX + effDx}px`;
          grp.style.top = `${minY + effDy}px`;
        }
      }
      return;
    }

    // Resize single element
    let nx = activeDrag.origX;
    let ny = activeDrag.origY;
    let nw = activeDrag.origW;
    let nh = activeDrag.origH;
    const dir = activeDrag.dir;
    if (dir.includes("e")) nw = Math.max(16, activeDrag.origW + dx);
    if (dir.includes("s")) nh = Math.max(16, activeDrag.origH + dy);
    if (dir.includes("w")) {
      const clamped = Math.min(dx, activeDrag.origW - 16);
      nx = activeDrag.origX + clamped;
      nw = activeDrag.origW - clamped;
    }
    if (dir.includes("n")) {
      const clamped = Math.min(dy, activeDrag.origH - 16);
      ny = activeDrag.origY + clamped;
      nh = activeDrag.origH - clamped;
    }
    activeDrag.next = { x: nx, y: ny, w: nw, h: nh };

    if (surface) {
      const domEl = surface.querySelector(`.pptx-el[data-elem-path="${activeDrag.elemPath}"]`);
      const selBox = surface.querySelector(".pptx-selection-box");
      for (const node of [domEl, selBox]) {
        if (!node) continue;
        node.style.left = `${nx}px`;
        node.style.top = `${ny}px`;
        node.style.width = `${nw}px`;
        node.style.height = `${nh}px`;
      }
    }
  }

  function onPointerUp() {
    window.removeEventListener("pointermove", onPointerMove);
    window.removeEventListener("pointerup", onPointerUp);
    clearGuidesAndMarquee();
    const drag = activeDrag;
    activeDrag = null;
    if (!drag || !drag.moved) return;

    if (drag.mode === "table-col") {
      mutate(() => deck.resizeTableCol(st.slideIndex, drag.elemPath, drag.colIndex, pxToEmu(drag.deltaPx)));
      return;
    }
    if (drag.mode === "table-row") {
      mutate(() => deck.setTableRowHeight(st.slideIndex, drag.elemPath, drag.rowIndex, drag.origHeightEmu + pxToEmu(drag.deltaPx)));
      return;
    }
    if (drag.mode === "marquee" && drag.rect) {
      const { x0, y0, x1, y1 } = drag.rect;
      const slideData = deck.getSlideData(st.slideIndex);
      const hitPaths = (slideData?.elements || [])
        .filter((el) => {
          if (!el.editable) return false;
          const ex0 = emuToPx(el.xfrm.x);
          const ey0 = emuToPx(el.xfrm.y);
          const ex1 = ex0 + emuToPx(el.xfrm.cx);
          const ey1 = ey0 + emuToPx(el.xfrm.cy);
          return !(ex1 < x0 || ex0 > x1 || ey1 < y0 || ey0 > y1);
        })
        .map((el) => el.path);
      st.selectedCell = null;
      if (drag.additive) {
        st.selectedPaths = Array.from(new Set([...st.selectedPaths, ...hitPaths]));
      } else {
        st.selectedPaths = hitPaths;
      }
      renderActiveSlide();
      return;
    }
    if (drag.mode === "move" && Number.isFinite(drag.effDx)) {
      mutate(() =>
        deck.moveElements(
          st.slideIndex,
          drag.items.map((i) => i.path),
          pxToEmu(drag.effDx),
          pxToEmu(drag.effDy),
        ),
      );
      return;
    }
    if (drag.mode === "resize" && drag.next) {
      mutate(() =>
        deck.updateElementTransform(st.slideIndex, drag.elemPath, {
          x: pxToEmu(drag.next.x),
          y: pxToEmu(drag.next.y),
          cx: pxToEmu(drag.next.w),
          cy: pxToEmu(drag.next.h),
        }),
      );
    }
  }

  slideStageEl.addEventListener("dblclick", (e) => {
    if (readOnly || st.presenting) return;
    const tdEl = e.target.closest?.("td[data-table-row]");
    if (tdEl) {
      e.preventDefault();
      openInlineTableCellEditor(tdEl.dataset.elemPath, Number(tdEl.dataset.tableRow), Number(tdEl.dataset.tableCol), tdEl);
      return;
    }
    const elNode = e.target.closest?.("[data-elem-path]");
    if (elNode && elNode.dataset.elemKind === "shape") {
      e.preventDefault();
      openInlineShapeEditor(elNode.dataset.elemPath);
    }
  });

  /* Style Patching (works for single shape, multi-selected shapes, OR selected table cell!) */
  const patchStyle = (patch) => {
    if (st.selectedPaths.length === 0) return;
    if (st.selectedCell && st.selectedPaths.length === 1 && st.selectedPaths[0] === st.selectedCell.elemPath) {
      mutate(() =>
        deck.updateTableCellStyle(
          st.slideIndex,
          st.selectedCell.elemPath,
          st.selectedCell.row,
          st.selectedCell.col,
          patch,
        ),
      );
      return;
    }
    mutate(() => {
      let ok = false;
      for (const p of st.selectedPaths) {
        if (deck.updateElementStyle(st.slideIndex, p, patch)) ok = true;
      }
      return ok;
    });
  };

  /* Toolbar Actions */
  qAct("undo").addEventListener("click", undo);
  qAct("redo").addEventListener("click", redo);
  qAct("save").addEventListener("click", () => { closeInlineEditor(true); onSaveRequest(); });

  qAct("add-text").addEventListener("click", () => {
    const p = mutate(() => deck.addShape(st.slideIndex, { kind: "textbox" }));
    if (p) { st.selectedPaths = [p]; st.selectedCell = null; renderActiveSlide(); openInlineShapeEditor(p); }
  });

  shapePickerEl.addEventListener("change", () => {
    const kind = shapePickerEl.value;
    shapePickerEl.value = "";
    if (!kind) return;
    const p = mutate(() => deck.addShape(st.slideIndex, { kind }));
    if (p) { st.selectedPaths = [p]; st.selectedCell = null; renderActiveSlide(); }
  });

  qAct("add-arrow").addEventListener("click", () => {
    const p = mutate(() => deck.addConnector(st.slideIndex, { tailEnd: "triangle" }));
    if (p) { st.selectedPaths = [p]; st.selectedCell = null; renderActiveSlide(); }
  });

  qAct("add-table").addEventListener("click", () => {
    const p = mutate(() => deck.addTable(st.slideIndex, { rows: 3, cols: 3 }));
    if (p) { st.selectedPaths = [p]; st.selectedCell = { elemPath: p, row: 0, col: 0 }; renderActiveSlide(); }
  });

  qAct("add-image").addEventListener("click", () => imageInputEl.click());
  imageInputEl.addEventListener("change", async () => {
    const file = imageInputEl.files?.[0];
    imageInputEl.value = "";
    if (!file) return;
    const ab = await file.arrayBuffer();
    const blobUrl = URL.createObjectURL(new Blob([ab], { type: file.type || "image/png" }));
    const dims = await readImageDimensions(blobUrl);
    URL.revokeObjectURL(blobUrl);
    const p = mutate(() =>
      deck.addImage(st.slideIndex, {
        bytes: new Uint8Array(ab),
        mimeType: file.type || "image/png",
        widthPx: dims.width,
        heightPx: dims.height,
      }),
    );
    if (p) { st.selectedPaths = [p]; st.selectedCell = null; renderActiveSlide(); }
  });

  slideBgInputEl.addEventListener("change", () => mutate(() => deck.setSlideBackground(st.slideIndex, slideBgInputEl.value)));
  qAct("slide-bg-reset").addEventListener("click", () => mutate(() => deck.setSlideBackground(st.slideIndex, null)));

  fontFamilyEl.addEventListener("change", () => { if (fontFamilyEl.value) patchStyle({ fontFamily: fontFamilyEl.value }); });
  qAct("font-dec").addEventListener("click", () => patchStyle({ fontSizePt: Math.max(6, (Number(fontSizeEl.value) || 18) - 2) }));
  qAct("font-inc").addEventListener("click", () => patchStyle({ fontSizePt: Math.min(144, (Number(fontSizeEl.value) || 18) + 2) }));
  fontSizeEl.addEventListener("change", () => { if (Number.isFinite(Number(fontSizeEl.value))) patchStyle({ fontSizePt: Number(fontSizeEl.value) }); });
  lineHeightEl.addEventListener("change", () => {
    const val = Number(lineHeightEl.value);
    if (Number.isFinite(val) && val > 0) patchStyle({ lineHeight: val });
  });
  qAct("bold").addEventListener("click", () => patchStyle({ bold: !qAct("bold").classList.contains("active") }));
  qAct("italic").addEventListener("click", () => patchStyle({ italic: !qAct("italic").classList.contains("active") }));
  qAct("underline").addEventListener("click", () => patchStyle({ underline: !qAct("underline").classList.contains("active") }));
  qAct("strike").addEventListener("click", () => patchStyle({ strike: !qAct("strike").classList.contains("active") }));
  qAct("bullet").addEventListener("click", () => patchStyle({ bullet: !qAct("bullet").classList.contains("active") }));
  qAct("align-l").addEventListener("click", () => patchStyle({ align: "l" }));
  qAct("align-c").addEventListener("click", () => patchStyle({ align: "ctr" }));
  qAct("align-r").addEventListener("click", () => patchStyle({ align: "r" }));
  qAct("align-j").addEventListener("click", () => patchStyle({ align: "just" }));
  qAct("valign-t").addEventListener("click", () => patchStyle({ valign: "t" }));
  qAct("valign-c").addEventListener("click", () => patchStyle({ valign: "ctr" }));
  qAct("valign-b").addEventListener("click", () => patchStyle({ valign: "b" }));
  colorTextEl.addEventListener("change", () => patchStyle({ textColor: colorTextEl.value }));

  colorFillEl.addEventListener("change", () => patchStyle({ fillColor: colorFillEl.value, fillOpacity: Number(fillOpacityEl.value) || 1 }));
  fillOpacityEl.addEventListener("change", () => patchStyle({ fillOpacity: Number(fillOpacityEl.value) || 1 }));
  qAct("nofill").addEventListener("click", () => patchStyle({ noFill: true }));
  colorStrokeEl.addEventListener("change", () => patchStyle({ strokeColor: colorStrokeEl.value, strokeWidthPt: Number(strokeWidthEl.value) || 1.5 }));
  strokeWidthEl.addEventListener("change", () => patchStyle({ strokeWidthPt: Number(strokeWidthEl.value) || 1.5 }));
  strokeDashEl.addEventListener("change", () => patchStyle({ strokeDash: strokeDashEl.value }));
  qAct("nostroke").addEventListener("click", () => patchStyle({ noStroke: true }));
  qAct("rotate-cw").addEventListener("click", () => {
    const el = findElementByPath(deck.getSlideData(st.slideIndex)?.elements || [], primaryPath());
    patchStyle({ rotation: ((el?.xfrm.rot || 0) + 15) % 360 });
  });
  qAct("rotate-0").addEventListener("click", () => patchStyle({ rotation: 0 }));

  /* Table Cell Background & Numeric Sizing & Row/Col Controls */
  cellFillEl.addEventListener("change", () => {
    if (!st.selectedCell) return;
    mutate(() => deck.updateTableCellStyle(st.slideIndex, st.selectedCell.elemPath, st.selectedCell.row, st.selectedCell.col, { fillColor: cellFillEl.value }));
  });
  qAct("cell-nofill").addEventListener("click", () => {
    if (!st.selectedCell) return;
    mutate(() => deck.updateTableCellStyle(st.slideIndex, st.selectedCell.elemPath, st.selectedCell.row, st.selectedCell.col, { noFill: true }));
  });
  cellColWEl.addEventListener("change", () => {
    const p = primaryPath();
    const px = Number(cellColWEl.value);
    if (!p || !Number.isFinite(px)) return;
    mutate(() => deck.setTableColWidth(st.slideIndex, p, st.selectedCell?.col ?? 0, pxToEmu(px)));
  });
  cellRowHEl.addEventListener("change", () => {
    const p = primaryPath();
    const px = Number(cellRowHEl.value);
    if (!p || !Number.isFinite(px)) return;
    mutate(() => deck.setTableRowHeight(st.slideIndex, p, st.selectedCell?.row ?? 0, pxToEmu(px)));
  });
  qAct("tbl-add-row").addEventListener("click", () => mutate(() => deck.addTableRow(st.slideIndex, primaryPath())));
  qAct("tbl-del-row").addEventListener("click", () => mutate(() => deck.deleteTableRow(st.slideIndex, primaryPath(), st.selectedCell?.row ?? -1)));
  qAct("tbl-add-col").addEventListener("click", () => mutate(() => deck.addTableCol(st.slideIndex, primaryPath())));
  qAct("tbl-del-col").addEventListener("click", () => mutate(() => deck.deleteTableCol(st.slideIndex, primaryPath(), st.selectedCell?.col ?? -1)));

  /* Multi-Select & Single Alignment */
  for (const [act, mode] of [
    ["align-obj-l", "left"],
    ["align-obj-ch", "centerH"],
    ["align-obj-r", "right"],
    ["align-obj-t", "top"],
    ["align-obj-cv", "centerV"],
    ["align-obj-b", "bottom"],
    ["dist-h", "distributeH"],
    ["dist-v", "distributeV"],
    ["center-h", "centerH"],
    ["center-v", "centerV"],
  ]) {
    qAct(act).addEventListener("click", () => mutate(() => deck.alignElements(st.slideIndex, st.selectedPaths, mode)));
  }

  for (const [act, dir] of [["z-forward", "forward"], ["z-backward", "backward"], ["z-front", "front"], ["z-back", "back"]]) {
    qAct(act).addEventListener("click", () => {
      const next = mutate(() => deck.reorderElementZ(st.slideIndex, primaryPath(), dir));
      if (next !== null) { st.selectedPaths = [next]; renderActiveSlide(); }
    });
  }

  qAct("dup-el").addEventListener("click", () => {
    const created = mutate(() => deck.duplicateElements(st.slideIndex, st.selectedPaths));
    if (Array.isArray(created) && created.length > 0) {
      st.selectedPaths = created;
      st.selectedCell = null;
      renderActiveSlide();
    }
  });

  qAct("del-el").addEventListener("click", () => {
    const targets = [...st.selectedPaths];
    st.selectedPaths = [];
    st.selectedCell = null;
    mutate(() => deck.deleteElements(st.slideIndex, targets));
  });

  /* Slide Rail */
  qAct("slide-add").addEventListener("click", () => {
    const idx = mutate(() => deck.addBlankSlide(st.slideIndex), { refreshRail: true });
    if (typeof idx === "number" && idx >= 0) { st.slideIndex = idx; st.selectedPaths = []; st.selectedCell = null; renderAll(); }
  });
  qAct("slide-up").addEventListener("click", () => {
    if (mutate(() => deck.reorderSlide(st.slideIndex, st.slideIndex - 1), { refreshRail: true })) { st.slideIndex -= 1; renderAll(); }
  });
  qAct("slide-down").addEventListener("click", () => {
    if (mutate(() => deck.reorderSlide(st.slideIndex, st.slideIndex + 1), { refreshRail: true })) { st.slideIndex += 1; renderAll(); }
  });
  qAct("slide-dup").addEventListener("click", () => {
    const idx = mutate(() => deck.duplicateSlide(st.slideIndex), { refreshRail: true });
    if (typeof idx === "number" && idx >= 0) { st.slideIndex = idx; st.selectedPaths = []; st.selectedCell = null; renderAll(); }
  });
  qAct("slide-hide").addEventListener("click", () => mutate(() => deck.toggleHideSlide(st.slideIndex), { refreshRail: true }));
  qAct("slide-del").addEventListener("click", () => {
    if (mutate(() => deck.deleteSlide(st.slideIndex), { refreshRail: true })) {
      st.slideIndex = Math.min(st.slideIndex, deck.slideCount - 1);
      st.selectedPaths = [];
      st.selectedCell = null;
      renderAll();
    }
  });

  /* Notes, Rail, Zoom, Search, Present */
  qAct("notes").addEventListener("click", () => {
    const show = notesPanelEl.hidden;
    notesPanelEl.hidden = !show;
    qAct("notes").classList.toggle("active", show);
    requestAnimationFrame(applyScale);
  });
  let notesTimer = null;
  notesTextareaEl.addEventListener("input", () => {
    if (readOnly) return;
    if (notesTimer) clearTimeout(notesTimer);
    notesTimer = setTimeout(() => {
      notesTimer = null;
      mutate(() => deck.updateNotesText(st.slideIndex, notesTextareaEl.value));
    }, 300);
  });

  qAct("rail").addEventListener("click", () => {
    const show = slideRailEl.hidden;
    slideRailEl.hidden = !show;
    qAct("rail").classList.toggle("active", show);
    requestAnimationFrame(applyScale);
  });
  qAct("zoom-fit").addEventListener("click", () => { st.zoomMode = "fit"; applyScale(); });
  qAct("zoom-in").addEventListener("click", () => { st.zoomMode = "manual"; st.zoom = Math.min(3, st.currentScale * 1.18); applyScale(); });
  qAct("zoom-out").addEventListener("click", () => { st.zoomMode = "manual"; st.zoom = Math.max(0.2, st.currentScale / 1.18); applyScale(); });
  canvasViewportEl.addEventListener("wheel", (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    e.preventDefault();
    st.zoomMode = "manual";
    st.zoom = Math.max(0.2, Math.min(3, st.currentScale * (e.deltaY < 0 ? 1.1 : 0.9)));
    applyScale();
  }, { passive: false });

  function jumpSearch(idx) {
    const m = st.searchMatches[idx];
    if (!m) return;
    st.searchIndex = idx;
    searchCountEl.textContent = `${idx + 1} / ${st.searchMatches.length}`;
    if (m.slideIndex !== st.slideIndex) {
      st.slideIndex = m.slideIndex;
      for (const c of railListEl.querySelectorAll(".thumb-card")) {
        c.classList.toggle("active", Number(c.dataset.slideIndex) === st.slideIndex);
      }
    }
    st.selectedPaths = m.elemPath !== null ? [m.elemPath] : [];
    st.selectedCell = m.kind === "table" ? { elemPath: m.elemPath, row: m.rowIndex, col: m.colIndex } : null;
    if (m.kind === "notes") { notesPanelEl.hidden = false; qAct("notes").classList.add("active"); }
    renderActiveSlide();
  }
  qAct("find").addEventListener("click", () => {
    searchBarEl.hidden = !searchBarEl.hidden;
    if (!searchBarEl.hidden) { searchInputEl.focus(); searchInputEl.select(); }
    else { st.searchMatches = []; st.searchIndex = -1; renderActiveSlide(); }
  });
  qAct("search-close").addEventListener("click", () => {
    searchBarEl.hidden = true;
    st.searchMatches = [];
    st.searchIndex = -1;
    renderActiveSlide();
  });
  searchInputEl.addEventListener("input", () => {
    st.searchMatches = deck.search(searchInputEl.value);
    st.searchIndex = st.searchMatches.length > 0 ? 0 : -1;
    searchCountEl.textContent = st.searchMatches.length > 0 ? `1 / ${st.searchMatches.length}` : "0건";
    if (st.searchIndex >= 0) jumpSearch(0);
    else renderActiveSlide();
  });
  searchInputEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && st.searchMatches.length > 0) {
      e.preventDefault();
      jumpSearch((st.searchIndex + (e.shiftKey ? -1 : 1) + st.searchMatches.length) % st.searchMatches.length);
    } else if (e.key === "Escape") qAct("search-close").click();
  });
  qAct("search-next").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex + 1) % st.searchMatches.length); });
  qAct("search-prev").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex - 1 + st.searchMatches.length) % st.searchMatches.length); });

  const setPresenting = (on) => {
    closeInlineEditor(true);
    st.presenting = Boolean(on);
    rootEl.classList.toggle("presenting", st.presenting);
    if (st.presenting) { st.selectedPaths = []; st.selectedCell = null; }
    renderActiveSlide();
    requestAnimationFrame(applyScale);
  };
  qAct("present").addEventListener("click", () => setPresenting(true));
  qAct("present-exit").addEventListener("click", () => setPresenting(false));
  qAct("present-prev").addEventListener("click", () => selectSlide(st.slideIndex - 1));
  qAct("present-next").addEventListener("click", () => selectSlide(st.slideIndex + 1));

  const onKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const inInput = document.activeElement && ["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement.tagName);

    if (e.key === "Escape") {
      if (st.presenting) { e.preventDefault(); setPresenting(false); return; }
      if (!searchBarEl.hidden) { qAct("search-close").click(); return; }
      if (st.selectedPaths.length > 0 || st.selectedCell) { st.selectedPaths = []; st.selectedCell = null; renderActiveSlide(); }
      return;
    }
    if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); searchBarEl.hidden = false; searchInputEl.focus(); searchInputEl.select(); return; }
    if (mod && e.key.toLowerCase() === "s") { e.preventDefault(); closeInlineEditor(true); onSaveRequest(); return; }
    if (inInput) return;

    if (mod && e.key.toLowerCase() === "a") {
      e.preventDefault();
      const slideData = deck.getSlideData(st.slideIndex);
      st.selectedPaths = (slideData?.elements || []).filter((el) => el.editable).map((el) => el.path);
      st.selectedCell = null;
      renderActiveSlide();
      return;
    }
    if (mod && e.key.toLowerCase() === "z") { e.preventDefault(); if (e.shiftKey) redo(); else undo(); return; }
    if (mod && e.key.toLowerCase() === "y") { e.preventDefault(); redo(); return; }
    if (mod && e.key.toLowerCase() === "c" && st.selectedPaths.length > 0) {
      st.clipboard = st.selectedPaths.map((p) => deck.copyElement(st.slideIndex, p)).filter(Boolean);
      return;
    }
    if (mod && e.key.toLowerCase() === "v" && st.clipboard.length > 0 && !readOnly) {
      e.preventDefault();
      const pasted = mutate(() => st.clipboard.map((c) => deck.pasteElement(st.slideIndex, c)).filter(Boolean));
      if (Array.isArray(pasted) && pasted.length > 0) {
        st.selectedPaths = pasted;
        st.selectedCell = null;
        renderActiveSlide();
      }
      return;
    }
    if (mod && e.key.toLowerCase() === "d" && st.selectedPaths.length > 0) { e.preventDefault(); qAct("dup-el").click(); return; }
    if (e.key === "F5") { e.preventDefault(); setPresenting(!st.presenting); return; }

    if (st.presenting) {
      if (["ArrowRight", "ArrowDown", "PageDown", " "].includes(e.key)) { e.preventDefault(); selectSlide(st.slideIndex + 1); }
      else if (["ArrowLeft", "ArrowUp", "PageUp"].includes(e.key)) { e.preventDefault(); selectSlide(st.slideIndex - 1); }
      return;
    }

    if ((e.key === "Delete" || e.key === "Backspace") && st.selectedPaths.length > 0 && !readOnly) {
      e.preventDefault();
      qAct("del-el").click();
      return;
    }
    if (st.selectedPaths.length > 0 && !readOnly && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key)) {
      e.preventDefault();
      const step = e.shiftKey ? 10 : 2;
      const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
      const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
      mutate(() => deck.moveElements(st.slideIndex, st.selectedPaths, pxToEmu(dx), pxToEmu(dy)));
      return;
    }
    if (e.key === "PageDown" || (st.selectedPaths.length === 0 && e.key === "ArrowRight")) { e.preventDefault(); selectSlide(st.slideIndex + 1); }
    else if (e.key === "PageUp" || (st.selectedPaths.length === 0 && e.key === "ArrowLeft")) { e.preventDefault(); selectSlide(st.slideIndex - 1); }
  };

  window.addEventListener("keydown", onKeyDown);
  const ro = typeof ResizeObserver === "function" ? new ResizeObserver(() => applyScale()) : null;
  ro?.observe(canvasViewportEl);

  renderAll();

  return {
    kind: "pptx",
    getState: () => ({ slideIndex: st.slideIndex }),
    setSaveState,
    commitPendingEdits: () => closeInlineEditor(true),
    exportBytes: () => deck.exportBytes(),
    dispose: () => {
      closeInlineEditor(false);
      clearGuidesAndMarquee();
      window.removeEventListener("keydown", onKeyDown);
      window.removeEventListener("pointermove", onPointerMove);
      window.removeEventListener("pointerup", onPointerUp);
      ro?.disconnect();
      deck.dispose();
    },
  };
}
