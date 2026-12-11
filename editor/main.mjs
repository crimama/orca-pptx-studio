/**
 * Main controller for PPTX Studio custom editor in Orca.
 * Connects interactive WYSIWYG canvas editing, thumbnail navigation, speaker notes,
 * undo/redo history, search, presentation mode, and Orca's binary document sync.
 */

import { PptxDeck, txBodyPlainText } from "./ooxml/model.mjs";
import { emuToPx, pxToEmu } from "./ooxml/xml-util.mjs";
import { findElementByPath, renderSlideSurface, resolveCssFont } from "./render.mjs";

const $ = (id) => document.getElementById(id);

const appShell = $("app-shell");
const badgeEl = $("file-badge");
const slideCounterEl = $("slide-counter");
const savePillEl = $("save-pill");
const statusViewEl = $("status-view");
const workspaceEl = $("workspace");
const slideRailEl = $("slide-rail");
const railListEl = $("rail-list");
const canvasViewportEl = $("canvas-viewport");
const slideStageEl = $("slide-stage");
const formatBarEl = $("format-bar");
const selLabelEl = $("sel-label");
const textFormatGroupEl = $("text-format-group");
const shapeFormatGroupEl = $("shape-format-group");
const notesPanelEl = $("notes-panel");
const notesTextareaEl = $("notes-textarea");
const searchBarEl = $("search-bar");
const searchInputEl = $("search-input");
const searchCountEl = $("search-count");
const presentCounterEl = $("present-counter");

const btnUndo = $("btn-undo");
const btnRedo = $("btn-redo");
const btnSave = $("btn-save");
const btnNotes = $("btn-notes");
const btnRail = $("btn-rail");
const inputFontSize = $("input-font-size");
const btnBold = $("btn-bold");
const btnItalic = $("btn-italic");
const btnUnderline = $("btn-underline");
const colorText = $("color-text");
const colorFill = $("color-fill");
const colorStroke = $("color-stroke");

const MAX_UNDO = 50;
const DEBOUNCE_SYNC_MS = 350;

const state = {
  deck: null,
  version: -1,
  readOnly: false,
  slideIndex: 0,
  selectedPath: null,
  zoomMode: "fit", // "fit" | "manual"
  zoom: 1,
  currentScale: 1,
  presenting: false,
  dirty: false,
  syncTimer: null,
  inFlightSync: null,
  undoStack: [],
  redoStack: [],
  activeInlineEditor: null,
  searchMatches: [],
  searchIndex: -1,
  loadSeq: 0,
};

/* =========================================================================
 * Status & Save State Helpers
 * ========================================================================= */

function setStatus(kind, message) {
  statusViewEl.dataset.state = kind;
  statusViewEl.textContent = message;
  statusViewEl.hidden = kind === "ready";
  workspaceEl.hidden = kind !== "ready";
}

function setSaveState(kind, label) {
  savePillEl.dataset.state = kind;
  savePillEl.textContent = label;
}

function updateToolbarButtons() {
  const hasDeck = Boolean(state.deck);
  const editable = hasDeck && !state.readOnly;
  btnUndo.disabled = !editable || state.undoStack.length === 0;
  btnRedo.disabled = !editable || state.redoStack.length === 0;
  btnSave.disabled = !editable;
  for (const id of ["btn-add-text", "btn-add-rect", "btn-add-round", "btn-add-ellipse", "btn-slide-add"]) {
    $(id).disabled = !editable;
  }
  const count = state.deck?.slideCount || 0;
  slideCounterEl.textContent = count > 0 ? `${state.slideIndex + 1} / ${count}` : "0 / 0";
  presentCounterEl.textContent = slideCounterEl.textContent;

  $("btn-slide-up").disabled = !editable || state.slideIndex <= 0;
  $("btn-slide-down").disabled = !editable || state.slideIndex >= count - 1;
  $("btn-slide-dup").disabled = !editable || count === 0;
  $("btn-slide-hide").disabled = !editable || count === 0;
  $("btn-slide-del").disabled = !editable || count <= 1;
  notesTextareaEl.readOnly = !editable;
}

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

function updateFormatBar(slideData) {
  if (!slideData || state.selectedPath === null || state.readOnly) {
    formatBarEl.hidden = true;
    return;
  }
  const el = findElementByPath(slideData.elements, state.selectedPath);
  if (!el) {
    formatBarEl.hidden = true;
    return;
  }
  formatBarEl.hidden = false;
  selLabelEl.textContent = el.name || el.kind;

  const isShape = el.kind === "shape";
  textFormatGroupEl.style.display = isShape ? "inline-flex" : "none";
  shapeFormatGroupEl.style.display = (isShape || el.kind === "connector" || el.kind === "picture") ? "inline-flex" : "none";

  if (isShape) {
    const firstRun = el.txBody?.paragraphs?.flatMap((p) => p.runs || []).find((r) => !r.isBreak);
    inputFontSize.value = String(Math.round(firstRun?.fontSizePt || 18));
    btnBold.classList.toggle("active", Boolean(firstRun?.bold));
    btnItalic.classList.toggle("active", Boolean(firstRun?.italic));
    btnUnderline.classList.toggle("active", Boolean(firstRun?.underline));
    colorText.value = toHexInput(firstRun?.color, "#1c1c1e");
  }
  if (el.fill?.color) colorFill.value = toHexInput(el.fill.color, "#ffffff");
  if (el.line?.color) colorStroke.value = toHexInput(el.line.color, "#333333");

  const isTopLevel = !String(state.selectedPath).includes(".");
  $("btn-z-front").disabled = !isTopLevel;
  $("btn-z-back").disabled = !isTopLevel;
  $("btn-dup-el").disabled = !isTopLevel;
}

/* =========================================================================
 * Orca Binary Document Sync
 * ========================================================================= */

function scheduleSyncToOrca() {
  if (state.readOnly || !state.deck) return;
  state.dirty = true;
  setSaveState("dirty", "수정됨");
  if (state.syncTimer) clearTimeout(state.syncTimer);
  state.syncTimer = setTimeout(() => {
    state.syncTimer = null;
    void flushSyncToOrca();
  }, DEBOUNCE_SYNC_MS);
}

async function flushSyncToOrca() {
  if (state.syncTimer) {
    clearTimeout(state.syncTimer);
    state.syncTimer = null;
  }
  if (!state.dirty || state.readOnly || !state.deck || !window.orca?.document) {
    return;
  }
  if (state.inFlightSync) {
    await state.inFlightSync;
    if (!state.dirty) return;
  }

  const run = async () => {
    state.dirty = false;
    setSaveState("saving", "반영 중…");
    try {
      const bytes = await state.deck.exportBytes();
      await window.orca.document.applyEdit({
        baseVersion: state.version,
        content: { kind: "bytes", bytes },
      });
      if (!state.dirty) {
        setSaveState("saved", "저장됨");
      }
    } catch (err) {
      state.dirty = true;
      const code = err?.code || "";
      if (code === "conflict") {
        setSaveState("error", "외부 변경 충돌");
      } else if (code === "too_large") {
        setSaveState("error", "파일 크기 초과");
      } else {
        setSaveState("error", "반영 실패");
      }
    }
  };

  state.inFlightSync = run().finally(() => {
    state.inFlightSync = null;
  });
  await state.inFlightSync;
}

/* =========================================================================
 * Undo / Redo & Mutation Wrapper
 * ========================================================================= */

function pushUndoSnapshot() {
  if (!state.deck) return;
  state.undoStack.push({
    xml: state.deck.captureXmlSnapshot(),
    slideIndex: state.slideIndex,
    selectedPath: state.selectedPath,
  });
  if (state.undoStack.length > MAX_UNDO) state.undoStack.shift();
  state.redoStack.length = 0;
}

function mutateDeck(fn, { refreshRail = false } = {}) {
  if (!state.deck || state.readOnly) return null;
  closeInlineEditor(true);
  pushUndoSnapshot();
  const result = fn(state.deck);
  if (result === false || result === null || result === -1) {
    state.undoStack.pop();
    return result;
  }
  renderActiveSlide();
  if (refreshRail) renderThumbnails();
  else refreshSingleThumbnail(state.slideIndex);
  updateToolbarButtons();
  scheduleSyncToOrca();
  return result;
}

function undo() {
  if (!state.deck || state.readOnly || state.undoStack.length === 0) return;
  closeInlineEditor(true);
  const current = {
    xml: state.deck.captureXmlSnapshot(),
    slideIndex: state.slideIndex,
    selectedPath: state.selectedPath,
  };
  const prev = state.undoStack.pop();
  state.redoStack.push(current);
  state.deck.restoreXmlSnapshot(prev.xml);
  state.slideIndex = Math.max(0, Math.min(prev.slideIndex, state.deck.slideCount - 1));
  state.selectedPath = prev.selectedPath;
  renderAll();
  scheduleSyncToOrca();
}

function redo() {
  if (!state.deck || state.readOnly || state.redoStack.length === 0) return;
  closeInlineEditor(true);
  const current = {
    xml: state.deck.captureXmlSnapshot(),
    slideIndex: state.slideIndex,
    selectedPath: state.selectedPath,
  };
  const next = state.redoStack.pop();
  state.undoStack.push(current);
  state.deck.restoreXmlSnapshot(next.xml);
  state.slideIndex = Math.max(0, Math.min(next.slideIndex, state.deck.slideCount - 1));
  state.selectedPath = next.selectedPath;
  renderAll();
  scheduleSyncToOrca();
}

/* =========================================================================
 * Rendering: Active Slide + Thumbnails + Scaling
 * ========================================================================= */

function computeScale(slideWidthPx, slideHeightPx) {
  const pad = state.presenting ? 24 : 48;
  const availW = Math.max(200, canvasViewportEl.clientWidth - pad);
  const availH = Math.max(150, canvasViewportEl.clientHeight - pad);
  const fitScale = Math.min(availW / slideWidthPx, availH / slideHeightPx);
  if (state.zoomMode === "fit" || state.presenting) {
    return Math.max(0.15, Math.min(state.presenting ? 4 : 2.5, fitScale));
  }
  return Math.max(0.2, Math.min(3, state.zoom));
}

function applyStageScale() {
  if (!state.deck) return;
  const w = state.deck.slideWidthPx;
  const h = state.deck.slideHeightPx;
  const scale = computeScale(w, h);
  state.currentScale = scale;
  slideStageEl.style.width = `${Math.round(w * scale)}px`;
  slideStageEl.style.height = `${Math.round(h * scale)}px`;
  const surface = slideStageEl.querySelector(".pptx-slide-surface");
  if (surface) {
    surface.style.transform = `scale(${scale})`;
  }
}

function activeSearchHighlights() {
  const set = new Set();
  for (const m of state.searchMatches) {
    if (m.slideIndex === state.slideIndex && m.elemPath !== null) {
      set.add(m.elemPath);
    }
  }
  return set.size > 0 ? set : null;
}

function renderActiveSlide(hideTextForPath = null) {
  if (!state.deck) return;
  const slideData = state.deck.getSlideData(state.slideIndex);
  if (!slideData) return;

  slideStageEl.textContent = "";
  const surface = renderSlideSurface(document, state.deck, slideData, {
    interactive: !state.presenting,
    selectedPath: state.presenting ? null : state.selectedPath,
    highlightedPaths: activeSearchHighlights(),
    hideTextForPath,
  });
  slideStageEl.appendChild(surface);
  applyStageScale();

  // Sync notes panel without clobbering active typing
  if (document.activeElement !== notesTextareaEl) {
    notesTextareaEl.value = slideData.notesText || "";
  }
  updateFormatBar(slideData);
  updateToolbarButtons();
}

function buildThumbnailCard(index) {
  const slideData = state.deck.getSlideData(index);
  const card = document.createElement("div");
  card.className = "thumb-card";
  card.dataset.slideIndex = String(index);
  if (index === state.slideIndex) card.classList.add("active");
  if (slideData?.hidden) card.classList.add("hidden-slide");

  const thumbW = 172;
  const ratio = state.deck.slideHeightPx / state.deck.slideWidthPx;
  const thumbH = Math.round(thumbW * ratio);
  const scale = thumbW / state.deck.slideWidthPx;

  const frame = document.createElement("div");
  frame.className = "thumb-frame";
  frame.style.width = `${thumbW}px`;
  frame.style.height = `${thumbH}px`;
  if (slideData) {
    const mini = renderSlideSurface(document, state.deck, slideData, { interactive: false });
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
  if (!state.deck) return;
  railListEl.textContent = "";
  for (let i = 0; i < state.deck.slideCount; i++) {
    railListEl.appendChild(buildThumbnailCard(i));
  }
  scrollActiveThumbIntoView();
}

function refreshSingleThumbnail(index) {
  const oldCard = railListEl.querySelector(`.thumb-card[data-slide-index="${index}"]`);
  if (!oldCard) return;
  const fresh = buildThumbnailCard(index);
  oldCard.replaceWith(fresh);
}

function updateActiveThumbHighlight() {
  for (const card of railListEl.querySelectorAll(".thumb-card")) {
    card.classList.toggle("active", Number(card.dataset.slideIndex) === state.slideIndex);
  }
  scrollActiveThumbIntoView();
}

function scrollActiveThumbIntoView() {
  const active = railListEl.querySelector(".thumb-card.active");
  if (active && typeof active.scrollIntoView === "function") {
    active.scrollIntoView({ block: "nearest" });
  }
}

function renderAll() {
  renderActiveSlide();
  renderThumbnails();
}

function selectSlide(index) {
  if (!state.deck) return;
  const clamped = Math.max(0, Math.min(index, state.deck.slideCount - 1));
  if (clamped === state.slideIndex && !state.activeInlineEditor) return;
  closeInlineEditor(true);
  state.slideIndex = clamped;
  state.selectedPath = null;
  renderActiveSlide();
  updateActiveThumbHighlight();
}

/* =========================================================================
 * Inline Text & Table Cell Editing
 * ========================================================================= */

function closeInlineEditor(commit = true) {
  const active = state.activeInlineEditor;
  if (!active) return;
  state.activeInlineEditor = null;
  const { textarea, initialText, onCommit } = active;
  const finalText = textarea.value;
  textarea.remove();
  if (commit && finalText !== initialText) {
    onCommit(finalText);
  } else {
    renderActiveSlide();
  }
}

function openInlineShapeEditor(elemPath) {
  if (!state.deck || state.readOnly || state.presenting) return;
  const slideData = state.deck.getSlideData(state.slideIndex);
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
  ta.style.textAlign = firstP?.align === "ctr" ? "center" : firstP?.align === "r" ? "right" : "left";

  ta.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Escape") {
      e.preventDefault();
      closeInlineEditor(false);
    } else if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      closeInlineEditor(true);
    }
  });
  ta.addEventListener("blur", () => closeInlineEditor(true));

  surface.appendChild(ta);
  state.activeInlineEditor = {
    textarea: ta,
    initialText,
    onCommit: (nextText) => {
      mutateDeck((deck) => deck.updateShapeText(state.slideIndex, elemPath, nextText));
    },
  };
  ta.focus();
  ta.select();
}

function openInlineTableCellEditor(elemPath, rowIdx, colIdx, tdEl) {
  if (!state.deck || state.readOnly || state.presenting) return;
  const slideData = state.deck.getSlideData(state.slideIndex);
  const el = slideData ? findElementByPath(slideData.elements, elemPath) : null;
  const cell = el?.kind === "table" ? el.table.rows[rowIdx]?.cells[colIdx] : null;
  if (!cell) return;

  closeInlineEditor(true);
  const initialText = txBodyPlainText(cell.txBody);
  const surface = slideStageEl.querySelector(".pptx-slide-surface");
  if (!surface) return;

  const surfaceRect = surface.getBoundingClientRect();
  const tdRect = tdEl.getBoundingClientRect();
  const scale = state.currentScale || 1;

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
    if (e.key === "Escape") {
      e.preventDefault();
      closeInlineEditor(false);
    } else if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      closeInlineEditor(true);
    }
  });
  ta.addEventListener("blur", () => closeInlineEditor(true));

  surface.appendChild(ta);
  state.activeInlineEditor = {
    textarea: ta,
    initialText,
    onCommit: (nextText) => {
      mutateDeck((deck) => deck.updateTableCellText(state.slideIndex, elemPath, rowIdx, colIdx, nextText));
    },
  };
  ta.focus();
  ta.select();
}

/* =========================================================================
 * Pointer Interaction: Select, Drag-to-Move, Handle Resize, Double-Click
 * ========================================================================= */

let activeDrag = null;

slideStageEl.addEventListener("pointerdown", (e) => {
  if (!state.deck || state.presenting || state.activeInlineEditor) return;
  if (e.button !== 0) return;

  const handleEl = e.target.closest?.(".pptx-handle");
  if (handleEl && state.selectedPath !== null && !state.readOnly) {
    e.preventDefault();
    const slideData = state.deck.getSlideData(state.slideIndex);
    const el = slideData ? findElementByPath(slideData.elements, state.selectedPath) : null;
    if (!el || !el.editable) return;
    activeDrag = {
      mode: "resize",
      dir: handleEl.dataset.resizeDir,
      elemPath: state.selectedPath,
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

  const targetEl = e.target.closest?.("[data-elem-path]");
  if (!targetEl) {
    if (state.selectedPath !== null) {
      state.selectedPath = null;
      renderActiveSlide();
    }
    return;
  }

  const elemPath = targetEl.dataset.elemPath;
  const changedSelection = state.selectedPath !== elemPath;
  state.selectedPath = elemPath;
  if (changedSelection) renderActiveSlide();

  if (state.readOnly) return;
  const slideData = state.deck.getSlideData(state.slideIndex);
  const el = slideData ? findElementByPath(slideData.elements, elemPath) : null;
  if (!el || !el.editable) return;

  activeDrag = {
    mode: "move",
    elemPath,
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
});

function onPointerMove(e) {
  if (!activeDrag) return;
  const scale = state.currentScale || 1;
  const dx = (e.clientX - activeDrag.startClientX) / scale;
  const dy = (e.clientY - activeDrag.startClientY) / scale;
  if (!activeDrag.moved && Math.hypot(dx, dy) < 3) return;
  activeDrag.moved = true;

  let nx = activeDrag.origX;
  let ny = activeDrag.origY;
  let nw = activeDrag.origW;
  let nh = activeDrag.origH;

  if (activeDrag.mode === "move") {
    nx = activeDrag.origX + dx;
    ny = activeDrag.origY + dy;
  } else {
    const dir = activeDrag.dir;
    if (dir.includes("e")) nw = Math.max(16, activeDrag.origW + dx);
    if (dir.includes("s")) nh = Math.max(16, activeDrag.origH + dy);
    if (dir.includes("w")) {
      const clampedDx = Math.min(dx, activeDrag.origW - 16);
      nx = activeDrag.origX + clampedDx;
      nw = activeDrag.origW - clampedDx;
    }
    if (dir.includes("n")) {
      const clampedDy = Math.min(dy, activeDrag.origH - 16);
      ny = activeDrag.origY + clampedDy;
      nh = activeDrag.origH - clampedDy;
    }
  }

  activeDrag.next = { x: nx, y: ny, w: nw, h: nh };

  const surface = slideStageEl.querySelector(".pptx-slide-surface");
  const domEl = surface?.querySelector(`.pptx-el[data-elem-path="${activeDrag.elemPath}"]`);
  const selBox = surface?.querySelector(".pptx-selection-box");
  for (const node of [domEl, selBox]) {
    if (!node) continue;
    node.style.left = `${nx}px`;
    node.style.top = `${ny}px`;
    node.style.width = `${nw}px`;
    node.style.height = `${nh}px`;
  }
}

function onPointerUp() {
  window.removeEventListener("pointermove", onPointerMove);
  window.removeEventListener("pointerup", onPointerUp);
  const drag = activeDrag;
  activeDrag = null;
  if (!drag || !drag.moved || !drag.next) return;

  mutateDeck((deck) =>
    deck.updateElementTransform(state.slideIndex, drag.elemPath, {
      x: pxToEmu(drag.next.x),
      y: pxToEmu(drag.next.y),
      cx: pxToEmu(drag.next.w),
      cy: pxToEmu(drag.next.h),
    }),
  );
}

slideStageEl.addEventListener("dblclick", (e) => {
  if (!state.deck || state.readOnly || state.presenting) return;
  const tdEl = e.target.closest?.("td[data-table-row]");
  if (tdEl) {
    e.preventDefault();
    openInlineTableCellEditor(
      tdEl.dataset.elemPath,
      Number(tdEl.dataset.tableRow),
      Number(tdEl.dataset.tableCol),
      tdEl,
    );
    return;
  }
  const elNode = e.target.closest?.("[data-elem-path]");
  if (elNode && elNode.dataset.elemKind === "shape") {
    e.preventDefault();
    openInlineShapeEditor(elNode.dataset.elemPath);
  }
});

/* =========================================================================
 * Toolbar & Panel Actions
 * ========================================================================= */

btnUndo.addEventListener("click", undo);
btnRedo.addEventListener("click", redo);
btnSave.addEventListener("click", () => {
  closeInlineEditor(true);
  void flushSyncToOrca();
});

$("btn-add-text").addEventListener("click", () => {
  const newPath = mutateDeck((deck) => deck.addShape(state.slideIndex, { kind: "textbox" }));
  if (newPath) {
    state.selectedPath = newPath;
    renderActiveSlide();
    openInlineShapeEditor(newPath);
  }
});

$("btn-add-rect").addEventListener("click", () => {
  const newPath = mutateDeck((deck) => deck.addShape(state.slideIndex, { kind: "rect" }));
  if (newPath) {
    state.selectedPath = newPath;
    renderActiveSlide();
  }
});

$("btn-add-round").addEventListener("click", () => {
  const newPath = mutateDeck((deck) => deck.addShape(state.slideIndex, { kind: "roundRect" }));
  if (newPath) {
    state.selectedPath = newPath;
    renderActiveSlide();
  }
});

$("btn-add-ellipse").addEventListener("click", () => {
  const newPath = mutateDeck((deck) => deck.addShape(state.slideIndex, { kind: "ellipse" }));
  if (newPath) {
    state.selectedPath = newPath;
    renderActiveSlide();
  }
});

function patchSelectedStyle(patch) {
  if (state.selectedPath === null) return;
  mutateDeck((deck) => deck.updateElementStyle(state.slideIndex, state.selectedPath, patch));
}

$("btn-font-dec").addEventListener("click", () => {
  const cur = Number(inputFontSize.value) || 18;
  patchSelectedStyle({ fontSizePt: Math.max(6, cur - 2) });
});

$("btn-font-inc").addEventListener("click", () => {
  const cur = Number(inputFontSize.value) || 18;
  patchSelectedStyle({ fontSizePt: Math.min(144, cur + 2) });
});

inputFontSize.addEventListener("change", () => {
  const val = Number(inputFontSize.value);
  if (Number.isFinite(val)) patchSelectedStyle({ fontSizePt: val });
});

btnBold.addEventListener("click", () => patchSelectedStyle({ bold: !btnBold.classList.contains("active") }));
btnItalic.addEventListener("click", () => patchSelectedStyle({ italic: !btnItalic.classList.contains("active") }));
btnUnderline.addEventListener("click", () => patchSelectedStyle({ underline: !btnUnderline.classList.contains("active") }));
$("btn-align-l").addEventListener("click", () => patchSelectedStyle({ align: "l" }));
$("btn-align-c").addEventListener("click", () => patchSelectedStyle({ align: "ctr" }));
$("btn-align-r").addEventListener("click", () => patchSelectedStyle({ align: "r" }));

colorText.addEventListener("change", () => patchSelectedStyle({ textColor: colorText.value }));
colorFill.addEventListener("change", () => patchSelectedStyle({ fillColor: colorFill.value }));
$("btn-nofill").addEventListener("click", () => patchSelectedStyle({ noFill: true }));
colorStroke.addEventListener("change", () => patchSelectedStyle({ strokeColor: colorStroke.value, strokeWidthPt: 1.5 }));
$("btn-nostroke").addEventListener("click", () => patchSelectedStyle({ noStroke: true }));

$("btn-z-front").addEventListener("click", () => {
  const nextPath = mutateDeck((deck) => deck.reorderElementZ(state.slideIndex, state.selectedPath, "front"));
  if (nextPath !== null) {
    state.selectedPath = nextPath;
    renderActiveSlide();
  }
});

$("btn-z-back").addEventListener("click", () => {
  const nextPath = mutateDeck((deck) => deck.reorderElementZ(state.slideIndex, state.selectedPath, "back"));
  if (nextPath !== null) {
    state.selectedPath = nextPath;
    renderActiveSlide();
  }
});

$("btn-dup-el").addEventListener("click", () => {
  if (state.selectedPath === null) return;
  const dupPath = mutateDeck((deck) => deck.duplicateElement(state.slideIndex, state.selectedPath));
  if (dupPath) {
    state.selectedPath = dupPath;
    renderActiveSlide();
  }
});

$("btn-del-el").addEventListener("click", () => {
  if (state.selectedPath === null) return;
  const target = state.selectedPath;
  state.selectedPath = null;
  mutateDeck((deck) => deck.deleteElement(state.slideIndex, target));
});

/* Slide Rail Actions */
$("btn-slide-add").addEventListener("click", () => {
  const idx = mutateDeck((deck) => deck.addBlankSlide(state.slideIndex), { refreshRail: true });
  if (typeof idx === "number" && idx >= 0) {
    state.slideIndex = idx;
    state.selectedPath = null;
    renderAll();
  }
});

$("btn-slide-up").addEventListener("click", () => {
  if (state.slideIndex <= 0) return;
  const ok = mutateDeck((deck) => deck.reorderSlide(state.slideIndex, state.slideIndex - 1), { refreshRail: true });
  if (ok) {
    state.slideIndex -= 1;
    renderAll();
  }
});

$("btn-slide-down").addEventListener("click", () => {
  if (!state.deck || state.slideIndex >= state.deck.slideCount - 1) return;
  const ok = mutateDeck((deck) => deck.reorderSlide(state.slideIndex, state.slideIndex + 1), { refreshRail: true });
  if (ok) {
    state.slideIndex += 1;
    renderAll();
  }
});

$("btn-slide-dup").addEventListener("click", () => {
  const idx = mutateDeck((deck) => deck.duplicateSlide(state.slideIndex), { refreshRail: true });
  if (typeof idx === "number" && idx >= 0) {
    state.slideIndex = idx;
    state.selectedPath = null;
    renderAll();
  }
});

$("btn-slide-hide").addEventListener("click", () => {
  mutateDeck((deck) => deck.toggleHideSlide(state.slideIndex), { refreshRail: true });
});

$("btn-slide-del").addEventListener("click", () => {
  if (!state.deck || state.deck.slideCount <= 1) return;
  const ok = mutateDeck((deck) => deck.deleteSlide(state.slideIndex), { refreshRail: true });
  if (ok) {
    state.slideIndex = Math.min(state.slideIndex, state.deck.slideCount - 1);
    state.selectedPath = null;
    renderAll();
  }
});

/* Speaker Notes */
btnNotes.addEventListener("click", () => {
  const willShow = notesPanelEl.hidden;
  notesPanelEl.hidden = !willShow;
  btnNotes.classList.toggle("active", willShow);
  requestAnimationFrame(applyStageScale);
});

let notesDebounce = null;
notesTextareaEl.addEventListener("input", () => {
  if (!state.deck || state.readOnly) return;
  if (notesDebounce) clearTimeout(notesDebounce);
  notesDebounce = setTimeout(() => {
    notesDebounce = null;
    mutateDeck((deck) => deck.updateNotesText(state.slideIndex, notesTextareaEl.value));
  }, 300);
});

/* Rail Toggle & Zoom */
btnRail.addEventListener("click", () => {
  const willShow = slideRailEl.hidden;
  slideRailEl.hidden = !willShow;
  btnRail.classList.toggle("active", willShow);
  requestAnimationFrame(applyStageScale);
});

$("btn-zoom-fit").addEventListener("click", () => {
  state.zoomMode = "fit";
  applyStageScale();
});

$("btn-zoom-in").addEventListener("click", () => {
  state.zoomMode = "manual";
  state.zoom = Math.min(3, (state.currentScale || 1) * 1.18);
  applyStageScale();
});

$("btn-zoom-out").addEventListener("click", () => {
  state.zoomMode = "manual";
  state.zoom = Math.max(0.2, (state.currentScale || 1) / 1.18);
  applyStageScale();
});

canvasViewportEl.addEventListener("wheel", (e) => {
  if (!(e.ctrlKey || e.metaKey)) return;
  e.preventDefault();
  state.zoomMode = "manual";
  state.zoom = Math.max(0.2, Math.min(3, (state.currentScale || 1) * (e.deltaY < 0 ? 1.1 : 0.9)));
  applyStageScale();
}, { passive: false });

/* Search */
function runSearch() {
  if (!state.deck) return;
  state.searchMatches = state.deck.search(searchInputEl.value);
  state.searchIndex = state.searchMatches.length > 0 ? 0 : -1;
  updateSearchUi();
  if (state.searchIndex >= 0) jumpToSearchMatch(state.searchIndex);
  else renderActiveSlide();
}

function updateSearchUi() {
  const total = state.searchMatches.length;
  searchCountEl.textContent = total > 0 ? `${state.searchIndex + 1} / ${total}` : "0건";
}

function jumpToSearchMatch(idx) {
  const m = state.searchMatches[idx];
  if (!m) return;
  state.searchIndex = idx;
  updateSearchUi();
  if (m.slideIndex !== state.slideIndex) {
    state.slideIndex = m.slideIndex;
    updateActiveThumbHighlight();
  }
  state.selectedPath = m.elemPath;
  if (m.kind === "notes") {
    notesPanelEl.hidden = false;
    btnNotes.classList.add("active");
  }
  renderActiveSlide();
}

$("btn-find").addEventListener("click", () => {
  searchBarEl.hidden = !searchBarEl.hidden;
  if (!searchBarEl.hidden) {
    searchInputEl.focus();
    searchInputEl.select();
  } else {
    state.searchMatches = [];
    state.searchIndex = -1;
    renderActiveSlide();
  }
});

$("btn-search-close").addEventListener("click", () => {
  searchBarEl.hidden = true;
  state.searchMatches = [];
  state.searchIndex = -1;
  renderActiveSlide();
});

searchInputEl.addEventListener("input", runSearch);
searchInputEl.addEventListener("keydown", (e) => {
  if (e.key === "Enter" && state.searchMatches.length > 0) {
    e.preventDefault();
    const delta = e.shiftKey ? -1 : 1;
    const next = (state.searchIndex + delta + state.searchMatches.length) % state.searchMatches.length;
    jumpToSearchMatch(next);
  } else if (e.key === "Escape") {
    $("btn-search-close").click();
  }
});

$("btn-search-next").addEventListener("click", () => {
  if (state.searchMatches.length === 0) return;
  jumpToSearchMatch((state.searchIndex + 1) % state.searchMatches.length);
});

$("btn-search-prev").addEventListener("click", () => {
  if (state.searchMatches.length === 0) return;
  jumpToSearchMatch((state.searchIndex - 1 + state.searchMatches.length) % state.searchMatches.length);
});

/* Presentation Mode */
function setPresenting(on) {
  closeInlineEditor(true);
  state.presenting = Boolean(on);
  appShell.classList.toggle("presenting", state.presenting);
  if (state.presenting) state.selectedPath = null;
  renderActiveSlide();
  requestAnimationFrame(applyStageScale);
}

$("btn-present").addEventListener("click", () => setPresenting(true));
$("btn-present-exit").addEventListener("click", () => setPresenting(false));
$("btn-present-prev").addEventListener("click", () => selectSlide(state.slideIndex - 1));
$("btn-present-next").addEventListener("click", () => selectSlide(state.slideIndex + 1));

/* Global Keyboard Shortcuts */
window.addEventListener("keydown", (e) => {
  if (!state.deck) return;
  const mod = e.ctrlKey || e.metaKey;
  const inInput =
    document.activeElement &&
    (document.activeElement.tagName === "INPUT" || document.activeElement.tagName === "TEXTAREA");

  if (e.key === "Escape") {
    if (state.presenting) {
      e.preventDefault();
      setPresenting(false);
      return;
    }
    if (!searchBarEl.hidden) {
      $("btn-search-close").click();
      return;
    }
    if (state.selectedPath !== null) {
      state.selectedPath = null;
      renderActiveSlide();
    }
    return;
  }

  if (mod && e.key.toLowerCase() === "f") {
    e.preventDefault();
    searchBarEl.hidden = false;
    searchInputEl.focus();
    searchInputEl.select();
    return;
  }

  if (mod && e.key.toLowerCase() === "s") {
    e.preventDefault();
    closeInlineEditor(true);
    void flushSyncToOrca();
    return;
  }

  if (inInput) return;

  if (mod && e.key.toLowerCase() === "z") {
    e.preventDefault();
    if (e.shiftKey) redo();
    else undo();
    return;
  }
  if (mod && e.key.toLowerCase() === "y") {
    e.preventDefault();
    redo();
    return;
  }
  if (mod && e.key.toLowerCase() === "d" && state.selectedPath !== null) {
    e.preventDefault();
    $("btn-dup-el").click();
    return;
  }
  if (e.key === "F5") {
    e.preventDefault();
    setPresenting(!state.presenting);
    return;
  }

  if (state.presenting) {
    if (e.key === "ArrowRight" || e.key === "ArrowDown" || e.key === "PageDown" || e.key === " ") {
      e.preventDefault();
      selectSlide(state.slideIndex + 1);
    } else if (e.key === "ArrowLeft" || e.key === "ArrowUp" || e.key === "PageUp") {
      e.preventDefault();
      selectSlide(state.slideIndex - 1);
    }
    return;
  }

  if ((e.key === "Delete" || e.key === "Backspace") && state.selectedPath !== null && !state.readOnly) {
    e.preventDefault();
    $("btn-del-el").click();
    return;
  }

  if (state.selectedPath !== null && !state.readOnly && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key)) {
    const slideData = state.deck.getSlideData(state.slideIndex);
    const el = slideData ? findElementByPath(slideData.elements, state.selectedPath) : null;
    if (el && el.editable) {
      e.preventDefault();
      const stepPx = e.shiftKey ? 10 : 2;
      const dx = e.key === "ArrowLeft" ? -stepPx : e.key === "ArrowRight" ? stepPx : 0;
      const dy = e.key === "ArrowUp" ? -stepPx : e.key === "ArrowDown" ? stepPx : 0;
      mutateDeck((deck) =>
        deck.updateElementTransform(state.slideIndex, state.selectedPath, {
          x: el.xfrm.x + pxToEmu(dx),
          y: el.xfrm.y + pxToEmu(dy),
          cx: el.xfrm.cx,
          cy: el.xfrm.cy,
        }),
      );
      return;
    }
  }

  if (e.key === "PageDown" || (state.selectedPath === null && e.key === "ArrowRight")) {
    e.preventDefault();
    selectSlide(state.slideIndex + 1);
  } else if (e.key === "PageUp" || (state.selectedPath === null && e.key === "ArrowLeft")) {
    e.preventDefault();
    selectSlide(state.slideIndex - 1);
  }
});

if (typeof ResizeObserver === "function") {
  new ResizeObserver(() => applyStageScale()).observe(canvasViewportEl);
}

/* =========================================================================
 * Load Document from Orca
 * ========================================================================= */

async function handleDocument(doc) {
  if (!doc || typeof doc !== "object") return;
  if (typeof doc.version === "number" && doc.version === state.version) return;

  const seq = ++state.loadSeq;
  state.version = typeof doc.version === "number" ? doc.version : state.version + 1;
  state.readOnly = Boolean(doc.readOnly);

  const ext = String(doc.fileType || "pptx").replace(/^\.+/, "").toUpperCase();
  badgeEl.textContent = ext;

  const content = doc.content;
  if (!content || content.kind !== "bytes" || !(content.bytes instanceof ArrayBuffer)) {
    setStatus("error", "Orca가 바이너리 파일 내용을 전달하지 않았습니다.");
    return;
  }

  if (!state.deck) {
    setStatus("loading", "프레젠테이션 불러오는 중…");
  }

  try {
    const nextDeck = await PptxDeck.load(content.bytes);
    if (seq !== state.loadSeq) {
      nextDeck.dispose();
      return;
    }
    if (state.deck) state.deck.dispose();
    state.deck = nextDeck;
    state.dirty = false;
    state.undoStack.length = 0;
    state.redoStack.length = 0;
    state.selectedPath = null;
    state.slideIndex = Math.max(0, Math.min(state.slideIndex, Math.max(0, nextDeck.slideCount - 1)));
    setSaveState("saved", state.readOnly ? "읽기 전용" : "저장됨");
    setStatus("ready", "");
    renderAll();
  } catch (err) {
    if (seq !== state.loadSeq) return;
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("error", `PPTX 파일을 열 수 없습니다.\n${msg}`);
  }
}

async function start() {
  const api = window.orca;
  if (!api || !api.document) {
    setStatus("error", "Orca 커스텀 에디터 API를 사용할 수 없습니다.");
    return;
  }
  api.on?.("editor.flush", () => {
    closeInlineEditor(true);
    return flushSyncToOrca();
  });
  api.document.onDidChange((doc) => {
    void handleDocument(doc);
  });
  try {
    const initial = await api.document.get();
    await handleDocument(initial);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("error", `문서를 불러오지 못했습니다.\n${msg}`);
  }
}

void start();
