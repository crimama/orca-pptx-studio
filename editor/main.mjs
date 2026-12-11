/**
 * Unified Office Studio entry controller for Orca custom editor frames.
 * Dispatches `.pptx`/`.pptm`/`.ppsx`/`.potx`, `.docx`/`.docm`, and `.xlsx`/`.xlsm`
 * into dedicated lossless OOXML editors and syncs binary bytes with Orca.
 */

import { mountPptxEditor } from "./pptx-ui.mjs";
import { mountDocxEditor } from "./docx-ui.mjs";
import { mountXlsxEditor } from "./xlsx-ui.mjs";

const statusViewEl = document.getElementById("status-view");
const modeRootEl = document.getElementById("mode-root");

const DEBOUNCE_SYNC_MS = 350;

const FORMAT_MAP = Object.freeze({
  pptx: "pptx",
  pptm: "pptx",
  ppsx: "pptx",
  potx: "pptx",
  docx: "docx",
  docm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
});

function detectFormat(fileType) {
  const cleaned = String(fileType || "").trim().replace(/^\.+/, "").toLowerCase();
  return FORMAT_MAP[cleaned] || null;
}

const hostState = {
  activeEditor: null,
  version: -1,
  readOnly: false,
  dirty: false,
  syncTimer: null,
  inFlightSync: null,
  loadSeq: 0,
};

function setStatus(kind, message) {
  statusViewEl.dataset.state = kind;
  statusViewEl.textContent = message;
  statusViewEl.hidden = kind === "ready";
  modeRootEl.hidden = kind !== "ready";
}

function scheduleSync() {
  if (hostState.readOnly || !hostState.activeEditor) return;
  hostState.dirty = true;
  hostState.activeEditor.setSaveState("dirty", "수정됨");
  if (hostState.syncTimer) clearTimeout(hostState.syncTimer);
  hostState.syncTimer = setTimeout(() => {
    hostState.syncTimer = null;
    void flushSync();
  }, DEBOUNCE_SYNC_MS);
}

async function flushSync() {
  if (hostState.syncTimer) {
    clearTimeout(hostState.syncTimer);
    hostState.syncTimer = null;
  }
  const editor = hostState.activeEditor;
  if (!hostState.dirty || hostState.readOnly || !editor || !window.orca?.document) {
    return;
  }
  if (hostState.inFlightSync) {
    await hostState.inFlightSync;
    if (!hostState.dirty) return;
  }

  const run = async () => {
    hostState.dirty = false;
    editor.setSaveState("saving", "반영 중…");
    try {
      const bytes = await editor.exportBytes();
      await window.orca.document.applyEdit({
        baseVersion: hostState.version,
        content: { kind: "bytes", bytes },
      });
      if (!hostState.dirty) {
        editor.setSaveState("saved", "저장됨");
      }
    } catch (err) {
      hostState.dirty = true;
      const code = err?.code || "";
      if (code === "conflict") editor.setSaveState("error", "외부 변경 충돌");
      else if (code === "too_large") editor.setSaveState("error", "파일 크기 초과");
      else editor.setSaveState("error", "반영 실패");
    }
  };

  hostState.inFlightSync = run().finally(() => {
    hostState.inFlightSync = null;
  });
  await hostState.inFlightSync;
}

async function handleDocument(doc) {
  if (!doc || typeof doc !== "object") return;
  if (typeof doc.version === "number" && doc.version === hostState.version) return;

  const seq = ++hostState.loadSeq;
  hostState.version = typeof doc.version === "number" ? doc.version : hostState.version + 1;
  hostState.readOnly = Boolean(doc.readOnly);

  const kind = detectFormat(doc.fileType);
  if (!kind) {
    setStatus("error", `지원하지 않는 오피스 형식입니다 (${doc.fileType || "알 수 없음"}).`);
    return;
  }

  const content = doc.content;
  if (!content || content.kind !== "bytes" || !(content.bytes instanceof ArrayBuffer)) {
    setStatus("error", "Orca가 바이너리 파일 내용을 전달하지 않았습니다.");
    return;
  }

  const prevState = hostState.activeEditor?.kind === kind ? hostState.activeEditor.getState() : {};
  if (!hostState.activeEditor) {
    setStatus("loading", `${kind.toUpperCase()} 문서 불러오는 중…`);
  }

  try {
    const tempHost = document.createElement("div");
    tempHost.className = "mode-inner";

    const mountOpts = {
      bytes: content.bytes,
      fileType: doc.fileType,
      readOnly: hostState.readOnly,
      initialSlideIndex: prevState.slideIndex || 0,
      initialSheetIndex: prevState.sheetIndex || 0,
      onDirty: scheduleSync,
      onSaveRequest: () => void flushSync(),
    };

    const nextEditor =
      kind === "pptx"
        ? await mountPptxEditor(tempHost, mountOpts)
        : kind === "docx"
          ? await mountDocxEditor(tempHost, mountOpts)
          : await mountXlsxEditor(tempHost, mountOpts);

    if (seq !== hostState.loadSeq) {
      nextEditor.dispose();
      return;
    }

    if (hostState.activeEditor) {
      hostState.activeEditor.dispose();
    }
    modeRootEl.textContent = "";
    modeRootEl.appendChild(tempHost);
    hostState.activeEditor = nextEditor;
    hostState.dirty = false;
    setStatus("ready", "");
  } catch (err) {
    if (seq !== hostState.loadSeq) return;
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("error", `문서를 열 수 없습니다.\n${msg}`);
  }
}

async function start() {
  const api = window.orca;
  if (!api || !api.document) {
    setStatus("error", "Orca 커스텀 에디터 API를 사용할 수 없습니다.");
    return;
  }
  api.on?.("editor.flush", () => {
    hostState.activeEditor?.commitPendingEdits?.();
    return flushSync();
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
