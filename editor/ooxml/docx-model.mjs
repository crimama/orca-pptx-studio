/**
 * Pure OOXML Word (.docx / .docm) parser and lossless XML patcher.
 * Preserves untouched ZIP entries (styles, themes, headers, footers, media, footnotes)
 * and only re-serializes mutated `word/document.xml`.
 */

import { JSZip } from "../vendor/jszip.mjs";
import { cssToOoxmlHex } from "./colors.mjs";
import {
  NS_R,
  attr,
  child,
  children,
  createEl,
  defaultParseXml,
  defaultSerializeXml,
  descendants,
  findFirst,
  localName,
  mediaMimeType,
  numAttr,
  parseRelsDoc,
  removeChildren,
} from "./xml-util.mjs";

export const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const HIGHLIGHT_COLORS = Object.freeze({
  yellow: "#fef08a",
  green: "#bbf7d0",
  cyan: "#a5f3fc",
  magenta: "#f5d0fe",
  blue: "#bfdbfe",
  red: "#fecaca",
  darkBlue: "#1e3a8a",
  darkCyan: "#155e75",
  darkGreen: "#166534",
  darkMagenta: "#701a75",
  darkRed: "#991b1b",
  darkYellow: "#ca8a04",
  darkGray: "#6b7280",
  lightGray: "#e5e7eb",
  black: "#111827",
});

function wAttr(el, name) {
  return attr(el, `w:${name}`) ?? attr(el, name);
}

function wToggle(parentEl, childName) {
  const el = child(parentEl, childName);
  if (!el) return null;
  const val = wAttr(el, "val");
  if (val === "0" || val === "false" || val === "none") return false;
  return true;
}

function parseColorHex(raw) {
  if (!raw || raw === "auto") return null;
  const clean = String(raw).replace(/^#/, "").trim();
  return /^[0-9a-fA-F]{6}$/.test(clean) ? `#${clean}` : null;
}

function parseRunStyle(rPr) {
  if (!rPr) return {};
  const szEl = child(rPr, "sz");
  const szRaw = szEl ? Number(wAttr(szEl, "val")) : NaN;
  const colorEl = child(rPr, "color");
  const hlEl = child(rPr, "highlight");
  const rFonts = child(rPr, "rFonts");
  const fontFamily = rFonts
    ? (wAttr(rFonts, "eastAsia") || wAttr(rFonts, "ascii") || wAttr(rFonts, "hAnsi") || null)
    : null;
  return {
    fontSizePt: Number.isFinite(szRaw) && szRaw > 0 ? szRaw / 2 : null,
    bold: wToggle(rPr, "b"),
    italic: wToggle(rPr, "i"),
    underline: wToggle(rPr, "u"),
    strike: wToggle(rPr, "strike"),
    color: colorEl ? parseColorHex(wAttr(colorEl, "val")) : null,
    highlight: hlEl ? (HIGHLIGHT_COLORS[wAttr(hlEl, "val")] || null) : null,
    fontFamily,
  };
}

function detectHeadingLevel(styleId, styleName, outlineLvl) {
  if (Number.isFinite(outlineLvl) && outlineLvl >= 0 && outlineLvl <= 5) {
    return outlineLvl + 1;
  }
  const combined = `${styleId || ""} ${styleName || ""}`.toLowerCase();
  const m = combined.match(/(?:heading|제목)\s*(\d)/);
  if (m) return Math.min(6, Math.max(1, Number(m[1])));
  if (combined.includes("title") || combined.includes("표제")) return 1;
  return 0;
}

function parseStylesDoc(stylesDoc) {
  const rawMap = new Map();
  const headingStyleIds = {};
  if (!stylesDoc) return { styles: rawMap, headingStyleIds };

  for (const st of children(stylesDoc.documentElement, "style")) {
    const id = wAttr(st, "styleId");
    if (!id) continue;
    const nameEl = child(st, "name");
    const name = nameEl ? wAttr(nameEl, "val") || "" : "";
    const basedOnEl = child(st, "basedOn");
    const basedOn = basedOnEl ? wAttr(basedOnEl, "val") || null : null;
    const pPr = child(st, "pPr");
    const rPr = child(st, "rPr");
    const jcEl = pPr ? child(pPr, "jc") : null;
    const outEl = pPr ? child(pPr, "outlineLvl") : null;
    const outlineLvl = outEl ? Number(wAttr(outEl, "val")) : NaN;
    const headingLevel = detectHeadingLevel(id, name, outlineLvl);
    if (headingLevel >= 1 && headingLevel <= 3 && !headingStyleIds[headingLevel]) {
      headingStyleIds[headingLevel] = id;
    }
    rawMap.set(id, {
      id,
      name,
      basedOn,
      headingLevel,
      align: jcEl ? wAttr(jcEl, "val") : null,
      run: parseRunStyle(rPr),
    });
  }

  // Resolve `basedOn` chain
  const resolved = new Map();
  const resolveOne = (id, depth = 0) => {
    if (!id || !rawMap.has(id) || depth > 8) return null;
    if (resolved.has(id)) return resolved.get(id);
    const cur = rawMap.get(id);
    const parent = cur.basedOn ? resolveOne(cur.basedOn, depth + 1) : null;
    const merged = {
      id: cur.id,
      name: cur.name,
      headingLevel: cur.headingLevel || parent?.headingLevel || 0,
      align: cur.align || parent?.align || null,
      run: {
        fontSizePt: cur.run.fontSizePt ?? parent?.run.fontSizePt ?? null,
        bold: cur.run.bold ?? parent?.run.bold ?? null,
        italic: cur.run.italic ?? parent?.run.italic ?? null,
        underline: cur.run.underline ?? parent?.run.underline ?? null,
        strike: cur.run.strike ?? parent?.run.strike ?? null,
        color: cur.run.color ?? parent?.run.color ?? null,
        highlight: cur.run.highlight ?? parent?.run.highlight ?? null,
        fontFamily: cur.run.fontFamily ?? parent?.run.fontFamily ?? null,
      },
    };
    resolved.set(id, merged);
    return merged;
  };
  for (const id of rawMap.keys()) resolveOne(id);
  return { styles: resolved, headingStyleIds };
}

function parseParagraph(pEl, blockIndex, styles, rels) {
  const pPr = child(pEl, "pPr");
  const pStyleEl = pPr ? child(pPr, "pStyle") : null;
  const styleId = pStyleEl ? wAttr(pStyleEl, "val") || "" : "";
  const styleDef = styles.get(styleId) || null;
  const jcEl = pPr ? child(pPr, "jc") : null;
  const align = (jcEl && wAttr(jcEl, "val")) || styleDef?.align || "left";
  const numPr = pPr ? child(pPr, "numPr") : null;
  const ilvlEl = numPr ? child(numPr, "ilvl") : null;
  const listLevel = numPr ? (Number(wAttr(ilvlEl, "val")) || 0) : -1;
  const indEl = pPr ? child(pPr, "ind") : null;
  const indentLeftPx = indEl ? Math.round(((Number(wAttr(indEl, "left")) || 0) / 20) * (96 / 72)) : 0;
  const spcEl = pPr ? child(pPr, "spacing") : null;
  const rawLine = spcEl ? Number(wAttr(spcEl, "line")) : NaN;
  const lineRule = spcEl ? (wAttr(spcEl, "lineRule") || "auto") : "auto";
  const lineHeight = Number.isFinite(rawLine) && rawLine > 0 && lineRule === "auto" ? rawLine / 240 : null;

  const headingLevel = styleDef?.headingLevel || 0;
  const defaultSize = headingLevel === 1 ? 20 : headingLevel === 2 ? 16 : headingLevel === 3 ? 13.5 : 11;

  const runs = [];
  const images = [];

  const visitRunContainer = (container) => {
    for (const ch of children(container)) {
      const tag = localName(ch);
      if (tag === "hyperlink" || tag === "ins" || tag === "sdt") {
        const inner = tag === "sdt" ? child(ch, "sdtContent") : ch;
        if (inner) visitRunContainer(inner);
        continue;
      }
      if (tag !== "r") continue;
      const rStyle = parseRunStyle(child(ch, "rPr"));
      let text = "";
      for (const sub of children(ch)) {
        const st = localName(sub);
        if (st === "t") text += sub.textContent || "";
        else if (st === "tab") text += "\t";
        else if (st === "br" || st === "cr") text += "\n";
        else if (st === "drawing" || st === "pict") {
          for (const blip of descendants(sub, "blip")) {
            const rId = attr(blip, "r:embed") || attr(blip, "embed");
            const rel = rId ? rels.get(rId) : null;
            if (rel?.resolvedTarget) {
              const extent = findFirst(sub, "extent");
              const wPx = extent ? Math.round((numAttr(extent, "cx", 0) || 0) / 9525) : 0;
              images.push({ mediaPath: rel.resolvedTarget, widthPx: wPx });
            }
          }
        }
      }
      if (text.length > 0) {
        runs.push({
          text,
          fontSizePt: rStyle.fontSizePt ?? styleDef?.run.fontSizePt ?? defaultSize,
          bold: rStyle.bold ?? styleDef?.run.bold ?? (headingLevel > 0),
          italic: rStyle.italic ?? styleDef?.run.italic ?? false,
          underline: rStyle.underline ?? styleDef?.run.underline ?? false,
          strike: rStyle.strike ?? styleDef?.run.strike ?? false,
          color: rStyle.color ?? styleDef?.run.color ?? "#1c1c1e",
          highlight: rStyle.highlight ?? null,
          fontFamily: rStyle.fontFamily ?? styleDef?.run.fontFamily ?? null,
        });
      }
    }
  };
  visitRunContainer(pEl);

  const plainText = runs.map((r) => r.text).join("");
  return {
    kind: "paragraph",
    blockIndex,
    styleId,
    headingLevel,
    align,
    listLevel,
    indentLeftPx,
    lineHeight,
    runs,
    images,
    plainText,
  };
}

function parseWordTable(tblEl, blockIndex, styles, rels) {
  const tblGrid = child(tblEl, "tblGrid");
  const colWidthsPx = tblGrid
    ? children(tblGrid, "gridCol").map((gc) => {
        const twips = Number(wAttr(gc, "w"));
        return Number.isFinite(twips) && twips > 0 ? Math.round(twips / 15) : 0;
      })
    : [];
  const rows = [];
  for (const trEl of children(tblEl, "tr")) {
    const trPr = child(trEl, "trPr");
    const trH = trPr ? child(trPr, "trHeight") : null;
    const hTwips = trH ? Number(wAttr(trH, "val")) : NaN;
    const heightPx = Number.isFinite(hTwips) && hTwips > 0 ? Math.round(hTwips / 15) : 0;
    const cells = [];
    for (const tcEl of children(trEl, "tc")) {
      const tcPr = child(tcEl, "tcPr");
      const gridSpanEl = tcPr ? child(tcPr, "gridSpan") : null;
      const gridSpan = gridSpanEl ? (Number(wAttr(gridSpanEl, "val")) || 1) : 1;
      const vMergeEl = tcPr ? child(tcPr, "vMerge") : null;
      const vMergeVal = vMergeEl ? wAttr(vMergeEl, "val") : null;
      const vMergeContinue = Boolean(vMergeEl && vMergeVal !== "restart");
      const shdEl = tcPr ? child(tcPr, "shd") : null;
      const fill = shdEl ? parseColorHex(wAttr(shdEl, "fill")) : null;
      const vAlignEl = tcPr ? child(tcPr, "vAlign") : null;
      const valign = vAlignEl ? (wAttr(vAlignEl, "val") || "top") : "top";

      const paragraphs = children(tcEl, "p").map((p, i) => parseParagraph(p, i, styles, rels));
      const plainText = paragraphs.map((p) => p.plainText).join("\n");
      cells.push({
        gridSpan,
        vMergeContinue,
        fill,
        valign,
        align: paragraphs[0]?.align || "left",
        lineHeight: paragraphs[0]?.lineHeight || null,
        paragraphs,
        plainText,
      });
    }
    rows.push({ heightPx, cells });
  }
  return {
    kind: "table",
    blockIndex,
    colWidthsPx,
    rows,
  };
}

function applyTextToWordParagraph(doc, pEl, newText) {
  const pPr = child(pEl, "pPr");
  const firstR = child(pEl, "r");
  const templateRPr = firstR ? child(firstR, "rPr") : null;

  for (const ch of children(pEl)) {
    if (localName(ch) !== "pPr") {
      pEl.removeChild(ch);
    }
  }

  const lines = String(newText ?? "").replace(/\r\n/g, "\n").split("\n");
  lines.forEach((line, idx) => {
    const r = createEl(doc, NS_W, "w:r");
    if (templateRPr) r.appendChild(templateRPr.cloneNode(true));
    if (idx > 0) r.appendChild(createEl(doc, NS_W, "w:br"));
    const t = createEl(doc, NS_W, "w:t");
    if (/^\s|\s$/.test(line)) t.setAttribute("xml:space", "preserve");
    t.textContent = line;
    r.appendChild(t);
    pEl.appendChild(r);
  });

  if (pPr && pEl.firstChild !== pPr) {
    pEl.insertBefore(pPr, pEl.firstChild);
  }
}

export class DocxDocument {
  constructor(zip, xmlCodec) {
    this.zip = zip;
    this.parseXml = xmlCodec.parseXml;
    this.serializeXml = xmlCodec.serializeXml;
    this.xmlDocs = new Map();
    this.dirtyParts = new Set();
    this.mediaBlobUrls = new Map();
    this.styles = new Map();
    this.headingStyleIds = {};
    this.rels = new Map();
  }

  static async load(bytes, options = {}) {
    const zip = await JSZip.loadAsync(bytes);
    const xmlCodec = {
      parseXml: options.parseXml || defaultParseXml,
      serializeXml: options.serializeXml || defaultSerializeXml,
    };
    const instance = new DocxDocument(zip, xmlCodec);
    await instance._loadParts();
    return instance;
  }

  async _loadParts() {
    for (const path of ["word/document.xml", "word/_rels/document.xml.rels", "word/styles.xml"]) {
      const f = this.zip.file(path);
      if (f) {
        const text = await f.async("string");
        this.xmlDocs.set(path, this.parseXml(text));
      }
    }
    if (!this.xmlDocs.has("word/document.xml")) {
      throw new Error("Missing word/document.xml — not a valid DOCX file.");
    }
    const { styles, headingStyleIds } = parseStylesDoc(this.xmlDocs.get("word/styles.xml"));
    this.styles = styles;
    this.headingStyleIds = headingStyleIds;
    this.rels = parseRelsDoc(this.xmlDocs.get("word/_rels/document.xml.rels"), "word/document.xml");
  }

  _getBody() {
    const doc = this.xmlDocs.get("word/document.xml");
    return doc ? child(doc.documentElement, "body") : null;
  }

  _getBlockNodes() {
    const body = this._getBody();
    if (!body) return [];
    return children(body).filter((ch) => {
      const t = localName(ch);
      return t === "p" || t === "tbl";
    });
  }

  getBlocks() {
    const nodes = this._getBlockNodes();
    return nodes.map((node, idx) => {
      if (localName(node) === "tbl") {
        return parseWordTable(node, idx, this.styles, this.rels);
      }
      return parseParagraph(node, idx, this.styles, this.rels);
    });
  }

  getOutline() {
    return this.getBlocks()
      .filter((b) => b.kind === "paragraph" && b.headingLevel > 0 && b.plainText.trim())
      .map((b) => ({
        blockIndex: b.blockIndex,
        level: b.headingLevel,
        text: b.plainText.trim(),
      }));
  }

  async getMediaUrl(zipPath) {
    if (!zipPath) return null;
    if (this.mediaBlobUrls.has(zipPath)) return this.mediaBlobUrls.get(zipPath);
    const f = this.zip.file(zipPath);
    if (!f) return null;
    const mime = mediaMimeType(zipPath);
    if (typeof URL !== "undefined" && typeof URL.createObjectURL === "function" && typeof Blob === "function") {
      const u8 = await f.async("uint8array");
      const url = URL.createObjectURL(new Blob([u8], { type: mime }));
      this.mediaBlobUrls.set(zipPath, url);
      return url;
    }
    const b64 = await f.async("base64");
    const url = `data:${mime};base64,${b64}`;
    this.mediaBlobUrls.set(zipPath, url);
    return url;
  }

  dispose() {
    if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
      for (const url of this.mediaBlobUrls.values()) {
        if (url.startsWith("blob:")) URL.revokeObjectURL(url);
      }
    }
    this.mediaBlobUrls.clear();
  }

  captureXmlSnapshot() {
    const doc = this.xmlDocs.get("word/document.xml");
    return doc ? this.serializeXml(doc) : "";
  }

  restoreXmlSnapshot(xmlText) {
    if (!xmlText) return;
    this.xmlDocs.set("word/document.xml", this.parseXml(xmlText));
    this.dirtyParts.add("word/document.xml");
  }

  updateParagraphText(blockIndex, newText) {
    const doc = this.xmlDocs.get("word/document.xml");
    const node = this._getBlockNodes()[blockIndex];
    if (!doc || !node || localName(node) !== "p") return false;
    applyTextToWordParagraph(doc, node, newText);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  updateParagraphStyle(blockIndex, patch) {
    const doc = this.xmlDocs.get("word/document.xml");
    const pEl = this._getBlockNodes()[blockIndex];
    if (!doc || !pEl || localName(pEl) !== "p") return false;

    let pPr = child(pEl, "pPr");
    if (!pPr) {
      pPr = createEl(doc, NS_W, "w:pPr");
      pEl.insertBefore(pPr, pEl.firstChild);
    }

    if (typeof patch.headingLevel === "number") {
      removeChildren(pPr, ["pStyle"]);
      if (patch.headingLevel > 0) {
        const stId = this.headingStyleIds[patch.headingLevel] || `Heading${patch.headingLevel}`;
        const pStyle = createEl(doc, NS_W, "w:pStyle");
        pStyle.setAttribute("w:val", stId);
        pPr.insertBefore(pStyle, pPr.firstChild);
      }
    }

    if (patch.align) {
      removeChildren(pPr, ["jc"]);
      const jc = createEl(doc, NS_W, "w:jc");
      jc.setAttribute("w:val", patch.align);
      pPr.appendChild(jc);
    }

    if (Number.isFinite(patch.lineHeight)) {
      let spc = child(pPr, "spacing");
      if (!spc) {
        spc = createEl(doc, NS_W, "w:spacing");
        pPr.appendChild(spc);
      }
      spc.setAttribute("w:line", String(Math.round(Math.max(0.5, Math.min(4, patch.lineHeight)) * 240)));
      spc.setAttribute("w:lineRule", "auto");
    }

    const hasRunPatch =
      typeof patch.bold === "boolean" ||
      typeof patch.italic === "boolean" ||
      typeof patch.underline === "boolean" ||
      Number.isFinite(patch.fontSizePt) ||
      Boolean(patch.color);

    if (hasRunPatch) {
      for (const r of children(pEl, "r")) {
        let rPr = child(r, "rPr");
        if (!rPr) {
          rPr = createEl(doc, NS_W, "w:rPr");
          r.insertBefore(rPr, r.firstChild);
        }
        if (typeof patch.bold === "boolean") {
          removeChildren(rPr, ["b"]);
          const b = createEl(doc, NS_W, "w:b");
          b.setAttribute("w:val", patch.bold ? "1" : "0");
          rPr.appendChild(b);
        }
        if (typeof patch.italic === "boolean") {
          removeChildren(rPr, ["i"]);
          const i = createEl(doc, NS_W, "w:i");
          i.setAttribute("w:val", patch.italic ? "1" : "0");
          rPr.appendChild(i);
        }
        if (typeof patch.underline === "boolean") {
          removeChildren(rPr, ["u"]);
          const u = createEl(doc, NS_W, "w:u");
          u.setAttribute("w:val", patch.underline ? "single" : "none");
          rPr.appendChild(u);
        }
        if (Number.isFinite(patch.fontSizePt)) {
          removeChildren(rPr, ["sz", "szCs"]);
          const halfPts = String(Math.round(Math.max(6, patch.fontSizePt) * 2));
          const sz = createEl(doc, NS_W, "w:sz");
          sz.setAttribute("w:val", halfPts);
          const szCs = createEl(doc, NS_W, "w:szCs");
          szCs.setAttribute("w:val", halfPts);
          rPr.appendChild(sz);
          rPr.appendChild(szCs);
        }
        if (patch.color) {
          const hex = cssToOoxmlHex(patch.color);
          if (hex) {
            removeChildren(rPr, ["color"]);
            const c = createEl(doc, NS_W, "w:color");
            c.setAttribute("w:val", hex);
            rPr.appendChild(c);
          }
        }
      }
    }

    this.dirtyParts.add("word/document.xml");
    return true;
  }

  insertParagraph(afterBlockIndex, { text = "", headingLevel = 0 } = {}) {
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return -1;

    const p = createEl(doc, NS_W, "w:p");
    if (headingLevel > 0) {
      const pPr = createEl(doc, NS_W, "w:pPr");
      const pStyle = createEl(doc, NS_W, "w:pStyle");
      pStyle.setAttribute("w:val", this.headingStyleIds[headingLevel] || `Heading${headingLevel}`);
      pPr.appendChild(pStyle);
      p.appendChild(pPr);
    }
    const r = createEl(doc, NS_W, "w:r");
    const t = createEl(doc, NS_W, "w:t");
    if (/^\s|\s$/.test(text)) t.setAttribute("xml:space", "preserve");
    t.textContent = text;
    r.appendChild(t);
    p.appendChild(r);

    const blocks = this._getBlockNodes();
    const refNode = blocks[afterBlockIndex];
    const sectPr = child(body, "sectPr");
    if (refNode && refNode.nextSibling) {
      body.insertBefore(p, refNode.nextSibling);
    } else if (sectPr) {
      body.insertBefore(p, sectPr);
    } else {
      body.appendChild(p);
    }
    this.dirtyParts.add("word/document.xml");
    return this._getBlockNodes().indexOf(p);
  }

  deleteBlock(blockIndex) {
    const blocks = this._getBlockNodes();
    if (blocks.length <= 1) return false;
    const node = blocks[blockIndex];
    if (!node || !node.parentNode) return false;
    node.parentNode.removeChild(node);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  insertTable(afterBlockIndex, { rows = 3, cols = 3 } = {}) {
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return -1;

    const tbl = createEl(doc, NS_W, "w:tbl");
    const tblPr = createEl(doc, NS_W, "w:tblPr");
    const borders = createEl(doc, NS_W, "w:tblBorders");
    for (const side of ["w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"]) {
      const b = createEl(doc, NS_W, side);
      b.setAttribute("w:val", "single");
      b.setAttribute("w:sz", "4");
      b.setAttribute("w:color", "CBD5E1");
      borders.appendChild(b);
    }
    tblPr.appendChild(borders);
    tbl.appendChild(tblPr);

    const rCount = Math.max(1, Math.min(20, rows));
    const cCount = Math.max(1, Math.min(10, cols));
    for (let r = 0; r < rCount; r++) {
      const tr = createEl(doc, NS_W, "w:tr");
      for (let c = 0; c < cCount; c++) {
        const tc = createEl(doc, NS_W, "w:tc");
        if (r === 0) {
          const tcPr = createEl(doc, NS_W, "w:tcPr");
          const shd = createEl(doc, NS_W, "w:shd");
          shd.setAttribute("w:val", "clear");
          shd.setAttribute("w:fill", "F1F5F9");
          tcPr.appendChild(shd);
          tc.appendChild(tcPr);
        }
        const p = createEl(doc, NS_W, "w:p");
        const run = createEl(doc, NS_W, "w:r");
        if (r === 0) {
          const rPr = createEl(doc, NS_W, "w:rPr");
          rPr.appendChild(createEl(doc, NS_W, "w:b"));
          run.appendChild(rPr);
        }
        const t = createEl(doc, NS_W, "w:t");
        t.textContent = r === 0 ? `항목 ${c + 1}` : "";
        run.appendChild(t);
        p.appendChild(run);
        tc.appendChild(p);
        tr.appendChild(tc);
      }
      tbl.appendChild(tr);
    }

    const blocks = this._getBlockNodes();
    const refNode = blocks[afterBlockIndex];
    const sectPr = child(body, "sectPr");
    if (refNode && refNode.nextSibling) {
      body.insertBefore(tbl, refNode.nextSibling);
    } else if (sectPr) {
      body.insertBefore(tbl, sectPr);
    } else {
      body.appendChild(tbl);
    }
    this.dirtyParts.add("word/document.xml");
    return this._getBlockNodes().indexOf(tbl);
  }

  updateTableCellText(blockIndex, rowIndex, colIndex, newText) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const tr = children(tbl, "tr")[rowIndex];
    const tc = tr ? children(tr, "tc")[colIndex] : null;
    if (!tc) return false;

    const existingPs = children(tc, "p");
    const lines = String(newText ?? "").replace(/\r\n/g, "\n").split("\n");
    const templateP = existingPs[0] || null;
    for (const oldP of existingPs) tc.removeChild(oldP);
    lines.forEach((line, idx) => {
      const p = existingPs[idx] ? existingPs[idx].cloneNode(true) : (templateP ? templateP.cloneNode(true) : createEl(doc, NS_W, "w:p"));
      applyTextToWordParagraph(doc, p, line);
      tc.appendChild(p);
    });
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  addTableRow(blockIndex) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    const last = rows[rows.length - 1];
    if (!last) return false;
    const clone = last.cloneNode(true);
    for (const tc of children(clone, "tc")) {
      const ps = children(tc, "p");
      ps.forEach((p, idx) => {
        if (idx === 0) applyTextToWordParagraph(doc, p, "");
        else tc.removeChild(p);
      });
    }
    tbl.appendChild(clone);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  deleteTableRow(blockIndex) {
    const tbl = this._getBlockNodes()[blockIndex];
    if (!tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    if (rows.length <= 1) return false;
    tbl.removeChild(rows[rows.length - 1]);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  updateTableCellStyle(blockIndex, rowIndex, colIndex, patch) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const tr = children(tbl, "tr")[rowIndex];
    const tc = tr ? children(tr, "tc")[colIndex] : null;
    if (!tc) return false;

    if (patch.valign) {
      let tcPr = child(tc, "tcPr");
      if (!tcPr) {
        tcPr = createEl(doc, NS_W, "w:tcPr");
        tc.insertBefore(tcPr, tc.firstChild);
      }
      removeChildren(tcPr, ["vAlign"]);
      const va = createEl(doc, NS_W, "w:vAlign");
      va.setAttribute("w:val", patch.valign);
      tcPr.appendChild(va);
    }

    if (patch.align || Number.isFinite(patch.lineHeight)) {
      for (const p of children(tc, "p")) {
        let pPr = child(p, "pPr");
        if (!pPr) {
          pPr = createEl(doc, NS_W, "w:pPr");
          p.insertBefore(pPr, p.firstChild);
        }
        if (patch.align) {
          removeChildren(pPr, ["jc"]);
          const jc = createEl(doc, NS_W, "w:jc");
          jc.setAttribute("w:val", patch.align);
          pPr.appendChild(jc);
        }
        if (Number.isFinite(patch.lineHeight)) {
          let spc = child(pPr, "spacing");
          if (!spc) {
            spc = createEl(doc, NS_W, "w:spacing");
            pPr.appendChild(spc);
          }
          spc.setAttribute("w:line", String(Math.round(Math.max(0.5, Math.min(4, patch.lineHeight)) * 240)));
          spc.setAttribute("w:lineRule", "auto");
        }
      }
    }
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  setTableColWidth(blockIndex, colIndex, widthPx) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl" || !Number.isFinite(widthPx)) return false;
    const twips = String(Math.max(400, Math.round(widthPx * 15)));
    const tblGrid = child(tbl, "tblGrid");
    if (tblGrid) {
      const gc = children(tblGrid, "gridCol")[colIndex];
      if (gc) gc.setAttribute("w:w", twips);
    }
    for (const tr of children(tbl, "tr")) {
      const tc = children(tr, "tc")[colIndex];
      if (!tc) continue;
      let tcPr = child(tc, "tcPr");
      if (!tcPr) {
        tcPr = createEl(doc, NS_W, "w:tcPr");
        tc.insertBefore(tcPr, tc.firstChild);
      }
      let tcW = child(tcPr, "tcW");
      if (!tcW) {
        tcW = createEl(doc, NS_W, "w:tcW");
        tcPr.insertBefore(tcW, tcPr.firstChild);
      }
      tcW.setAttribute("w:w", twips);
      tcW.setAttribute("w:type", "dxa");
    }
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  setTableRowHeight(blockIndex, rowIndex, heightPx) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl" || !Number.isFinite(heightPx)) return false;
    const tr = children(tbl, "tr")[rowIndex];
    if (!tr) return false;
    let trPr = child(tr, "trPr");
    if (!trPr) {
      trPr = createEl(doc, NS_W, "w:trPr");
      tr.insertBefore(trPr, tr.firstChild);
    }
    removeChildren(trPr, ["trHeight"]);
    const th = createEl(doc, NS_W, "w:trHeight");
    th.setAttribute("w:val", String(Math.max(240, Math.round(heightPx * 15))));
    th.setAttribute("w:hRule", "atLeast");
    trPr.appendChild(th);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  search(query) {
    const q = String(query || "").trim().toLowerCase();
    if (!q) return [];
    const out = [];
    for (const b of this.getBlocks()) {
      if (b.kind === "paragraph" && b.plainText.toLowerCase().includes(q)) {
        out.push({ blockIndex: b.blockIndex, kind: "paragraph", snippet: b.plainText.slice(0, 80) });
      } else if (b.kind === "table") {
        b.rows.forEach((row, rIdx) => {
          row.cells.forEach((cell, cIdx) => {
            if (cell.plainText.toLowerCase().includes(q)) {
              out.push({ blockIndex: b.blockIndex, rowIndex: rIdx, colIndex: cIdx, kind: "table", snippet: cell.plainText.slice(0, 80) });
            }
          });
        });
      }
    }
    return out;
  }

  async exportBytes() {
    for (const path of this.dirtyParts) {
      const doc = this.xmlDocs.get(path);
      if (doc) {
        this.zip.file(path, this.serializeXml(doc), { compression: "DEFLATE" });
      }
    }
    const u8 = await this.zip.generateAsync({ type: "uint8array" });
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
  }
}
