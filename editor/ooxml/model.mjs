/**
 * Pure OOXML PowerPoint (.pptx) parser and lossless XML patcher.
 *
 * Preserves all untouched ZIP entries (media, themes, masters, layouts, charts, animations)
 * byte-for-byte and only re-serializes XML parts mutated by the user.
 */

import { JSZip } from "../vendor/jszip.mjs";
import {
  DEFAULT_COLOR_MAP,
  DEFAULT_THEME_COLORS,
  cssToOoxmlHex,
  resolveColorFromParent,
  resolveFill,
} from "./colors.mjs";
import {
  EMU_PER_PT,
  NS_A,
  NS_CT,
  NS_P,
  NS_R,
  NS_REL,
  attr,
  boolAttr,
  child,
  children,
  createEl,
  defaultParseXml,
  defaultSerializeXml,
  descendants,
  emuToPx,
  findFirst,
  localName,
  mediaMimeType,
  numAttr,
  parseRelsDoc,
  relsPathFor,
  removeChildren,
  resolvePartPath,
} from "./xml-util.mjs";

const DRAWABLE_TAGS = new Set(["sp", "pic", "cxnSp", "graphicFrame", "grpSp"]);
const REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const REL_TYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
const REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
const REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
const REL_TYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
const REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
const CT_NOTES = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";

const DEFAULT_SLIDE_CX = 12192000; // 16:9 widescreen (1280px at 96dpi)
const DEFAULT_SLIDE_CY = 6858000;  // 720px at 96dpi

/** Parse `clrMap` or `clrMapOvr` attributes into a plain mapping object. */
function parseColorMap(el, fallback = DEFAULT_COLOR_MAP) {
  const map = { ...fallback };
  if (!el) return map;
  const target = localName(el) === "clrMapOvr" ? child(el, "overrideClrMapping") : el;
  if (!target) return map;
  for (const key of Object.keys(DEFAULT_COLOR_MAP)) {
    const val = attr(target, key);
    if (val) map[key] = val;
  }
  return map;
}

/** Parse `<a:xfrm>` into EMU transform object. */
function parseXfrm(xfrmEl) {
  if (!xfrmEl) return null;
  const off = child(xfrmEl, "off");
  const ext = child(xfrmEl, "ext");
  if (!off && !ext) return null;
  const chOff = child(xfrmEl, "chOff");
  const chExt = child(xfrmEl, "chExt");
  return {
    x: off ? numAttr(off, "x", 0) : 0,
    y: off ? numAttr(off, "y", 0) : 0,
    cx: ext ? numAttr(ext, "cx", 0) : 0,
    cy: ext ? numAttr(ext, "cy", 0) : 0,
    rot: (numAttr(xfrmEl, "rot", 0) || 0) / 60000,
    flipH: boolAttr(xfrmEl, "flipH", false) || false,
    flipV: boolAttr(xfrmEl, "flipV", false) || false,
    chX: chOff ? numAttr(chOff, "x", 0) : 0,
    chY: chOff ? numAttr(chOff, "y", 0) : 0,
    chCx: chExt ? numAttr(chExt, "cx", 0) : 0,
    chCy: chExt ? numAttr(chExt, "cy", 0) : 0,
  };
}

/** Parse `<a:ln>` border/stroke properties. */
function parseLine(lnEl, themeColors, colorMap) {
  if (!lnEl) return null;
  if (child(lnEl, "noFill")) return { none: true };
  const fill = resolveFill(lnEl, themeColors, colorMap);
  const wEmu = numAttr(lnEl, "w", null);
  const prstDash = child(lnEl, "prstDash");
  const headEnd = child(lnEl, "headEnd");
  const tailEnd = child(lnEl, "tailEnd");
  return {
    none: false,
    color: fill?.color || null,
    widthPt: wEmu !== null ? wEmu / EMU_PER_PT : 1,
    widthPx: wEmu !== null ? Math.max(0.75, emuToPx(wEmu)) : 1,
    dash: prstDash ? attr(prstDash, "val") || "solid" : "solid",
    headEnd: headEnd ? attr(headEnd, "type") || "none" : "none",
    tailEnd: tailEnd ? attr(tailEnd, "type") || "none" : "none",
  };
}

/** Parse level style (`lvl1pPr`..`lvl9pPr`) defaults from an `<a:lstStyle>` or master `<p:txStyles>` child. */
function parseLevelStyles(containerEl, themeColors, colorMap, fontScheme) {
  const levels = {};
  if (!containerEl) return levels;
  for (let lvl = 0; lvl < 9; lvl++) {
    const pPr = child(containerEl, `lvl${lvl + 1}pPr`);
    if (!pPr) continue;
    const defRPr = child(pPr, "defRPr");
    levels[lvl] = {
      align: attr(pPr, "algn") || null,
      marL: numAttr(pPr, "marL", null),
      indent: numAttr(pPr, "indent", null),
      hasBullet: child(pPr, "buNone") ? false : (child(pPr, "buChar") || child(pPr, "buAutoNum") ? true : null),
      bulletChar: child(pPr, "buChar") ? attr(child(pPr, "buChar"), "char") : null,
      fontSizePt: defRPr && numAttr(defRPr, "sz", null) !== null ? numAttr(defRPr, "sz", 0) / 100 : null,
      bold: defRPr ? boolAttr(defRPr, "b", null) : null,
      italic: defRPr ? boolAttr(defRPr, "i", null) : null,
      color: defRPr ? resolveFill(defRPr, themeColors, colorMap)?.color || null : null,
      fontFamily: defRPr ? resolveRunFont(defRPr, fontScheme) : null,
    };
  }
  return levels;
}

function resolveRunFont(rPrEl, fontScheme) {
  if (!rPrEl) return null;
  const ea = child(rPrEl, "ea");
  const latin = child(rPrEl, "latin");
  const cs = child(rPrEl, "cs");
  const raw = attr(ea, "typeface") || attr(latin, "typeface") || attr(cs, "typeface") || null;
  if (!raw) return null;
  if (raw.startsWith("+mj")) return fontScheme?.majorEa || fontScheme?.majorLatin || null;
  if (raw.startsWith("+mn")) return fontScheme?.minorEa || fontScheme?.minorLatin || null;
  return raw;
}

/** Extract placeholder key (`type:idx` or `type` or `idx`). */
function parsePlaceholderRef(spEl) {
  const nvSpPr = child(spEl, "nvSpPr");
  const nvPr = nvSpPr ? child(nvSpPr, "nvPr") : null;
  const ph = nvPr ? child(nvPr, "ph") : null;
  if (!ph) return null;
  return {
    type: attr(ph, "type") || "",
    idx: attr(ph, "idx") || "",
  };
}

function findMatchingPlaceholder(placeholders, phRef) {
  if (!phRef || !placeholders || placeholders.length === 0) return null;
  if (phRef.idx) {
    const byIdx = placeholders.find((p) => p.ph.idx === phRef.idx);
    if (byIdx) return byIdx;
  }
  if (phRef.type) {
    const byType = placeholders.find((p) => p.ph.type === phRef.type);
    if (byType) return byType;
  }
  if (!phRef.type && !phRef.idx) {
    return placeholders.find((p) => p.ph.type === "body" || (!p.ph.type && !p.ph.idx)) || null;
  }
  return null;
}

/** Parse `<a:txBody>` into structured paragraphs and runs. */
function parseTxBody(txBodyEl, ctx, placeholderRole = "other", extraLstLevels = null) {
  if (!txBodyEl) return null;
  const bodyPr = child(txBodyEl, "bodyPr");
  const lstStyle = child(txBodyEl, "lstStyle");
  const localLevels = parseLevelStyles(lstStyle, ctx.themeColors, ctx.colorMap, ctx.fontScheme);
  const masterTxStyle =
    placeholderRole === "title" || placeholderRole === "ctrTitle"
      ? ctx.masterTxStyles?.title
      : placeholderRole === "body" || placeholderRole === "subTitle"
        ? ctx.masterTxStyles?.body
        : ctx.masterTxStyles?.other;

  const anchor = bodyPr ? attr(bodyPr, "anchor") || "t" : "t";
  const lIns = bodyPr ? numAttr(bodyPr, "lIns", 91440) : 91440;
  const rIns = bodyPr ? numAttr(bodyPr, "rIns", 91440) : 91440;
  const tIns = bodyPr ? numAttr(bodyPr, "tIns", 45720) : 45720;
  const bIns = bodyPr ? numAttr(bodyPr, "bIns", 45720) : 45720;
  const wrap = bodyPr ? attr(bodyPr, "wrap") !== "none" : true;

  const paragraphs = [];
  for (const pEl of children(txBodyEl, "p")) {
    const pPr = child(pEl, "pPr");
    const lvl = pPr ? numAttr(pPr, "lvl", 0) || 0 : 0;
    const lvlDef = {
      ...(masterTxStyle?.[lvl] || {}),
      ...(extraLstLevels?.[lvl] || {}),
      ...(localLevels?.[lvl] || {}),
    };
    const pDefRPr = pPr ? child(pPr, "defRPr") : null;
    const align = (pPr && attr(pPr, "algn")) || lvlDef.align || "l";
    const marL = pPr && numAttr(pPr, "marL", null) !== null ? numAttr(pPr, "marL", 0) : (lvlDef.marL || 0);
    const indent = pPr && numAttr(pPr, "indent", null) !== null ? numAttr(pPr, "indent", 0) : (lvlDef.indent || 0);

    // Line spacing & paragraph spacing
    let lineHeight = null;
    const lnSpc = pPr ? child(pPr, "lnSpc") : null;
    if (lnSpc) {
      const spcPct = child(lnSpc, "spcPct");
      if (spcPct) lineHeight = (numAttr(spcPct, "val", 100000) || 100000) / 100000;
    }
    const spcBefEl = pPr ? child(pPr, "spcBef") : null;
    const spcAftEl = pPr ? child(pPr, "spcAft") : null;
    const spcBefPt = spcBefEl && child(spcBefEl, "spcPts") ? (numAttr(child(spcBefEl, "spcPts"), "val", 0) || 0) / 100 : 0;
    const spcAftPt = spcAftEl && child(spcAftEl, "spcPts") ? (numAttr(child(spcAftEl, "spcPts"), "val", 0) || 0) / 100 : 0;

    // Bullet detection
    let bullet = null;
    if (pPr && child(pPr, "buNone")) {
      bullet = null;
    } else if (pPr && child(pPr, "buChar")) {
      bullet = attr(child(pPr, "buChar"), "char") || "•";
    } else if (pPr && child(pPr, "buAutoNum")) {
      bullet = "•";
    } else if (lvlDef.hasBullet) {
      bullet = lvlDef.bulletChar || "•";
    }

    const runs = [];
    for (const ch of children(pEl)) {
      const tag = localName(ch);
      if (tag === "r" || tag === "fld") {
        const rPr = child(ch, "rPr");
        const tEl = child(ch, "t");
        const text = tEl ? tEl.textContent || "" : "";
        const szRaw = (rPr && numAttr(rPr, "sz", null)) ?? (pDefRPr && numAttr(pDefRPr, "sz", null));
        const fontSizePt = szRaw !== null && szRaw !== undefined ? szRaw / 100 : (lvlDef.fontSizePt || 18);
        const bold = (rPr && boolAttr(rPr, "b", null)) ?? (pDefRPr && boolAttr(pDefRPr, "b", null)) ?? lvlDef.bold ?? false;
        const italic = (rPr && boolAttr(rPr, "i", null)) ?? (pDefRPr && boolAttr(pDefRPr, "i", null)) ?? lvlDef.italic ?? false;
        const uVal = (rPr && attr(rPr, "u")) || (pDefRPr && attr(pDefRPr, "u")) || "none";
        const underline = uVal !== "none" && uVal !== "";
        const strikeVal = (rPr && attr(rPr, "strike")) || "noStrike";
        const strike = strikeVal !== "noStrike" && strikeVal !== "";
        const color =
          (rPr && resolveFill(rPr, ctx.themeColors, ctx.colorMap)?.color) ||
          (pDefRPr && resolveFill(pDefRPr, ctx.themeColors, ctx.colorMap)?.color) ||
          lvlDef.color ||
          ctx.defaultTextColor ||
          "#1c1c1e";
        const fontFamily =
          resolveRunFont(rPr, ctx.fontScheme) ||
          resolveRunFont(pDefRPr, ctx.fontScheme) ||
          lvlDef.fontFamily ||
          ctx.fontScheme?.minorEa ||
          ctx.fontScheme?.minorLatin ||
          null;
        runs.push({ text, fontSizePt, bold, italic, underline, strike, color, fontFamily });
      } else if (tag === "br") {
        runs.push({ text: "\n", isBreak: true, fontSizePt: lvlDef.fontSizePt || 18 });
      }
    }

    // Fallback style from endParaRPr when paragraph is empty
    const endParaRPr = child(pEl, "endParaRPr");
    const endFontSizePt = endParaRPr && numAttr(endParaRPr, "sz", null) !== null
      ? numAttr(endParaRPr, "sz", 1800) / 100
      : (lvlDef.fontSizePt || 18);

    paragraphs.push({
      lvl,
      align,
      marLPx: emuToPx(marL),
      indentPx: emuToPx(indent),
      lineHeight,
      spcBefPt,
      spcAftPt,
      bullet,
      endFontSizePt,
      runs,
    });
  }

  return {
    anchor,
    wrap,
    paddingPx: {
      left: emuToPx(lIns),
      right: emuToPx(rIns),
      top: emuToPx(tIns),
      bottom: emuToPx(bIns),
    },
    paragraphs,
  };
}

/** Extract plain text from parsed txBody. */
export function txBodyPlainText(txBody) {
  if (!txBody || !txBody.paragraphs) return "";
  return txBody.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("\n");
}

/** Resolve shape style reference (`p:style/a:fillRef`, `lnRef`, `fontRef`). */
function parseShapeStyle(el, themeColors, colorMap) {
  const styleEl = child(el, "style");
  if (!styleEl) return {};
  const fillRef = child(styleEl, "fillRef");
  const lnRef = child(styleEl, "lnRef");
  const fontRef = child(styleEl, "fontRef");
  return {
    fillColor: fillRef && numAttr(fillRef, "idx", 0) > 0 ? resolveColorFromParent(fillRef, themeColors, colorMap) : null,
    strokeColor: lnRef && numAttr(lnRef, "idx", 0) > 0 ? resolveColorFromParent(lnRef, themeColors, colorMap) : null,
    fontColor: fontRef ? resolveColorFromParent(fontRef, themeColors, colorMap) : null,
  };
}

/** Parse a table (`<a:tbl>`) inside a `<p:graphicFrame>`. */
function parseTable(tblEl, ctx) {
  const tblGrid = child(tblEl, "tblGrid");
  const colWidthsEmu = tblGrid ? children(tblGrid, "gridCol").map((c) => numAttr(c, "w", 0) || 0) : [];
  const totalColEmu = colWidthsEmu.reduce((a, b) => a + b, 0) || 1;
  const colFractions = colWidthsEmu.map((w) => w / totalColEmu);

  const rows = [];
  for (const trEl of children(tblEl, "tr")) {
    const heightEmu = numAttr(trEl, "h", 370840) || 370840;
    const cells = [];
    for (const tcEl of children(trEl, "tc")) {
      const gridSpan = numAttr(tcEl, "gridSpan", 1) || 1;
      const rowSpan = numAttr(tcEl, "rowSpan", 1) || 1;
      const hMerge = boolAttr(tcEl, "hMerge", false) || false;
      const vMerge = boolAttr(tcEl, "vMerge", false) || false;
      const tcPr = child(tcEl, "tcPr");
      const fill = tcPr ? resolveFill(tcPr, ctx.themeColors, ctx.colorMap) : null;
      const anchor = tcPr ? attr(tcPr, "anchor") || "ctr" : "ctr";
      const borders = {
        left: tcPr ? parseLine(child(tcPr, "lnL"), ctx.themeColors, ctx.colorMap) : null,
        right: tcPr ? parseLine(child(tcPr, "lnR"), ctx.themeColors, ctx.colorMap) : null,
        top: tcPr ? parseLine(child(tcPr, "lnT"), ctx.themeColors, ctx.colorMap) : null,
        bottom: tcPr ? parseLine(child(tcPr, "lnB"), ctx.themeColors, ctx.colorMap) : null,
      };
      const marL = tcPr ? emuToPx(numAttr(tcPr, "marL", 91440)) : emuToPx(91440);
      const marR = tcPr ? emuToPx(numAttr(tcPr, "marR", 91440)) : emuToPx(91440);
      const marT = tcPr ? emuToPx(numAttr(tcPr, "marT", 45720)) : emuToPx(45720);
      const marB = tcPr ? emuToPx(numAttr(tcPr, "marB", 45720)) : emuToPx(45720);
      const txBody = parseTxBody(child(tcEl, "txBody"), ctx, "other");
      cells.push({
        gridSpan,
        rowSpan,
        hMerge,
        vMerge,
        fill,
        anchor,
        borders,
        paddingPx: { left: marL, right: marR, top: marT, bottom: marB },
        txBody,
      });
    }
    rows.push({ heightEmu, heightPx: emuToPx(heightEmu), cells });
  }
  return { colWidthsEmu, colFractions, rows };
}

/** Map child EMU coordinates through a group transform (`off/ext` + `chOff/chExt`). */
function mapGroupCoords(rect, grpTransform) {
  if (!grpTransform) return rect;
  const scaleX = grpTransform.chCx ? grpTransform.cx / grpTransform.chCx : 1;
  const scaleY = grpTransform.chCy ? grpTransform.cy / grpTransform.chCy : 1;
  return {
    ...rect,
    x: grpTransform.x + (rect.x - grpTransform.chX) * scaleX,
    y: grpTransform.y + (rect.y - grpTransform.chY) * scaleY,
    cx: rect.cx * scaleX,
    cy: rect.cy * scaleY,
  };
}

/** Parse all drawable elements inside a `<p:spTree>` or `<p:grpSp>`. */
function parseContainerElements(containerEl, ctx, pathPrefix = "", groupTransform = null, skipPlaceholders = false) {
  const elements = [];
  if (!containerEl) return elements;
  let drawIdx = 0;

  for (const el of children(containerEl)) {
    const tag = localName(el);
    if (!DRAWABLE_TAGS.has(tag)) continue;
    const elemPath = pathPrefix ? `${pathPrefix}.${drawIdx}` : String(drawIdx);
    drawIdx++;

    if (tag === "grpSp") {
      const grpSpPr = child(el, "grpSpPr");
      const rawXfrm = parseXfrm(grpSpPr ? child(grpSpPr, "xfrm") : null);
      if (!rawXfrm) continue;
      const mapped = mapGroupCoords(rawXfrm, groupTransform);
      const nestedTransform = {
        x: mapped.x,
        y: mapped.y,
        cx: mapped.cx,
        cy: mapped.cy,
        chX: rawXfrm.chX,
        chY: rawXfrm.chY,
        chCx: rawXfrm.chCx || rawXfrm.cx,
        chCy: rawXfrm.chCy || rawXfrm.cy,
      };
      const nvGrp = child(el, "nvGrpSpPr");
      const cNvPr = nvGrp ? child(nvGrp, "cNvPr") : null;
      const childrenEls = parseContainerElements(el, ctx, elemPath, nestedTransform, skipPlaceholders);
      elements.push({
        kind: "group",
        path: elemPath,
        id: cNvPr ? attr(cNvPr, "id") : "",
        name: cNvPr ? attr(cNvPr, "name") || "Group" : "Group",
        xfrm: mapped,
        editable: !pathPrefix,
        children: childrenEls,
      });
      continue;
    }

    if (tag === "sp") {
      const phRef = parsePlaceholderRef(el);
      if (skipPlaceholders && phRef) continue;

      const nvSpPr = child(el, "nvSpPr");
      const cNvPr = nvSpPr ? child(nvSpPr, "cNvPr") : null;
      const spPr = child(el, "spPr");
      const layoutPh = phRef ? findMatchingPlaceholder(ctx.layoutPlaceholders, phRef) : null;
      const masterPh = phRef ? findMatchingPlaceholder(ctx.masterPlaceholders, phRef) : null;

      let xfrm = parseXfrm(spPr ? child(spPr, "xfrm") : null) || layoutPh?.xfrm || masterPh?.xfrm;
      if (!xfrm) continue;
      xfrm = mapGroupCoords(xfrm, groupTransform);

      const prstGeom = spPr ? child(spPr, "prstGeom") : null;
      const prst = (prstGeom && attr(prstGeom, "prst")) || layoutPh?.prst || masterPh?.prst || "rect";
      const avLst = prstGeom ? child(prstGeom, "avLst") : null;
      const adjustValues = {};
      if (avLst) {
        for (const gd of children(avLst, "gd")) {
          const name = attr(gd, "name");
          const fmla = attr(gd, "fmla") || "";
          const m = fmla.match(/val\s+(-?\d+)/);
          if (name && m) adjustValues[name] = Number(m[1]);
        }
      }

      const styleRef = parseShapeStyle(el, ctx.themeColors, ctx.colorMap);
      let fill = resolveFill(spPr, ctx.themeColors, ctx.colorMap);
      if (!fill && layoutPh?.fill) fill = layoutPh.fill;
      if (!fill && masterPh?.fill) fill = masterPh.fill;
      if (!fill && styleRef.fillColor) fill = { kind: "solid", color: styleRef.fillColor, css: styleRef.fillColor };
      if (fill?.kind === "image" && fill.rId) {
        const rel = ctx.rels?.get(fill.rId);
        if (rel) fill = { ...fill, mediaPath: rel.resolvedTarget };
      }

      let line = parseLine(spPr ? child(spPr, "ln") : null, ctx.themeColors, ctx.colorMap);
      if (!line && styleRef.strokeColor) {
        line = { none: false, color: styleRef.strokeColor, widthPt: 1, widthPx: 1, dash: "solid", headEnd: "none", tailEnd: "none" };
      }

      const txBodyEl = child(el, "txBody");
      const phRole = phRef?.type || layoutPh?.ph?.type || masterPh?.ph?.type || "other";
      const extraLst = layoutPh?.lstLevels || masterPh?.lstLevels || null;
      const txCtx = styleRef.fontColor ? { ...ctx, defaultTextColor: styleRef.fontColor } : ctx;
      const txBody = parseTxBody(txBodyEl, txCtx, phRole, extraLst);

      elements.push({
        kind: "shape",
        path: elemPath,
        id: cNvPr ? attr(cNvPr, "id") : "",
        name: cNvPr ? attr(cNvPr, "name") || "Shape" : "Shape",
        xfrm,
        prst,
        adjustValues,
        fill,
        line,
        txBody,
        ph: phRef,
        editable: !groupTransform,
      });
      continue;
    }

    if (tag === "pic") {
      const nvPicPr = child(el, "nvPicPr");
      const cNvPr = nvPicPr ? child(nvPicPr, "cNvPr") : null;
      const spPr = child(el, "spPr");
      let xfrm = parseXfrm(spPr ? child(spPr, "xfrm") : null);
      if (!xfrm) continue;
      xfrm = mapGroupCoords(xfrm, groupTransform);

      const blipFill = child(el, "blipFill");
      const blip = blipFill ? child(blipFill, "blip") : null;
      const rId = blip ? (attr(blip, "r:embed") || attr(blip, "embed")) : null;
      const rel = rId ? ctx.rels?.get(rId) : null;
      const srcRectEl = blipFill ? child(blipFill, "srcRect") : null;
      const srcRect = srcRectEl
        ? {
            l: (numAttr(srcRectEl, "l", 0) || 0) / 100000,
            t: (numAttr(srcRectEl, "t", 0) || 0) / 100000,
            r: (numAttr(srcRectEl, "r", 0) || 0) / 100000,
            b: (numAttr(srcRectEl, "b", 0) || 0) / 100000,
          }
        : null;
      const prstGeom = spPr ? child(spPr, "prstGeom") : null;
      const prst = (prstGeom && attr(prstGeom, "prst")) || "rect";
      const line = parseLine(spPr ? child(spPr, "ln") : null, ctx.themeColors, ctx.colorMap);

      elements.push({
        kind: "picture",
        path: elemPath,
        id: cNvPr ? attr(cNvPr, "id") : "",
        name: cNvPr ? attr(cNvPr, "name") || "Picture" : "Picture",
        xfrm,
        prst,
        mediaPath: rel?.resolvedTarget || null,
        srcRect,
        line,
        editable: !groupTransform,
      });
      continue;
    }

    if (tag === "cxnSp") {
      const nvCxn = child(el, "nvCxnSpPr");
      const cNvPr = nvCxn ? child(nvCxn, "cNvPr") : null;
      const spPr = child(el, "spPr");
      let xfrm = parseXfrm(spPr ? child(spPr, "xfrm") : null);
      if (!xfrm) continue;
      xfrm = mapGroupCoords(xfrm, groupTransform);

      const prstGeom = spPr ? child(spPr, "prstGeom") : null;
      const prst = (prstGeom && attr(prstGeom, "prst")) || "line";
      const styleRef = parseShapeStyle(el, ctx.themeColors, ctx.colorMap);
      let line = parseLine(spPr ? child(spPr, "ln") : null, ctx.themeColors, ctx.colorMap);
      if (!line) {
        line = {
          none: false,
          color: styleRef.strokeColor || "#333333",
          widthPt: 1,
          widthPx: 1,
          dash: "solid",
          headEnd: "none",
          tailEnd: "none",
        };
      } else if (!line.none && !line.color) {
        line.color = styleRef.strokeColor || "#333333";
      }

      elements.push({
        kind: "connector",
        path: elemPath,
        id: cNvPr ? attr(cNvPr, "id") : "",
        name: cNvPr ? attr(cNvPr, "name") || "Connector" : "Connector",
        xfrm,
        prst,
        line,
        editable: !groupTransform,
      });
      continue;
    }

    if (tag === "graphicFrame") {
      const nvGf = child(el, "nvGraphicFramePr");
      const cNvPr = nvGf ? child(nvGf, "cNvPr") : null;
      let xfrm = parseXfrm(child(el, "xfrm"));
      if (!xfrm) continue;
      xfrm = mapGroupCoords(xfrm, groupTransform);
      const tblEl = findFirst(el, "tbl");
      if (tblEl) {
        elements.push({
          kind: "table",
          path: elemPath,
          id: cNvPr ? attr(cNvPr, "id") : "",
          name: cNvPr ? attr(cNvPr, "name") || "Table" : "Table",
          xfrm,
          table: parseTable(tblEl, ctx),
          editable: !groupTransform,
        });
      }
    }
  }

  return elements;
}

/** Resolve `<p:bg>` on a slide, layout, or master. */
function parseBackground(rootEl, themeColors, colorMap, rels) {
  const cSld = child(rootEl, "cSld");
  const bg = cSld ? child(cSld, "bg") : null;
  if (!bg) return null;
  const bgPr = child(bg, "bgPr");
  if (bgPr) {
    const fill = resolveFill(bgPr, themeColors, colorMap);
    if (fill?.kind === "image" && fill.rId) {
      const rel = rels?.get(fill.rId);
      if (rel) return { ...fill, mediaPath: rel.resolvedTarget };
    }
    if (fill) return fill;
  }
  const bgRef = child(bg, "bgRef");
  if (bgRef) {
    const col = resolveColorFromParent(bgRef, themeColors, colorMap);
    if (col) return { kind: "solid", color: col, css: col };
  }
  return null;
}

/** Extract placeholder templates from a slideMaster or slideLayout. */
function extractPlaceholders(rootEl, themeColors, colorMap, fontScheme) {
  const cSld = child(rootEl, "cSld");
  const spTree = cSld ? child(cSld, "spTree") : null;
  if (!spTree) return [];
  const out = [];
  for (const spEl of children(spTree, "sp")) {
    const ph = parsePlaceholderRef(spEl);
    if (!ph) continue;
    const spPr = child(spEl, "spPr");
    const prstGeom = spPr ? child(spPr, "prstGeom") : null;
    const txBody = child(spEl, "txBody");
    const lstStyle = txBody ? child(txBody, "lstStyle") : null;
    out.push({
      ph,
      xfrm: parseXfrm(spPr ? child(spPr, "xfrm") : null),
      prst: prstGeom ? attr(prstGeom, "prst") : null,
      fill: resolveFill(spPr, themeColors, colorMap),
      lstLevels: parseLevelStyles(lstStyle, themeColors, colorMap, fontScheme),
    });
  }
  return out;
}

/** Resolve an element XML node from `<p:spTree>` using an `elemPath` like `"2"` or `"4.1"`. */
export function resolveElementXmlNode(slideDoc, elemPath) {
  const root = slideDoc.documentElement;
  const cSld = child(root, "cSld");
  let container = cSld ? child(cSld, "spTree") : null;
  if (!container) return null;
  const indices = String(elemPath).split(".").map((n) => Number(n));
  let current = null;
  for (const targetIdx of indices) {
    let seen = 0;
    current = null;
    for (const ch of children(container)) {
      if (!DRAWABLE_TAGS.has(localName(ch))) continue;
      if (seen === targetIdx) {
        current = ch;
        break;
      }
      seen++;
    }
    if (!current) return null;
    container = current;
  }
  return current;
}

/** Compute next unique numeric `cNvPr@id` in a slide XML document. */
function nextShapeId(slideDoc) {
  let maxId = 1;
  for (const node of descendants(slideDoc.documentElement, "cNvPr")) {
    const id = numAttr(node, "id", 0) || 0;
    if (id > maxId) maxId = id;
  }
  return maxId + 1;
}

/** Mutate an `<a:txBody>` in-place to match plain text lines, preserving `<a:pPr>` and first run `<a:rPr>`. */
function applyPlainTextToTxBody(doc, txBodyEl, text) {
  const lines = String(text ?? "").replace(/\r\n/g, "\n").split("\n");
  const existingPs = children(txBodyEl, "p");

  const buildParagraph = (templateP, lineText) => {
    const p = templateP ? templateP.cloneNode(true) : createEl(doc, NS_A, "a:p");
    const pPr = child(p, "pPr");
    const firstR = child(p, "r");
    const templateRPr = firstR ? child(firstR, "rPr") : child(p, "endParaRPr");
    const endParaRPr = child(p, "endParaRPr");

    // Clear all children except pPr and endParaRPr
    for (const ch of children(p)) {
      const t = localName(ch);
      if (t !== "pPr" && t !== "endParaRPr") {
        p.removeChild(ch);
      }
    }

    if (lineText.length > 0) {
      const r = createEl(doc, NS_A, "a:r");
      if (templateRPr) {
        const clonedRPr = templateRPr.cloneNode(true);
        // Ensure tag name is a:rPr if cloned from endParaRPr
        if (localName(clonedRPr) === "endParaRPr") {
          const freshRPr = createEl(doc, NS_A, "a:rPr");
          if (clonedRPr.attributes) {
            for (let i = 0; i < clonedRPr.attributes.length; i++) {
              const a = clonedRPr.attributes[i];
              freshRPr.setAttribute(a.name, a.value);
            }
          }
          for (const sub of children(clonedRPr)) {
            freshRPr.appendChild(sub.cloneNode(true));
          }
          r.appendChild(freshRPr);
        } else {
          r.appendChild(clonedRPr);
        }
      } else {
        const rPr = createEl(doc, NS_A, "a:rPr");
        rPr.setAttribute("lang", "ko-KR");
        rPr.setAttribute("dirty", "0");
        r.appendChild(rPr);
      }
      const t = createEl(doc, NS_A, "a:t");
      t.textContent = lineText;
      r.appendChild(t);
      if (endParaRPr) {
        p.insertBefore(r, endParaRPr);
      } else {
        p.appendChild(r);
      }
    }

    // Keep pPr as first child
    if (pPr && p.firstChild !== pPr) {
      p.insertBefore(pPr, p.firstChild);
    }
    return p;
  };

  // Remove old paragraphs
  const lastTemplate = existingPs[existingPs.length - 1] || null;
  for (const oldP of existingPs) {
    txBodyEl.removeChild(oldP);
  }

  for (let i = 0; i < lines.length; i++) {
    const templateP = existingPs[i] || lastTemplate;
    txBodyEl.appendChild(buildParagraph(templateP, lines[i]));
  }
}

export class PptxDeck {
  /**
   * @param {JSZip} zip
   * @param {{ parseXml: (s: string) => Document, serializeXml: (d: Document) => string }} xmlCodec
   */
  constructor(zip, xmlCodec) {
    this.zip = zip;
    this.parseXml = xmlCodec.parseXml;
    this.serializeXml = xmlCodec.serializeXml;
    /** @type {Map<string, Document>} */
    this.xmlDocs = new Map();
    /** @type {Set<string>} */
    this.dirtyParts = new Set();
    /** @type {Set<string>} */
    this.removedParts = new Set();
    /** @type {Map<string, string>} */
    this.mediaBlobUrls = new Map();

    this.slideWidthEmu = DEFAULT_SLIDE_CX;
    this.slideHeightEmu = DEFAULT_SLIDE_CY;
    /** @type {Array<{ slideId: string, rId: string, path: string, hidden: boolean }>} */
    this.slideEntries = [];

    this._themeCache = new Map();
    this._masterCache = new Map();
    this._layoutCache = new Map();
  }

  static async load(bytes, options = {}) {
    const zip = await JSZip.loadAsync(bytes);
    const xmlCodec = {
      parseXml: options.parseXml || defaultParseXml,
      serializeXml: options.serializeXml || defaultSerializeXml,
    };
    const deck = new PptxDeck(zip, xmlCodec);
    await deck._loadInitialParts();
    return deck;
  }

  async _readXmlPart(path) {
    if (this.removedParts.has(path)) return null;
    if (this.xmlDocs.has(path)) return this.xmlDocs.get(path);
    const file = this.zip.file(path);
    if (!file) return null;
    const text = await file.async("string");
    const doc = this.parseXml(text);
    this.xmlDocs.set(path, doc);
    return doc;
  }

  async _loadInitialParts() {
    // Preload all XML & .rels parts in ppt/ and [Content_Types].xml for synchronous editing & snapshotting
    const xmlPaths = [];
    this.zip.forEach((relPath, entry) => {
      if (entry.dir) return;
      if (relPath.endsWith(".xml") || relPath.endsWith(".rels")) {
        xmlPaths.push(relPath);
      }
    });
    await Promise.all(xmlPaths.map((p) => this._readXmlPart(p).catch(() => null)));
    this._refreshPresentationIndex();
  }

  _refreshPresentationIndex() {
    this._themeCache.clear();
    this._masterCache.clear();
    this._layoutCache.clear();

    const presDoc = this.xmlDocs.get("ppt/presentation.xml");
    if (!presDoc) throw new Error("Missing ppt/presentation.xml — not a valid PPTX file.");
    const presRoot = presDoc.documentElement;
    const sldSz = child(presRoot, "sldSz");
    if (sldSz) {
      this.slideWidthEmu = numAttr(sldSz, "cx", DEFAULT_SLIDE_CX) || DEFAULT_SLIDE_CX;
      this.slideHeightEmu = numAttr(sldSz, "cy", DEFAULT_SLIDE_CY) || DEFAULT_SLIDE_CY;
    }

    const presRels = parseRelsDoc(this.xmlDocs.get("ppt/_rels/presentation.xml.rels"), "ppt/presentation.xml");
    const sldIdLst = child(presRoot, "sldIdLst");
    const entries = [];
    if (sldIdLst) {
      for (const sldIdEl of children(sldIdLst, "sldId")) {
        const slideId = attr(sldIdEl, "id") || "";
        const rId = attr(sldIdEl, "r:id") || attr(sldIdEl, "id") || "";
        const relId = attr(sldIdEl, "r:id") || (() => {
          // Find attribute ending with :id or named r:id
          if (!sldIdEl.attributes) return "";
          for (let i = 0; i < sldIdEl.attributes.length; i++) {
            const a = sldIdEl.attributes[i];
            if (a.name === "r:id" || (a.localName === "id" && a.name !== "id")) return a.value;
          }
          return "";
        })();
        const rel = presRels.get(relId || rId);
        if (!rel) continue;
        const slideDoc = this.xmlDocs.get(rel.resolvedTarget);
        const hidden = slideDoc ? boolAttr(slideDoc.documentElement, "show", true) === false : false;
        entries.push({
          slideId,
          rId: relId || rId,
          path: rel.resolvedTarget,
          hidden,
        });
      }
    }
    this.slideEntries = entries;
  }

  get slideCount() {
    return this.slideEntries.length;
  }

  get slideWidthPx() {
    return emuToPx(this.slideWidthEmu);
  }

  get slideHeightPx() {
    return emuToPx(this.slideHeightEmu);
  }

  _getTheme(themePath) {
    if (!themePath) return { colorScheme: DEFAULT_THEME_COLORS, fontScheme: {} };
    if (this._themeCache.has(themePath)) return this._themeCache.get(themePath);
    const doc = this.xmlDocs.get(themePath);
    const colorScheme = { ...DEFAULT_THEME_COLORS };
    const fontScheme = {};
    if (doc) {
      const clrSchemeEl = findFirst(doc.documentElement, "clrScheme");
      if (clrSchemeEl) {
        for (const slot of children(clrSchemeEl)) {
          const slotName = localName(slot);
          const srgb = child(slot, "srgbClr");
          const sys = child(slot, "sysClr");
          if (srgb && attr(srgb, "val")) colorScheme[slotName] = attr(srgb, "val");
          else if (sys && attr(sys, "lastClr")) colorScheme[slotName] = attr(sys, "lastClr");
        }
      }
      const fontSchemeEl = findFirst(doc.documentElement, "fontScheme");
      if (fontSchemeEl) {
        const major = child(fontSchemeEl, "majorFont");
        const minor = child(fontSchemeEl, "minorFont");
        if (major) {
          fontScheme.majorLatin = attr(child(major, "latin"), "typeface") || null;
          fontScheme.majorEa = attr(child(major, "ea"), "typeface") || null;
        }
        if (minor) {
          fontScheme.minorLatin = attr(child(minor, "latin"), "typeface") || null;
          fontScheme.minorEa = attr(child(minor, "ea"), "typeface") || null;
        }
      }
    }
    const res = { colorScheme, fontScheme };
    this._themeCache.set(themePath, res);
    return res;
  }

  _getMaster(masterPath) {
    if (!masterPath) return null;
    if (this._masterCache.has(masterPath)) return this._masterCache.get(masterPath);
    const doc = this.xmlDocs.get(masterPath);
    if (!doc) return null;
    const rels = parseRelsDoc(this.xmlDocs.get(relsPathFor(masterPath)), masterPath);
    let themePath = null;
    for (const rel of rels.values()) {
      if (rel.type === REL_TYPE_THEME || rel.type.endsWith("/theme")) {
        themePath = rel.resolvedTarget;
        break;
      }
    }
    const theme = this._getTheme(themePath);
    const root = doc.documentElement;
    const colorMap = parseColorMap(child(root, "clrMap"), DEFAULT_COLOR_MAP);
    const txStylesEl = child(root, "txStyles");
    const txStyles = {
      title: parseLevelStyles(txStylesEl ? child(txStylesEl, "titleStyle") : null, theme.colorScheme, colorMap, theme.fontScheme),
      body: parseLevelStyles(txStylesEl ? child(txStylesEl, "bodyStyle") : null, theme.colorScheme, colorMap, theme.fontScheme),
      other: parseLevelStyles(txStylesEl ? child(txStylesEl, "otherStyle") : null, theme.colorScheme, colorMap, theme.fontScheme),
    };
    const placeholders = extractPlaceholders(root, theme.colorScheme, colorMap, theme.fontScheme);
    const background = parseBackground(root, theme.colorScheme, colorMap, rels);
    const cSld = child(root, "cSld");
    const spTree = cSld ? child(cSld, "spTree") : null;
    const staticElements = parseContainerElements(
      spTree,
      { themeColors: theme.colorScheme, colorMap, fontScheme: theme.fontScheme, rels, masterTxStyles: txStyles },
      "m",
      null,
      true,
    );
    const master = { path: masterPath, theme, colorMap, txStyles, placeholders, background, staticElements, rels };
    this._masterCache.set(masterPath, master);
    return master;
  }

  _getLayout(layoutPath) {
    if (!layoutPath) return null;
    if (this._layoutCache.has(layoutPath)) return this._layoutCache.get(layoutPath);
    const doc = this.xmlDocs.get(layoutPath);
    if (!doc) return null;
    const rels = parseRelsDoc(this.xmlDocs.get(relsPathFor(layoutPath)), layoutPath);
    let masterPath = null;
    for (const rel of rels.values()) {
      if (rel.type === REL_TYPE_MASTER || rel.type.endsWith("/slideMaster")) {
        masterPath = rel.resolvedTarget;
        break;
      }
    }
    const master = this._getMaster(masterPath);
    const themeColors = master?.theme.colorScheme || DEFAULT_THEME_COLORS;
    const fontScheme = master?.theme.fontScheme || {};
    const root = doc.documentElement;
    const colorMap = parseColorMap(child(root, "clrMapOvr"), master?.colorMap || DEFAULT_COLOR_MAP);
    const placeholders = extractPlaceholders(root, themeColors, colorMap, fontScheme);
    const background = parseBackground(root, themeColors, colorMap, rels);
    const showMasterSp = boolAttr(root, "showMasterSp", true) !== false;
    const cSld = child(root, "cSld");
    const spTree = cSld ? child(cSld, "spTree") : null;
    const staticElements = parseContainerElements(
      spTree,
      {
        themeColors,
        colorMap,
        fontScheme,
        rels,
        masterTxStyles: master?.txStyles,
        masterPlaceholders: master?.placeholders,
      },
      "l",
      null,
      true,
    );
    const layout = { path: layoutPath, master, colorMap, placeholders, background, showMasterSp, staticElements, rels };
    this._layoutCache.set(layoutPath, layout);
    return layout;
  }

  /** Parse one slide into renderable & editable view data. */
  getSlideData(slideIndex) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return null;
    const doc = this.xmlDocs.get(entry.path);
    if (!doc) return null;
    const root = doc.documentElement;
    const rels = parseRelsDoc(this.xmlDocs.get(relsPathFor(entry.path)), entry.path);

    let layoutPath = null;
    let notesPath = null;
    for (const rel of rels.values()) {
      if (rel.type === REL_TYPE_LAYOUT || rel.type.endsWith("/slideLayout")) layoutPath = rel.resolvedTarget;
      if (rel.type === REL_TYPE_NOTES || rel.type.endsWith("/notesSlide")) notesPath = rel.resolvedTarget;
    }

    const layout = this._getLayout(layoutPath);
    const master = layout?.master || null;
    const themeColors = master?.theme.colorScheme || DEFAULT_THEME_COLORS;
    const fontScheme = master?.theme.fontScheme || {};
    const colorMap = parseColorMap(child(root, "clrMapOvr"), layout?.colorMap || master?.colorMap || DEFAULT_COLOR_MAP);

    const slideBg = parseBackground(root, themeColors, colorMap, rels);
    const background = slideBg || layout?.background || master?.background || { kind: "solid", color: "#FFFFFF", css: "#FFFFFF" };
    const showMasterSp = boolAttr(root, "showMasterSp", true) !== false;

    const backgroundElements = [];
    if (showMasterSp && layout?.showMasterSp !== false && master?.staticElements) {
      backgroundElements.push(...master.staticElements);
    }
    if (showMasterSp && layout?.staticElements) {
      backgroundElements.push(...layout.staticElements);
    }

    const cSld = child(root, "cSld");
    const spTree = cSld ? child(cSld, "spTree") : null;
    const defaultTextColor = `#${themeColors[colorMap.tx1 || "dk1"] || "000000"}`;

    const elements = parseContainerElements(spTree, {
      themeColors,
      colorMap,
      fontScheme,
      rels,
      masterTxStyles: master?.txStyles,
      masterPlaceholders: master?.placeholders,
      layoutPlaceholders: layout?.placeholders,
      defaultTextColor,
    });

    const notesText = this._readNotesText(notesPath);

    return {
      index: slideIndex,
      path: entry.path,
      slideId: entry.slideId,
      hidden: boolAttr(root, "show", true) === false,
      widthEmu: this.slideWidthEmu,
      heightEmu: this.slideHeightEmu,
      widthPx: this.slideWidthPx,
      heightPx: this.slideHeightPx,
      background,
      backgroundElements,
      elements,
      notesPath,
      notesText,
    };
  }

  _readNotesText(notesPath) {
    if (!notesPath) return "";
    const doc = this.xmlDocs.get(notesPath);
    if (!doc) return "";
    const cSld = child(doc.documentElement, "cSld");
    const spTree = cSld ? child(cSld, "spTree") : null;
    if (!spTree) return "";
    const bodySp = this._findNotesBodyShape(spTree);
    if (!bodySp) return "";
    const txBody = child(bodySp, "txBody");
    if (!txBody) return "";
    return children(txBody, "p")
      .map((p) =>
        children(p)
          .map((ch) => {
            const t = localName(ch);
            if (t === "r" || t === "fld") return child(ch, "t")?.textContent || "";
            if (t === "br") return "\n";
            return "";
          })
          .join(""),
      )
      .join("\n");
  }

  _findNotesBodyShape(spTree) {
    const shapes = children(spTree, "sp");
    for (const sp of shapes) {
      const ph = parsePlaceholderRef(sp);
      if (ph && ph.type === "body") return sp;
    }
    return shapes.find((sp) => {
      const ph = parsePlaceholderRef(sp);
      return !ph || (ph.type !== "sldImg" && ph.type !== "sldNum");
    }) || null;
  }

  /** Lazily create and cache an Object URL for an embedded media file inside the ZIP. */
  async getMediaUrl(zipPath) {
    if (!zipPath) return null;
    if (this.mediaBlobUrls.has(zipPath)) return this.mediaBlobUrls.get(zipPath);
    const file = this.zip.file(zipPath);
    if (!file) return null;
    const mime = mediaMimeType(zipPath);
    if (typeof URL !== "undefined" && typeof URL.createObjectURL === "function" && typeof Blob === "function") {
      const u8 = await file.async("uint8array");
      const url = URL.createObjectURL(new Blob([u8], { type: mime }));
      this.mediaBlobUrls.set(zipPath, url);
      return url;
    }
    const b64 = await file.async("base64");
    const dataUrl = `data:${mime};base64,${b64}`;
    this.mediaBlobUrls.set(zipPath, dataUrl);
    return dataUrl;
  }

  dispose() {
    if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
      for (const url of this.mediaBlobUrls.values()) {
        if (url.startsWith("blob:")) URL.revokeObjectURL(url);
      }
    }
    this.mediaBlobUrls.clear();
  }

  /* =========================================================================
   * Lightweight XML Snapshots for instant Undo / Redo (never clones media!)
   * ========================================================================= */

  captureXmlSnapshot() {
    const docs = new Map();
    for (const [path, doc] of this.xmlDocs.entries()) {
      docs.set(path, this.serializeXml(doc));
    }
    return {
      docs,
      dirtyParts: new Set(this.dirtyParts),
      removedParts: new Set(this.removedParts),
    };
  }

  restoreXmlSnapshot(snapshot) {
    this.xmlDocs.clear();
    for (const [path, xml] of snapshot.docs.entries()) {
      this.xmlDocs.set(path, this.parseXml(xml));
    }
    this.dirtyParts = new Set(snapshot.dirtyParts);
    this.removedParts = new Set(snapshot.removedParts);
    // Mark all restored XML parts dirty so exportBytes reflects rollback accurately
    for (const path of this.xmlDocs.keys()) {
      this.dirtyParts.add(path);
    }
    this._refreshPresentationIndex();
  }

  /* =========================================================================
   * Lossless XML Mutations
   * ========================================================================= */

  _markDirty(path) {
    this.removedParts.delete(path);
    this.dirtyParts.add(path);
  }

  updateShapeText(slideIndex, elemPath, newText) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el || localName(el) !== "sp") return false;

    let txBody = child(el, "txBody");
    if (!txBody) {
      txBody = createEl(doc, NS_P, "p:txBody");
      txBody.appendChild(createEl(doc, NS_A, "a:bodyPr"));
      txBody.appendChild(createEl(doc, NS_A, "a:lstStyle"));
      el.appendChild(txBody);
    }
    applyPlainTextToTxBody(doc, txBody, newText);
    this._markDirty(entry.path);
    return true;
  }

  updateTableCellText(slideIndex, elemPath, rowIndex, colIndex, newText) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el || localName(el) !== "graphicFrame") return false;
    const tbl = findFirst(el, "tbl");
    if (!tbl) return false;
    const rows = children(tbl, "tr");
    const tr = rows[rowIndex];
    if (!tr) return false;
    const cells = children(tr, "tc");
    const tc = cells[colIndex];
    if (!tc) return false;

    let txBody = child(tc, "txBody");
    if (!txBody) {
      txBody = createEl(doc, NS_A, "a:txBody");
      txBody.appendChild(createEl(doc, NS_A, "a:bodyPr"));
      txBody.appendChild(createEl(doc, NS_A, "a:lstStyle"));
      tc.insertBefore(txBody, tc.firstChild);
    }
    applyPlainTextToTxBody(doc, txBody, newText);
    this._markDirty(entry.path);
    return true;
  }

  updateElementTransform(slideIndex, elemPath, { x, y, cx, cy }) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el) return false;
    const tag = localName(el);

    let xfrmParent = null;
    let xfrmTag = "a:xfrm";
    let xfrmNs = NS_A;
    if (tag === "graphicFrame") {
      xfrmParent = el;
      xfrmTag = "p:xfrm";
      xfrmNs = NS_P;
    } else if (tag === "grpSp") {
      xfrmParent = child(el, "grpSpPr");
    } else {
      xfrmParent = child(el, "spPr");
    }
    if (!xfrmParent) return false;

    let xfrm = child(xfrmParent, "xfrm");
    if (!xfrm) {
      xfrm = createEl(doc, xfrmNs, xfrmTag);
      xfrmParent.insertBefore(xfrm, xfrmParent.firstChild);
    }
    let off = child(xfrm, "off");
    if (!off) {
      off = createEl(doc, NS_A, "a:off");
      xfrm.insertBefore(off, xfrm.firstChild);
    }
    let ext = child(xfrm, "ext");
    if (!ext) {
      ext = createEl(doc, NS_A, "a:ext");
      if (off.nextSibling) xfrm.insertBefore(ext, off.nextSibling);
      else xfrm.appendChild(ext);
    }

    if (Number.isFinite(x)) off.setAttribute("x", String(Math.round(x)));
    if (Number.isFinite(y)) off.setAttribute("y", String(Math.round(y)));
    if (Number.isFinite(cx)) ext.setAttribute("cx", String(Math.max(9525, Math.round(cx))));
    if (Number.isFinite(cy)) ext.setAttribute("cy", String(Math.max(9525, Math.round(cy))));

    this._markDirty(entry.path);
    return true;
  }

  updateElementStyle(slideIndex, elemPath, patch) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el) return false;
    const tag = localName(el);

    // Rotation on xfrm
    if (Number.isFinite(patch.rotation)) {
      const xfrmParent = tag === "graphicFrame" ? el : tag === "grpSp" ? child(el, "grpSpPr") : child(el, "spPr");
      const xfrm = xfrmParent ? child(xfrmParent, "xfrm") : null;
      if (xfrm) {
        const deg = ((patch.rotation % 360) + 360) % 360;
        if (deg === 0) xfrm.removeAttribute("rot");
        else xfrm.setAttribute("rot", String(Math.round(deg * 60000)));
      }
    }

    // Shape fill, opacity & stroke
    if (tag === "sp" || tag === "cxnSp" || tag === "pic") {
      const spPr = child(el, "spPr");
      if (spPr) {
        if (patch.noFill || patch.fillColor) {
          removeChildren(spPr, ["noFill", "solidFill", "gradFill", "blipFill", "pattFill"]);
          const ln = child(spPr, "ln");
          const effectLst = child(spPr, "effectLst");
          const insertBefore = ln || effectLst || null;
          if (patch.noFill) {
            spPr.insertBefore(createEl(doc, NS_A, "a:noFill"), insertBefore);
          } else {
            const hex = cssToOoxmlHex(patch.fillColor);
            if (hex) {
              const sf = createEl(doc, NS_A, "a:solidFill");
              const clr = createEl(doc, NS_A, "a:srgbClr");
              clr.setAttribute("val", hex);
              if (Number.isFinite(patch.fillOpacity) && patch.fillOpacity < 1) {
                const alpha = createEl(doc, NS_A, "a:alpha");
                alpha.setAttribute("val", String(Math.round(Math.max(0.05, Math.min(1, patch.fillOpacity)) * 100000)));
                clr.appendChild(alpha);
              }
              sf.appendChild(clr);
              spPr.insertBefore(sf, insertBefore);
            }
          }
        } else if (Number.isFinite(patch.fillOpacity)) {
          const sf = child(spPr, "solidFill");
          const clr = sf ? children(sf)[0] : null;
          if (clr) {
            removeChildren(clr, ["alpha"]);
            if (patch.fillOpacity < 0.999) {
              const alpha = createEl(doc, NS_A, "a:alpha");
              alpha.setAttribute("val", String(Math.round(Math.max(0.05, Math.min(1, patch.fillOpacity)) * 100000)));
              clr.appendChild(alpha);
            }
          }
        }

        if (
          patch.noStroke ||
          patch.strokeColor ||
          Number.isFinite(patch.strokeWidthPt) ||
          patch.strokeDash ||
          patch.headEnd ||
          patch.tailEnd
        ) {
          let ln = child(spPr, "ln");
          if (!ln) {
            ln = createEl(doc, NS_A, "a:ln");
            const effectLst = child(spPr, "effectLst");
            spPr.insertBefore(ln, effectLst || null);
          }
          if (patch.noStroke) {
            removeChildren(ln, ["noFill", "solidFill", "gradFill"]);
            ln.insertBefore(createEl(doc, NS_A, "a:noFill"), ln.firstChild);
          } else {
            if (Number.isFinite(patch.strokeWidthPt)) {
              ln.setAttribute("w", String(Math.round(Math.max(0.25, patch.strokeWidthPt) * EMU_PER_PT)));
            }
            if (patch.strokeColor) {
              const hex = cssToOoxmlHex(patch.strokeColor);
              if (hex) {
                removeChildren(ln, ["noFill", "solidFill", "gradFill"]);
                const sf = createEl(doc, NS_A, "a:solidFill");
                const clr = createEl(doc, NS_A, "a:srgbClr");
                clr.setAttribute("val", hex);
                sf.appendChild(clr);
                ln.insertBefore(sf, ln.firstChild);
              }
            }
            if (patch.strokeDash) {
              removeChildren(ln, ["prstDash"]);
              const dashEl = createEl(doc, NS_A, "a:prstDash");
              dashEl.setAttribute("val", patch.strokeDash);
              const ref = child(ln, "headEnd") || child(ln, "tailEnd") || null;
              ln.insertBefore(dashEl, ref);
            }
            if (patch.headEnd) {
              removeChildren(ln, ["headEnd"]);
              if (patch.headEnd !== "none") {
                const he = createEl(doc, NS_A, "a:headEnd");
                he.setAttribute("type", patch.headEnd);
                ln.insertBefore(he, child(ln, "tailEnd") || null);
              }
            }
            if (patch.tailEnd) {
              removeChildren(ln, ["tailEnd"]);
              if (patch.tailEnd !== "none") {
                const te = createEl(doc, NS_A, "a:tailEnd");
                te.setAttribute("type", patch.tailEnd);
                ln.appendChild(te);
              }
            }
          }
        }
      }
    }

    // Text formatting on <p:txBody>
    const hasTextPatch =
      Number.isFinite(patch.fontSizePt) ||
      Number.isFinite(patch.lineHeight) ||
      typeof patch.bold === "boolean" ||
      typeof patch.italic === "boolean" ||
      typeof patch.underline === "boolean" ||
      typeof patch.strike === "boolean" ||
      typeof patch.bullet === "boolean" ||
      Boolean(patch.textColor) ||
      Boolean(patch.fontFamily) ||
      Boolean(patch.align) ||
      Boolean(patch.valign);

    if (hasTextPatch && tag === "sp") {
      const txBody = child(el, "txBody");
      if (txBody) {
        this._applyTxBodyStylePatch(doc, txBody, patch, true);
      }
    }

    this._markDirty(entry.path);
    return true;
  }

  _applyTxBodyStylePatch(doc, txBody, patch, applyBodyAnchor = true) {
    if (applyBodyAnchor && patch.valign) {
      let bodyPr = child(txBody, "bodyPr");
      if (!bodyPr) {
        bodyPr = createEl(doc, NS_A, "a:bodyPr");
        txBody.insertBefore(bodyPr, txBody.firstChild);
      }
      bodyPr.setAttribute("anchor", patch.valign);
    }
    for (const p of children(txBody, "p")) {
      if (patch.align || typeof patch.bullet === "boolean" || Number.isFinite(patch.lineHeight)) {
        let pPr = child(p, "pPr");
        if (!pPr) {
          pPr = createEl(doc, NS_A, "a:pPr");
          p.insertBefore(pPr, p.firstChild);
        }
        if (patch.align) pPr.setAttribute("algn", patch.align);
        if (Number.isFinite(patch.lineHeight)) {
          removeChildren(pPr, ["lnSpc"]);
          const lnSpc = createEl(doc, NS_A, "a:lnSpc");
          const spcPct = createEl(doc, NS_A, "a:spcPct");
          spcPct.setAttribute("val", String(Math.round(Math.max(0.5, Math.min(4, patch.lineHeight)) * 100000)));
          lnSpc.appendChild(spcPct);
          pPr.insertBefore(lnSpc, pPr.firstChild);
        }
        if (typeof patch.bullet === "boolean") {
          removeChildren(pPr, ["buNone", "buChar", "buAutoNum"]);
          if (patch.bullet) {
            const bu = createEl(doc, NS_A, "a:buChar");
            bu.setAttribute("char", "•");
            pPr.appendChild(bu);
          } else {
            pPr.appendChild(createEl(doc, NS_A, "a:buNone"));
          }
        }
      }
      const rPrTargets = [];
      for (const r of children(p, "r")) {
        let rPr = child(r, "rPr");
        if (!rPr) {
          rPr = createEl(doc, NS_A, "a:rPr");
          r.insertBefore(rPr, r.firstChild);
        }
        rPrTargets.push(rPr);
      }
      const endParaRPr = child(p, "endParaRPr");
      if (endParaRPr) rPrTargets.push(endParaRPr);

      for (const rPr of rPrTargets) {
        if (Number.isFinite(patch.fontSizePt)) {
          rPr.setAttribute("sz", String(Math.round(Math.max(6, patch.fontSizePt) * 100)));
        }
        if (typeof patch.bold === "boolean") {
          rPr.setAttribute("b", patch.bold ? "1" : "0");
        }
        if (typeof patch.italic === "boolean") {
          rPr.setAttribute("i", patch.italic ? "1" : "0");
        }
        if (typeof patch.underline === "boolean") {
          rPr.setAttribute("u", patch.underline ? "sng" : "none");
        }
        if (typeof patch.strike === "boolean") {
          rPr.setAttribute("strike", patch.strike ? "sngStrike" : "noStrike");
        }
        if (patch.textColor) {
          const hex = cssToOoxmlHex(patch.textColor);
          if (hex) {
            removeChildren(rPr, ["noFill", "solidFill", "gradFill"]);
            const sf = createEl(doc, NS_A, "a:solidFill");
            const clr = createEl(doc, NS_A, "a:srgbClr");
            clr.setAttribute("val", hex);
            sf.appendChild(clr);
            rPr.insertBefore(sf, rPr.firstChild);
          }
        }
        if (patch.fontFamily) {
          removeChildren(rPr, ["latin", "ea"]);
          const latin = createEl(doc, NS_A, "a:latin");
          latin.setAttribute("typeface", patch.fontFamily);
          const ea = createEl(doc, NS_A, "a:ea");
          ea.setAttribute("typeface", patch.fontFamily);
          rPr.appendChild(latin);
          rPr.appendChild(ea);
        }
      }
    }
  }

  addShape(slideIndex, { kind = "textbox", x, y, cx, cy, text = "" } = {}) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return null;
    const doc = this.xmlDocs.get(entry.path);
    const spTree = child(child(doc?.documentElement, "cSld"), "spTree");
    if (!spTree) return null;

    const id = nextShapeId(doc);
    const isTextBox = kind === "textbox";
    const allowedPrsts = new Set([
      "rect", "roundRect", "ellipse", "triangle", "diamond",
      "rightArrow", "leftArrow", "upArrow", "downArrow", "chevron", "hexagon",
    ]);
    const prst = isTextBox ? "rect" : (allowedPrsts.has(kind) ? kind : "rect");
    const boxX = Math.round(x ?? this.slideWidthEmu * 0.25);
    const boxY = Math.round(y ?? this.slideHeightEmu * 0.3);
    const boxCx = Math.round(cx ?? this.slideWidthEmu * (isTextBox ? 0.45 : 0.24));
    const boxCy = Math.round(cy ?? this.slideHeightEmu * (isTextBox ? 0.14 : 0.2));

    const sp = createEl(doc, NS_P, "p:sp");

    const nvSpPr = createEl(doc, NS_P, "p:nvSpPr");
    const cNvPr = createEl(doc, NS_P, "p:cNvPr");
    cNvPr.setAttribute("id", String(id));
    cNvPr.setAttribute("name", isTextBox ? `TextBox ${id}` : `${prst} ${id}`);
    const cNvSpPr = createEl(doc, NS_P, "p:cNvSpPr");
    if (isTextBox) cNvSpPr.setAttribute("txBox", "1");
    const nvPr = createEl(doc, NS_P, "p:nvPr");
    nvSpPr.appendChild(cNvPr);
    nvSpPr.appendChild(cNvSpPr);
    nvSpPr.appendChild(nvPr);
    sp.appendChild(nvSpPr);

    const spPr = createEl(doc, NS_P, "p:spPr");
    const xfrm = createEl(doc, NS_A, "a:xfrm");
    const off = createEl(doc, NS_A, "a:off");
    off.setAttribute("x", String(boxX));
    off.setAttribute("y", String(boxY));
    const ext = createEl(doc, NS_A, "a:ext");
    ext.setAttribute("cx", String(boxCx));
    ext.setAttribute("cy", String(boxCy));
    xfrm.appendChild(off);
    xfrm.appendChild(ext);
    spPr.appendChild(xfrm);

    const prstGeom = createEl(doc, NS_A, "a:prstGeom");
    prstGeom.setAttribute("prst", prst);
    prstGeom.appendChild(createEl(doc, NS_A, "a:avLst"));
    spPr.appendChild(prstGeom);

    if (isTextBox) {
      spPr.appendChild(createEl(doc, NS_A, "a:noFill"));
      const ln = createEl(doc, NS_A, "a:ln");
      ln.appendChild(createEl(doc, NS_A, "a:noFill"));
      spPr.appendChild(ln);
    } else {
      const sf = createEl(doc, NS_A, "a:solidFill");
      const clr = createEl(doc, NS_A, "a:srgbClr");
      clr.setAttribute("val", "E8F0FE");
      sf.appendChild(clr);
      spPr.appendChild(sf);
      const ln = createEl(doc, NS_A, "a:ln");
      ln.setAttribute("w", String(Math.round(1.5 * EMU_PER_PT)));
      const lnSf = createEl(doc, NS_A, "a:solidFill");
      const lnClr = createEl(doc, NS_A, "a:srgbClr");
      lnClr.setAttribute("val", "1A73E8");
      lnSf.appendChild(lnClr);
      ln.appendChild(lnSf);
      spPr.appendChild(ln);
    }
    sp.appendChild(spPr);

    const txBody = createEl(doc, NS_P, "p:txBody");
    const bodyPr = createEl(doc, NS_A, "a:bodyPr");
    bodyPr.setAttribute("wrap", "square");
    bodyPr.setAttribute("anchor", isTextBox ? "t" : "ctr");
    txBody.appendChild(bodyPr);
    txBody.appendChild(createEl(doc, NS_A, "a:lstStyle"));

    const p = createEl(doc, NS_A, "a:p");
    const pPr = createEl(doc, NS_A, "a:pPr");
    pPr.setAttribute("algn", isTextBox ? "l" : "ctr");
    p.appendChild(pPr);
    const r = createEl(doc, NS_A, "a:r");
    const rPr = createEl(doc, NS_A, "a:rPr");
    rPr.setAttribute("lang", "ko-KR");
    rPr.setAttribute("sz", isTextBox ? "2000" : "1600");
    const rSf = createEl(doc, NS_A, "a:solidFill");
    const rClr = createEl(doc, NS_A, "a:srgbClr");
    rClr.setAttribute("val", "1C1C1E");
    rSf.appendChild(rClr);
    rPr.appendChild(rSf);
    r.appendChild(rPr);
    const t = createEl(doc, NS_A, "a:t");
    t.textContent = text || (isTextBox ? "새 텍스트" : "");
    r.appendChild(t);
    p.appendChild(r);
    txBody.appendChild(p);
    sp.appendChild(txBody);

    spTree.appendChild(sp);
    this._markDirty(entry.path);

    const drawCount = children(spTree).filter((c) => DRAWABLE_TAGS.has(localName(c))).length;
    return String(drawCount - 1);
  }

  addConnector(slideIndex, { headEnd = "none", tailEnd = "triangle", strokeColor = "#1A73E8", strokeWidthPt = 2, x, y, cx, cy } = {}) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return null;
    const doc = this.xmlDocs.get(entry.path);
    const spTree = child(child(doc?.documentElement, "cSld"), "spTree");
    if (!spTree) return null;

    const id = nextShapeId(doc);
    const boxX = Math.round(x ?? this.slideWidthEmu * 0.25);
    const boxY = Math.round(y ?? this.slideHeightEmu * 0.5);
    const boxCx = Math.round(cx ?? this.slideWidthEmu * 0.35);
    const boxCy = Math.round(cy ?? 0);

    const cxn = createEl(doc, NS_P, "p:cxnSp");
    const nv = createEl(doc, NS_P, "p:nvCxnSpPr");
    const cNvPr = createEl(doc, NS_P, "p:cNvPr");
    cNvPr.setAttribute("id", String(id));
    cNvPr.setAttribute("name", `Connector ${id}`);
    nv.appendChild(cNvPr);
    nv.appendChild(createEl(doc, NS_P, "p:cNvCxnSpPr"));
    nv.appendChild(createEl(doc, NS_P, "p:nvPr"));
    cxn.appendChild(nv);

    const spPr = createEl(doc, NS_P, "p:spPr");
    const xfrm = createEl(doc, NS_A, "a:xfrm");
    const off = createEl(doc, NS_A, "a:off");
    off.setAttribute("x", String(boxX));
    off.setAttribute("y", String(boxY));
    const ext = createEl(doc, NS_A, "a:ext");
    ext.setAttribute("cx", String(boxCx));
    ext.setAttribute("cy", String(boxCy));
    xfrm.appendChild(off);
    xfrm.appendChild(ext);
    spPr.appendChild(xfrm);

    const geom = createEl(doc, NS_A, "a:prstGeom");
    geom.setAttribute("prst", "line");
    geom.appendChild(createEl(doc, NS_A, "a:avLst"));
    spPr.appendChild(geom);

    const ln = createEl(doc, NS_A, "a:ln");
    ln.setAttribute("w", String(Math.round(strokeWidthPt * EMU_PER_PT)));
    const sf = createEl(doc, NS_A, "a:solidFill");
    const clr = createEl(doc, NS_A, "a:srgbClr");
    clr.setAttribute("val", cssToOoxmlHex(strokeColor) || "1A73E8");
    sf.appendChild(clr);
    ln.appendChild(sf);
    if (headEnd && headEnd !== "none") {
      const he = createEl(doc, NS_A, "a:headEnd");
      he.setAttribute("type", headEnd);
      ln.appendChild(he);
    }
    if (tailEnd && tailEnd !== "none") {
      const te = createEl(doc, NS_A, "a:tailEnd");
      te.setAttribute("type", tailEnd);
      ln.appendChild(te);
    }
    spPr.appendChild(ln);
    cxn.appendChild(spPr);

    spTree.appendChild(cxn);
    this._markDirty(entry.path);
    const drawCount = children(spTree).filter((c) => DRAWABLE_TAGS.has(localName(c))).length;
    return String(drawCount - 1);
  }

  addTable(slideIndex, { rows = 3, cols = 3, x, y, cx, cy } = {}) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return null;
    const doc = this.xmlDocs.get(entry.path);
    const spTree = child(child(doc?.documentElement, "cSld"), "spTree");
    if (!spTree) return null;

    const rCount = Math.max(1, Math.min(20, Math.round(rows)));
    const cCount = Math.max(1, Math.min(12, Math.round(cols)));
    const id = nextShapeId(doc);
    const boxX = Math.round(x ?? this.slideWidthEmu * 0.12);
    const boxY = Math.round(y ?? this.slideHeightEmu * 0.22);
    const boxCx = Math.round(cx ?? this.slideWidthEmu * 0.76);
    const boxCy = Math.round(cy ?? Math.min(this.slideHeightEmu * 0.55, rCount * 520000));
    const colW = Math.round(boxCx / cCount);
    const rowH = Math.round(boxCy / rCount);

    const gf = createEl(doc, NS_P, "p:graphicFrame");
    const nv = createEl(doc, NS_P, "p:nvGraphicFramePr");
    const cNvPr = createEl(doc, NS_P, "p:cNvPr");
    cNvPr.setAttribute("id", String(id));
    cNvPr.setAttribute("name", `Table ${id}`);
    nv.appendChild(cNvPr);
    nv.appendChild(createEl(doc, NS_P, "p:cNvGraphicFramePr"));
    nv.appendChild(createEl(doc, NS_P, "p:nvPr"));
    gf.appendChild(nv);

    const xfrm = createEl(doc, NS_P, "p:xfrm");
    const off = createEl(doc, NS_A, "a:off");
    off.setAttribute("x", String(boxX));
    off.setAttribute("y", String(boxY));
    const ext = createEl(doc, NS_A, "a:ext");
    ext.setAttribute("cx", String(boxCx));
    ext.setAttribute("cy", String(boxCy));
    xfrm.appendChild(off);
    xfrm.appendChild(ext);
    gf.appendChild(xfrm);

    const graphic = createEl(doc, NS_A, "a:graphic");
    const gData = createEl(doc, NS_A, "a:graphicData");
    gData.setAttribute("uri", "http://schemas.openxmlformats.org/drawingml/2006/table");

    const tbl = createEl(doc, NS_A, "a:tbl");
    const tblPr = createEl(doc, NS_A, "a:tblPr");
    tblPr.setAttribute("firstRow", "1");
    tblPr.setAttribute("bandRow", "1");
    tbl.appendChild(tblPr);

    const tblGrid = createEl(doc, NS_A, "a:tblGrid");
    for (let c = 0; c < cCount; c++) {
      const gc = createEl(doc, NS_A, "a:gridCol");
      gc.setAttribute("w", String(colW));
      tblGrid.appendChild(gc);
    }
    tbl.appendChild(tblGrid);

    const makeCell = (text, isHeader) => {
      const tc = createEl(doc, NS_A, "a:tc");
      const txBody = createEl(doc, NS_A, "a:txBody");
      txBody.appendChild(createEl(doc, NS_A, "a:bodyPr"));
      txBody.appendChild(createEl(doc, NS_A, "a:lstStyle"));
      const p = createEl(doc, NS_A, "a:p");
      const pPr = createEl(doc, NS_A, "a:pPr");
      pPr.setAttribute("algn", isHeader ? "ctr" : "l");
      p.appendChild(pPr);
      const r = createEl(doc, NS_A, "a:r");
      const rPr = createEl(doc, NS_A, "a:rPr");
      rPr.setAttribute("lang", "ko-KR");
      rPr.setAttribute("sz", "1300");
      if (isHeader) rPr.setAttribute("b", "1");
      const sf = createEl(doc, NS_A, "a:solidFill");
      const clr = createEl(doc, NS_A, "a:srgbClr");
      clr.setAttribute("val", isHeader ? "FFFFFF" : "1C1C1E");
      sf.appendChild(clr);
      rPr.appendChild(sf);
      r.appendChild(rPr);
      const t = createEl(doc, NS_A, "a:t");
      t.textContent = text;
      r.appendChild(t);
      p.appendChild(r);
      txBody.appendChild(p);
      tc.appendChild(txBody);

      const tcPr = createEl(doc, NS_A, "a:tcPr");
      tcPr.setAttribute("anchor", "ctr");
      for (const side of ["a:lnL", "a:lnR", "a:lnT", "a:lnB"]) {
        const ln = createEl(doc, NS_A, side);
        ln.setAttribute("w", String(Math.round(0.75 * EMU_PER_PT)));
        const lsf = createEl(doc, NS_A, "a:solidFill");
        const lclr = createEl(doc, NS_A, "a:srgbClr");
        lclr.setAttribute("val", "CBD5E1");
        lsf.appendChild(lclr);
        ln.appendChild(lsf);
        tcPr.appendChild(ln);
      }
      const bg = createEl(doc, NS_A, "a:solidFill");
      const bgClr = createEl(doc, NS_A, "a:srgbClr");
      bgClr.setAttribute("val", isHeader ? "1E3A5F" : "FFFFFF");
      bg.appendChild(bgClr);
      tcPr.appendChild(bg);
      tc.appendChild(tcPr);
      return tc;
    };

    for (let r = 0; r < rCount; r++) {
      const tr = createEl(doc, NS_A, "a:tr");
      tr.setAttribute("h", String(rowH));
      for (let c = 0; c < cCount; c++) {
        tr.appendChild(makeCell(r === 0 ? `열 ${c + 1}` : "", r === 0));
      }
      tbl.appendChild(tr);
    }

    gData.appendChild(tbl);
    graphic.appendChild(gData);
    gf.appendChild(graphic);
    spTree.appendChild(gf);
    this._markDirty(entry.path);
    const drawCount = children(spTree).filter((c) => DRAWABLE_TAGS.has(localName(c))).length;
    return String(drawCount - 1);
  }

  addTableRow(slideIndex, elemPath) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    if (!tbl) return false;
    const rows = children(tbl, "tr");
    const templateRow = rows[rows.length - 1];
    if (!templateRow) return false;
    const clone = templateRow.cloneNode(true);
    for (const tc of children(clone, "tc")) {
      const txBody = child(tc, "txBody");
      if (txBody) applyPlainTextToTxBody(doc, txBody, "");
    }
    tbl.appendChild(clone);
    this._markDirty(entry.path);
    return true;
  }

  deleteTableRow(slideIndex, elemPath, rowIndex = -1) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    if (!tbl) return false;
    const rows = children(tbl, "tr");
    if (rows.length <= 1) return false;
    const idx = rowIndex >= 0 && rowIndex < rows.length ? rowIndex : rows.length - 1;
    tbl.removeChild(rows[idx]);
    this._markDirty(entry.path);
    return true;
  }

  addTableCol(slideIndex, elemPath) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    if (!tbl) return false;
    const tblGrid = child(tbl, "tblGrid");
    if (tblGrid) {
      const cols = children(tblGrid, "gridCol");
      const lastW = cols.length ? numAttr(cols[cols.length - 1], "w", 1500000) : 1500000;
      const gc = createEl(doc, NS_A, "a:gridCol");
      gc.setAttribute("w", String(lastW));
      tblGrid.appendChild(gc);
    }
    for (const tr of children(tbl, "tr")) {
      const cells = children(tr, "tc");
      const lastCell = cells[cells.length - 1];
      if (!lastCell) continue;
      const clone = lastCell.cloneNode(true);
      const txBody = child(clone, "txBody");
      if (txBody) applyPlainTextToTxBody(doc, txBody, "");
      tr.appendChild(clone);
    }
    this._markDirty(entry.path);
    return true;
  }

  deleteTableCol(slideIndex, elemPath, colIndex = -1) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    if (!tbl) return false;
    const tblGrid = child(tbl, "tblGrid");
    const gridCols = tblGrid ? children(tblGrid, "gridCol") : [];
    if (gridCols.length <= 1) return false;
    const idx = colIndex >= 0 && colIndex < gridCols.length ? colIndex : gridCols.length - 1;
    tblGrid.removeChild(gridCols[idx]);
    for (const tr of children(tbl, "tr")) {
      const cells = children(tr, "tc");
      if (cells[idx]) tr.removeChild(cells[idx]);
    }
    this._markDirty(entry.path);
    return true;
  }

  updateTableCellStyle(slideIndex, elemPath, rowIndex, colIndex, patch) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    const tr = tbl ? children(tbl, "tr")[rowIndex] : null;
    const tc = tr ? children(tr, "tc")[colIndex] : null;
    if (!tc) return false;

    const txBody = child(tc, "txBody");
    if (txBody) {
      this._applyTxBodyStylePatch(doc, txBody, patch, false);
    }

    if (patch.valign || patch.fillColor || patch.noFill) {
      let tcPr = child(tc, "tcPr");
      if (!tcPr) {
        tcPr = createEl(doc, NS_A, "a:tcPr");
        tc.appendChild(tcPr);
      }
      if (patch.valign) {
        tcPr.setAttribute("anchor", patch.valign);
      }
      if (patch.noFill || patch.fillColor) {
        removeChildren(tcPr, ["noFill", "solidFill", "gradFill", "blipFill", "pattFill"]);
        if (patch.noFill) {
          tcPr.appendChild(createEl(doc, NS_A, "a:noFill"));
        } else {
          const hex = cssToOoxmlHex(patch.fillColor);
          if (hex) {
            const sf = createEl(doc, NS_A, "a:solidFill");
            const clr = createEl(doc, NS_A, "a:srgbClr");
            clr.setAttribute("val", hex);
            sf.appendChild(clr);
            tcPr.appendChild(sf);
          }
        }
      }
    }

    this._markDirty(entry.path);
    return true;
  }

  resizeTableCol(slideIndex, elemPath, colIndex, deltaEmu) {
    const entry = this.slideEntries[slideIndex];
    if (!entry || !Number.isFinite(deltaEmu)) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    const tblGrid = tbl ? child(tbl, "tblGrid") : null;
    const cols = tblGrid ? children(tblGrid, "gridCol") : [];
    if (colIndex < 0 || colIndex >= cols.length) return false;

    const minW = 240000;
    const curW = numAttr(cols[colIndex], "w", 1000000) || 1000000;
    if (colIndex < cols.length - 1) {
      const nextW = numAttr(cols[colIndex + 1], "w", 1000000) || 1000000;
      const clampedDelta = Math.max(-(curW - minW), Math.min(nextW - minW, Math.round(deltaEmu)));
      cols[colIndex].setAttribute("w", String(curW + clampedDelta));
      cols[colIndex + 1].setAttribute("w", String(nextW - clampedDelta));
    } else {
      const nextW = Math.max(minW, curW + Math.round(deltaEmu));
      cols[colIndex].setAttribute("w", String(nextW));
      const totalW = cols.reduce((sum, c) => sum + (numAttr(c, "w", 0) || 0), 0);
      const xfrm = child(el, "xfrm");
      const ext = xfrm ? child(xfrm, "ext") : null;
      if (ext && totalW > 0) ext.setAttribute("cx", String(totalW));
    }
    this._markDirty(entry.path);
    return true;
  }

  setTableColWidth(slideIndex, elemPath, colIndex, widthEmu) {
    const entry = this.slideEntries[slideIndex];
    if (!entry || !Number.isFinite(widthEmu)) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    const tblGrid = tbl ? child(tbl, "tblGrid") : null;
    const cols = tblGrid ? children(tblGrid, "gridCol") : [];
    if (colIndex < 0 || colIndex >= cols.length) return false;

    cols[colIndex].setAttribute("w", String(Math.max(240000, Math.round(widthEmu))));
    const totalW = cols.reduce((sum, c) => sum + (numAttr(c, "w", 0) || 0), 0);
    const xfrm = child(el, "xfrm");
    const ext = xfrm ? child(xfrm, "ext") : null;
    if (ext && totalW > 0) ext.setAttribute("cx", String(totalW));
    this._markDirty(entry.path);
    return true;
  }

  setTableRowHeight(slideIndex, elemPath, rowIndex, heightEmu) {
    const entry = this.slideEntries[slideIndex];
    if (!entry || !Number.isFinite(heightEmu)) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    const tbl = el ? findFirst(el, "tbl") : null;
    const rows = tbl ? children(tbl, "tr") : [];
    if (rowIndex < 0 || rowIndex >= rows.length) return false;

    rows[rowIndex].setAttribute("h", String(Math.max(180000, Math.round(heightEmu))));
    const totalH = rows.reduce((sum, r) => sum + (numAttr(r, "h", 370840) || 370840), 0);
    const xfrm = child(el, "xfrm");
    const ext = xfrm ? child(xfrm, "ext") : null;
    if (ext && totalH > 0) ext.setAttribute("cy", String(totalH));
    this._markDirty(entry.path);
    return true;
  }

  moveElements(slideIndex, elemPaths, dxEmu, dyEmu) {
    const slideData = this.getSlideData(slideIndex);
    if (!slideData || !Array.isArray(elemPaths) || elemPaths.length === 0) return false;
    let changed = false;
    for (const p of elemPaths) {
      const el = slideData.elements.find((e) => e.path === p);
      if (!el || !el.editable) continue;
      if (
        this.updateElementTransform(slideIndex, p, {
          x: el.xfrm.x + dxEmu,
          y: el.xfrm.y + dyEmu,
          cx: el.xfrm.cx,
          cy: el.xfrm.cy,
        })
      ) {
        changed = true;
      }
    }
    return changed;
  }

  alignElements(slideIndex, elemPaths, mode) {
    const slideData = this.getSlideData(slideIndex);
    if (!slideData || !Array.isArray(elemPaths) || elemPaths.length === 0) return false;
    const items = elemPaths
      .map((p) => slideData.elements.find((e) => e.path === p))
      .filter((e) => e && e.editable);
    if (items.length === 0) return false;
    if (items.length === 1) {
      if (mode === "centerH" || mode === "centerV") {
        return this.alignElementOnSlide(slideIndex, items[0].path, mode);
      }
      if (mode === "left") return this.updateElementTransform(slideIndex, items[0].path, { x: 0, y: items[0].xfrm.y, cx: items[0].xfrm.cx, cy: items[0].xfrm.cy });
      if (mode === "right") return this.updateElementTransform(slideIndex, items[0].path, { x: this.slideWidthEmu - items[0].xfrm.cx, y: items[0].xfrm.y, cx: items[0].xfrm.cx, cy: items[0].xfrm.cy });
      if (mode === "top") return this.updateElementTransform(slideIndex, items[0].path, { x: items[0].xfrm.x, y: 0, cx: items[0].xfrm.cx, cy: items[0].xfrm.cy });
      if (mode === "bottom") return this.updateElementTransform(slideIndex, items[0].path, { x: items[0].xfrm.x, y: this.slideHeightEmu - items[0].xfrm.cy, cx: items[0].xfrm.cx, cy: items[0].xfrm.cy });
      return false;
    }

    const minX = Math.min(...items.map((e) => e.xfrm.x));
    const maxR = Math.max(...items.map((e) => e.xfrm.x + e.xfrm.cx));
    const midX = (minX + maxR) / 2;
    const minY = Math.min(...items.map((e) => e.xfrm.y));
    const maxB = Math.max(...items.map((e) => e.xfrm.y + e.xfrm.cy));
    const midY = (minY + maxB) / 2;

    if (mode === "distributeH" && items.length >= 3) {
      const sorted = [...items].sort((a, b) => a.xfrm.x - b.xfrm.x);
      const totalW = sorted.reduce((s, e) => s + e.xfrm.cx, 0);
      const span = (sorted[sorted.length - 1].xfrm.x + sorted[sorted.length - 1].xfrm.cx) - sorted[0].xfrm.x;
      const gap = (span - totalW) / (sorted.length - 1);
      let cursor = sorted[0].xfrm.x;
      for (const e of sorted) {
        this.updateElementTransform(slideIndex, e.path, { x: cursor, y: e.xfrm.y, cx: e.xfrm.cx, cy: e.xfrm.cy });
        cursor += e.xfrm.cx + gap;
      }
      return true;
    }
    if (mode === "distributeV" && items.length >= 3) {
      const sorted = [...items].sort((a, b) => a.xfrm.y - b.xfrm.y);
      const totalH = sorted.reduce((s, e) => s + e.xfrm.cy, 0);
      const span = (sorted[sorted.length - 1].xfrm.y + sorted[sorted.length - 1].xfrm.cy) - sorted[0].xfrm.y;
      const gap = (span - totalH) / (sorted.length - 1);
      let cursor = sorted[0].xfrm.y;
      for (const e of sorted) {
        this.updateElementTransform(slideIndex, e.path, { x: e.xfrm.x, y: cursor, cx: e.xfrm.cx, cy: e.xfrm.cy });
        cursor += e.xfrm.cy + gap;
      }
      return true;
    }

    for (const e of items) {
      let nx = e.xfrm.x;
      let ny = e.xfrm.y;
      if (mode === "left") nx = minX;
      else if (mode === "centerH") nx = midX - e.xfrm.cx / 2;
      else if (mode === "right") nx = maxR - e.xfrm.cx;
      else if (mode === "top") ny = minY;
      else if (mode === "centerV") ny = midY - e.xfrm.cy / 2;
      else if (mode === "bottom") ny = maxB - e.xfrm.cy;
      this.updateElementTransform(slideIndex, e.path, { x: nx, y: ny, cx: e.xfrm.cx, cy: e.xfrm.cy });
    }
    return true;
  }

  deleteElements(slideIndex, elemPaths) {
    if (!Array.isArray(elemPaths) || elemPaths.length === 0) return false;
    // Delete highest indices first so earlier indices remain stable
    const sorted = [...new Set(elemPaths)].sort((a, b) => {
      const pa = String(a).split(".").map(Number);
      const pb = String(b).split(".").map(Number);
      for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
        const d = (pb[i] ?? -1) - (pa[i] ?? -1);
        if (d !== 0) return d;
      }
      return 0;
    });
    let removed = false;
    for (const p of sorted) {
      if (this.deleteElement(slideIndex, p)) removed = true;
    }
    return removed;
  }

  duplicateElements(slideIndex, elemPaths) {
    if (!Array.isArray(elemPaths) || elemPaths.length === 0) return [];
    const created = [];
    for (const p of elemPaths) {
      const next = this.duplicateElement(slideIndex, p);
      if (next) created.push(next);
    }
    return created;
  }

  addImage(slideIndex, { bytes, mimeType = "image/png", widthPx = 400, heightPx = 300 } = {}) {
    const entry = this.slideEntries[slideIndex];
    if (!entry || !bytes) return null;
    const doc = this.xmlDocs.get(entry.path);
    const spTree = child(child(doc?.documentElement, "cSld"), "spTree");
    if (!spTree) return null;

    const extMap = {
      "image/png": "png",
      "image/jpeg": "jpg",
      "image/gif": "gif",
      "image/webp": "webp",
      "image/svg+xml": "svg",
    };
    const ext = extMap[mimeType] || "png";
    let n = 1;
    while (this.zip.file(`ppt/media/image${n}.${ext}`)) n++;
    const mediaPath = `ppt/media/image${n}.${ext}`;
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    this.zip.file(mediaPath, u8, { compression: "STORE" });
    this._ensureDefaultContentType(ext, mimeType);

    const slideRelsPath = relsPathFor(entry.path);
    let slideRelsDoc = this.xmlDocs.get(slideRelsPath);
    if (!slideRelsDoc) {
      slideRelsDoc = this.parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}"/>`);
      this.xmlDocs.set(slideRelsPath, slideRelsDoc);
    }
    const rId = this._nextRelId(slideRelsDoc);
    const relEl = createEl(slideRelsDoc, NS_REL, "Relationship");
    relEl.setAttribute("Id", rId);
    relEl.setAttribute("Type", REL_TYPE_IMAGE);
    relEl.setAttribute("Target", `../media/image${n}.${ext}`);
    slideRelsDoc.documentElement.appendChild(relEl);
    this._markDirty(slideRelsPath);

    // Fit image cleanly within 60% of slide while keeping aspect ratio
    const maxW = this.slideWidthEmu * 0.6;
    const maxH = this.slideHeightEmu * 0.6;
    const ratio = (widthPx || 400) / Math.max(1, heightPx || 300);
    let cx = Math.min(maxW, Math.round((widthPx || 400) * 9525));
    let cy = Math.round(cx / ratio);
    if (cy > maxH) {
      cy = Math.round(maxH);
      cx = Math.round(cy * ratio);
    }
    const x = Math.round((this.slideWidthEmu - cx) / 2);
    const y = Math.round((this.slideHeightEmu - cy) / 2);
    const id = nextShapeId(doc);

    const pic = createEl(doc, NS_P, "p:pic");
    const nv = createEl(doc, NS_P, "p:nvPicPr");
    const cNvPr = createEl(doc, NS_P, "p:cNvPr");
    cNvPr.setAttribute("id", String(id));
    cNvPr.setAttribute("name", `Picture ${id}`);
    nv.appendChild(cNvPr);
    nv.appendChild(createEl(doc, NS_P, "p:cNvPicPr"));
    nv.appendChild(createEl(doc, NS_P, "p:nvPr"));
    pic.appendChild(nv);

    const blipFill = createEl(doc, NS_P, "p:blipFill");
    const blip = createEl(doc, NS_A, "a:blip");
    if (typeof blip.setAttributeNS === "function") blip.setAttributeNS(NS_R, "r:embed", rId);
    else blip.setAttribute("r:embed", rId);
    blipFill.appendChild(blip);
    const stretch = createEl(doc, NS_A, "a:stretch");
    stretch.appendChild(createEl(doc, NS_A, "a:fillRect"));
    blipFill.appendChild(stretch);
    pic.appendChild(blipFill);

    const spPr = createEl(doc, NS_P, "p:spPr");
    const xfrm = createEl(doc, NS_A, "a:xfrm");
    const off = createEl(doc, NS_A, "a:off");
    off.setAttribute("x", String(x));
    off.setAttribute("y", String(y));
    const extEl = createEl(doc, NS_A, "a:ext");
    extEl.setAttribute("cx", String(cx));
    extEl.setAttribute("cy", String(cy));
    xfrm.appendChild(off);
    xfrm.appendChild(extEl);
    spPr.appendChild(xfrm);
    const geom = createEl(doc, NS_A, "a:prstGeom");
    geom.setAttribute("prst", "rect");
    geom.appendChild(createEl(doc, NS_A, "a:avLst"));
    spPr.appendChild(geom);
    pic.appendChild(spPr);

    spTree.appendChild(pic);
    this._markDirty(entry.path);
    const drawCount = children(spTree).filter((c) => DRAWABLE_TAGS.has(localName(c))).length;
    return String(drawCount - 1);
  }

  setSlideBackground(slideIndex, hexColorOrNull) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const cSld = child(doc?.documentElement, "cSld");
    if (!cSld) return false;
    removeChildren(cSld, ["bg"]);
    if (hexColorOrNull) {
      const hex = cssToOoxmlHex(hexColorOrNull);
      if (hex) {
        const bg = createEl(doc, NS_P, "p:bg");
        const bgPr = createEl(doc, NS_P, "p:bgPr");
        const sf = createEl(doc, NS_A, "a:solidFill");
        const clr = createEl(doc, NS_A, "a:srgbClr");
        clr.setAttribute("val", hex);
        sf.appendChild(clr);
        bgPr.appendChild(sf);
        bgPr.appendChild(createEl(doc, NS_A, "a:effectLst"));
        bg.appendChild(bgPr);
        cSld.insertBefore(bg, child(cSld, "spTree") || cSld.firstChild);
      }
    }
    this._markDirty(entry.path);
    return true;
  }

  alignElementOnSlide(slideIndex, elemPath, mode) {
    const slideData = this.getSlideData(slideIndex);
    if (!slideData) return false;
    const findEl = (list) => {
      for (const e of list) {
        if (e.path === elemPath) return e;
        if (e.children) {
          const f = findEl(e.children);
          if (f) return f;
        }
      }
      return null;
    };
    const el = findEl(slideData.elements);
    if (!el || !el.editable) return false;
    const next = { x: el.xfrm.x, y: el.xfrm.y, cx: el.xfrm.cx, cy: el.xfrm.cy };
    if (mode === "centerH") next.x = Math.round((this.slideWidthEmu - el.xfrm.cx) / 2);
    if (mode === "centerV") next.y = Math.round((this.slideHeightEmu - el.xfrm.cy) / 2);
    return this.updateElementTransform(slideIndex, elemPath, next);
  }

  copyElement(slideIndex, elemPath) {
    const entry = this.slideEntries[slideIndex];
    if (!entry || String(elemPath).includes(".")) return null;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el) return null;
    // Also record any embedded image rel targets so cross-slide paste works cleanly
    const rels = parseRelsDoc(this.xmlDocs.get(relsPathFor(entry.path)), entry.path);
    const mediaRefs = {};
    for (const blip of descendants(el, "blip")) {
      const rId = attr(blip, "r:embed") || attr(blip, "embed");
      if (rId && rels.has(rId)) mediaRefs[rId] = rels.get(rId);
    }
    const wrapper = createEl(doc, NS_P, "p:clip");
    wrapper.setAttribute("xmlns:a", NS_A);
    wrapper.setAttribute("xmlns:r", NS_R);
    wrapper.setAttribute("xmlns:p", NS_P);
    wrapper.appendChild(el.cloneNode(true));
    return {
      sourceSlidePath: entry.path,
      xml: this.serializeXml(wrapper),
      mediaRefs,
    };
  }

  pasteElement(targetSlideIndex, clipboard) {
    const entry = this.slideEntries[targetSlideIndex];
    if (!entry || !clipboard?.xml) return null;
    const doc = this.xmlDocs.get(entry.path);
    const spTree = child(child(doc?.documentElement, "cSld"), "spTree");
    if (!spTree) return null;

    const parsed = this.parseXml(clipboard.xml);
    const rawNode = children(parsed.documentElement)[0];
    if (!rawNode) return null;
    const imported = typeof doc.importNode === "function" ? doc.importNode(rawNode, true) : rawNode.cloneNode(true);

    const newId = nextShapeId(doc);
    for (const cNvPr of descendants(imported, "cNvPr")) {
      cNvPr.setAttribute("id", String(newId));
      break;
    }

    // Re-bind image rels if pasting onto a different slide
    if (clipboard.mediaRefs && Object.keys(clipboard.mediaRefs).length > 0 && clipboard.sourceSlidePath !== entry.path) {
      const relsPath = relsPathFor(entry.path);
      let relsDoc = this.xmlDocs.get(relsPath);
      if (!relsDoc) {
        relsDoc = this.parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}"/>`);
        this.xmlDocs.set(relsPath, relsDoc);
      }
      const rIdMap = new Map();
      for (const [oldId, relInfo] of Object.entries(clipboard.mediaRefs)) {
        const nextId = this._nextRelId(relsDoc);
        const relEl = createEl(relsDoc, NS_REL, "Relationship");
        relEl.setAttribute("Id", nextId);
        relEl.setAttribute("Type", relInfo.type);
        relEl.setAttribute("Target", relInfo.target);
        relsDoc.documentElement.appendChild(relEl);
        rIdMap.set(oldId, nextId);
      }
      this._markDirty(relsPath);
      for (const blip of descendants(imported, "blip")) {
        const oldId = attr(blip, "r:embed") || attr(blip, "embed");
        if (oldId && rIdMap.has(oldId)) {
          if (typeof blip.setAttributeNS === "function") blip.setAttributeNS(NS_R, "r:embed", rIdMap.get(oldId));
          else blip.setAttribute("r:embed", rIdMap.get(oldId));
        }
      }
    }

    const xfrm = findFirst(imported, "xfrm");
    const off = xfrm ? child(xfrm, "off") : null;
    if (off) {
      off.setAttribute("x", String((numAttr(off, "x", 0) || 0) + 190500));
      off.setAttribute("y", String((numAttr(off, "y", 0) || 0) + 190500));
    }

    spTree.appendChild(imported);
    this._markDirty(entry.path);
    const drawCount = children(spTree).filter((c) => DRAWABLE_TAGS.has(localName(c))).length;
    return String(drawCount - 1);
  }

  _ensureDefaultContentType(extension, contentType) {
    const ctDoc = this.xmlDocs.get("[Content_Types].xml");
    if (!ctDoc) return;
    const extLower = extension.toLowerCase();
    for (const def of descendants(ctDoc.documentElement, "Default")) {
      if ((attr(def, "Extension") || "").toLowerCase() === extLower) return;
    }
    const def = createEl(ctDoc, NS_CT, "Default");
    def.setAttribute("Extension", extLower);
    def.setAttribute("ContentType", contentType);
    ctDoc.documentElement.insertBefore(def, ctDoc.documentElement.firstChild);
    this._markDirty("[Content_Types].xml");
  }

  deleteElement(slideIndex, elemPath) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el || !el.parentNode) return false;
    el.parentNode.removeChild(el);
    this._markDirty(entry.path);
    return true;
  }

  duplicateElement(slideIndex, elemPath) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return null;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el || !el.parentNode || String(elemPath).includes(".")) return null;

    const clone = el.cloneNode(true);
    const newId = nextShapeId(doc);
    for (const cNvPr of descendants(clone, "cNvPr")) {
      cNvPr.setAttribute("id", String(newId));
      break;
    }
    // Offset clone slightly (+20px, +20px)
    const xfrm = findFirst(clone, "xfrm");
    const off = xfrm ? child(xfrm, "off") : null;
    if (off) {
      off.setAttribute("x", String((numAttr(off, "x", 0) || 0) + 190500));
      off.setAttribute("y", String((numAttr(off, "y", 0) || 0) + 190500));
    }
    el.parentNode.appendChild(clone);
    this._markDirty(entry.path);

    const drawCount = children(el.parentNode).filter((c) => DRAWABLE_TAGS.has(localName(c))).length;
    return String(drawCount - 1);
  }

  reorderElementZ(slideIndex, elemPath, action) {
    const entry = this.slideEntries[slideIndex];
    if (!entry || String(elemPath).includes(".")) return null;
    const doc = this.xmlDocs.get(entry.path);
    const el = doc ? resolveElementXmlNode(doc, elemPath) : null;
    if (!el || !el.parentNode) return null;
    const parent = el.parentNode;
    const drawables = children(parent).filter((c) => DRAWABLE_TAGS.has(localName(c)));
    const idx = drawables.indexOf(el);
    if (idx < 0) return null;

    let newIdx = idx;
    if (action === "front" && idx < drawables.length - 1) {
      parent.appendChild(el);
      newIdx = drawables.length - 1;
    } else if (action === "back" && idx > 0) {
      parent.insertBefore(el, drawables[0]);
      newIdx = 0;
    } else if (action === "forward" && idx < drawables.length - 1) {
      const next = drawables[idx + 1];
      parent.insertBefore(el, next.nextSibling);
      newIdx = idx + 1;
    } else if (action === "backward" && idx > 0) {
      parent.insertBefore(el, drawables[idx - 1]);
      newIdx = idx - 1;
    } else {
      return String(idx);
    }
    this._markDirty(entry.path);
    return String(newIdx);
  }

  updateNotesText(slideIndex, text) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const slideRelsPath = relsPathFor(entry.path);
    let slideRelsDoc = this.xmlDocs.get(slideRelsPath);
    const rels = parseRelsDoc(slideRelsDoc, entry.path);
    let notesPath = null;
    for (const rel of rels.values()) {
      if (rel.type === REL_TYPE_NOTES || rel.type.endsWith("/notesSlide")) {
        notesPath = rel.resolvedTarget;
        break;
      }
    }

    if (!notesPath) {
      // Create a minimal notesSlide XML part and link it to this slide
      let n = 1;
      while (this.xmlDocs.has(`ppt/notesSlides/notesSlide${n}.xml`) || this.zip.file(`ppt/notesSlides/notesSlide${n}.xml`)) {
        n++;
      }
      notesPath = `ppt/notesSlides/notesSlide${n}.xml`;
      const slideFile = entry.path.split("/").pop();
      const notesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`;
      this.xmlDocs.set(notesPath, this.parseXml(notesXml));
      this._markDirty(notesPath);

      const notesRelsPath = relsPathFor(notesPath);
      const notesRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_REL}">
  <Relationship Id="rId1" Type="${REL_TYPE_SLIDE}" Target="../slides/${slideFile}"/>
</Relationships>`;
      this.xmlDocs.set(notesRelsPath, this.parseXml(notesRelsXml));
      this._markDirty(notesRelsPath);

      if (!slideRelsDoc) {
        slideRelsDoc = this.parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}"/>`);
        this.xmlDocs.set(slideRelsPath, slideRelsDoc);
      }
      const nextRId = this._nextRelId(slideRelsDoc);
      const relEl = createEl(slideRelsDoc, NS_REL, "Relationship");
      relEl.setAttribute("Id", nextRId);
      relEl.setAttribute("Type", REL_TYPE_NOTES);
      relEl.setAttribute("Target", `../notesSlides/notesSlide${n}.xml`);
      slideRelsDoc.documentElement.appendChild(relEl);
      this._markDirty(slideRelsPath);
      this._ensureContentTypeOverride(`/${notesPath}`, CT_NOTES);
    }

    const notesDoc = this.xmlDocs.get(notesPath);
    if (!notesDoc) return false;
    const spTree = child(child(notesDoc.documentElement, "cSld"), "spTree");
    const bodySp = spTree ? this._findNotesBodyShape(spTree) : null;
    if (!bodySp) return false;
    let txBody = child(bodySp, "txBody");
    if (!txBody) {
      txBody = createEl(notesDoc, NS_P, "p:txBody");
      txBody.appendChild(createEl(notesDoc, NS_A, "a:bodyPr"));
      txBody.appendChild(createEl(notesDoc, NS_A, "a:lstStyle"));
      bodySp.appendChild(txBody);
    }
    applyPlainTextToTxBody(notesDoc, txBody, text);
    this._markDirty(notesPath);
    return true;
  }

  _nextRelId(relsDoc) {
    let max = 0;
    for (const rel of descendants(relsDoc.documentElement, "Relationship")) {
      const m = (attr(rel, "Id") || "").match(/^rId(\d+)$/);
      if (m) max = Math.max(max, Number(m[1]));
    }
    return `rId${max + 1}`;
  }

  _ensureContentTypeOverride(partName, contentType) {
    const ctDoc = this.xmlDocs.get("[Content_Types].xml");
    if (!ctDoc) return;
    for (const ov of descendants(ctDoc.documentElement, "Override")) {
      if (attr(ov, "PartName") === partName) return;
    }
    const ov = createEl(ctDoc, NS_CT, "Override");
    ov.setAttribute("PartName", partName);
    ov.setAttribute("ContentType", contentType);
    ctDoc.documentElement.appendChild(ov);
    this._markDirty("[Content_Types].xml");
  }

  _nextSlideFileIndex() {
    let max = 0;
    for (const path of this.xmlDocs.keys()) {
      const m = path.match(/^ppt\/slides\/slide(\d+)\.xml$/);
      if (m) max = Math.max(max, Number(m[1]));
    }
    this.zip.forEach((p) => {
      const m = p.match(/^ppt\/slides\/slide(\d+)\.xml$/);
      if (m) max = Math.max(max, Number(m[1]));
    });
    return max + 1;
  }

  _nextSlideIdNum() {
    const presDoc = this.xmlDocs.get("ppt/presentation.xml");
    let max = 255;
    if (presDoc) {
      for (const sldId of descendants(presDoc.documentElement, "sldId")) {
        const id = numAttr(sldId, "id", 0) || 0;
        if (id > max) max = id;
      }
    }
    return max + 1;
  }

  reorderSlide(fromIndex, toIndex) {
    if (fromIndex === toIndex || fromIndex < 0 || toIndex < 0 || fromIndex >= this.slideCount || toIndex >= this.slideCount) {
      return false;
    }
    const presDoc = this.xmlDocs.get("ppt/presentation.xml");
    const sldIdLst = child(presDoc?.documentElement, "sldIdLst");
    if (!sldIdLst) return false;
    const nodes = children(sldIdLst, "sldId");
    const moving = nodes[fromIndex];
    const target = nodes[toIndex];
    if (!moving || !target) return false;
    if (fromIndex < toIndex) {
      sldIdLst.insertBefore(moving, target.nextSibling);
    } else {
      sldIdLst.insertBefore(moving, target);
    }
    this._markDirty("ppt/presentation.xml");
    this._refreshPresentationIndex();
    return true;
  }

  toggleHideSlide(slideIndex) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return false;
    const doc = this.xmlDocs.get(entry.path);
    if (!doc) return false;
    const isHidden = boolAttr(doc.documentElement, "show", true) === false;
    if (isHidden) {
      doc.documentElement.removeAttribute("show");
    } else {
      doc.documentElement.setAttribute("show", "0");
    }
    this._markDirty(entry.path);
    this._refreshPresentationIndex();
    return true;
  }

  duplicateSlide(slideIndex) {
    const entry = this.slideEntries[slideIndex];
    if (!entry) return -1;
    const srcDoc = this.xmlDocs.get(entry.path);
    if (!srcDoc) return -1;

    const newNum = this._nextSlideFileIndex();
    const newPath = `ppt/slides/slide${newNum}.xml`;
    this.xmlDocs.set(newPath, this.parseXml(this.serializeXml(srcDoc)));
    this._markDirty(newPath);

    // Clone slide rels (excluding notesSlide so notes don't point to the same notes part)
    const srcRelsDoc = this.xmlDocs.get(relsPathFor(entry.path));
    if (srcRelsDoc) {
      const clonedRels = this.parseXml(this.serializeXml(srcRelsDoc));
      for (const rel of descendants(clonedRels.documentElement, "Relationship")) {
        const type = attr(rel, "Type") || "";
        if (type === REL_TYPE_NOTES || type.endsWith("/notesSlide")) {
          rel.parentNode?.removeChild(rel);
        }
      }
      const newRelsPath = relsPathFor(newPath);
      this.xmlDocs.set(newRelsPath, clonedRels);
      this._markDirty(newRelsPath);
    }

    return this._registerSlideAfter(slideIndex, newPath);
  }

  addBlankSlide(afterIndex) {
    const refIdx = Math.max(0, Math.min(afterIndex ?? this.slideCount - 1, this.slideCount - 1));
    const refEntry = this.slideEntries[refIdx];
    let layoutTarget = "../slideLayouts/slideLayout1.xml";
    if (refEntry) {
      const refRels = parseRelsDoc(this.xmlDocs.get(relsPathFor(refEntry.path)), refEntry.path);
      for (const rel of refRels.values()) {
        if (rel.type === REL_TYPE_LAYOUT || rel.type.endsWith("/slideLayout")) {
          layoutTarget = rel.target;
          break;
        }
      }
    }

    const newNum = this._nextSlideFileIndex();
    const newPath = `ppt/slides/slide${newNum}.xml`;
    const blankXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
    this.xmlDocs.set(newPath, this.parseXml(blankXml));
    this._markDirty(newPath);

    const newRelsPath = relsPathFor(newPath);
    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_REL}">
  <Relationship Id="rId1" Type="${REL_TYPE_LAYOUT}" Target="${layoutTarget}"/>
</Relationships>`;
    this.xmlDocs.set(newRelsPath, this.parseXml(relsXml));
    this._markDirty(newRelsPath);

    return this._registerSlideAfter(refIdx, newPath);
  }

  _registerSlideAfter(afterIndex, newSlidePath) {
    const presDoc = this.xmlDocs.get("ppt/presentation.xml");
    const presRelsDoc = this.xmlDocs.get("ppt/_rels/presentation.xml.rels");
    if (!presDoc || !presRelsDoc) return -1;

    const newRId = this._nextRelId(presRelsDoc);
    const relEl = createEl(presRelsDoc, NS_REL, "Relationship");
    relEl.setAttribute("Id", newRId);
    relEl.setAttribute("Type", REL_TYPE_SLIDE);
    relEl.setAttribute("Target", newSlidePath.replace(/^ppt\//, ""));
    presRelsDoc.documentElement.appendChild(relEl);
    this._markDirty("ppt/_rels/presentation.xml.rels");

    let sldIdLst = child(presDoc.documentElement, "sldIdLst");
    if (!sldIdLst) {
      sldIdLst = createEl(presDoc, NS_P, "p:sldIdLst");
      presDoc.documentElement.appendChild(sldIdLst);
    }
    const newSldId = createEl(presDoc, NS_P, "p:sldId");
    newSldId.setAttribute("id", String(this._nextSlideIdNum()));
    if (typeof newSldId.setAttributeNS === "function") {
      newSldId.setAttributeNS(NS_R, "r:id", newRId);
    } else {
      newSldId.setAttribute("r:id", newRId);
    }
    const nodes = children(sldIdLst, "sldId");
    const afterNode = nodes[afterIndex];
    if (afterNode) sldIdLst.insertBefore(newSldId, afterNode.nextSibling);
    else sldIdLst.appendChild(newSldId);
    this._markDirty("ppt/presentation.xml");
    this._ensureContentTypeOverride(`/${newSlidePath}`, CT_SLIDE);
    this._refreshPresentationIndex();
    return afterNode ? afterIndex + 1 : this.slideCount - 1;
  }

  deleteSlide(slideIndex) {
    if (this.slideCount <= 1 || slideIndex < 0 || slideIndex >= this.slideCount) return false;
    const presDoc = this.xmlDocs.get("ppt/presentation.xml");
    const sldIdLst = child(presDoc?.documentElement, "sldIdLst");
    if (!sldIdLst) return false;
    const nodes = children(sldIdLst, "sldId");
    const node = nodes[slideIndex];
    if (!node) return false;
    sldIdLst.removeChild(node);
    this._markDirty("ppt/presentation.xml");
    this._refreshPresentationIndex();
    return true;
  }

  /** Search all slides (shapes, tables, speaker notes) for case-insensitive text query. */
  search(query) {
    const q = String(query || "").trim().toLowerCase();
    if (!q) return [];
    const results = [];
    for (let i = 0; i < this.slideCount; i++) {
      const slide = this.getSlideData(i);
      if (!slide) continue;
      const visit = (els) => {
        for (const el of els) {
          if (el.kind === "group") {
            visit(el.children);
          } else if (el.kind === "shape" && el.txBody) {
            const txt = txBodyPlainText(el.txBody);
            if (txt.toLowerCase().includes(q)) {
              results.push({ slideIndex: i, elemPath: el.path, kind: "shape", snippet: txt.slice(0, 80) });
            }
          } else if (el.kind === "table") {
            el.table.rows.forEach((row, rIdx) => {
              row.cells.forEach((cell, cIdx) => {
                const txt = txBodyPlainText(cell.txBody);
                if (txt.toLowerCase().includes(q)) {
                  results.push({ slideIndex: i, elemPath: el.path, rowIndex: rIdx, colIndex: cIdx, kind: "table", snippet: txt.slice(0, 80) });
                }
              });
            });
          }
        }
      };
      visit(slide.elements);
      if (slide.notesText && slide.notesText.toLowerCase().includes(q)) {
        results.push({ slideIndex: i, elemPath: null, kind: "notes", snippet: slide.notesText.slice(0, 80) });
      }
    }
    return results;
  }

  /** Serialize dirty XML parts back into the original ZIP container and return ArrayBuffer. */
  async exportBytes() {
    for (const path of this.removedParts) {
      this.zip.remove(path);
    }
    for (const path of this.dirtyParts) {
      const doc = this.xmlDocs.get(path);
      if (doc) {
        this.zip.file(path, this.serializeXml(doc), { compression: "DEFLATE" });
      }
    }
    const u8 = await this.zip.generateAsync({
      type: "uint8array",
    });
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
  }
}
