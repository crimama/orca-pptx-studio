/**
 * High-fidelity interactive HTML/SVG slide renderer for PptxDeck.
 * Maps every editable element 1:1 to its OOXML `elemPath` for direct WYSIWYG selection,
 * dragging, resizing, and inline text / table-cell editing.
 */

import { emuToPx } from "./ooxml/xml-util.mjs";

const PT_TO_PX = 96 / 72; // Matches 96 DPI slide coordinates (12192000 EMU = 1280px)
const SVG_NS = "http://www.w3.org/2000/svg";

/** Map PowerPoint / Korean font names to CSS font stacks + implied font weight. */
export function resolveCssFont(rawFamily, explicitBold = false) {
  const name = String(rawFamily || "").trim();
  const lower = name.toLowerCase();
  let impliedWeight = null;
  let stack = '"Noto Sans CJK KR", "Malgun Gothic", "Apple SD Gothic Neo", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';

  if (lower.includes("nanumsquare")) {
    if (lower.includes("extrabold") || lower.includes("eb")) {
      impliedWeight = 800;
      stack = `"${name}", "NanumSquareOTFEB00", "NanumSquare ExtraBold", "NanumSquare", "Noto Sans CJK KR", sans-serif`;
    } else if (lower.includes("bold") || lower.endsWith(" b")) {
      impliedWeight = 700;
      stack = `"${name}", "NanumSquareOTFB00", "NanumSquare Bold", "NanumSquare", "Noto Sans CJK KR", sans-serif`;
    } else if (lower.includes("light") || lower.endsWith(" l")) {
      impliedWeight = 300;
      stack = `"${name}", "NanumSquareOTFL00", "NanumSquare Light", "NanumSquare", "Noto Sans CJK KR", sans-serif`;
    } else {
      stack = `"${name}", "NanumSquareOTFR00", "NanumSquare", "Noto Sans CJK KR", sans-serif`;
    }
  } else if (name) {
    if (lower.includes("extrabold") || lower.includes("black")) impliedWeight = 800;
    else if (lower.includes("bold")) impliedWeight = 700;
    else if (lower.includes("semibold") || lower.includes("medium")) impliedWeight = 600;
    else if (lower.includes("light")) impliedWeight = 300;
    stack = `"${name}", ${stack}`;
  }

  const weight = explicitBold ? Math.max(700, impliedWeight || 700) : (impliedWeight || 400);
  return { fontFamily: stack, fontWeight: weight };
}

function cssBorderStyle(dash) {
  if (!dash || dash === "solid") return "solid";
  if (dash.includes("dot")) return "dotted";
  return "dashed";
}

function svgDashArray(dash, strokeWidth) {
  if (!dash || dash === "solid") return null;
  const w = Math.max(1, strokeWidth);
  if (dash === "sysDot" || dash === "dot") return `${w} ${w * 2}`;
  if (dash === "dashDot" || dash === "lgDashDot") return `${w * 4} ${w * 2} ${w} ${w * 2}`;
  return `${w * 4} ${w * 2.5}`;
}

function alignToCss(algn) {
  switch (algn) {
    case "ctr": return "center";
    case "r": return "right";
    case "just":
    case "dist": return "justify";
    default: return "left";
  }
}

function anchorToFlex(anchor) {
  switch (anchor) {
    case "ctr": return "center";
    case "b": return "flex-end";
    default: return "flex-start";
  }
}

function renderTxBodyDom(doc, txBody) {
  const wrap = doc.createElement("div");
  wrap.className = "pptx-txbody";
  wrap.style.justifyContent = anchorToFlex(txBody.anchor);
  wrap.style.padding = `${txBody.paddingPx.top}px ${txBody.paddingPx.right}px ${txBody.paddingPx.bottom}px ${txBody.paddingPx.left}px`;
  if (!txBody.wrap) wrap.style.whiteSpace = "nowrap";

  for (const p of txBody.paragraphs) {
    const pEl = doc.createElement("div");
    pEl.className = "pptx-p";
    pEl.style.textAlign = alignToCss(p.align);
    if (p.marLPx > 0) pEl.style.paddingLeft = `${p.marLPx}px`;
    if (p.indentPx) pEl.style.textIndent = `${p.indentPx}px`;
    if (p.lineHeight) pEl.style.lineHeight = String(p.lineHeight);
    if (p.spcBefPt > 0) pEl.style.marginTop = `${p.spcBefPt * PT_TO_PX}px`;
    if (p.spcAftPt > 0) pEl.style.marginBottom = `${p.spcAftPt * PT_TO_PX}px`;

    const hasVisibleText = p.runs.some((r) => r.text && r.text !== "\n");
    if (p.bullet && hasVisibleText) {
      const bSpan = doc.createElement("span");
      bSpan.className = "pptx-bullet";
      bSpan.textContent = `${p.bullet} `;
      const firstRun = p.runs.find((r) => !r.isBreak);
      if (firstRun) {
        bSpan.style.fontSize = `${firstRun.fontSizePt * PT_TO_PX}px`;
        bSpan.style.color = firstRun.color;
      }
      pEl.appendChild(bSpan);
    }

    if (p.runs.length === 0) {
      const br = doc.createElement("span");
      br.textContent = "\u200B";
      br.style.fontSize = `${(p.endFontSizePt || 14) * PT_TO_PX}px`;
      pEl.appendChild(br);
    } else {
      for (const r of p.runs) {
        if (r.isBreak) {
          pEl.appendChild(doc.createElement("br"));
          continue;
        }
        const span = doc.createElement("span");
        span.textContent = r.text;
        const { fontFamily, fontWeight } = resolveCssFont(r.fontFamily, r.bold);
        span.style.fontFamily = fontFamily;
        span.style.fontWeight = String(fontWeight);
        span.style.fontSize = `${r.fontSizePt * PT_TO_PX}px`;
        if (r.italic) span.style.fontStyle = "italic";
        const decos = [];
        if (r.underline) decos.push("underline");
        if (r.strike) decos.push("line-through");
        if (decos.length) span.style.textDecoration = decos.join(" ");
        span.style.color = r.color;
        pEl.appendChild(span);
      }
    }
    wrap.appendChild(pEl);
  }
  return wrap;
}

/** Build SVG path/shape for non-rectangular preset geometries. */
function buildPresetSvg(doc, prst, w, h, fill, line, uniqueId) {
  const svg = doc.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", `0 0 ${Math.max(1, w)} ${Math.max(1, h)}`);
  svg.setAttribute("preserveAspectRatio", "none");
  svg.classList.add("pptx-shape-svg");

  const sw = line && !line.none && line.color ? line.widthPx : 0;
  const pad = sw / 2;
  const x0 = pad;
  const y0 = pad;
  const rw = Math.max(1, w - sw);
  const rh = Math.max(1, h - sw);

  let geom = null;
  if (prst === "ellipse") {
    geom = doc.createElementNS(SVG_NS, "ellipse");
    geom.setAttribute("cx", String(w / 2));
    geom.setAttribute("cy", String(h / 2));
    geom.setAttribute("rx", String(rw / 2));
    geom.setAttribute("ry", String(rh / 2));
  } else if (prst === "triangle" || prst === "isoscelesTriangle") {
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${w / 2},${y0} ${x0 + rw},${y0 + rh} ${x0},${y0 + rh}`);
  } else if (prst === "rtTriangle") {
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${x0},${y0} ${x0 + rw},${y0 + rh} ${x0},${y0 + rh}`);
  } else if (prst === "diamond") {
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${w / 2},${y0} ${x0 + rw},${h / 2} ${w / 2},${y0 + rh} ${x0},${h / 2}`);
  } else if (prst === "rightArrow") {
    const headW = Math.min(rw * 0.45, rh * 0.6);
    const bodyT = y0 + rh * 0.25;
    const bodyB = y0 + rh * 0.75;
    const neckX = x0 + rw - headW;
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${x0},${bodyT} ${neckX},${bodyT} ${neckX},${y0} ${x0 + rw},${h / 2} ${neckX},${y0 + rh} ${neckX},${bodyB} ${x0},${bodyB}`);
  } else if (prst === "leftArrow") {
    const headW = Math.min(rw * 0.45, rh * 0.6);
    const bodyT = y0 + rh * 0.25;
    const bodyB = y0 + rh * 0.75;
    const neckX = x0 + headW;
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${x0},${h / 2} ${neckX},${y0} ${neckX},${bodyT} ${x0 + rw},${bodyT} ${x0 + rw},${bodyB} ${neckX},${bodyB} ${neckX},${y0 + rh}`);
  } else if (prst === "downArrow") {
    const headH = Math.min(rh * 0.45, rw * 0.6);
    const bodyL = x0 + rw * 0.25;
    const bodyR = x0 + rw * 0.75;
    const neckY = y0 + rh - headH;
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${bodyL},${y0} ${bodyR},${y0} ${bodyR},${neckY} ${x0 + rw},${neckY} ${w / 2},${y0 + rh} ${x0},${neckY} ${bodyL},${neckY}`);
  } else if (prst === "upArrow") {
    const headH = Math.min(rh * 0.45, rw * 0.6);
    const bodyL = x0 + rw * 0.25;
    const bodyR = x0 + rw * 0.75;
    const neckY = y0 + headH;
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${w / 2},${y0} ${x0 + rw},${neckY} ${bodyR},${neckY} ${bodyR},${y0 + rh} ${bodyL},${y0 + rh} ${bodyL},${neckY} ${x0},${neckY}`);
  } else if (prst === "chevron" || prst === "homePlate") {
    const tip = Math.min(rw * 0.25, rh * 0.5);
    geom = doc.createElementNS(SVG_NS, "polygon");
    if (prst === "homePlate") {
      geom.setAttribute("points", `${x0},${y0} ${x0 + rw - tip},${y0} ${x0 + rw},${h / 2} ${x0 + rw - tip},${y0 + rh} ${x0},${y0 + rh}`);
    } else {
      geom.setAttribute("points", `${x0},${y0} ${x0 + rw - tip},${y0} ${x0 + rw},${h / 2} ${x0 + rw - tip},${y0 + rh} ${x0},${y0 + rh} ${x0 + tip},${h / 2}`);
    }
  } else if (prst === "parallelogram") {
    const skew = rw * 0.2;
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${x0 + skew},${y0} ${x0 + rw},${y0} ${x0 + rw - skew},${y0 + rh} ${x0},${y0 + rh}`);
  } else if (prst === "hexagon") {
    const dx = rw * 0.22;
    geom = doc.createElementNS(SVG_NS, "polygon");
    geom.setAttribute("points", `${x0 + dx},${y0} ${x0 + rw - dx},${y0} ${x0 + rw},${h / 2} ${x0 + rw - dx},${y0 + rh} ${x0 + dx},${y0 + rh} ${x0},${h / 2}`);
  } else {
    geom = doc.createElementNS(SVG_NS, "rect");
    geom.setAttribute("x", String(x0));
    geom.setAttribute("y", String(y0));
    geom.setAttribute("width", String(rw));
    geom.setAttribute("height", String(rh));
  }

  if (fill && fill.kind === "solid" && fill.color) {
    geom.setAttribute("fill", fill.color);
  } else if (fill && fill.kind === "gradient" && fill.color) {
    geom.setAttribute("fill", fill.color);
  } else {
    geom.setAttribute("fill", "none");
  }

  if (sw > 0 && line?.color) {
    geom.setAttribute("stroke", line.color);
    geom.setAttribute("stroke-width", String(sw));
    const dashArr = svgDashArray(line.dash, sw);
    if (dashArr) geom.setAttribute("stroke-dasharray", dashArr);
  } else {
    geom.setAttribute("stroke", "none");
  }

  svg.appendChild(geom);
  return svg;
}

/** Build SVG connector/line element with arrowheads and easy click hit-area. */
function buildConnectorSvg(doc, el, w, h, uniqueId) {
  const pad = 12;
  const svgW = Math.max(1, w) + pad * 2;
  const svgH = Math.max(1, h) + pad * 2;
  const svg = doc.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", `${-pad} ${-pad} ${svgW} ${svgH}`);
  svg.style.position = "absolute";
  svg.style.left = `${-pad}px`;
  svg.style.top = `${-pad}px`;
  svg.style.width = `${svgW}px`;
  svg.style.height = `${svgH}px`;
  svg.style.overflow = "visible";

  const color = el.line?.color || "#333333";
  const sw = el.line && !el.line.none ? Math.max(1, el.line.widthPx) : 1;

  const defs = doc.createElementNS(SVG_NS, "defs");
  const makeMarker = (suffix, isStart) => {
    const m = doc.createElementNS(SVG_NS, "marker");
    const id = `arr-${uniqueId}-${suffix}`;
    m.setAttribute("id", id);
    m.setAttribute("viewBox", "0 0 10 10");
    m.setAttribute("refX", isStart ? "2" : "8");
    m.setAttribute("refY", "5");
    m.setAttribute("markerWidth", String(Math.max(6, sw * 3.5)));
    m.setAttribute("markerHeight", String(Math.max(6, sw * 3.5)));
    m.setAttribute("orient", "auto");
    m.setAttribute("markerUnits", "userSpaceOnUse");
    const path = doc.createElementNS(SVG_NS, "path");
    path.setAttribute("d", isStart ? "M 9 1 L 1 5 L 9 9 z" : "M 1 1 L 9 5 L 1 9 z");
    path.setAttribute("fill", color);
    m.appendChild(path);
    defs.appendChild(m);
    return `url(#${id})`;
  };

  let x1 = 0;
  let y1 = 0;
  let x2 = w;
  let y2 = h;
  if (el.xfrm.flipH) {
    x1 = w;
    x2 = 0;
  }
  if (el.xfrm.flipV) {
    y1 = h;
    y2 = 0;
  }

  let markerStart = null;
  let markerEnd = null;
  if (el.line?.headEnd && el.line.headEnd !== "none") markerStart = makeMarker("head", true);
  if (el.line?.tailEnd && el.line.tailEnd !== "none") markerEnd = makeMarker("tail", false);
  if (defs.childNodes.length > 0) svg.appendChild(defs);

  // Invisible wider hit line
  const hitLine = doc.createElementNS(SVG_NS, "line");
  hitLine.setAttribute("x1", String(x1));
  hitLine.setAttribute("y1", String(y1));
  hitLine.setAttribute("x2", String(x2));
  hitLine.setAttribute("y2", String(y2));
  hitLine.setAttribute("stroke", "transparent");
  hitLine.setAttribute("stroke-width", "12");
  svg.appendChild(hitLine);

  const visLine = doc.createElementNS(SVG_NS, "line");
  visLine.setAttribute("x1", String(x1));
  visLine.setAttribute("y1", String(y1));
  visLine.setAttribute("x2", String(x2));
  visLine.setAttribute("y2", String(y2));
  visLine.setAttribute("stroke", color);
  visLine.setAttribute("stroke-width", String(sw));
  const dashArr = svgDashArray(el.line?.dash, sw);
  if (dashArr) visLine.setAttribute("stroke-dasharray", dashArr);
  if (markerStart) visLine.setAttribute("marker-start", markerStart);
  if (markerEnd) visLine.setAttribute("marker-end", markerEnd);
  svg.appendChild(visLine);

  return svg;
}

function applyBoxBorder(style, line) {
  if (!line || line.none || !line.color) return;
  style.border = `${line.widthPx}px ${cssBorderStyle(line.dash)} ${line.color}`;
}

function applyCellBorders(style, borders) {
  if (!borders) return;
  const applySide = (prop, ln) => {
    if (!ln) return;
    if (ln.none) {
      style[prop] = "none";
    } else if (ln.color) {
      style[prop] = `${ln.widthPx}px ${cssBorderStyle(ln.dash)} ${ln.color}`;
    }
  };
  applySide("borderLeft", borders.left);
  applySide("borderRight", borders.right);
  applySide("borderTop", borders.top);
  applySide("borderBottom", borders.bottom);
}

let uidCounter = 1;

/**
 * Render one slide into a DOM container at native slide pixel dimensions (`slideData.widthPx x slideData.heightPx`).
 * Caller scales the returned `.pptx-slide-surface` via CSS `transform: scale(...)`.
 */
export function renderSlideSurface(doc, deck, slideData, options = {}) {
  const {
    interactive = true,
    selectedPath = null,
    selectedPaths = null,
    selectedCell = null,
    highlightedPaths = null,
    hideTextForPath = null,
  } = options;

  const selList = selectedPaths
    ? Array.from(selectedPaths)
    : (selectedPath !== null ? [selectedPath] : []);
  const selSet = new Set(selList);

  const surface = doc.createElement("div");
  surface.className = "pptx-slide-surface";
  surface.style.width = `${slideData.widthPx}px`;
  surface.style.height = `${slideData.heightPx}px`;

  // Slide background
  if (slideData.background?.kind === "solid" || slideData.background?.kind === "gradient") {
    surface.style.background = slideData.background.css;
  } else if (slideData.background?.kind === "image" && slideData.background.mediaPath) {
    surface.style.backgroundColor = "#ffffff";
    void deck.getMediaUrl(slideData.background.mediaPath).then((url) => {
      if (url) {
        surface.style.backgroundImage = `url("${url}")`;
        surface.style.backgroundSize = "cover";
        surface.style.backgroundPosition = "center";
      }
    });
  } else {
    surface.style.background = "#ffffff";
  }

  const renderElementList = (list, targetParent, isBackgroundLayer) => {
    for (const el of list) {
      if (el.kind === "group") {
        // Render group container & children (flattened in slide coords for crisp display)
        const grpDiv = doc.createElement("div");
        grpDiv.className = "pptx-el pptx-group";
        if (interactive && !isBackgroundLayer && el.editable) {
          grpDiv.dataset.elemPath = el.path;
          grpDiv.dataset.elemKind = "group";
        }
        const gx = emuToPx(el.xfrm.x);
        const gy = emuToPx(el.xfrm.y);
        const gw = emuToPx(el.xfrm.cx);
        const gh = emuToPx(el.xfrm.cy);
        grpDiv.style.left = `${gx}px`;
        grpDiv.style.top = `${gy}px`;
        grpDiv.style.width = `${gw}px`;
        grpDiv.style.height = `${gh}px`;
        if (isBackgroundLayer) grpDiv.style.pointerEvents = "none";
        targetParent.appendChild(grpDiv);

        // Render children directly onto targetParent at their mapped slide coordinates
        renderElementList(el.children, targetParent, isBackgroundLayer);
        continue;
      }

      const x = emuToPx(el.xfrm.x);
      const y = emuToPx(el.xfrm.y);
      const w = emuToPx(el.xfrm.cx);
      const h = emuToPx(el.xfrm.cy);

      const node = doc.createElement("div");
      node.className = `pptx-el pptx-${el.kind}`;
      if (isBackgroundLayer) {
        node.classList.add("pptx-bg-el");
      } else if (interactive) {
        node.dataset.elemPath = el.path;
        node.dataset.elemKind = el.kind;
        if (el.editable) node.dataset.editable = "1";
      }
      if (highlightedPaths && highlightedPaths.has(el.path)) {
        node.classList.add("pptx-search-hit");
      }

      node.style.left = `${x}px`;
      node.style.top = `${y}px`;
      node.style.width = `${Math.max(1, w)}px`;
      node.style.height = `${Math.max(1, h)}px`;

      const transforms = [];
      if (el.xfrm.rot) transforms.push(`rotate(${el.xfrm.rot}deg)`);
      if (el.kind !== "connector") {
        if (el.xfrm.flipH) transforms.push("scaleX(-1)");
        if (el.xfrm.flipV) transforms.push("scaleY(-1)");
      }
      if (transforms.length > 0) {
        node.style.transform = transforms.join(" ");
        node.style.transformOrigin = "center center";
      }

      if (el.kind === "shape") {
        const isRectLike = el.prst === "rect" || el.prst === "roundRect";
        if (isRectLike) {
          if (el.fill?.kind === "solid" || el.fill?.kind === "gradient") {
            node.style.background = el.fill.css;
          } else if (el.fill?.kind === "image" && el.fill.mediaPath) {
            void deck.getMediaUrl(el.fill.mediaPath).then((url) => {
              if (url) {
                node.style.backgroundImage = `url("${url}")`;
                node.style.backgroundSize = "cover";
                node.style.backgroundPosition = "center";
              }
            });
          }
          applyBoxBorder(node.style, el.line);
          if (el.prst === "roundRect") {
            const adj = el.adjustValues?.adj ?? 16667;
            const radiusPx = Math.min(w, h) * (adj / 100000);
            node.style.borderRadius = `${Math.max(2, radiusPx)}px`;
          }
        } else {
          node.appendChild(buildPresetSvg(doc, el.prst, w, h, el.fill, el.line, uidCounter++));
        }

        if (el.txBody && hideTextForPath !== el.path) {
          node.appendChild(renderTxBodyDom(doc, el.txBody));
        }
      } else if (el.kind === "picture") {
        node.style.overflow = "hidden";
        applyBoxBorder(node.style, el.line);
        if (el.prst === "ellipse") node.style.borderRadius = "50%";
        else if (el.prst === "roundRect") node.style.borderRadius = "8px";

        const img = doc.createElement("img");
        img.className = "pptx-img";
        img.draggable = false;
        img.alt = el.name || "";
        if (el.srcRect && (el.srcRect.l || el.srcRect.t || el.srcRect.r || el.srcRect.b)) {
          const visW = Math.max(0.05, 1 - el.srcRect.l - el.srcRect.r);
          const visH = Math.max(0.05, 1 - el.srcRect.t - el.srcRect.b);
          img.style.position = "absolute";
          img.style.width = `${(1 / visW) * 100}%`;
          img.style.height = `${(1 / visH) * 100}%`;
          img.style.left = `${(-el.srcRect.l / visW) * 100}%`;
          img.style.top = `${(-el.srcRect.t / visH) * 100}%`;
          img.style.maxWidth = "none";
          img.style.maxHeight = "none";
        } else {
          img.style.width = "100%";
          img.style.height = "100%";
          img.style.objectFit = "fill";
        }
        img.addEventListener("error", () => {
          img.style.display = "none";
          node.classList.add("pptx-img-fallback");
          node.textContent = el.mediaPath ? el.mediaPath.split("/").pop() : "Image";
        });
        node.appendChild(img);
        if (el.mediaPath) {
          void deck.getMediaUrl(el.mediaPath).then((url) => {
            if (url) img.src = url;
          });
        }
      } else if (el.kind === "connector") {
        node.appendChild(buildConnectorSvg(doc, el, w, h, uidCounter++));
      } else if (el.kind === "table") {
        const tbl = doc.createElement("table");
        tbl.className = "pptx-table";
        const colgroup = doc.createElement("colgroup");
        for (const frac of el.table.colFractions) {
          const col = doc.createElement("col");
          col.style.width = `${(frac * 100).toFixed(3)}%`;
          colgroup.appendChild(col);
        }
        tbl.appendChild(colgroup);

        const tbody = doc.createElement("tbody");
        el.table.rows.forEach((row, rIdx) => {
          const tr = doc.createElement("tr");
          if (row.heightPx > 0) tr.style.height = `${row.heightPx}px`;
          row.cells.forEach((cell, cIdx) => {
            if (cell.hMerge || cell.vMerge) return;
            const td = doc.createElement("td");
            td.className = "pptx-td";
            if (interactive && !isBackgroundLayer) {
              td.dataset.elemPath = el.path;
              td.dataset.tableRow = String(rIdx);
              td.dataset.tableCol = String(cIdx);
              if (
                selectedCell &&
                selectedCell.elemPath === el.path &&
                selectedCell.row === rIdx &&
                selectedCell.col === cIdx
              ) {
                td.classList.add("pptx-td-selected");
              }
            }
            if (cell.gridSpan > 1) td.colSpan = cell.gridSpan;
            if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
            if (cell.fill?.kind === "solid" || cell.fill?.kind === "gradient") {
              td.style.background = cell.fill.css;
            }
            applyCellBorders(td.style, cell.borders);
            td.style.verticalAlign = cell.anchor === "t" ? "top" : cell.anchor === "b" ? "bottom" : "middle";
            td.style.padding = `${cell.paddingPx.top}px ${cell.paddingPx.right}px ${cell.paddingPx.bottom}px ${cell.paddingPx.left}px`;
            if (cell.txBody) {
              const inner = renderTxBodyDom(doc, cell.txBody);
              inner.style.padding = "0";
              td.appendChild(inner);
            }
            tr.appendChild(td);
          });
          tbody.appendChild(tr);
        });
        tbl.appendChild(tbody);
        node.appendChild(tbl);

        // Interactive column & row divider handles when this table is selected
        if (interactive && !isBackgroundLayer && selSet.has(el.path) && selList.length === 1) {
          let accX = 0;
          for (let c = 0; c < el.table.colFractions.length; c++) {
            accX += el.table.colFractions[c] * w;
            const colHandle = doc.createElement("div");
            colHandle.className = "pptx-col-resizer";
            colHandle.style.left = `${accX}px`;
            colHandle.dataset.elemPath = el.path;
            colHandle.dataset.tableColResize = String(c);
            node.appendChild(colHandle);
          }
          const totalRowPx = el.table.rows.reduce((s, r) => s + (r.heightPx || 24), 0) || 1;
          let accY = 0;
          for (let r = 0; r < el.table.rows.length; r++) {
            accY += ((el.table.rows[r].heightPx || 24) / totalRowPx) * h;
            const rowHandle = doc.createElement("div");
            rowHandle.className = "pptx-row-resizer";
            rowHandle.style.top = `${accY}px`;
            rowHandle.dataset.elemPath = el.path;
            rowHandle.dataset.tableRowResize = String(r);
            node.appendChild(rowHandle);
          }
        }
      }

      targetParent.appendChild(node);
    }
  };

  // Master & Layout static layer
  if (slideData.backgroundElements.length > 0) {
    renderElementList(slideData.backgroundElements, surface, true);
  }
  // Editable slide elements layer
  renderElementList(slideData.elements, surface, false);

  // Selection box(es) + 8 resize handles (single) or multi-select outlines + bounding box
  if (interactive && selList.length > 0) {
    const selectedEls = selList
      .map((p) => findElementByPath(slideData.elements, p))
      .filter(Boolean);

    if (selectedEls.length === 1) {
      const selectedEl = selectedEls[0];
      const box = doc.createElement("div");
      box.className = "pptx-selection-box";
      box.dataset.elemPath = selectedEl.path;
      box.style.left = `${emuToPx(selectedEl.xfrm.x)}px`;
      box.style.top = `${emuToPx(selectedEl.xfrm.y)}px`;
      box.style.width = `${Math.max(4, emuToPx(selectedEl.xfrm.cx))}px`;
      box.style.height = `${Math.max(4, emuToPx(selectedEl.xfrm.cy))}px`;

      if (selectedEl.editable) {
        for (const dir of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) {
          const handle = doc.createElement("div");
          handle.className = `pptx-handle pptx-handle-${dir}`;
          handle.dataset.resizeDir = dir;
          box.appendChild(handle);
        }
      }
      surface.appendChild(box);
    } else if (selectedEls.length > 1) {
      let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
      for (const el of selectedEls) {
        const x = emuToPx(el.xfrm.x);
        const y = emuToPx(el.xfrm.y);
        const w = Math.max(4, emuToPx(el.xfrm.cx));
        const h = Math.max(4, emuToPx(el.xfrm.cy));
        minX = Math.min(minX, x);
        minY = Math.min(minY, y);
        maxX = Math.max(maxX, x + w);
        maxY = Math.max(maxY, y + h);

        const itemBox = doc.createElement("div");
        itemBox.className = "pptx-selection-box pptx-selection-multi-item";
        itemBox.dataset.elemPath = el.path;
        itemBox.style.left = `${x}px`;
        itemBox.style.top = `${y}px`;
        itemBox.style.width = `${w}px`;
        itemBox.style.height = `${h}px`;
        surface.appendChild(itemBox);
      }
      const groupBox = doc.createElement("div");
      groupBox.className = "pptx-selection-group-bounds";
      groupBox.style.left = `${minX}px`;
      groupBox.style.top = `${minY}px`;
      groupBox.style.width = `${Math.max(4, maxX - minX)}px`;
      groupBox.style.height = `${Math.max(4, maxY - minY)}px`;
      surface.appendChild(groupBox);
    }
  }

  return surface;
}

export function findElementByPath(elements, targetPath) {
  for (const el of elements) {
    if (el.path === targetPath) return el;
    if (el.kind === "group" && el.children) {
      const found = findElementByPath(el.children, targetPath);
      if (found) return found;
    }
  }
  return null;
}
