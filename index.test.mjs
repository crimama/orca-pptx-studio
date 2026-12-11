import assert from "node:assert/strict";
import test from "node:test";
import { JSZip } from "./editor/vendor/jszip.mjs";
import { PptxDeck, txBodyPlainText } from "./editor/ooxml/model.mjs";
import { resolveColorElement } from "./editor/ooxml/colors.mjs";
import { resolveCssFont } from "./editor/render.mjs";

/* --------------------------------------------------------------------------
 * Minimal zero-dependency XML DOM for Node.js unit testing
 * (In Orca's browser frame, native DOMParser & XMLSerializer are used.)
 * -------------------------------------------------------------------------- */

function unescapeXml(s) {
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function escapeXml(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function escapeAttr(s) {
  return escapeXml(s).replace(/"/g, "&quot;");
}

class MiniNode {
  constructor(nodeType, nodeName, doc) {
    this.nodeType = nodeType;
    this.nodeName = nodeName;
    this.tagName = nodeName;
    const colon = nodeName.indexOf(":");
    this.prefix = colon >= 0 ? nodeName.slice(0, colon) : null;
    this.localName = colon >= 0 ? nodeName.slice(colon + 1) : nodeName;
    this.ownerDocument = doc;
    this.parentNode = null;
    this.childNodes = [];
    this._attrs = [];
    this._text = "";
  }
  get attributes() { return this._attrs; }
  get firstChild() { return this.childNodes[0] || null; }
  get nextSibling() {
    if (!this.parentNode) return null;
    const i = this.parentNode.childNodes.indexOf(this);
    return i >= 0 ? this.parentNode.childNodes[i + 1] || null : null;
  }
  get textContent() {
    if (this.nodeType === 3) return this._text;
    return this.childNodes.map((c) => c.textContent).join("");
  }
  set textContent(v) {
    if (this.nodeType === 3) {
      this._text = String(v);
      return;
    }
    this.childNodes = [];
    if (v !== "" && v !== null && v !== undefined) {
      const t = new MiniNode(3, "#text", this.ownerDocument);
      t._text = String(v);
      t.parentNode = this;
      this.childNodes.push(t);
    }
  }
  getAttribute(name) {
    const found = this._attrs.find((a) => a.name === name);
    return found ? found.value : null;
  }
  setAttribute(name, value) {
    const str = String(value);
    const existing = this._attrs.find((a) => a.name === name);
    if (existing) {
      existing.value = str;
    } else {
      const colon = name.indexOf(":");
      this._attrs.push({
        name,
        prefix: colon >= 0 ? name.slice(0, colon) : null,
        localName: colon >= 0 ? name.slice(colon + 1) : name,
        value: str,
      });
    }
  }
  setAttributeNS(_ns, qualifiedName, value) {
    this.setAttribute(qualifiedName, value);
  }
  removeAttribute(name) {
    this._attrs = this._attrs.filter((a) => a.name !== name);
  }
  appendChild(child) {
    if (child.parentNode) child.parentNode.removeChild(child);
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }
  insertBefore(child, ref) {
    if (!ref) return this.appendChild(child);
    if (child.parentNode) child.parentNode.removeChild(child);
    const idx = this.childNodes.indexOf(ref);
    if (idx < 0) return this.appendChild(child);
    child.parentNode = this;
    this.childNodes.splice(idx, 0, child);
    return child;
  }
  removeChild(child) {
    const idx = this.childNodes.indexOf(child);
    if (idx >= 0) {
      this.childNodes.splice(idx, 1);
      child.parentNode = null;
    }
    return child;
  }
  cloneNode(deep = false) {
    const copy = new MiniNode(this.nodeType, this.nodeName, this.ownerDocument);
    copy._text = this._text;
    copy._attrs = this._attrs.map((a) => ({ ...a }));
    if (deep) {
      for (const ch of this.childNodes) {
        copy.appendChild(ch.cloneNode(true));
      }
    }
    return copy;
  }
}

function parseMiniXml(xmlText) {
  const doc = {
    documentElement: null,
    createElement(name) { return new MiniNode(1, name, doc); },
    createElementNS(_ns, name) { return new MiniNode(1, name, doc); },
  };
  const stack = [];
  const tokenRe = /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<\/([A-Za-z0-9_.:-]+)\s*>|<([A-Za-z0-9_.:-]+)([^>]*?)(\/?)>|([^<]+)/g;
  let match;
  while ((match = tokenRe.exec(xmlText)) !== null) {
    if (match[0].startsWith("<?") || match[0].startsWith("<!--")) continue;
    if (match[1]) {
      stack.pop();
    } else if (match[2]) {
      const el = new MiniNode(1, match[2], doc);
      const attrStr = match[3] || "";
      const attrRe = /([A-Za-z0-9_.:-]+)\s*=\s*"([^"]*)"/g;
      let am;
      while ((am = attrRe.exec(attrStr)) !== null) {
        el.setAttribute(am[1], unescapeXml(am[2]));
      }
      if (stack.length > 0) stack[stack.length - 1].appendChild(el);
      else doc.documentElement = el;
      if (!match[4]) stack.push(el);
    } else if (match[5] !== undefined && stack.length > 0) {
      const text = unescapeXml(match[5]);
      if (text.length > 0) {
        const t = new MiniNode(3, "#text", doc);
        t._text = text;
        stack[stack.length - 1].appendChild(t);
      }
    }
  }
  return doc;
}

function serializeMiniNode(node) {
  if (node.nodeType === 3) return escapeXml(node._text);
  const attrs = node._attrs.map((a) => ` ${a.name}="${escapeAttr(a.value)}"`).join("");
  if (node.childNodes.length === 0) return `<${node.nodeName}${attrs}/>`;
  return `<${node.nodeName}${attrs}>${node.childNodes.map(serializeMiniNode).join("")}</${node.nodeName}>`;
}

function serializeMiniXml(doc) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serializeMiniNode(doc.documentElement)}`;
}

const xmlCodec = { parseXml: parseMiniXml, serializeXml: serializeMiniXml };

async function makeSamplePptxBytes() {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`);

  zip.file("ppt/presentation.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId1"/>
    <p:sldId id="257" r:id="rId2"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>`);

  zip.file("ppt/_rels/presentation.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>`);

  zip.file("ppt/slides/slide1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="457200"/><a:ext cx="8000000" cy="1000000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:pPr algn="l"/><a:r><a:rPr lang="ko-KR" sz="3200" b="1"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr><a:t>초기 제목</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="3" name="Table 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="914400" y="2000000"/><a:ext cx="6000000" cy="2000000"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
          <a:tbl>
            <a:tblGrid><a:gridCol w="3000000"/><a:gridCol w="3000000"/></a:tblGrid>
            <a:tr h="1000000">
              <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>항목</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>수치</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
            </a:tr>
          </a:tbl>
        </a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`);

  zip.file("ppt/slides/slide2.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide 2 Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="5000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2000"/><a:t>두 번째 슬라이드</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`);

  const u8 = await zip.generateAsync({ type: "uint8array" });
  return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
}

test("resolves DrawingML colors with schemeClr and modifiers", () => {
  const doc = parseMiniXml(`<a:schemeClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="accent1"><a:alpha val="50000"/></a:schemeClr>`);
  const css = resolveColorElement(doc.documentElement, { accent1: "2563EB" });
  assert.equal(css, "rgba(37, 99, 235, 0.5)");
});

test("maps Korean NanumSquare font weight variants cleanly", () => {
  const eb = resolveCssFont("NanumSquare ExtraBold", false);
  assert.equal(eb.fontWeight, 800);
  assert.ok(eb.fontFamily.includes("NanumSquareOTFEB00"));
});

test("loads PPTX, edits text/table/transform/style/notes/slides, and round-trips losslessly", async () => {
  const bytes = await makeSamplePptxBytes();
  const deck = await PptxDeck.load(bytes, xmlCodec);
  assert.equal(deck.slideCount, 2);

  // Edit title text while preserving run formatting (32pt bold #112233)
  assert.equal(deck.updateShapeText(0, "0", "수정된 제목\n부제목"), true);
  let s0 = deck.getSlideData(0);
  assert.equal(txBodyPlainText(s0.elements[0].txBody), "수정된 제목\n부제목");
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].fontSizePt, 32);
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].bold, true);
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].color, "#112233");

  // Edit table cell
  assert.equal(deck.updateTableCellText(0, "1", 0, 1, "98.5%"), true);
  s0 = deck.getSlideData(0);
  assert.equal(txBodyPlainText(s0.elements[1].table.rows[0].cells[1].txBody), "98.5%");

  // Move & resize shape
  assert.equal(deck.updateElementTransform(0, "0", { x: 1000000, y: 600000, cx: 9000000, cy: 1200000 }), true);
  s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].xfrm.x, 1000000);
  assert.equal(s0.elements[0].xfrm.cx, 9000000);

  // Update shape style
  assert.equal(deck.updateElementStyle(0, "0", { fillColor: "#FEF3C7", fontSizePt: 28, italic: true }), true);
  s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].fill.color, "#fef3c7");
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].fontSizePt, 28);
  assert.equal(s0.elements[0].txBody.paragraphs[0].runs[0].italic, true);

  // Add shape, duplicate, and undo snapshot test
  const snapBeforeAdd = deck.captureXmlSnapshot();
  const addedPath = deck.addShape(0, { kind: "textbox", text: "추가 메모" });
  assert.equal(addedPath, "2");
  assert.equal(deck.getSlideData(0).elements.length, 3);
  deck.restoreXmlSnapshot(snapBeforeAdd);
  assert.equal(deck.getSlideData(0).elements.length, 2);

  // Speaker notes creation & update
  assert.equal(deck.updateNotesText(0, "발표자 핵심 포인트"), true);
  assert.equal(deck.getSlideData(0).notesText, "발표자 핵심 포인트");

  // Slide management: duplicate, reorder, hide
  const dupIdx = deck.duplicateSlide(1);
  assert.equal(dupIdx, 2);
  assert.equal(deck.slideCount, 3);
  assert.equal(deck.toggleHideSlide(2), true);
  assert.equal(deck.getSlideData(2).hidden, true);
  assert.equal(deck.reorderSlide(0, 1), true);

  // Search across slides and notes
  const hits = deck.search("발표자 핵심");
  assert.equal(hits.length, 1);
  assert.equal(hits[0].kind, "notes");
  assert.equal(hits[0].slideIndex, 1);

  // Round-trip export & reload
  const exported = await deck.exportBytes();
  const reloaded = await PptxDeck.load(exported, xmlCodec);
  assert.equal(reloaded.slideCount, 3);
  assert.equal(txBodyPlainText(reloaded.getSlideData(1).elements[0].txBody), "수정된 제목\n부제목");
  assert.equal(reloaded.getSlideData(1).notesText, "발표자 핵심 포인트");
  assert.equal(reloaded.getSlideData(2).hidden, true);
});
