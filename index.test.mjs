import assert from "node:assert/strict";
import test from "node:test";
import { JSZip } from "./editor/vendor/jszip.mjs";
import { PptxDeck, txBodyPlainText } from "./editor/ooxml/model.mjs";
import { DocxDocument } from "./editor/ooxml/docx-model.mjs";
import { XlsxWorkbook } from "./editor/ooxml/xlsx-model.mjs";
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
  const root = doc.documentElement || doc;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serializeMiniNode(root)}`;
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

test("PPTX supports connectors, tables, image embedding, background, rotation, copy/paste across slides", async () => {
  const bytes = await makeSamplePptxBytes();
  const deck = await PptxDeck.load(bytes, xmlCodec);

  // Add arrow connector, table, and image
  const arrowPath = deck.addConnector(0, { tailEnd: "triangle", strokeColor: "#2563EB", strokeWidthPt: 2.5 });
  assert.ok(arrowPath);
  const tblPath = deck.addTable(0, { rows: 2, cols: 2 });
  assert.ok(tblPath);
  assert.equal(deck.addTableRow(0, tblPath), true);
  assert.equal(deck.addTableCol(0, tblPath), true);
  let s0 = deck.getSlideData(0);
  const addedTbl = s0.elements.find((e) => e.path === tblPath);
  assert.equal(addedTbl.table.rows.length, 3);
  assert.equal(addedTbl.table.rows[0].cells.length, 3);
  assert.equal(deck.deleteTableRow(0, tblPath), true);
  assert.equal(deck.deleteTableCol(0, tblPath), true);

  // Embed 1x1 PNG image
  const tinyPng = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]);
  const picPath = deck.addImage(0, { bytes: tinyPng, mimeType: "image/png", widthPx: 200, heightPx: 100 });
  assert.ok(picPath);

  // Background color, font family, strike, bullet, valign, rotation, align center
  assert.equal(deck.setSlideBackground(0, "#F8FAFC"), true);
  assert.equal(
    deck.updateElementStyle(0, "0", {
      fontFamily: "NanumSquare ExtraBold",
      strike: true,
      bullet: true,
      valign: "ctr",
      rotation: 15,
      fillColor: "#FFFFFF",
      fillOpacity: 0.5,
      strokeColor: "#0F172A",
      strokeDash: "dash",
    }),
    true,
  );
  assert.equal(deck.alignElementOnSlide(0, "0", "centerH"), true);

  // Copy shape from slide 0 and paste onto slide 1
  const clip = deck.copyElement(0, "0");
  assert.ok(clip?.xml);
  const pastedPath = deck.pasteElement(1, clip);
  assert.ok(pastedPath);

  const exported = await deck.exportBytes();
  const reloaded = await PptxDeck.load(exported, xmlCodec);
  const rs0 = reloaded.getSlideData(0);
  assert.equal(rs0.background.color, "#f8fafc");
  assert.equal(rs0.elements[0].xfrm.rot, 15);
  assert.equal(rs0.elements[0].txBody.anchor, "ctr");
  assert.equal(rs0.elements[0].txBody.paragraphs[0].bullet, "•");
  assert.equal(rs0.elements[0].txBody.paragraphs[0].runs[0].strike, true);
  assert.equal(reloaded.getSlideData(1).elements.length, 2);
});

test("DOCX loads, resolves styles, edits paragraphs and tables, and round-trips losslessly", async () => {
  const zip = new JSZip();
  zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
</w:styles>`);
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>연구 개요</w:t></w:r></w:p>
    <w:p><w:r><w:t>초기 본문</w:t></w:r></w:p>
    <w:sectPr/>
  </w:body>
</w:document>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });

  const doc = await DocxDocument.load(bytes, xmlCodec);
  assert.equal(doc.getBlocks().length, 2);
  assert.equal(doc.getOutline().length, 1);
  assert.equal(doc.getOutline()[0].text, "연구 개요");

  assert.equal(doc.updateParagraphText(1, "수정된 본문 내용"), true);
  assert.equal(doc.updateParagraphStyle(1, { bold: true, align: "center", fontSizePt: 14, color: "#2563EB" }), true);
  const newP = doc.insertParagraph(1, { text: "추가 문단", headingLevel: 1 });
  assert.equal(newP, 2);
  const tblIdx = doc.insertTable(2, { rows: 2, cols: 2 });
  assert.equal(tblIdx, 3);
  assert.equal(doc.updateTableCellText(tblIdx, 1, 0, "데이터 A"), true);
  assert.equal(doc.addTableRow(tblIdx), true);

  assert.equal(doc.search("데이터 A").length, 1);

  const exported = await doc.exportBytes();
  const reloaded = await DocxDocument.load(exported, xmlCodec);
  const blocks = reloaded.getBlocks();
  assert.equal(blocks.length, 4);
  assert.equal(blocks[1].plainText, "수정된 본문 내용");
  assert.equal(blocks[1].align, "center");
  assert.equal(blocks[3].kind, "table");
  assert.equal(blocks[3].rows.length, 3);
  assert.equal(blocks[3].rows[1].cells[0].plainText, "데이터 A");
});

test("XLSX loads, evaluates formulas, edits cells/rows/sheets, and round-trips losslessly", async () => {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="요약" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  zip.file("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>항목</t></si><si><t>점수</t></si></sst>`);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>모델1</t></is></c><c r="B2"><v>80</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>모델2</t></is></c><c r="B3"><v>95</v></c></row>
  </sheetData>
</worksheet>`);
  const bytes = await zip.generateAsync({ type: "uint8array" });

  const wb = await XlsxWorkbook.load(bytes, xmlCodec);
  assert.equal(wb.sheetCount, 1);
  assert.equal(wb.getSheetData(0).cells.get("0,0").display, "항목");

  // Edit cells including SUM formula & text
  assert.equal(wb.setCellValue(0, 3, 0, "합계"), true);
  assert.equal(wb.setCellValue(0, 3, 1, "=SUM(B2:B3)"), true);
  assert.equal(wb.getSheetData(0).cells.get("3,1").display, "175");
  assert.equal(wb.getSheetData(0).cells.get("3,1").raw, "=SUM(B2:B3)");

  // Add and rename sheet
  const s2 = wb.addSheet("결과");
  assert.equal(s2, 1);
  assert.equal(wb.renameSheet(s2, "실험결과"), true);
  assert.equal(wb.setCellValue(s2, 0, 0, "완료"), true);
  assert.equal(wb.search("완료").length, 1);

  const exported = await wb.exportBytes();
  const reloaded = await XlsxWorkbook.load(exported, xmlCodec);
  assert.equal(reloaded.sheetCount, 2);
  assert.equal(reloaded.sheets[1].name, "실험결과");
  assert.equal(reloaded.getSheetData(0).cells.get("3,1").display, "175");
  assert.equal(reloaded.getSheetData(1).cells.get("0,0").display, "완료");
});

test("v0.3.0: PPTX multi-select move/align/delete, line spacing, table col/row resize, and cell alignment", async () => {
  const bytes = await makeSamplePptxBytes();
  const deck = await PptxDeck.load(bytes, xmlCodec);

  // Add a 2nd shape so we have multiple top-level shapes + table
  const p2 = deck.addShape(0, { kind: "rect", x: 3000000, y: 1200000, cx: 2000000, cy: 800000, text: "박스" });
  assert.equal(p2, "2");

  // Multi-select move
  assert.equal(deck.moveElements(0, ["0", "2"], 100000, 50000), true);
  let s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].xfrm.x, 1014400);
  assert.equal(s0.elements[2].xfrm.x, 3100000);

  // Multi-select align left
  assert.equal(deck.alignElements(0, ["0", "2"], "left"), true);
  s0 = deck.getSlideData(0);
  assert.equal(s0.elements[0].xfrm.x, s0.elements[2].xfrm.x);

  // Line spacing on shape
  assert.equal(deck.updateElementStyle(0, "0", { lineHeight: 1.5 }), true);

  // Table cell alignment, line spacing, fill, and col/row resizing on element "1"
  assert.equal(
    deck.updateTableCellStyle(0, "1", 0, 0, {
      align: "ctr",
      valign: "b",
      lineHeight: 1.4,
      fillColor: "#FEF08A",
    }),
    true,
  );
  assert.equal(deck.resizeTableCol(0, "1", 0, 500000), true);
  assert.equal(deck.setTableRowHeight(0, "1", 0, 1200000), true);

  // Multi-select duplicate & delete
  const dups = deck.duplicateElements(0, ["0", "2"]);
  assert.equal(dups.length, 2);
  assert.equal(deck.deleteElements(0, dups), true);

  const exported = await deck.exportBytes();
  const reloaded = await PptxDeck.load(exported, xmlCodec);
  const rs0 = reloaded.getSlideData(0);
  assert.equal(rs0.elements[0].txBody.paragraphs[0].lineHeight, 1.5);
  const tbl = rs0.elements[1].table;
  assert.equal(tbl.colWidthsEmu[0], 3500000);
  assert.equal(tbl.colWidthsEmu[1], 2500000);
  assert.equal(tbl.rows[0].heightEmu, 1200000);
  const c00 = tbl.rows[0].cells[0];
  assert.equal(c00.anchor, "b");
  assert.equal(c00.fill.color, "#fef08a");
  assert.equal(c00.txBody.paragraphs[0].align, "ctr");
  assert.equal(c00.txBody.paragraphs[0].lineHeight, 1.4);
});

test("v0.3.0: DOCX line spacing, cell alignment, table sizing & XLSX col/row resize and cell alignment", async () => {
  // DOCX check
  const dZip = new JSZip();
  dZip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>문단</w:t></w:r></w:p>
    <w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:r><w:t>셀</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>셀2</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr/>
  </w:body>
</w:document>`);
  const dDoc = await DocxDocument.load(await dZip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(dDoc.updateParagraphStyle(0, { lineHeight: 1.5 }), true);
  assert.equal(dDoc.updateTableCellStyle(1, 0, 0, { align: "center", valign: "bottom", lineHeight: 1.3 }), true);
  assert.equal(dDoc.setTableColWidth(1, 0, 240), true);
  assert.equal(dDoc.setTableRowHeight(1, 0, 48), true);
  const dReload = await DocxDocument.load(await dDoc.exportBytes(), xmlCodec);
  const dBlocks = dReload.getBlocks();
  assert.equal(dBlocks[0].lineHeight, 1.5);
  assert.equal(dBlocks[1].colWidthsPx[0], 240);
  assert.equal(dBlocks[1].rows[0].heightPx, 48);
  assert.equal(dBlocks[1].rows[0].cells[0].align, "center");
  assert.equal(dBlocks[1].rows[0].cells[0].valign, "bottom");

  // XLSX check
  const xZip = new JSZip();
  xZip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`);
  xZip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`);
  xZip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Hello</t></is></c></row></sheetData>
</worksheet>`);
  const wb = await XlsxWorkbook.load(await xZip.generateAsync({ type: "uint8array" }), xmlCodec);
  assert.equal(wb.setColWidth(0, 0, 180), true);
  assert.equal(wb.setRowHeight(0, 0, 44), true);
  assert.equal(wb.setCellAlignment(0, 0, 0, { horizontal: "center", vertical: "bottom" }), true);
  const wbReload = await XlsxWorkbook.load(await wb.exportBytes(), xmlCodec);
  const sData = wbReload.getSheetData(0);
  assert.ok(sData.colWidthsPx.get(0) >= 175 && sData.colWidthsPx.get(0) <= 185);
  assert.ok(sData.rowHeightsPx.get(0) >= 42 && sData.rowHeightsPx.get(0) <= 46);
  assert.equal(sData.cells.get("0,0").style.align, "center");
  assert.equal(sData.cells.get("0,0").style.valign, "bottom");
});
