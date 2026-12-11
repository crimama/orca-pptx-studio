/**
 * Namespace-safe XML DOM helpers and OOXML path/unit utilities.
 * Works in browser frames (DOMParser/XMLSerializer) and accepts custom implementations in Node tests.
 */

export const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";

/** 1 inch = 914400 EMU, 1 px (at 96 DPI) = 9525 EMU, 1 pt = 12700 EMU */
export const EMU_PER_PX = 9525;
export const EMU_PER_PT = 12700;

export function emuToPx(emu) {
  return (Number(emu) || 0) / EMU_PER_PX;
}

export function pxToEmu(px) {
  return Math.round((Number(px) || 0) * EMU_PER_PX);
}

export function defaultParseXml(xmlText) {
  if (typeof DOMParser !== "function") {
    throw new Error("DOMParser is unavailable; pass parseXml option in non-browser environments.");
  }
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, "application/xml");
  const parseErr = doc.getElementsByTagName("parsererror")[0];
  if (parseErr) {
    throw new Error(`XML parse error: ${parseErr.textContent || "invalid XML"}`);
  }
  return doc;
}

export function defaultSerializeXml(doc) {
  if (typeof XMLSerializer !== "function") {
    throw new Error("XMLSerializer is unavailable; pass serializeXml option in non-browser environments.");
  }
  let xml = new XMLSerializer().serializeToString(doc);
  if (!xml.startsWith("<?xml")) {
    xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml}`;
  }
  return xml;
}

export function localName(node) {
  if (!node) return "";
  if (node.localName) return node.localName;
  const name = node.nodeName || node.tagName || "";
  const idx = name.indexOf(":");
  return idx >= 0 ? name.slice(idx + 1) : name;
}

/** Direct element children matching optional localName. */
export function children(node, name = null) {
  if (!node || !node.childNodes) return [];
  const out = [];
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i];
    if (ch.nodeType !== 1) continue;
    if (!name || localName(ch) === name) out.push(ch);
  }
  return out;
}

/** First direct element child matching localName. */
export function child(node, name) {
  if (!node || !node.childNodes) return null;
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i];
    if (ch.nodeType === 1 && localName(ch) === name) return ch;
  }
  return null;
}

/** Depth-first descendants matching localName. */
export function descendants(node, name) {
  const out = [];
  if (!node) return out;
  const walk = (curr) => {
    if (!curr || !curr.childNodes) return;
    for (let i = 0; i < curr.childNodes.length; i++) {
      const ch = curr.childNodes[i];
      if (ch.nodeType !== 1) continue;
      if (localName(ch) === name) out.push(ch);
      walk(ch);
    }
  };
  walk(node);
  return out;
}

/** First descendant matching localName. */
export function findFirst(node, name) {
  if (!node || !node.childNodes) return null;
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i];
    if (ch.nodeType !== 1) continue;
    if (localName(ch) === name) return ch;
    const found = findFirst(ch, name);
    if (found) return found;
  }
  return null;
}

/** Attribute lookup supporting both unqualified and namespace-prefixed attributes (e.g. r:embed / r:id). */
export function attr(node, name) {
  if (!node || !node.getAttribute) return null;
  const direct = node.getAttribute(name);
  if (direct !== null && direct !== undefined) return direct;
  const colonIdx = name.indexOf(":");
  if (colonIdx >= 0) {
    const prefix = name.slice(0, colonIdx);
    const local = name.slice(colonIdx + 1);
    if (typeof node.getAttributeNS === "function") {
      const ns = prefix === "r" ? NS_R : prefix === "a" ? NS_A : prefix === "p" ? NS_P : null;
      if (ns) {
        const nsVal = node.getAttributeNS(ns, local);
        if (nsVal !== null && nsVal !== undefined && nsVal !== "") return nsVal;
      }
    }
    if (node.attributes) {
      for (let i = 0; i < node.attributes.length; i++) {
        const a = node.attributes[i];
        if (a.name === name || (a.prefix === prefix && a.localName === local)) return a.value;
      }
    }
    return null;
  }
  if (node.attributes) {
    for (let i = 0; i < node.attributes.length; i++) {
      const a = node.attributes[i];
      if (a.name === name || (!a.prefix && a.localName === name)) return a.value;
    }
  }
  return null;
}

export function numAttr(node, name, fallback = null) {
  const v = attr(node, name);
  if (v === null || v === "") return fallback;
  const n = Number(v);
  return Number.isFinite(n) ? n : fallback;
}

export function boolAttr(node, name, fallback = null) {
  const v = attr(node, name);
  if (v === null || v === "") return fallback;
  if (v === "1" || v === "true") return true;
  if (v === "0" || v === "false") return false;
  return fallback;
}

/** Create an XML element with namespace when supported by document. */
export function createEl(doc, ns, qualifiedName) {
  if (typeof doc.createElementNS === "function") {
    return doc.createElementNS(ns, qualifiedName);
  }
  return doc.createElement(qualifiedName);
}

/** Resolve an OOXML relationship target relative to a source part path (e.g. `ppt/slides/slide1.xml`). */
export function resolvePartPath(basePartPath, target) {
  if (!target) return "";
  if (target.startsWith("/")) return target.slice(1);
  const slash = basePartPath.lastIndexOf("/");
  const baseDir = slash >= 0 ? basePartPath.slice(0, slash) : "";
  const combined = baseDir ? `${baseDir}/${target}` : target;
  const parts = combined.split("/");
  const stack = [];
  for (const seg of parts) {
    if (!seg || seg === ".") continue;
    if (seg === "..") stack.pop();
    else stack.push(seg);
  }
  return stack.join("/");
}

/** Build the `.rels` path for a given OOXML part path. */
export function relsPathFor(partPath) {
  const slash = partPath.lastIndexOf("/");
  if (slash < 0) return `_rels/${partPath}.rels`;
  const dir = partPath.slice(0, slash);
  const file = partPath.slice(slash + 1);
  return `${dir}/_rels/${file}.rels`;
}

/** Parse a `.rels` XML document into a Map<rId, { id, type, target, resolvedTarget, targetMode }>. */
export function parseRelsDoc(relsDoc, basePartPath) {
  const map = new Map();
  if (!relsDoc) return map;
  const root = relsDoc.documentElement || relsDoc;
  for (const rel of descendants(root, "Relationship")) {
    const id = attr(rel, "Id");
    const type = attr(rel, "Type") || "";
    const target = attr(rel, "Target") || "";
    const targetMode = attr(rel, "TargetMode") || "";
    if (!id) continue;
    map.set(id, {
      id,
      type,
      target,
      targetMode,
      resolvedTarget: targetMode === "External" ? target : resolvePartPath(basePartPath, target),
    });
  }
  return map;
}

/** Remove all element children matching any localName in `names`. */
export function removeChildren(node, names) {
  if (!node) return;
  const set = new Set(Array.isArray(names) ? names : [names]);
  for (const ch of children(node)) {
    if (set.has(localName(ch))) {
      node.removeChild(ch);
    }
  }
}

/** Mime type helper for embedded media files. */
export function mediaMimeType(path) {
  const ext = String(path || "").split(".").pop()?.toLowerCase() || "";
  switch (ext) {
    case "png": return "image/png";
    case "jpg":
    case "jpeg": return "image/jpeg";
    case "gif": return "image/gif";
    case "svg": return "image/svg+xml";
    case "webp": return "image/webp";
    case "bmp": return "image/bmp";
    case "ico": return "image/x-icon";
    case "tif":
    case "tiff": return "image/tiff";
    case "emf": return "image/x-emf";
    case "wmf": return "image/x-wmf";
    default: return "application/octet-stream";
  }
}
