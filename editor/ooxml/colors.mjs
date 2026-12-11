/**
 * DrawingML color and fill resolution (srgbClr, schemeClr, prstClr, sysClr,
 * tint/shade/lumMod/lumOff/satMod/alpha modifiers, solidFill, gradFill).
 */

import { attr, child, children, localName, numAttr } from "./xml-util.mjs";

const PRESET_COLORS = Object.freeze({
  aliceBlue: "F0F8FF", antiqueWhite: "FAEBD7", aqua: "00FFFF", aquamarine: "7FFFD4",
  azure: "F0FFFF", beige: "F5F5DC", bisque: "FFE4C4", black: "000000",
  blanchedAlmond: "FFEBCD", blue: "0000FF", blueViolet: "8A2BE2", brown: "A52A2A",
  burlyWood: "DEB887", cadetBlue: "5F9EA0", chartreuse: "7FFF00", chocolate: "D2691E",
  coral: "FF7F50", cornflowerBlue: "6495ED", cornsilk: "FFF8DC", crimson: "DC143C",
  cyan: "00FFFF", darkBlue: "00008B", darkCyan: "008B8B", darkGoldenrod: "B8860B",
  darkGray: "A9A9A9", darkGreen: "006400", darkKhaki: "BDB76B", darkMagenta: "8B008B",
  darkOliveGreen: "556B2F", darkOrange: "FF8C00", darkOrchid: "9932CC", darkRed: "8B0000",
  darkSalmon: "E9967A", darkSeaGreen: "8FBC8F", darkSlateBlue: "483D8B", darkSlateGray: "2F4F4F",
  darkTurquoise: "00CED1", darkViolet: "9400D3", deepPink: "FF1493", deepSkyBlue: "00BFFF",
  dimGray: "696969", dkBlue: "00008B", dkCyan: "008B8B", dkGray: "A9A9A9",
  dkGreen: "006400", dkMagenta: "8B008B", dkRed: "8B0000", dkYellow: "808000",
  dodgerBlue: "1E90FF", firebrick: "B22222", floralWhite: "FFFAF0", forestGreen: "228B22",
  fuchsia: "FF00FF", gainsboro: "DCDCDC", ghostWhite: "F8F8FF", gold: "FFD700",
  goldenrod: "DAA520", gray: "808080", green: "008000", greenYellow: "ADFF2F",
  honeydew: "F0FFF0", hotPink: "FF69B4", indianRed: "CD5C5C", indigo: "4B0082",
  ivory: "FFFFF0", khaki: "F0E68C", lavender: "E6E6FA", lavenderBlush: "FFF0F5",
  lawnGreen: "7CFC00", lemonChiffon: "FFFACD", lightBlue: "ADD8E6", lightCoral: "F08080",
  lightCyan: "E0FFFF", lightGoldenrodYellow: "FAFAD2", lightGray: "D3D3D3", lightGreen: "90EE90",
  lightPink: "FFB6C1", lightSalmon: "FFA07A", lightSeaGreen: "20B2AA", lightSkyBlue: "87CEFA",
  lightSlateGray: "778899", lightSteelBlue: "B0C4DE", lightYellow: "FFFFE0", lime: "00FF00",
  limeGreen: "32CD32", linen: "FAF0E6", ltBlue: "ADD8E6", ltGray: "D3D3D3",
  ltGreen: "90EE90", ltYellow: "FFFFE0", magenta: "FF00FF", maroon: "800000",
  medAquamarine: "66CDAA", medBlue: "0000CD", medOrchid: "BA55D3", medPurple: "9370DB",
  medSeaGreen: "3CB371", medSlateBlue: "7B68EE", medSpringGreen: "00FA9A", medTurquoise: "48D1CC",
  medVioletRed: "C71585", midnightBlue: "191970", mintCream: "F5FFFA", mistyRose: "FFE4E1",
  moccasin: "FFE4B5", navajoWhite: "FFDEAD", navy: "000080", oldLace: "FDF5E6",
  olive: "808000", oliveDrab: "6B8E23", orange: "FFA500", orangeRed: "FF4500",
  orchid: "DA70D6", paleGoldenrod: "EEE8AA", paleGreen: "98FB98", paleTurquoise: "AFEEEE",
  paleVioletRed: "DB7093", papayaWhip: "FFEFD5", peachPuff: "FFDAB9", peru: "CD853F",
  pink: "FFC0CB", plum: "DDA0DD", powderBlue: "B0E0E6", purple: "800080",
  red: "FF0000", rosyBrown: "BC8F8F", royalBlue: "4169E1", saddleBrown: "8B4513",
  salmon: "FA8072", sandyBrown: "F4A460", seaGreen: "2E8B57", seaShell: "FFF5EE",
  sienna: "A0522D", silver: "C0C0C0", skyBlue: "87CEEB", slateBlue: "6A5ACD",
  slateGray: "708090", snow: "FFFAFA", springGreen: "00FF7F", steelBlue: "4682B4",
  tan: "D2B48C", teal: "008080", thistle: "D8BFD8", tomato: "FF6347",
  turquoise: "40E0D0", violet: "EE82EE", wheat: "F5DEB3", white: "FFFFFF",
  whiteSmoke: "F5F5F5", yellow: "FFFF00", yellowGreen: "9ACD32",
});

export const DEFAULT_COLOR_MAP = Object.freeze({
  bg1: "lt1",
  tx1: "dk1",
  bg2: "lt2",
  tx2: "dk2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
});

export const DEFAULT_THEME_COLORS = Object.freeze({
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "1F497D",
  lt2: "EEECE1",
  accent1: "4F81BD",
  accent2: "C0504D",
  accent3: "9BBB59",
  accent4: "8064A2",
  accent5: "4BACC6",
  accent6: "F79646",
  hlink: "0000FF",
  folHlink: "800080",
});

function clamp01(v) {
  return Math.max(0, Math.min(1, v));
}

function clamp255(v) {
  return Math.max(0, Math.min(255, Math.round(v)));
}

function hexToRgb(hex) {
  const clean = String(hex || "").replace(/^#/, "").trim();
  if (clean.length !== 6) return null;
  const n = Number.parseInt(clean, 16);
  if (Number.isNaN(n)) return null;
  return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255 };
}

function rgbToHex({ r, g, b }) {
  const h = (v) => clamp255(v).toString(16).padStart(2, "0");
  return `#${h(r)}${h(g)}${h(b)}`;
}

function rgbToHsl({ r, g, b }) {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  let h = 0;
  let s = 0;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case rn: h = (gn - bn) / d + (gn < bn ? 6 : 0); break;
      case gn: h = (bn - rn) / d + 2; break;
      case bn: h = (rn - gn) / d + 4; break;
    }
    h /= 6;
  }
  return { h, s, l };
}

function hslToRgb({ h, s, l }) {
  if (s === 0) {
    const v = clamp255(l * 255);
    return { r: v, g: v, b: v };
  }
  const hue2rgb = (p, q, t) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return {
    r: clamp255(hue2rgb(p, q, h + 1 / 3) * 255),
    g: clamp255(hue2rgb(p, q, h) * 255),
    b: clamp255(hue2rgb(p, q, h - 1 / 3) * 255),
  };
}

/**
 * Resolve a DrawingML color element (`srgbClr`, `schemeClr`, `prstClr`, `sysClr`) to CSS color string.
 */
export function resolveColorElement(colorEl, themeColors = DEFAULT_THEME_COLORS, colorMap = DEFAULT_COLOR_MAP) {
  if (!colorEl) return null;
  const tag = localName(colorEl);
  let hex = null;

  if (tag === "srgbClr") {
    hex = attr(colorEl, "val");
  } else if (tag === "schemeClr") {
    const val = attr(colorEl, "val") || "";
    const mapped = colorMap?.[val] || DEFAULT_COLOR_MAP[val] || val;
    hex = themeColors?.[mapped] || DEFAULT_THEME_COLORS[mapped] || null;
  } else if (tag === "prstClr") {
    const val = attr(colorEl, "val") || "";
    hex = PRESET_COLORS[val] || null;
  } else if (tag === "sysClr") {
    hex = attr(colorEl, "lastClr") || "000000";
  }

  let rgb = hexToRgb(hex);
  if (!rgb) return null;
  let alpha = 1;

  for (const mod of children(colorEl)) {
    const mName = localName(mod);
    const val = numAttr(mod, "val", null);
    if (val === null) continue;
    const frac = val / 100000;
    if (mName === "alpha") {
      alpha = clamp01(frac);
    } else if (mName === "tint") {
      rgb = {
        r: clamp255(rgb.r * frac + 255 * (1 - frac)),
        g: clamp255(rgb.g * frac + 255 * (1 - frac)),
        b: clamp255(rgb.b * frac + 255 * (1 - frac)),
      };
    } else if (mName === "shade") {
      rgb = {
        r: clamp255(rgb.r * frac),
        g: clamp255(rgb.g * frac),
        b: clamp255(rgb.b * frac),
      };
    } else if (mName === "lumMod") {
      const hsl = rgbToHsl(rgb);
      hsl.l = clamp01(hsl.l * frac);
      rgb = hslToRgb(hsl);
    } else if (mName === "lumOff") {
      const hsl = rgbToHsl(rgb);
      hsl.l = clamp01(hsl.l + frac);
      rgb = hslToRgb(hsl);
    } else if (mName === "satMod") {
      const hsl = rgbToHsl(rgb);
      hsl.s = clamp01(hsl.s * frac);
      rgb = hslToRgb(hsl);
    } else if (mName === "satOff") {
      const hsl = rgbToHsl(rgb);
      hsl.s = clamp01(hsl.s + frac);
      rgb = hslToRgb(hsl);
    }
  }

  if (alpha < 0.999) {
    return `rgba(${rgb.r}, ${rgb.g}, ${rgb.b}, ${Number(alpha.toFixed(3))})`;
  }
  return rgbToHex(rgb);
}

/** Find and resolve the first color child inside a fill/line container element. */
export function resolveColorFromParent(parentEl, themeColors, colorMap) {
  if (!parentEl) return null;
  for (const ch of children(parentEl)) {
    const tag = localName(ch);
    if (tag === "srgbClr" || tag === "schemeClr" || tag === "prstClr" || tag === "sysClr") {
      return resolveColorElement(ch, themeColors, colorMap);
    }
  }
  return null;
}

/**
 * Resolve fill from a container (`spPr`, `bgPr`, `tcPr`, etc.).
 * Returns `{ kind: 'none' | 'solid' | 'gradient' | 'image', css?, color?, rId?, srcRect? }` or `null` (inherit).
 */
export function resolveFill(containerEl, themeColors, colorMap) {
  if (!containerEl) return null;
  if (child(containerEl, "noFill")) {
    return { kind: "none", css: "transparent" };
  }
  const solid = child(containerEl, "solidFill");
  if (solid) {
    const color = resolveColorFromParent(solid, themeColors, colorMap);
    if (color) return { kind: "solid", color, css: color };
  }
  const grad = child(containerEl, "gradFill");
  if (grad) {
    const gsLst = child(grad, "gsLst");
    const stops = [];
    if (gsLst) {
      for (const gs of children(gsLst, "gs")) {
        const pos = (numAttr(gs, "pos", 0) / 1000);
        const col = resolveColorFromParent(gs, themeColors, colorMap);
        if (col) stops.push({ pos, color: col });
      }
    }
    stops.sort((a, b) => a.pos - b.pos);
    if (stops.length > 0) {
      const lin = child(grad, "lin");
      // OOXML lin@ang is in 60000ths of a degree clockwise from left->right (0deg = 90deg CSS).
      const ooxmlDeg = lin ? (numAttr(lin, "ang", 0) / 60000) : 90;
      const cssDeg = (ooxmlDeg + 90) % 360;
      const stopStr = stops.map((s) => `${s.color} ${s.pos.toFixed(1)}%`).join(", ");
      return {
        kind: "gradient",
        color: stops[0].color,
        css: `linear-gradient(${cssDeg.toFixed(1)}deg, ${stopStr})`,
      };
    }
  }
  const blipFill = child(containerEl, "blipFill");
  if (blipFill) {
    const blip = child(blipFill, "blip");
    const rId = blip ? (attr(blip, "r:embed") || attr(blip, "embed")) : null;
    if (rId) {
      const srcRectEl = child(blipFill, "srcRect");
      const srcRect = srcRectEl
        ? {
            l: (numAttr(srcRectEl, "l", 0) || 0) / 100000,
            t: (numAttr(srcRectEl, "t", 0) || 0) / 100000,
            r: (numAttr(srcRectEl, "r", 0) || 0) / 100000,
            b: (numAttr(srcRectEl, "b", 0) || 0) / 100000,
          }
        : null;
      return { kind: "image", rId, srcRect };
    }
  }
  return null;
}

/** Normalize a CSS hex color (`#RRGGBB`) into uppercase 6-char OOXML hex string (`RRGGBB`). */
export function cssToOoxmlHex(cssColor) {
  const s = String(cssColor || "").trim();
  const hexMatch = s.match(/^#?([0-9a-fA-F]{6})$/);
  if (hexMatch) return hexMatch[1].toUpperCase();
  const shortMatch = s.match(/^#?([0-9a-fA-F]{3})$/);
  if (shortMatch) {
    const [r, g, b] = shortMatch[1].split("");
    return `${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  const rgbMatch = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    return rgbToHex({ r: Number(rgbMatch[1]), g: Number(rgbMatch[2]), b: Number(rgbMatch[3]) })
      .slice(1)
      .toUpperCase();
  }
  return null;
}
