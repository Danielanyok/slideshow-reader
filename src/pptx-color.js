import { attr, child, elementChildren, localName, numAttr } from './xml.js';

const PRESET = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00',
  gray: '808080', grey: '808080', darkGray: 'A9A9A9', lightGray: 'D3D3D3', orange: 'FFA500',
  purple: '800080', navy: '000080', teal: '008080', silver: 'C0C0C0', maroon: '800000',
};

const COLOR_TAGS = new Set(['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr']);

function hexToRgb(hex) {
  const clean = String(hex || '000000').replace('#', '').padStart(6, '0').slice(0, 6);
  return {
    r: parseInt(clean.slice(0, 2), 16) || 0,
    g: parseInt(clean.slice(2, 4), 16) || 0,
    b: parseInt(clean.slice(4, 6), 16) || 0,
  };
}

function rgbToHsl({ r, g, b }) {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return { h: 0, s: 0, l };
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return { h: h / 6, s, l };
}

function hslToRgb({ h, s, l }) {
  if (s === 0) {
    const v = Math.round(l * 255);
    return { r: v, g: v, b: v };
  }
  const hue = (p, q, t) => {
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
    r: Math.round(hue(p, q, h + 1 / 3) * 255),
    g: Math.round(hue(p, q, h) * 255),
    b: Math.round(hue(p, q, h - 1 / 3) * 255),
  };
}

const clamp01 = (n) => Math.min(1, Math.max(0, n));
const clamp255 = (n) => Math.min(255, Math.max(0, Math.round(n)));

function applyMods(rgb, el) {
  let color = { ...rgb, a: 1 };
  for (const mod of elementChildren(el)) {
    const name = localName(mod);
    const val = numAttr(mod, 'val', 0) / 100000;
    if (name === 'alpha') color.a = clamp01(val);
    else if (name === 'alphaMod') color.a = clamp01(color.a * val);
    else if (name === 'tint') {
      color = { ...color, r: clamp255(255 - (255 - color.r) * val), g: clamp255(255 - (255 - color.g) * val), b: clamp255(255 - (255 - color.b) * val) };
    } else if (name === 'shade') {
      color = { ...color, r: clamp255(color.r * val), g: clamp255(color.g * val), b: clamp255(color.b * val) };
    } else if (name === 'lumMod' || name === 'lumOff' || name === 'satMod' || name === 'hueOff' || name === 'satOff') {
      const hsl = rgbToHsl(color);
      if (name === 'lumMod') hsl.l = clamp01(hsl.l * val);
      if (name === 'lumOff') hsl.l = clamp01(hsl.l + val);
      if (name === 'satMod') hsl.s = clamp01(hsl.s * val);
      if (name === 'satOff') hsl.s = clamp01(hsl.s + val);
      if (name === 'hueOff') hsl.h = (hsl.h + numAttr(mod, 'val', 0) / 21600000 + 1) % 1;
      color = { ...hslToRgb(hsl), a: color.a };
    }
  }
  return color;
}

/** The theme color scheme, fonts, and format styles a slide resolves against. */
export function readTheme(themeDoc) {
  const theme = { colors: {}, major: '', minor: '', fillStyles: [], bgFillStyles: [], lineStyles: [] };
  if (!themeDoc) return theme;
  const root = themeDoc.documentElement;
  const elements = child(root, 'themeElements');
  const scheme = child(elements, 'clrScheme');
  for (const entry of elementChildren(scheme)) {
    const srgb = child(entry, 'srgbClr');
    const sys = child(entry, 'sysClr');
    const value = srgb ? attr(srgb, 'val') : sys ? (attr(sys, 'lastClr') || (attr(sys, 'val') === 'window' ? 'FFFFFF' : '000000')) : null;
    if (value) theme.colors[localName(entry)] = value;
  }
  const fonts = child(elements, 'fontScheme');
  theme.major = attr(child(child(fonts, 'majorFont'), 'latin'), 'typeface') || '';
  theme.minor = attr(child(child(fonts, 'minorFont'), 'latin'), 'typeface') || '';
  const fmt = child(elements, 'fmtScheme');
  theme.fillStyles = elementChildren(child(fmt, 'fillStyleLst'));
  theme.bgFillStyles = elementChildren(child(fmt, 'bgFillStyleLst'));
  theme.lineStyles = elementChildren(child(fmt, 'lnStyleLst'));
  return theme;
}

export const DEFAULT_CLR_MAP = {
  bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2',
  accent1: 'accent1', accent2: 'accent2', accent3: 'accent3', accent4: 'accent4', accent5: 'accent5', accent6: 'accent6',
  hlink: 'hlink', folHlink: 'folHlink',
};

export function readClrMap(el, base = DEFAULT_CLR_MAP) {
  if (!el) return base;
  const map = { ...base };
  const attrs = el.attributes || [];
  for (let i = 0; i < attrs.length; i += 1) {
    const name = attrs[i].localName || attrs[i].name;
    map[name] = attrs[i].value;
  }
  return map;
}

/**
 * Resolve one DrawingML color element.
 * ctx: { theme, clrMap, phClr } where phClr is the color a style reference passes down.
 */
export function resolveColorElement(el, ctx) {
  if (!el) return null;
  const name = localName(el);
  let base = null;
  if (name === 'srgbClr') base = hexToRgb(attr(el, 'val'));
  else if (name === 'sysClr') base = hexToRgb(attr(el, 'lastClr') || (attr(el, 'val') === 'window' ? 'FFFFFF' : '000000'));
  else if (name === 'prstClr') base = hexToRgb(PRESET[attr(el, 'val')] || '000000');
  else if (name === 'scrgbClr') {
    base = {
      r: clamp255((numAttr(el, 'r', 0) / 100000) * 255),
      g: clamp255((numAttr(el, 'g', 0) / 100000) * 255),
      b: clamp255((numAttr(el, 'b', 0) / 100000) * 255),
    };
  } else if (name === 'hslClr') {
    base = hslToRgb({ h: numAttr(el, 'hue', 0) / 21600000, s: numAttr(el, 'sat', 0) / 100000, l: numAttr(el, 'lum', 0) / 100000 });
  } else if (name === 'schemeClr') {
    const val = attr(el, 'val');
    if (val === 'phClr') {
      if (!ctx?.phClr) return null;
      base = { r: ctx.phClr.r, g: ctx.phClr.g, b: ctx.phClr.b };
      const out = applyMods(base, el);
      out.a *= ctx.phClr.a ?? 1;
      return out;
    }
    const mapped = (ctx?.clrMap || DEFAULT_CLR_MAP)[val] || val;
    const hex = ctx?.theme?.colors?.[mapped];
    base = hexToRgb(hex || (mapped === 'lt1' ? 'FFFFFF' : '000000'));
  } else {
    return null;
  }
  return applyMods(base, el);
}

/** First color child of a fill or reference element (solidFill, fillRef, gs, buClr...). */
export function colorIn(parent, ctx) {
  if (!parent) return null;
  const el = elementChildren(parent).find((node) => COLOR_TAGS.has(localName(node)));
  return el ? resolveColorElement(el, ctx) : null;
}

export function css(color) {
  if (!color) return 'transparent';
  const a = color.a ?? 1;
  if (a >= 1) return `rgb(${color.r}, ${color.g}, ${color.b})`;
  return `rgba(${color.r}, ${color.g}, ${color.b}, ${Number(a.toFixed(3))})`;
}

export function luminance(color) {
  if (!color) return 1;
  return (0.2126 * color.r + 0.7152 * color.g + 0.0722 * color.b) / 255;
}
