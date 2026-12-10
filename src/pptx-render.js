import { colorIn, css, readClrMap, readTheme } from './pptx-color.js';
import { customPaths, isLinePreset, isOpenPreset, presetPath, presetRadius } from './pptx-geometry.js';
import {
  attr,
  boolAttr,
  child,
  children,
  descendants,
  elementChildren,
  findSpTree,
  forEachShape,
  localName,
  numAttr,
  paragraphText,
  parseRels,
  path,
  placeholder,
  relationshipId,
  relsPathFor,
  resolvePath,
  shapeParagraphs,
  zipText,
} from './xml.js';

const EMU = 9525;
const SVG_NS = 'http://www.w3.org/2000/svg';
const IMAGE_TYPES = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif',
  bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', ico: 'image/x-icon', avif: 'image/avif',
};
const FALLBACK_FONTS = '"Calibri", "Carlito", "Aptos", "Segoe UI", "Helvetica Neue", Arial, sans-serif';
const WINGDINGS = {
  '§': '▪', 'Ø': '➢', 'ü': '✓', 'v': '❖', 'Ÿ': '•', 'l': '●', 'n': '■', 'q': '❑', 'à': '➔', 'Ü': '➢', 'o': '□', 'w': '◆',
};
const HEADER_TYPES = new Set(['dt', 'ftr', 'sldNum', 'hdr']);

let uid = 0;

function el(tag, className) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  return node;
}

function niceStep(rough) {
  const power = 10 ** Math.floor(Math.log10(rough));
  const unit = rough / power;
  return (unit <= 1 ? 1 : unit <= 2 ? 2 : unit <= 5 ? 5 : 10) * power;
}

function svgEl(tag, attrs = {}) {
  const node = document.createElementNS(SVG_NS, tag);
  for (const [key, value] of Object.entries(attrs)) {
    if (value != null) node.setAttribute(key, String(value));
  }
  return node;
}

function normType(type) {
  if (type === 'title' || type === 'ctrTitle') return 'title';
  if (HEADER_TYPES.has(type)) return type;
  return 'body';
}

function matchPlaceholder(list, ph, { useIdx }) {
  if (!ph) return null;
  if (ph.type) {
    const exact = list.find((entry) => entry.ph.type === ph.type);
    if (exact) return exact.el;
  }
  if (useIdx && ph.idx != null) {
    const byIdx = list.find((entry) => entry.ph.idx === ph.idx);
    if (byIdx) return byIdx.el;
  }
  const wanted = normType(ph.type);
  return list.find((entry) => normType(entry.ph.type) === wanted)?.el || null;
}

function compose(parent, local) {
  return {
    a: parent.a + local.a * parent.b,
    b: local.b * parent.b,
    c: parent.c + local.c * parent.d,
    d: local.d * parent.d,
  };
}

function autoNumber(type, n) {
  const roman = (num) => {
    const table = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
    let out = '';
    let rest = num;
    for (const [value, sym] of table) {
      while (rest >= value) {
        out += sym;
        rest -= value;
      }
    }
    return out;
  };
  const alpha = (num) => {
    let out = '';
    let rest = num;
    while (rest > 0) {
      rest -= 1;
      out = String.fromCharCode(97 + (rest % 26)) + out;
      rest = Math.floor(rest / 26);
    }
    return out;
  };
  const t = String(type || 'arabicPeriod');
  let body = String(n);
  if (t.startsWith('romanUc')) body = roman(n).toUpperCase();
  else if (t.startsWith('romanLc')) body = roman(n);
  else if (t.startsWith('alphaUc')) body = alpha(n).toUpperCase();
  else if (t.startsWith('alphaLc')) body = alpha(n);
  if (t.endsWith('ParenBoth')) return `(${body})`;
  if (t.endsWith('ParenR')) return `${body})`;
  if (t.endsWith('Plain')) return body;
  return `${body}.`;
}

function dashArray(dash, width) {
  const w = Math.max(1, width);
  const table = {
    dash: [4, 3], sysDash: [3, 1], dot: [1, 2], sysDot: [1, 1], lgDash: [8, 3],
    dashDot: [4, 3, 1, 3], sysDashDot: [3, 1, 1, 1], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3],
    sysDashDotDot: [3, 1, 1, 1, 1, 1],
  };
  const pattern = table[dash];
  return pattern ? pattern.map((n) => n * w).join(' ') : null;
}

/** Shrink text boxes marked for autofit until their text fits. Needs the slide in the document. */
export function fitText(root) {
  for (const layer of root.querySelectorAll('[data-fit]')) {
    const inner = layer.firstElementChild;
    if (!inner) continue;
    const style = getComputedStyle(layer);
    const room = layer.clientHeight - parseFloat(style.paddingTop) - parseFloat(style.paddingBottom);
    if (room <= 0) continue;
    let fit = Number(layer.style.getPropertyValue('--fit')) || 1;
    let guard = 0;
    while (inner.offsetHeight > room + 1 && fit > 0.3 && guard < 30) {
      fit = Math.max(0.3, fit - 0.04);
      layer.style.setProperty('--fit', fit.toFixed(3));
      guard += 1;
    }
  }
}

/**
 * Draws PowerPoint slides as positioned HTML and SVG: backgrounds, theme colors,
 * master and layout artwork, shapes, pictures, tables, simple charts, SmartArt, and styled text.
 * Each spoken word on the slide carries data-vis, matching the reader's word ids.
 */
export async function createPptxRenderer(pkg) {
  const { zip, parseXml, presentation, slidePaths } = pkg;
  const root = presentation.documentElement;
  const size = child(root, 'sldSz');
  const width = Math.round(numAttr(size, 'cx', 12192000) / EMU);
  const height = Math.round(numAttr(size, 'cy', 6858000) / EMU);
  const defaultTextStyle = child(root, 'defaultTextStyle');
  const parts = new Map();
  const media = new Map();
  const urls = [];
  const themes = new Map();

  function loadPart(partPath) {
    if (!partPath) return Promise.resolve(null);
    if (!parts.has(partPath)) {
      parts.set(partPath, (async () => {
        const xml = await zipText(zip, partPath);
        if (!xml) return null;
        const doc = parseXml(xml);
        const relXml = await zipText(zip, relsPathFor(partPath));
        const rels = relXml ? parseRels(parseXml(relXml)) : new Map();
        return { path: partPath, doc, rels, root: doc.documentElement, phs: null };
      })().catch(() => null));
    }
    return parts.get(partPath);
  }

  function relTarget(part, type) {
    if (!part) return null;
    for (const rel of part.rels.values()) {
      if (!rel.external && rel.type.endsWith(`/${type}`)) return resolvePath(part.path, rel.target);
    }
    return null;
  }

  function relPath(part, id) {
    const rel = id ? part?.rels.get(id) : null;
    if (!rel || rel.external) return null;
    return resolvePath(part.path, rel.target);
  }

  function mediaUrl(mediaPath) {
    if (!mediaPath) return Promise.resolve(null);
    if (!media.has(mediaPath)) {
      media.set(mediaPath, (async () => {
        const ext = mediaPath.split('.').pop().toLowerCase();
        const type = IMAGE_TYPES[ext];
        const file = zip.file(mediaPath);
        if (!type || !file) return null;
        const blob = new Blob([await file.async('uint8array')], { type });
        const url = URL.createObjectURL(blob);
        urls.push(url);
        return url;
      })().catch(() => null));
    }
    return media.get(mediaPath);
  }

  function placeholders(part) {
    if (!part) return [];
    if (!part.phs) {
      part.phs = [];
      forEachShape(findSpTree(part.doc), (shape) => {
        const ph = placeholder(shape);
        if (ph) part.phs.push({ el: shape, ph });
      });
    }
    return part.phs;
  }

  async function slideContext(index) {
    const slidePart = await loadPart(slidePaths[index]);
    if (!slidePart) return null;
    const layoutPart = await loadPart(relTarget(slidePart, 'slideLayout'));
    const masterPart = layoutPart ? await loadPart(relTarget(layoutPart, 'slideMaster')) : null;
    const themePath = relTarget(masterPart, 'theme');
    if (themePath && !themes.has(themePath)) {
      const themePart = await loadPart(themePath);
      themes.set(themePath, readTheme(themePart?.doc));
    }
    const theme = themes.get(themePath) || readTheme(null);
    let clrMap = readClrMap(child(masterPart?.root, 'clrMap'));
    for (const part of [layoutPart, slidePart]) {
      const ovr = path(part?.root, 'clrMapOvr', 'overrideClrMapping');
      if (ovr) clrMap = readClrMap(ovr, clrMap);
    }
    return {
      number: index + 1,
      slidePart,
      layoutPart,
      masterPart,
      theme,
      clrMap,
      txStyles: child(masterPart?.root, 'txStyles'),
    };
  }

  function colorCtx(sctx, phClr = null) {
    return { theme: sctx.theme, clrMap: sctx.clrMap, phClr };
  }

  function typeface(name, sctx) {
    if (!name) return null;
    if (name.startsWith('+mj')) return sctx.theme.major || null;
    if (name.startsWith('+mn')) return sctx.theme.minor || null;
    return name;
  }

  function fontStack(name) {
    return name ? `"${name.replace(/"/g, '')}", ${FALLBACK_FONTS}` : FALLBACK_FONTS;
  }

  // ---------- fills and lines ----------

  function fillOf(node, cctx, part) {
    const name = localName(node);
    if (name === 'noFill') return { type: 'none' };
    if (name === 'solidFill') return { type: 'solid', color: colorIn(node, cctx) };
    if (name === 'gradFill') {
      const stops = children(child(node, 'gsLst'), 'gs')
        .map((gs) => ({ pos: numAttr(gs, 'pos', 0) / 1000, color: colorIn(gs, cctx) }))
        .filter((stop) => stop.color)
        .sort((a, b) => a.pos - b.pos);
      if (!stops.length) return null;
      const lin = child(node, 'lin');
      return {
        type: 'grad',
        stops,
        angle: lin ? numAttr(lin, 'ang', 0) / 60000 : 90,
        radial: !lin && !!child(node, 'path'),
      };
    }
    if (name === 'blipFill') {
      const blip = child(node, 'blip');
      const svgBlip = blip ? descendants(blip, 'svgBlip')[0] : null;
      const target = relPath(part, relationshipId(svgBlip, 'embed')) || relPath(part, relationshipId(blip, 'embed'));
      if (!target) return null;
      const alpha = child(blip, 'alphaModFix');
      return {
        type: 'blip',
        path: target,
        tile: !!child(node, 'tile'),
        crop: child(node, 'srcRect'),
        opacity: alpha ? numAttr(alpha, 'amt', 100000) / 100000 : 1,
      };
    }
    if (name === 'pattFill') {
      const color = colorIn(child(node, 'fgClr'), cctx) || colorIn(child(node, 'bgClr'), cctx);
      return color ? { type: 'solid', color } : null;
    }
    if (name === 'grpFill') return { type: 'group' };
    return null;
  }

  function fillIn(container, cctx, part) {
    for (const node of elementChildren(container)) {
      const fill = fillOf(node, cctx, part);
      if (fill) return fill;
    }
    return null;
  }

  function styleFill(ref, sctx, part) {
    if (!ref) return null;
    const idx = numAttr(ref, 'idx', 0);
    if (!idx) return { type: 'none' };
    const phClr = colorIn(ref, colorCtx(sctx));
    const list = idx >= 1000 ? sctx.theme.bgFillStyles : sctx.theme.fillStyles;
    const entry = list[(idx >= 1000 ? idx - 1001 : idx - 1)];
    if (!entry) return phClr ? { type: 'solid', color: phClr } : null;
    return fillOf(entry, colorCtx(sctx, phClr), part) || (phClr ? { type: 'solid', color: phClr } : null);
  }

  function lineOf(ln, cctx) {
    if (!ln) return null;
    const out = {};
    if (child(ln, 'noFill')) out.none = true;
    const solid = child(ln, 'solidFill');
    const grad = child(ln, 'gradFill');
    if (solid) out.color = colorIn(solid, cctx);
    else if (grad) out.color = colorIn(children(child(grad, 'gsLst'), 'gs')[0], cctx);
    if (attr(ln, 'w') != null) out.width = numAttr(ln, 'w', 0) / EMU;
    const dash = attr(child(ln, 'prstDash'), 'val');
    if (dash) out.dash = dash;
    const head = attr(child(ln, 'headEnd'), 'type');
    const tail = attr(child(ln, 'tailEnd'), 'type');
    if (head) out.head = head;
    if (tail) out.tail = tail;
    return out;
  }

  function styleLine(ref, sctx) {
    if (!ref) return null;
    const idx = numAttr(ref, 'idx', 0);
    if (!idx) return { none: true };
    const phClr = colorIn(ref, colorCtx(sctx));
    const entry = sctx.theme.lineStyles[idx - 1];
    const line = entry ? lineOf(entry, colorCtx(sctx, phClr)) : {};
    if (!line.color && phClr) line.color = phClr;
    return line;
  }

  function cssFill(fill) {
    if (!fill || fill.type === 'none') return 'transparent';
    if (fill.type === 'solid') return css(fill.color);
    if (fill.type === 'grad') {
      const stops = fill.stops.map((stop) => `${css(stop.color)} ${stop.pos.toFixed(1)}%`).join(', ');
      return fill.radial ? `radial-gradient(circle, ${stops})` : `linear-gradient(${(fill.angle + 90).toFixed(1)}deg, ${stops})`;
    }
    return 'transparent';
  }

  function applyBlipBackground(node, fill, pending) {
    pending.push(mediaUrl(fill.path).then((url) => {
      if (!url) return;
      node.style.backgroundImage = `url("${url}")`;
      node.style.backgroundSize = fill.tile ? 'auto' : '100% 100%';
      node.style.backgroundRepeat = fill.tile ? 'repeat' : 'no-repeat';
      if (fill.opacity < 1) node.style.opacity = String(fill.opacity);
    }));
  }

  function svgPaint(svg, fill) {
    if (!fill || fill.type === 'none' || fill.type === 'group' || fill.type === 'blip') return 'none';
    if (fill.type === 'solid') return fill.color ? css(fill.color) : 'none';
    const id = `g${(uid += 1)}`;
    const defs = svg.querySelector('defs') || svg.insertBefore(svgEl('defs'), svg.firstChild);
    const grad = fill.radial
      ? svgEl('radialGradient', { id, cx: '50%', cy: '50%', r: '70%' })
      : svgEl('linearGradient', { id, x1: '0', y1: '0', x2: '1', y2: '0', gradientTransform: `rotate(${fill.angle} 0.5 0.5)` });
    for (const stop of fill.stops) {
      grad.append(svgEl('stop', {
        offset: `${stop.pos}%`,
        'stop-color': `rgb(${stop.color.r}, ${stop.color.g}, ${stop.color.b})`,
        'stop-opacity': stop.color.a ?? 1,
      }));
    }
    defs.append(grad);
    return `url(#${id})`;
  }

  // ---------- text ----------

  function textSources(chain, ph, sctx) {
    const own = [];
    for (const node of chain) {
      const lst = path(node, 'txBody', 'lstStyle');
      own.push(lst);
    }
    const sources = own.filter(Boolean);
    const ownCount = own[0] ? 1 : 0;
    if (ph) {
      const kind = normType(ph.type);
      const styleName = kind === 'title' ? 'titleStyle' : HEADER_TYPES.has(kind) ? 'otherStyle' : 'bodyStyle';
      sources.push(child(sctx.txStyles, styleName));
      sources.push(defaultTextStyle);
    } else {
      sources.push(defaultTextStyle, child(sctx.txStyles, 'otherStyle'));
    }
    return { sources: sources.filter(Boolean), ownCount };
  }

  /**
   * Render a list of paragraphs into `container`.
   * opts: { sctx, sources, ownCount, slotColor, slotFont, slotBold, key, fontScale, lineReduce }
   */
  function renderParagraphs(container, paragraphs, opts) {
    const { sctx } = opts;
    const cctx = colorCtx(sctx);
    const counters = [];

    paragraphs.forEach(({ p, index }, order) => {
      const pPr = child(p, 'pPr');
      const lvl = Math.min(8, Math.max(0, numAttr(pPr, 'lvl', 0)));
      const levels = opts.sources.map((src) => child(src, `lvl${lvl + 1}pPr`) || (src === defaultTextStyle ? child(src, 'defPPr') : null));
      const pChain = [pPr, ...levels].filter(Boolean);
      const pAttr = (name) => {
        for (const node of pChain) {
          const value = attr(node, name);
          if (value != null) return value;
        }
        return null;
      };
      const pChild = (name) => {
        for (const node of pChain) {
          const found = child(node, name);
          if (found) return found;
        }
        return null;
      };
      const defR = [child(pPr, 'defRPr'), ...levels.map((lv) => child(lv, 'defRPr'))];
      const SLOT = {};
      const colorChain = [
        child(pPr, 'defRPr'),
        ...levels.slice(0, opts.ownCount).map((lv) => child(lv, 'defRPr')),
        SLOT,
        ...levels.slice(opts.ownCount).map((lv) => child(lv, 'defRPr')),
      ];

      const runProps = (rPr) => {
        const chain = [rPr, ...defR];
        const a = (name) => {
          for (const node of chain) {
            const value = attr(node, name);
            if (value != null) return value;
          }
          return null;
        };
        let color = null;
        let colorSet = false;
        const hlink = child(rPr, 'hlinkClick');
        for (const node of [rPr, ...colorChain]) {
          if (node === SLOT) {
            if (opts.slotColor) {
              color = opts.slotColor;
              colorSet = true;
              break;
            }
            continue;
          }
          if (!node) continue;
          const solid = child(node, 'solidFill');
          if (solid) {
            color = colorIn(solid, cctx);
            colorSet = true;
            break;
          }
          if (child(node, 'noFill')) {
            color = { r: 0, g: 0, b: 0, a: 0 };
            colorSet = true;
            break;
          }
          const grad = child(node, 'gradFill');
          if (grad) {
            color = colorIn(children(child(grad, 'gsLst'), 'gs')[0], cctx);
            colorSet = true;
            break;
          }
        }
        if (!colorSet && hlink) {
          color = hexColor(sctx.theme.colors[sctx.clrMap.hlink || 'hlink'] || '0563C1');
          colorSet = true;
        }
        if (!colorSet) color = hexColor(sctx.theme.colors[sctx.clrMap.tx1 || 'dk1'] || '000000');
        let font = null;
        for (const node of chain) {
          const face = attr(child(node, 'latin'), 'typeface');
          if (face) {
            font = typeface(face, sctx);
            break;
          }
        }
        if (!font) font = opts.slotFont || sctx.theme.minor || null;
        const b = a('b');
        return {
          size: (Number(a('sz')) || 1800) / 100,
          bold: b == null ? !!opts.slotBold : b === '1' || b === 'true',
          italic: a('i') === '1' || a('i') === 'true',
          underline: (a('u') && a('u') !== 'none') || (!!hlink && !child(rPr, 'solidFill')),
          strike: a('strike') && a('strike') !== 'noStrike',
          baseline: Number(a('baseline')) || 0,
          cap: a('cap'),
          spacing: Number(a('spc')) || 0,
          color,
          font,
        };
      };

      const styleRun = (node, props) => {
        const sizePx = props.size * (4 / 3) * (props.baseline ? 0.66 : 1);
        node.style.fontSize = `calc(${sizePx.toFixed(2)}px * var(--fit, 1))`;
        node.style.fontFamily = fontStack(props.font);
        if (props.bold) node.style.fontWeight = '700';
        if (props.italic) node.style.fontStyle = 'italic';
        const deco = [props.underline ? 'underline' : '', props.strike ? 'line-through' : ''].filter(Boolean).join(' ');
        if (deco) node.style.textDecoration = deco;
        if (props.baseline) node.style.verticalAlign = props.baseline > 0 ? 'super' : 'sub';
        if (props.cap === 'all') node.style.textTransform = 'uppercase';
        if (props.cap === 'small') node.style.fontVariant = 'small-caps';
        if (props.spacing) node.style.letterSpacing = `${((props.spacing / 100) * (4 / 3)).toFixed(2)}px`;
        if (props.color) node.style.color = css(props.color);
      };

      const para = el('div', 'pp');
      const algn = pAttr('algn');
      para.style.textAlign = { ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[algn] || 'left';
      const marL = Number(pAttr('marL')) || 0;
      const indent = Number(pAttr('indent')) || 0;
      if (marL) para.style.paddingLeft = `${(marL / EMU).toFixed(2)}px`;
      if (indent) para.style.textIndent = `${(indent / EMU).toFixed(2)}px`;
      const lnSpc = pChild('lnSpc');
      const reduce = 1 - (opts.lineReduce || 0);
      const firstProps = runProps(descendants(p, 'rPr')[0] || child(p, 'endParaRPr'));
      if (lnSpc && child(lnSpc, 'spcPts')) {
        para.style.lineHeight = `calc(${((numAttr(child(lnSpc, 'spcPts'), 'val', 1200) / 100) * (4 / 3) * reduce).toFixed(2)}px * var(--fit, 1))`;
      } else {
        const pct = lnSpc ? numAttr(child(lnSpc, 'spcPct'), 'val', 100000) / 100000 : 1;
        para.style.lineHeight = String((pct * 1.2 * reduce).toFixed(3));
      }
      const spacing = (name) => {
        const node = pChild(name);
        if (!node) return 0;
        const pts = child(node, 'spcPts');
        if (pts) return (numAttr(pts, 'val', 0) / 100) * (4 / 3);
        const pct = child(node, 'spcPct');
        if (pct) return (numAttr(pct, 'val', 0) / 100000) * firstProps.size * (4 / 3) * 1.2;
        return 0;
      };
      const before = spacing('spcBef');
      const after = spacing('spcAft');
      if (before && order > 0) para.style.marginTop = `calc(${before.toFixed(2)}px * var(--fit, 1))`;
      if (after) para.style.marginBottom = `calc(${after.toFixed(2)}px * var(--fit, 1))`;

      const raw = paragraphText(p);
      const hasText = raw.trim().length > 0;

      // Bullets
      let bulletSrc = null;
      for (const node of pChain) {
        if (child(node, 'buNone') || child(node, 'buChar') || child(node, 'buAutoNum') || child(node, 'buBlip')) {
          bulletSrc = node;
          break;
        }
      }
      const autoNum = bulletSrc ? child(bulletSrc, 'buAutoNum') : null;
      if (autoNum && hasText) {
        counters[lvl] = (counters[lvl] || numAttr(autoNum, 'startAt', 1) - 1) + 1;
        counters.length = lvl + 1;
      } else if (hasText) {
        counters.length = lvl;
      }
      let bulletText = null;
      if (hasText && bulletSrc) {
        if (autoNum) bulletText = autoNumber(attr(autoNum, 'type'), counters[lvl]);
        else if (child(bulletSrc, 'buChar')) {
          const ch = attr(child(bulletSrc, 'buChar'), 'char') || '•';
          const face = attr(pChild('buFont'), 'typeface') || '';
          bulletText = /wingdings|symbol/i.test(face) ? (WINGDINGS[ch] || '•') : ch;
        } else if (child(bulletSrc, 'buBlip')) bulletText = '•';
      }
      if (bulletText) {
        const bullet = el('span', 'pp-bullet');
        bullet.setAttribute('aria-hidden', 'true');
        bullet.textContent = bulletText;
        styleRun(bullet, { ...firstProps, underline: false, strike: false, baseline: 0 });
        const buClr = pChild('buClr');
        if (buClr) bullet.style.color = css(colorIn(buClr, cctx));
        const buSz = pChild('buSzPct');
        if (buSz) {
          const sizePx = firstProps.size * (4 / 3) * (numAttr(buSz, 'val', 100000) / 100000);
          bullet.style.fontSize = `calc(${sizePx.toFixed(2)}px * var(--fit, 1))`;
        }
        const face = attr(pChild('buFont'), 'typeface');
        if (face && !/wingdings|symbol/i.test(face)) bullet.style.fontFamily = fontStack(typeface(face, sctx));
        if (indent < 0) {
          bullet.style.display = 'inline-block';
          bullet.style.minWidth = `${(-indent / EMU).toFixed(2)}px`;
          bullet.style.textIndent = '0';
        } else {
          bullet.style.marginRight = '0.4em';
        }
        para.append(bullet);
      }

      // Runs, split into words that line up with the reader's word ids.
      const ranges = [];
      const re = /\S+/g;
      let match;
      while ((match = re.exec(raw))) ranges.push([match.index, match.index + match[0].length]);
      const segments = [];
      const walk = (node, rPr) => {
        for (const kid of elementChildren(node)) {
          const name = localName(kid);
          if (name === 't') segments.push({ text: kid.textContent || '', rPr });
          else if (name === 'br' || name === 'cr') segments.push({ text: '\n', rPr: child(kid, 'rPr') || rPr, br: true });
          else if (name !== 'pPr' && name !== 'rPr' && name !== 'endParaRPr') walk(kid, name === 'r' || name === 'fld' ? child(kid, 'rPr') : rPr);
        }
      };
      walk(p, null);

      let cursor = 0;
      let wi = 0;
      for (const seg of segments) {
        if (seg.br) {
          para.append(el('br'));
          cursor += 1;
          continue;
        }
        const span = el('span', 'pr');
        styleRun(span, runProps(seg.rPr));
        const end = cursor + seg.text.length;
        let pos = cursor;
        while (pos < end) {
          while (wi < ranges.length && ranges[wi][1] <= pos) wi += 1;
          const inWord = wi < ranges.length && ranges[wi][0] <= pos;
          const stop = inWord ? Math.min(end, ranges[wi][1]) : Math.min(end, wi < ranges.length ? ranges[wi][0] : end);
          const piece = seg.text.slice(pos - cursor, stop - cursor);
          if (inWord && opts.key != null) {
            const word = el('span', 'w');
            word.dataset.vis = `${opts.key}#${index}:${wi}`;
            word.textContent = piece;
            span.append(word);
          } else {
            span.append(document.createTextNode(piece));
          }
          pos = stop;
        }
        cursor = end;
        para.append(span);
      }
      if (!hasText) {
        const spacer = el('span', 'pr');
        styleRun(spacer, runProps(child(p, 'endParaRPr')));
        spacer.textContent = '\u00a0';
        para.append(spacer);
      }
      container.append(para);
    });
  }

  function hexColor(hex) {
    const clean = String(hex).replace('#', '');
    return { r: parseInt(clean.slice(0, 2), 16), g: parseInt(clean.slice(2, 4), 16), b: parseInt(clean.slice(4, 6), 16), a: 1 };
  }

  function renderTextLayer(box, shape, chain, ph, sctx, key, styleEl) {
    const paragraphs = shapeParagraphs(shape).map((p, index) => ({ p, index }));
    if (!paragraphs.length) return null;
    const anyText = paragraphs.some(({ p }) => paragraphText(p).trim());
    if (!anyText) return null;

    const bodies = chain.map((node) => path(node, 'txBody', 'bodyPr')).filter(Boolean);
    const bAttr = (name, fallback) => {
      for (const body of bodies) {
        const value = attr(body, name);
        if (value != null) return value;
      }
      return fallback;
    };
    let autofit = null;
    for (const body of bodies) {
      const found = child(body, 'normAutofit') || child(body, 'noAutofit') || child(body, 'spAutoFit');
      if (found) {
        autofit = found;
        break;
      }
    }
    const fontScale = autofit && localName(autofit) === 'normAutofit' ? numAttr(autofit, 'fontScale', 100000) / 100000 : 1;
    const lineReduce = autofit && localName(autofit) === 'normAutofit' ? numAttr(autofit, 'lnSpcReduction', 0) / 100000 : 0;

    const layer = el('div', 'sh-text');
    const txXfrm = child(shape, 'txXfrm');
    if (txXfrm && box.local) {
      const off = child(txXfrm, 'off');
      const ext = child(txXfrm, 'ext');
      layer.style.left = `${((numAttr(off, 'x', 0) - box.local.x) * box.scaleX) / EMU}px`;
      layer.style.top = `${((numAttr(off, 'y', 0) - box.local.y) * box.scaleY) / EMU}px`;
      layer.style.width = `${(numAttr(ext, 'cx', 0) * box.scaleX) / EMU}px`;
      layer.style.height = `${(numAttr(ext, 'cy', 0) * box.scaleY) / EMU}px`;
    } else {
      layer.style.inset = '0';
    }
    const ins = (name, fallback) => (Number(bAttr(name, fallback)) || 0) / EMU;
    layer.style.padding = `${ins('tIns', 45720)}px ${ins('rIns', 91440)}px ${ins('bIns', 45720)}px ${ins('lIns', 91440)}px`;
    const anchor = bAttr('anchor', 't');
    layer.style.justifyContent = anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start';
    if (bAttr('wrap', 'square') === 'none') layer.style.whiteSpace = 'pre';
    const vert = bAttr('vert', 'horz');
    if (vert === 'vert' || vert === 'eaVert' || vert === 'wordArtVert') layer.style.writingMode = 'vertical-rl';
    if (vert === 'vert270') {
      layer.style.writingMode = 'vertical-rl';
      layer.style.transform = 'rotate(180deg)';
    }
    layer.style.setProperty('--fit', String(fontScale));
    if (autofit && localName(autofit) === 'normAutofit') layer.dataset.fit = '1';

    const inner = el('div', 'sh-text-inner');
    const { sources, ownCount } = textSources(chain, ph, sctx);
    const fontRef = child(styleEl, 'fontRef');
    renderParagraphs(inner, paragraphs, {
      sctx,
      sources,
      ownCount,
      slotColor: fontRef ? colorIn(fontRef, colorCtx(sctx)) : null,
      slotFont: fontRef ? (attr(fontRef, 'idx') === 'major' ? sctx.theme.major : sctx.theme.minor) : null,
      key,
      fontScale,
      lineReduce,
    });
    layer.append(inner);
    return layer;
  }

  // ---------- shapes ----------

  function boxOf(xfrm, t) {
    const off = child(xfrm, 'off');
    const ext = child(xfrm, 'ext');
    if (!off || !ext) return null;
    const x = numAttr(off, 'x', 0);
    const y = numAttr(off, 'y', 0);
    const cx = numAttr(ext, 'cx', 0);
    const cy = numAttr(ext, 'cy', 0);
    return {
      x: (t.a + x * t.b) / EMU,
      y: (t.c + y * t.d) / EMU,
      w: (cx * t.b) / EMU,
      h: (cy * t.d) / EMU,
      rot: numAttr(xfrm, 'rot', 0) / 60000,
      flipH: boolAttr(xfrm, 'flipH') === true,
      flipV: boolAttr(xfrm, 'flipV') === true,
      local: { x, y },
      scaleX: t.b,
      scaleY: t.d,
    };
  }

  function propsChain(shape, env) {
    if (env.layer !== 'slide') return { chain: [shape], ph: null };
    const ph = placeholder(shape);
    if (!ph) return { chain: [shape], ph: null };
    const layoutPh = matchPlaceholder(placeholders(env.sctx.layoutPart), ph, { useIdx: true });
    const masterPh = matchPlaceholder(placeholders(env.sctx.masterPart), placeholder(layoutPh) || ph, { useIdx: false });
    return { chain: [shape, layoutPh, masterPh].filter(Boolean), ph };
  }

  function propsXfrm(chain, kind) {
    for (const node of chain) {
      const xfrm = kind === 'frame' ? child(node, 'xfrm') : path(node, kind === 'group' ? 'grpSpPr' : 'spPr', 'xfrm');
      if (xfrm && child(xfrm, 'off') && child(xfrm, 'ext')) return xfrm;
    }
    return null;
  }

  function positioned(box, className) {
    const node = el('div', className);
    node.style.left = `${box.x.toFixed(2)}px`;
    node.style.top = `${box.y.toFixed(2)}px`;
    node.style.width = `${Math.max(0, box.w).toFixed(2)}px`;
    node.style.height = `${Math.max(0, box.h).toFixed(2)}px`;
    if (box.rot) node.style.transform = `rotate(${box.rot}deg)`;
    return node;
  }

  function flipTransform(box) {
    if (!box.flipH && !box.flipV) return '';
    return `scale(${box.flipH ? -1 : 1}, ${box.flipV ? -1 : 1})`;
  }

  function partFor(index, env) {
    if (index === 0) return env.part;
    return index === 1 ? env.sctx.layoutPart : env.sctx.masterPart;
  }

  function resolveFill(chain, styleEl, env) {
    for (let i = 0; i < chain.length; i += 1) {
      const fill = fillIn(child(chain[i], 'spPr'), colorCtx(env.sctx), partFor(i, env));
      if (fill) return fill.type === 'group' ? env.groupFill || null : fill;
    }
    return styleFill(child(styleEl, 'fillRef'), env.sctx, env.part);
  }

  function resolveLine(chain, styleEl, env) {
    const base = styleLine(child(styleEl, 'lnRef'), env.sctx) || null;
    let explicit = null;
    for (const node of chain) {
      const ln = path(node, 'spPr', 'ln');
      if (ln) {
        explicit = lineOf(ln, colorCtx(env.sctx));
        break;
      }
    }
    if (!base && !explicit) return null;
    const line = { ...(base || {}), ...(explicit || {}) };
    if (explicit?.color || explicit?.width) {
      if (!explicit.none) delete line.none;
    }
    if (line.none || !line.color) return null;
    if (line.width == null) line.width = 1;
    return line;
  }

  function drawGeometry(node, box, chain, fill, line, env) {
    let geom = null;
    for (const item of chain) {
      const spPr = child(item, 'spPr');
      geom = child(spPr, 'prstGeom') || child(spPr, 'custGeom');
      if (geom) break;
    }
    const prst = geom && localName(geom) === 'prstGeom' ? attr(geom, 'prst') : geom ? null : 'rect';
    const isLine = prst && isLinePreset(prst);
    const hasFill = fill && fill.type !== 'none' && !isLine && !(prst && isOpenPreset(prst));
    if (!hasFill && !line) return;

    if (hasFill && fill.type === 'blip') {
      const pic = el('div', 'sh-fill');
      const radius = prst ? presetRadius(prst, box.w, box.h, geom) : '';
      if (radius) pic.style.borderRadius = radius;
      if (line) pic.style.border = `${line.width}px solid ${css(line.color)}`;
      applyBlipBackground(pic, fill, env.pending);
      node.append(pic);
      return;
    }

    const w = Math.max(box.w, 0.5);
    const h = Math.max(box.h, 0.5);
    const svg = svgEl('svg', { class: 'sh-geom', width: w, height: h, viewBox: `0 0 ${w} ${h}`, overflow: 'visible' });
    const g = svgEl('g');
    const flip = flipTransform(box);
    if (flip) g.setAttribute('transform', `translate(${box.flipH ? w : 0} ${box.flipV ? h : 0}) ${flip}`);
    svg.append(g);
    const stroke = line ? css(line.color) : 'none';
    const strokeAttrs = line
      ? { stroke, 'stroke-width': line.width, 'stroke-dasharray': dashArray(line.dash, line.width), 'vector-effect': 'non-scaling-stroke' }
      : {};

    if (isLine) {
      const d = prst.startsWith('bent')
        ? `M0 0 L${w / 2} 0 L${w / 2} ${h} L${w} ${h}`
        : prst.startsWith('curved')
          ? `M0 0 C${w / 2} 0 ${w / 2} ${h} ${w} ${h}`
          : `M0 0 L${w} ${h}`;
      const pathNode = svgEl('path', { d, fill: 'none', ...strokeAttrs });
      for (const [end, prop] of [['head', 'marker-start'], ['tail', 'marker-end']]) {
        if (line?.[end] && line[end] !== 'none') {
          const id = `m${(uid += 1)}`;
          const defs = svg.querySelector('defs') || svg.insertBefore(svgEl('defs'), svg.firstChild);
          const marker = svgEl('marker', { id, viewBox: '0 0 10 10', refX: '8', refY: '5', markerWidth: '5', markerHeight: '5', orient: 'auto-start-reverse' });
          marker.append(svgEl('path', { d: 'M0 0 L10 5 L0 10 Z', fill: stroke }));
          defs.append(marker);
          pathNode.setAttribute(prop, `url(#${id})`);
        }
      }
      g.append(pathNode);
      node.append(svg);
      return;
    }

    const paint = hasFill ? svgPaint(svg, fill) : 'none';
    if (geom && localName(geom) === 'custGeom') {
      for (const part of customPaths(geom, w, h)) {
        g.append(svgEl('path', {
          d: part.d,
          fill: part.fill ? paint : 'none',
          ...(part.stroke ? strokeAttrs : {}),
        }));
      }
    } else {
      g.append(svgEl('path', { d: presetPath(prst, w, h, geom), fill: paint, ...strokeAttrs }));
    }
    node.append(svg);
  }

  function renderPicture(shape, box, chain, env) {
    const node = positioned(box, 'sh sh-pic');
    const blipFill = child(shape, 'blipFill');
    const blip = child(blipFill, 'blip');
    const svgBlip = blip ? descendants(blip, 'svgBlip')[0] : null;
    const target = relPath(env.part, relationshipId(svgBlip, 'embed')) || relPath(env.part, relationshipId(blip, 'embed'));
    let geom = null;
    for (const item of chain) {
      geom = path(item, 'spPr', 'prstGeom');
      if (geom) break;
    }
    const radius = geom ? presetRadius(attr(geom, 'prst'), box.w, box.h, geom) : '';
    const frame = el('div', 'sh-pic-frame');
    if (radius) frame.style.borderRadius = radius;
    const flip = flipTransform(box);
    if (flip) frame.style.transform = flip;
    const line = resolveLine(chain, child(shape, 'style'), env);
    if (line) frame.style.boxShadow = `inset 0 0 0 ${line.width}px ${css(line.color)}`;
    const img = el('img');
    img.alt = '';
    img.draggable = false;
    const crop = child(blipFill, 'srcRect');
    const l = numAttr(crop, 'l', 0) / 100000;
    const t = numAttr(crop, 't', 0) / 100000;
    const r = numAttr(crop, 'r', 0) / 100000;
    const b = numAttr(crop, 'b', 0) / 100000;
    const iw = box.w / Math.max(0.01, 1 - l - r);
    const ih = box.h / Math.max(0.01, 1 - t - b);
    img.style.width = `${iw}px`;
    img.style.height = `${ih}px`;
    img.style.left = `${-iw * l}px`;
    img.style.top = `${-ih * t}px`;
    const alpha = child(blip, 'alphaModFix');
    if (alpha) img.style.opacity = String(numAttr(alpha, 'amt', 100000) / 100000);
    frame.append(img);
    node.append(frame);
    env.pending.push(mediaUrl(target).then(async (url) => {
      if (!url) {
        frame.classList.add('is-missing');
        img.remove();
        return;
      }
      img.src = url;
      try {
        await img.decode();
      } catch {
        frame.classList.add('is-missing');
        img.remove();
      }
    }));
    return node;
  }

  function renderTable(frame, box, env, shapePath) {
    const tbl = descendants(frame, 'tbl')[0];
    if (!tbl) return null;
    const node = positioned(box, 'sh sh-table');
    const tblPr = child(tbl, 'tblPr');
    const styled = !!child(tblPr, 'tableStyleId') || boolAttr(tblPr, 'firstRow') === true;
    const firstRow = boolAttr(tblPr, 'firstRow') === true;
    const bandRow = boolAttr(tblPr, 'bandRow') === true;
    const cctx = colorCtx(env.sctx);
    const accent = hexColor(env.sctx.theme.colors.accent1 || '4472C4');
    const tint = (color, amount) => ({
      r: Math.round(255 - (255 - color.r) * amount),
      g: Math.round(255 - (255 - color.g) * amount),
      b: Math.round(255 - (255 - color.b) * amount),
      a: 1,
    });
    const light = hexColor(env.sctx.theme.colors.lt1 || 'FFFFFF');
    const table = el('table');
    const cols = children(child(tbl, 'tblGrid'), 'gridCol').map((col) => (numAttr(col, 'w', 0) * box.scaleX) / EMU);
    const colgroup = el('colgroup');
    for (const w of cols) {
      const col = el('col');
      col.style.width = `${w}px`;
      colgroup.append(col);
    }
    table.append(colgroup);
    const paraIndex = new Map(shapeParagraphs(frame).map((p, index) => [p, index]));
    const { sources } = textSources([], null, env.sctx);
    children(tbl, 'tr').forEach((tr, ri) => {
      const row = el('tr');
      row.style.height = `${(numAttr(tr, 'h', 0) * box.scaleY) / EMU}px`;
      const header = firstRow && ri === 0;
      const bandIndex = ri - (firstRow ? 1 : 0);
      for (const tc of children(tr, 'tc')) {
        if (boolAttr(tc, 'hMerge') || boolAttr(tc, 'vMerge')) continue;
        const cell = el('td');
        const span = numAttr(tc, 'gridSpan', 1);
        const rowSpan = numAttr(tc, 'rowSpan', 1);
        if (span > 1) cell.colSpan = span;
        if (rowSpan > 1) cell.rowSpan = rowSpan;
        const tcPr = child(tc, 'tcPr');
        const m = (name, fallback) => numAttr(tcPr, name, fallback) / EMU;
        cell.style.padding = `${m('marT', 45720)}px ${m('marR', 91440)}px ${m('marB', 45720)}px ${m('marL', 91440)}px`;
        cell.style.verticalAlign = { ctr: 'middle', b: 'bottom' }[attr(tcPr, 'anchor')] || 'top';
        let fill = fillIn(tcPr, cctx, env.part);
        if (!fill && styled) {
          if (header) fill = { type: 'solid', color: accent };
          else if (bandRow) fill = { type: 'solid', color: tint(accent, bandIndex % 2 === 0 ? 0.4 : 0.2) };
          else fill = { type: 'solid', color: tint(accent, 0.2) };
        }
        if (fill) cell.style.background = cssFill(fill);
        const borderColor = styled ? css(light) : '#bfbfbf';
        for (const [side, name] of [['Left', 'lnL'], ['Right', 'lnR'], ['Top', 'lnT'], ['Bottom', 'lnB']]) {
          const ln = lineOf(child(tcPr, name), cctx);
          if (ln?.none) cell.style[`border${side}`] = 'none';
          else if (ln?.color) cell.style[`border${side}`] = `${Math.max(0.5, ln.width ?? 1)}px solid ${css(ln.color)}`;
          else cell.style[`border${side}`] = `1px solid ${borderColor}`;
        }
        const paragraphs = shapeParagraphs(tc).map((p) => ({ p, index: paraIndex.get(p) }));
        const cellSources = [path(tc, 'txBody', 'lstStyle'), ...sources].filter(Boolean);
        renderParagraphs(cell, paragraphs, {
          sctx: env.sctx,
          sources: cellSources,
          ownCount: path(tc, 'txBody', 'lstStyle') ? 1 : 0,
          slotColor: header ? light : null,
          slotBold: header,
          key: shapePath,
        });
        row.append(cell);
      }
      table.append(row);
    });
    node.append(table);
    return node;
  }

  async function renderChart(frame, node, env) {
    const chartRef = descendants(frame, 'chart')[0];
    const chartPart = await loadPart(relPath(env.part, relationshipId(chartRef)));
    node.classList.add('sh-chart');
    if (!chartPart) return;
    const doc = chartPart.root;
    const title = descendants(child(doc, 'chart'), 'title')[0];
    const titleText = title ? descendants(title, 'p').map((p) => paragraphText(p).trim()).filter(Boolean).join(' ') : '';
    const plot = descendants(doc, 'plotArea')[0];
    const chartEl = plot ? elementChildren(plot).find((n) => /Chart$/.test(localName(n))) : null;
    const kind = chartEl ? localName(chartEl) : '';
    const cctx = colorCtx(env.sctx);
    const palette = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
      .map((name) => hexColor(env.sctx.theme.colors[name] || '4472C4'));
    const numbers = (ref) => descendants(ref, 'pt')
      .map((pt) => ({ i: numAttr(pt, 'idx', 0), v: Number(child(pt, 'v')?.textContent) }))
      .sort((a, b) => a.i - b.i)
      .map((pt) => (Number.isFinite(pt.v) ? pt.v : 0));
    const series = chartEl ? children(chartEl, 'ser').map((ser, i) => {
      const spPr = child(ser, 'spPr');
      const fill = fillIn(spPr, cctx, chartPart);
      const color = fill?.type === 'solid' ? fill.color : palette[i % palette.length];
      return {
        name: descendants(child(ser, 'tx'), 'v').map((v) => v.textContent).join(' '),
        values: numbers(child(ser, 'val') || child(ser, 'yVal')),
        cats: descendants(child(ser, 'cat') || child(ser, 'xVal'), 'pt').map((pt) => child(pt, 'v')?.textContent || ''),
        color,
        points: children(ser, 'dPt').map((dPt) => ({ i: numAttr(child(dPt, 'idx'), 'val', 0), fill: fillIn(child(dPt, 'spPr'), cctx, chartPart) })),
      };
    }) : [];

    const w = parseFloat(node.style.width) || 300;
    const h = parseFloat(node.style.height) || 200;
    const svg = svgEl('svg', { class: 'chart-svg', width: w, height: h, viewBox: `0 0 ${w} ${h}` });
    const top = titleText ? 30 : 10;
    if (titleText) {
      const tt = svgEl('text', { x: w / 2, y: 20, 'text-anchor': 'middle', class: 'chart-title' });
      tt.textContent = titleText;
      svg.append(tt);
    }
    const cats = series[0]?.cats || [];
    const legendH = series.length > 1 || kind.includes('pie') || kind.includes('doughnut') ? 22 : 0;
    const bottom = h - 24 - legendH;
    const left = 36;
    const right = w - 12;

    if ((kind === 'pieChart' || kind === 'pie3DChart' || kind === 'doughnutChart') && series[0]) {
      const values = series[0].values;
      const total = values.reduce((sum, v) => sum + Math.max(0, v), 0) || 1;
      const r = Math.max(10, Math.min(w, bottom - top + 24) / 2 - 8);
      const cx = w / 2;
      const cy = top + (bottom + 24 - top) / 2;
      let angle = -Math.PI / 2;
      values.forEach((v, i) => {
        const sweep = (Math.max(0, v) / total) * Math.PI * 2;
        const x1 = cx + r * Math.cos(angle);
        const y1 = cy + r * Math.sin(angle);
        const x2 = cx + r * Math.cos(angle + sweep);
        const y2 = cy + r * Math.sin(angle + sweep);
        const pt = series[0].points.find((p) => p.i === i);
        const color = pt?.fill?.type === 'solid' ? pt.fill.color : palette[i % palette.length];
        const d = sweep >= Math.PI * 2 - 0.0001
          ? `M${cx - r} ${cy} A${r} ${r} 0 1 0 ${cx + r} ${cy} A${r} ${r} 0 1 0 ${cx - r} ${cy} Z`
          : `M${cx} ${cy} L${x1} ${y1} A${r} ${r} 0 ${sweep > Math.PI ? 1 : 0} 1 ${x2} ${y2} Z`;
        svg.append(svgEl('path', { d, fill: css(color), stroke: '#fff', 'stroke-width': 1 }));
        angle += sweep;
      });
      if (kind === 'doughnutChart') svg.append(svgEl('circle', { cx, cy, r: r * 0.5, fill: '#fff' }));
      cats.slice(0, 8).forEach((cat, i) => {
        const x = 12 + i * ((w - 24) / Math.min(8, cats.length));
        svg.append(svgEl('rect', { x, y: h - 16, width: 10, height: 10, fill: css(palette[i % palette.length]) }));
        const label = svgEl('text', { x: x + 14, y: h - 7, class: 'chart-label' });
        label.textContent = cat;
        svg.append(label);
      });
    } else if (series.length && (kind.startsWith('bar') || kind.startsWith('line') || kind.startsWith('area') || kind.startsWith('scatter'))) {
      const all = series.flatMap((s) => s.values);
      const rawMax = Math.max(0, ...all);
      const rawMin = Math.min(0, ...all);
      const step = niceStep((rawMax - rawMin || 1) / 4);
      const max = Math.ceil(rawMax / step) * step || step;
      const min = Math.floor(rawMin / step) * step;
      const span = max - min || 1;
      const y = (v) => bottom - ((v - min) / span) * (bottom - top);
      svg.append(svgEl('line', { x1: left, y1: y(0), x2: right, y2: y(0), stroke: '#999', 'stroke-width': 1 }));
      for (let v = min; v <= max + step / 2; v += step) {
        const gy = y(v);
        svg.append(svgEl('line', { x1: left, y1: gy, x2: right, y2: gy, stroke: '#e3e3e3', 'stroke-width': 1 }));
        const label = svgEl('text', { x: left - 4, y: gy + 3, 'text-anchor': 'end', class: 'chart-label' });
        label.textContent = Math.abs(v) >= 1000 ? `${Math.round(v / 100) / 10}k` : String(Number((Math.round(v / step) * step).toPrecision(12)));
        svg.append(label);
      }
      const count = Math.max(1, ...series.map((s) => s.values.length));
      const band = (right - left) / count;
      const horizontal = kind.startsWith('bar') && attr(child(chartEl, 'barDir'), 'val') === 'bar';
      if (kind.startsWith('bar') && !horizontal) {
        const bw = (band * 0.7) / series.length;
        series.forEach((s, si) => {
          s.values.forEach((v, i) => {
            const x = left + i * band + band * 0.15 + si * bw;
            const y0 = y(Math.max(0, v));
            const y1 = y(Math.min(0, v));
            svg.append(svgEl('rect', { x, y: y0, width: Math.max(1, bw - 1), height: Math.max(0.5, y1 - y0), fill: css(s.color) }));
          });
        });
      } else if (horizontal) {
        const xs = (v) => left + ((v - min) / span) * (right - left);
        const rowBand = (bottom - top) / count;
        const bh = (rowBand * 0.7) / series.length;
        series.forEach((s, si) => {
          s.values.forEach((v, i) => {
            const yy = top + i * rowBand + rowBand * 0.15 + si * bh;
            svg.append(svgEl('rect', { x: xs(Math.min(0, v)), y: yy, width: Math.max(1, Math.abs(xs(v) - xs(0))), height: Math.max(1, bh - 1), fill: css(s.color) }));
          });
        });
      } else {
        series.forEach((s) => {
          const pts = s.values.map((v, i) => `${left + i * band + band / 2},${y(v)}`).join(' ');
          if (kind.startsWith('area')) {
            svg.append(svgEl('polygon', { points: `${left + band / 2},${y(0)} ${pts} ${left + (s.values.length - 1) * band + band / 2},${y(0)}`, fill: css({ ...s.color, a: 0.6 }) }));
          } else {
            svg.append(svgEl('polyline', { points: pts, fill: 'none', stroke: css(s.color), 'stroke-width': 2.5 }));
          }
        });
      }
      if (!horizontal) {
        cats.forEach((cat, i) => {
          if (count > 12 && i % Math.ceil(count / 12)) return;
          const label = svgEl('text', { x: left + i * band + band / 2, y: bottom + 14, 'text-anchor': 'middle', class: 'chart-label' });
          label.textContent = cat;
          svg.append(label);
        });
      }
      if (series.length > 1) {
        series.forEach((s, i) => {
          const x = left + i * ((right - left) / series.length);
          svg.append(svgEl('rect', { x, y: h - 16, width: 10, height: 10, fill: css(s.color) }));
          const label = svgEl('text', { x: x + 14, y: h - 7, class: 'chart-label' });
          label.textContent = s.name;
          svg.append(label);
        });
      }
    } else {
      const label = svgEl('text', { x: w / 2, y: h / 2, 'text-anchor': 'middle', class: 'chart-title' });
      label.textContent = titleText || 'Chart';
      svg.append(label);
    }
    node.append(svg);
  }

  async function renderDiagram(frame, node, box, env) {
    const relIds = descendants(frame, 'relIds')[0];
    const dataPart = await loadPart(relPath(env.part, relationshipId(relIds, 'dm')));
    let drawingPath = null;
    const ext = dataPart ? descendants(dataPart.root, 'dataModelExt')[0] : null;
    if (ext) drawingPath = relPath(env.part, attr(ext, 'relId'));
    if (!drawingPath) drawingPath = relTarget(env.part, 'diagramDrawing');
    const drawing = await loadPart(drawingPath);
    if (!drawing) return;
    const tree = findSpTree(drawing.doc);
    const local = { a: 0, b: box.scaleX, c: 0, d: box.scaleY };
    const inner = el('div', 'sh-diagram');
    const subEnv = { ...env, part: drawing, layer: 'diagram', t: local, out: inner, keyed: false };
    forEachShape(tree, (shape, kind, shapePath) => renderNode(shape, kind, shapePath, subEnv));
    node.append(inner);
  }

  function renderNode(shape, kind, shapePath, env) {
    const cNvPr = descendants(shape, 'cNvPr')[0];
    if (boolAttr(cNvPr, 'hidden') === true) return;

    if (kind === 'group') {
      const xfrm = path(shape, 'grpSpPr', 'xfrm');
      let t = env.t;
      if (xfrm) {
        const off = child(xfrm, 'off');
        const ext = child(xfrm, 'ext');
        const chOff = child(xfrm, 'chOff');
        const chExt = child(xfrm, 'chExt');
        const sx = numAttr(chExt, 'cx', 0) ? numAttr(ext, 'cx', 0) / numAttr(chExt, 'cx', 1) : 1;
        const sy = numAttr(chExt, 'cy', 0) ? numAttr(ext, 'cy', 0) / numAttr(chExt, 'cy', 1) : 1;
        t = compose(env.t, {
          a: numAttr(off, 'x', 0) - numAttr(chOff, 'x', 0) * sx,
          b: sx,
          c: numAttr(off, 'y', 0) - numAttr(chOff, 'y', 0) * sy,
          d: sy,
        });
      }
      const groupFill = fillIn(child(shape, 'grpSpPr'), colorCtx(env.sctx), env.part) || env.groupFill;
      forEachShape(shape, (kid, kidKind, kidPath) => renderNode(kid, kidKind, kidPath, { ...env, t, groupFill }), `${shapePath}.`);
      return;
    }

    const { chain, ph } = propsChain(shape, env);
    if (env.layer !== 'slide' && env.layer !== 'diagram' && placeholder(shape)) return;
    const xfrm = propsXfrm(chain, kind);
    if (!xfrm) return;
    const box = boxOf(xfrm, env.t);
    if (!box) return;
    const key = env.keyed ? shapePath : null;
    const styleEl = child(shape, 'style') || chain.map((node) => child(node, 'style')).find(Boolean) || null;

    if (kind === 'pic') {
      env.out.append(renderPicture(shape, box, chain, env));
      return;
    }

    if (kind === 'frame') {
      const uri = attr(descendants(shape, 'graphicData')[0], 'uri') || '';
      if (uri.endsWith('/table')) {
        const table = renderTable(shape, box, env, key);
        if (table) env.out.append(table);
        return;
      }
      const node = positioned(box, 'sh sh-frame');
      if (uri.endsWith('/chart')) env.pending.push(renderChart(shape, node, env).catch(() => {}));
      else if (uri.endsWith('/diagram')) env.pending.push(renderDiagram(shape, node, box, env).catch(() => {}));
      else {
        const fallbackPic = descendants(shape, 'pic')[0];
        if (fallbackPic) {
          const picBox = { ...box, rot: 0, flipH: false, flipV: false };
          const pic = renderPicture(fallbackPic, { ...picBox, x: 0, y: 0 }, [fallbackPic], env);
          node.append(pic);
        }
      }
      env.out.append(node);
      return;
    }

    const node = positioned(box, 'sh');
    const fill = resolveFill(chain, styleEl, env);
    const line = resolveLine(chain, styleEl, env);
    drawGeometry(node, box, chain, fill, line, env);
    const text = renderTextLayer(box, shape, chain, ph, env.sctx, key, styleEl);
    if (text) node.append(text);
    if (node.childNodes.length) env.out.append(node);
  }

  function backgroundFill(sctx) {
    for (const part of [sctx.slidePart, sctx.layoutPart, sctx.masterPart]) {
      const bg = path(part?.root, 'cSld', 'bg');
      if (!bg) continue;
      const bgPr = child(bg, 'bgPr');
      if (bgPr) {
        const fill = fillIn(bgPr, colorCtx(sctx), part);
        if (fill) return fill;
      }
      const ref = child(bg, 'bgRef');
      if (ref) {
        const fill = styleFill(ref, sctx, part);
        if (fill) return fill;
      }
    }
    const white = hexColor(sctx.theme.colors[sctx.clrMap.bg1 || 'lt1'] || 'FFFFFF');
    return { type: 'solid', color: white };
  }

  return {
    width,
    height,
    async render(index) {
      const stage = el('div', 'pptx-slide');
      stage.style.width = `${width}px`;
      stage.style.height = `${height}px`;
      const sctx = await slideContext(index);
      if (!sctx) {
        stage.classList.add('is-missing');
        return stage;
      }
      stage.style.fontFamily = fontStack(sctx.theme.minor);
      const pending = [];
      const fill = backgroundFill(sctx);
      if (fill.type === 'blip') {
        stage.style.background = '#fff';
        const bg = el('div', 'pptx-bg');
        applyBlipBackground(bg, fill, pending);
        stage.append(bg);
      } else {
        stage.style.background = cssFill(fill);
      }
      const identity = { a: 0, b: 1, c: 0, d: 1 };
      const showMaster = (part) => attr(part?.root, 'showMasterSp') !== '0';
      const layers = [];
      if (showMaster(sctx.slidePart) && showMaster(sctx.layoutPart)) layers.push([sctx.masterPart, 'master']);
      if (showMaster(sctx.slidePart)) layers.push([sctx.layoutPart, 'layout']);
      layers.push([sctx.slidePart, 'slide']);
      for (const [part, layer] of layers) {
        if (!part) continue;
        const env = { sctx, part, layer, t: identity, out: stage, pending, keyed: layer === 'slide', groupFill: null };
        forEachShape(findSpTree(part.doc), (shape, kind, shapePath) => {
          try {
            renderNode(shape, kind, shapePath, env);
          } catch {
            // One malformed shape shouldn't blank the slide.
          }
        });
      }
      await Promise.all(pending);
      return stage;
    },
    destroy() {
      for (const url of urls) URL.revokeObjectURL(url);
      urls.length = 0;
      media.clear();
      parts.clear();
    },
  };
}
