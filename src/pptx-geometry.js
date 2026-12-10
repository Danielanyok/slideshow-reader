import { attr, child, children, elementChildren, localName, numAttr } from './xml.js';

const LINE_PRESETS = new Set([
  'line', 'lineInv', 'straightConnector1', 'bentConnector2', 'bentConnector3', 'bentConnector4', 'bentConnector5',
  'curvedConnector2', 'curvedConnector3', 'curvedConnector4', 'curvedConnector5',
]);

/** Presets with no closed outline worth filling. They draw as an outline-free box (text only). */
const OPEN_PRESETS = new Set(['arc', 'bracketPair', 'bracePair', 'leftBracket', 'rightBracket', 'leftBrace', 'rightBrace']);

export function isLinePreset(prst) {
  return LINE_PRESETS.has(prst);
}

export function isOpenPreset(prst) {
  return OPEN_PRESETS.has(prst);
}

function adj(geom, name, fallback) {
  const gd = children(child(geom, 'avLst'), 'gd').find((el) => attr(el, 'name') === name);
  const fmla = gd ? attr(gd, 'fmla') : null;
  const match = fmla ? /val\s+(-?\d+)/.exec(fmla) : null;
  return match ? Number(match[1]) : fallback;
}

function star(points, w, h, inner) {
  const out = [];
  for (let i = 0; i < points * 2; i += 1) {
    const r = i % 2 === 0 ? 0.5 : 0.5 * inner;
    const a = -Math.PI / 2 + (i * Math.PI) / points;
    out.push([w * (0.5 + r * Math.cos(a)), h * (0.5 + r * Math.sin(a))]);
  }
  return out;
}

function polygonFor(prst, w, h, geom) {
  const m = Math.min(w, h);
  switch (prst) {
    case 'triangle': {
      const x = w * (adj(geom, 'adj', 50000) / 100000);
      return [[x, 0], [w, h], [0, h]];
    }
    case 'rtTriangle':
      return [[0, 0], [w, h], [0, h]];
    case 'diamond':
    case 'flowChartDecision':
      return [[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]];
    case 'parallelogram':
    case 'flowChartInputOutput': {
      const o = Math.min(w, m * (adj(geom, 'adj', 25000) / 100000));
      return [[o, 0], [w, 0], [w - o, h], [0, h]];
    }
    case 'trapezoid': {
      const o = Math.min(w / 2, m * (adj(geom, 'adj', 25000) / 100000));
      return [[o, 0], [w - o, 0], [w, h], [0, h]];
    }
    case 'pentagon':
      return [[w / 2, 0], [w, h * 0.38], [w * 0.81, h], [w * 0.19, h], [0, h * 0.38]];
    case 'hexagon': {
      const o = Math.min(w / 2, m * (adj(geom, 'adj', 25000) / 100000));
      return [[o, 0], [w - o, 0], [w, h / 2], [w - o, h], [o, h], [0, h / 2]];
    }
    case 'octagon': {
      const o = Math.min(w / 2, h / 2, m * (adj(geom, 'adj', 29289) / 100000));
      return [[o, 0], [w - o, 0], [w, o], [w, h - o], [w - o, h], [o, h], [0, h - o], [0, o]];
    }
    case 'homePlate': {
      const o = Math.min(w, m * (adj(geom, 'adj', 50000) / 100000));
      return [[0, 0], [w - o, 0], [w, h / 2], [w - o, h], [0, h]];
    }
    case 'chevron': {
      const o = Math.min(w / 2, m * (adj(geom, 'adj', 50000) / 100000));
      return [[0, 0], [w - o, 0], [w, h / 2], [w - o, h], [0, h], [o, h / 2]];
    }
    case 'rightArrow':
    case 'leftArrow': {
      const shaft = adj(geom, 'adj1', 50000) / 100000;
      const head = Math.min(w, m * (adj(geom, 'adj2', 50000) / 100000));
      const y1 = (h * (1 - shaft)) / 2;
      const y2 = h - y1;
      const pts = [[0, y1], [w - head, y1], [w - head, 0], [w, h / 2], [w - head, h], [w - head, y2], [0, y2]];
      return prst === 'leftArrow' ? pts.map(([x, y]) => [w - x, y]) : pts;
    }
    case 'upArrow':
    case 'downArrow': {
      const shaft = adj(geom, 'adj1', 50000) / 100000;
      const head = Math.min(h, m * (adj(geom, 'adj2', 50000) / 100000));
      const x1 = (w * (1 - shaft)) / 2;
      const x2 = w - x1;
      const pts = [[x1, h], [x1, head], [0, head], [w / 2, 0], [w, head], [x2, head], [x2, h]];
      return prst === 'downArrow' ? pts.map(([x, y]) => [x, h - y]) : pts;
    }
    case 'plus':
    case 'mathPlus': {
      const o = m * (adj(geom, 'adj', 25000) / 100000);
      return [[o, 0], [w - o, 0], [w - o, o], [w, o], [w, h - o], [w - o, h - o], [w - o, h], [o, h], [o, h - o], [0, h - o], [0, o], [o, o]]
        .map(([x, y]) => [x, y]);
    }
    case 'snip1Rect': {
      const o = m * (adj(geom, 'adj', 16667) / 100000);
      return [[0, 0], [w - o, 0], [w, o], [w, h], [0, h]];
    }
    case 'snip2SameRect': {
      const o = m * (adj(geom, 'adj1', 16667) / 100000);
      return [[o, 0], [w - o, 0], [w, o], [w, h], [0, h], [0, o]];
    }
    case 'star4':
      return star(4, w, h, 0.38);
    case 'star5':
      return star(5, w, h, 0.38);
    case 'star6':
      return star(6, w, h, 0.5);
    case 'flowChartOffpageConnector':
      return [[0, 0], [w, 0], [w, h * 0.8], [w / 2, h], [0, h * 0.8]];
    default:
      return null;
  }
}

function pointsPath(points) {
  return `${points.map(([x, y], i) => `${i ? 'L' : 'M'}${x.toFixed(2)} ${y.toFixed(2)}`).join(' ')} Z`;
}

function roundRectPath(w, h, r) {
  const rr = Math.max(0, Math.min(r, w / 2, h / 2));
  if (!rr) return `M0 0 H${w} V${h} H0 Z`;
  return `M${rr} 0 H${w - rr} A${rr} ${rr} 0 0 1 ${w} ${rr} V${h - rr} A${rr} ${rr} 0 0 1 ${w - rr} ${h} H${rr} A${rr} ${rr} 0 0 1 0 ${h - rr} V${rr} A${rr} ${rr} 0 0 1 ${rr} 0 Z`;
}

function ellipsePath(w, h) {
  const rx = w / 2;
  const ry = h / 2;
  return `M0 ${ry} A${rx} ${ry} 0 1 0 ${w} ${ry} A${rx} ${ry} 0 1 0 0 ${ry} Z`;
}

/** SVG path data for a preset shape, in pixels of the shape box. */
export function presetPath(prst, w, h, geom) {
  const m = Math.min(w, h);
  switch (prst) {
    case 'ellipse':
    case 'flowChartConnector':
    case 'donut':
    case 'pie':
    case 'chord':
      return ellipsePath(w, h);
    case 'roundRect':
    case 'flowChartAlternateProcess':
    case 'wedgeRoundRectCallout':
      return roundRectPath(w, h, m * (adj(geom, 'adj', 16667) / 100000));
    case 'round1Rect':
    case 'round2SameRect':
    case 'round2DiagRect':
      return roundRectPath(w, h, m * (adj(geom, 'adj1', 16667) / 100000));
    case 'flowChartTerminator':
      return roundRectPath(w, h, m / 2);
    default: {
      const poly = polygonFor(prst, w, h, geom);
      return poly ? pointsPath(poly) : `M0 0 H${w} V${h} H0 Z`;
    }
  }
}

/** Border radius CSS for clipping pictures into simple shapes. */
export function presetRadius(prst, w, h, geom) {
  if (prst === 'ellipse') return '50%';
  if (prst === 'roundRect') return `${Math.min(w, h) * (adj(geom, 'adj', 16667) / 100000)}px`;
  return '';
}

/** SVG paths for a:custGeom. Returns [{d, fill, stroke}]. */
export function customPaths(geom, w, h) {
  const out = [];
  for (const pathEl of children(child(geom, 'pathLst'), 'path')) {
    const pw = numAttr(pathEl, 'w', 0) || w || 1;
    const ph = numAttr(pathEl, 'h', 0) || h || 1;
    const sx = w / pw;
    const sy = h / ph;
    const parts = [];
    let cx = 0;
    let cy = 0;
    const pt = (el) => [numAttr(el, 'x', 0) * sx, numAttr(el, 'y', 0) * sy];
    for (const cmd of elementChildren(pathEl)) {
      const name = localName(cmd);
      const pts = children(cmd, 'pt').map(pt);
      if (name === 'moveTo' && pts[0]) {
        [cx, cy] = pts[0];
        parts.push(`M${cx.toFixed(2)} ${cy.toFixed(2)}`);
      } else if (name === 'lnTo' && pts[0]) {
        [cx, cy] = pts[0];
        parts.push(`L${cx.toFixed(2)} ${cy.toFixed(2)}`);
      } else if (name === 'cubicBezTo' && pts.length === 3) {
        parts.push(`C${pts.map(([x, y]) => `${x.toFixed(2)} ${y.toFixed(2)}`).join(' ')}`);
        [cx, cy] = pts[2];
      } else if (name === 'quadBezTo' && pts.length === 2) {
        parts.push(`Q${pts.map(([x, y]) => `${x.toFixed(2)} ${y.toFixed(2)}`).join(' ')}`);
        [cx, cy] = pts[1];
      } else if (name === 'arcTo') {
        const wr = numAttr(cmd, 'wR', 0) * sx;
        const hr = numAttr(cmd, 'hR', 0) * sy;
        const st = (numAttr(cmd, 'stAng', 0) / 60000) * (Math.PI / 180);
        const sw = (numAttr(cmd, 'swAng', 0) / 60000) * (Math.PI / 180);
        const ox = cx - wr * Math.cos(st);
        const oy = cy - hr * Math.sin(st);
        const ex = ox + wr * Math.cos(st + sw);
        const ey = oy + hr * Math.sin(st + sw);
        const large = Math.abs(sw) > Math.PI ? 1 : 0;
        const sweep = sw > 0 ? 1 : 0;
        parts.push(`A${wr.toFixed(2)} ${hr.toFixed(2)} 0 ${large} ${sweep} ${ex.toFixed(2)} ${ey.toFixed(2)}`);
        cx = ex;
        cy = ey;
      } else if (name === 'close') {
        parts.push('Z');
      }
    }
    if (parts.length) {
      out.push({
        d: parts.join(' '),
        fill: attr(pathEl, 'fill') !== 'none',
        stroke: attr(pathEl, 'stroke') !== '0' && attr(pathEl, 'stroke') !== 'false',
      });
    }
  }
  return out;
}
