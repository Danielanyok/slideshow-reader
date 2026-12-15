import { readingOrder } from './reading-order.js';

function fontSizeOf(item) {
  const tr = item.transform || [0, 0, 0, 0, 0, 0];
  return Math.hypot(tr[2], tr[3]) || Math.hypot(tr[0], tr[1]) || item.height || 12;
}

function charPieces(item) {
  const tr = item.transform || [1, 0, 0, 1, 0, 0];
  const str = item.str;
  const len = str.length || 1;
  const adv = (item.width || 0) / len;
  const dx = tr[0];
  const dy = tr[1];
  const vlen = Math.hypot(dx, dy) || 1;
  const ux = dx / vlen;
  const uy = dy / vlen;
  const height = item.height || fontSizeOf(item);
  const pieces = [];
  for (let i = 0; i < str.length; i += 1) {
    if (/\s/.test(str[i])) {
      pieces.push(null);
      continue;
    }
    pieces.push({
      ch: str[i],
      x: tr[4] + ux * adv * i,
      baseline: tr[5] + uy * adv * i,
      width: adv,
      height,
    });
  }
  return pieces;
}

function mergeRects(pieces) {
  if (!pieces.length) return [];
  const groups = [[pieces[0]]];
  for (let i = 1; i < pieces.length; i += 1) {
    const prev = groups[groups.length - 1];
    const last = prev[prev.length - 1];
    const piece = pieces[i];
    const sameLine = Math.abs(piece.baseline - last.baseline) < 0.8 && piece.x >= last.x - 0.4;
    if (sameLine) prev.push(piece);
    else groups.push([piece]);
  }
  return groups.map((group) => {
    const x = Math.min(...group.map((p) => p.x));
    const right = Math.max(...group.map((p) => p.x + p.width));
    const height = Math.max(...group.map((p) => p.height));
    return {
      x,
      baseline: group[0].baseline,
      width: Math.max(0, right - x),
      height,
    };
  });
}

/**
 * Turn PDF.js text items into words with PDF-space rectangles.
 * Items without a string (marked-content markers) are ignored.
 */
export function itemsToWords(items) {
  const words = [];
  let buf = '';
  let pieces = [];
  let line = 0;
  let prev = null;

  function flush() {
    if (!buf) {
      pieces = [];
      return;
    }
    const height = pieces.reduce((max, p) => Math.max(max, p.height), 0);
    words.push({
      text: buf,
      rects: mergeRects(pieces),
      height,
      line,
    });
    buf = '';
    pieces = [];
  }

  for (const item of items || []) {
    if (!item || typeof item.str !== 'string' || item.str.length === 0) continue;
    const tr = item.transform || [1, 0, 0, 1, 0, 0];
    const size = fontSizeOf(item);
    const x = tr[4];
    const baseline = tr[5];
    const width = item.width || 0;

    if (prev) {
      const sameLine = Math.abs(baseline - prev.baseline) < Math.max(size, prev.fontSize) * 0.55;
      const hardBreak = !sameLine || prev.hasEOL;
      if (hardBreak) {
        flush();
        line += 1;
      } else {
        const gap = x - (prev.x + prev.width);
        if (gap > Math.max(size * 0.15, 1.25)) flush();
      }
    }

    for (const piece of charPieces(item)) {
      if (!piece) {
        flush();
        continue;
      }
      buf += piece.ch;
      pieces.push(piece);
    }

    prev = { x, baseline, width, fontSize: size, hasEOL: !!item.hasEOL };
    if (item.hasEOL) flush();
  }
  flush();
  return words;
}

export function linesFromItems(items) {
  return linesFromWords(itemsToWords(items));
}

/**
 * Group words ({ text, rects, height, line }) into lines in reading order, and mark a
 * larger first line as the title. Rects are in PDF space, with y growing upward.
 */
export function linesFromWords(words) {
  if (!words.length) return [];
  const grouped = new Map();
  let key = -1;
  let prev = null;
  for (const word of words) {
    // A wide gap on one baseline is usually two columns written row by row.
    const start = word.rects[0]?.x;
    const prevEnd = prev?.rects.length ? Math.max(...prev.rects.map((r) => r.x + r.width)) : null;
    const wideGap = prev && prev.line === word.line && start != null && prevEnd != null
      && start - prevEnd > Math.max(word.height, prev.height) * 2.5;
    if (!prev || prev.line !== word.line || wideGap) key += 1;
    if (!grouped.has(key)) grouped.set(key, []);
    grouped.get(key).push(word);
    prev = word;
  }
  const lines = orderLines([...grouped.keys()]
    .sort((a, b) => a - b)
    .map((key) => {
      const lineWords = grouped.get(key);
      return {
        height: Math.max(...lineWords.map((word) => word.height || 0)),
        words: lineWords.map((word) => ({ text: word.text, rects: word.rects, ...(word.spot ? { spot: word.spot } : {}) })),
      };
    }));
  const rest = lines.slice(1).map((line) => line.height).sort((a, b) => a - b);
  const typical = rest[Math.floor(rest.length / 2)] || 0;
  return lines.map((line, index) => ({
    role: index === 0 && typical > 0 && line.height >= typical * 1.15 ? 'title' : 'body',
    words: line.words,
  }));
}

/** Page box of a line with y growing downward, from its glyph rects in PDF space. */
function lineBox(line) {
  const rects = line.words.flatMap((word) => word.rects || []);
  if (!rects.length) return null;
  const left = Math.min(...rects.map((r) => r.x));
  const right = Math.max(...rects.map((r) => r.x + r.width));
  const top = Math.max(...rects.map((r) => r.baseline + r.height * 0.82));
  const bottom = Math.min(...rects.map((r) => r.baseline - r.height * 0.22));
  return { x: left, y: -top, w: right - left, h: top - bottom };
}

/**
 * Put lines in reading order. A line sitting just below another of the same size, and
 * overlapping it sideways, continues that paragraph; paragraphs are then ordered by
 * position. So columns and side boxes are read whole, whatever order the file lists them in.
 */
export function orderLines(lines) {
  const placed = [];
  const loose = [];
  lines.forEach((line, order) => {
    const box = lineBox(line);
    if (box) placed.push({ line, box, order });
    else loose.push(line);
  });
  placed.sort((a, b) => a.box.y - b.box.y || a.order - b.order);
  const paragraphs = [];
  for (const entry of placed) {
    let best = null;
    for (const paragraph of paragraphs) {
      const last = paragraph.entries[paragraph.entries.length - 1];
      if (!continues(last.box, entry.box, last.line.height, entry.line.height)) continue;
      const gap = entry.box.y - (last.box.y + last.box.h);
      if (!best || gap < best.gap) best = { paragraph, gap };
    }
    if (best) {
      best.paragraph.entries.push(entry);
      best.paragraph.box = union(best.paragraph.box, entry.box);
    } else {
      paragraphs.push({ entries: [entry], box: entry.box, order: entry.order });
    }
  }
  paragraphs.sort((a, b) => a.order - b.order);
  return [...readingOrder(paragraphs).flatMap((paragraph) => paragraph.entries.map((entry) => entry.line)), ...loose];
}

function continues(above, below, aboveHeight, belowHeight) {
  const size = Math.max(aboveHeight, belowHeight) || above.h;
  const sameSize = Math.min(aboveHeight, belowHeight) >= Math.max(aboveHeight, belowHeight) * 0.75;
  const gap = below.y - (above.y + above.h);
  const overlap = Math.min(above.x + above.w, below.x + below.w) - Math.max(above.x, below.x);
  return sameSize && gap > -size * 0.5 && gap < size * 0.9 && overlap > 0;
}

function union(a, b) {
  const x = Math.min(a.x, b.x);
  const y = Math.min(a.y, b.y);
  return { x, y, w: Math.max(a.x + a.w, b.x + b.w) - x, h: Math.max(a.y + a.h, b.y + b.h) - y };
}

/** Axis-aligned CSS box for a PDF-space glyph rect, through a PDF.js viewport. */
export function rectToViewport(rect, viewport) {
  const top = rect.baseline + rect.height * 0.82;
  const bottom = rect.baseline - rect.height * 0.22;
  const [x1, y1] = viewport.convertToViewportPoint(rect.x, top);
  const [x2, y2] = viewport.convertToViewportPoint(rect.x + rect.width, bottom);
  return {
    left: Math.min(x1, x2),
    top: Math.min(y1, y2),
    width: Math.abs(x2 - x1),
    height: Math.abs(y2 - y1),
  };
}

function boxHit(box, x, y) {
  const right = box.left + box.width;
  const bottom = box.top + box.height;
  const dx = x < box.left ? box.left - x : x > right ? x - right : 0;
  const dy = y < box.top ? box.top - y : y > bottom ? y - bottom : 0;
  return {
    inside: dx === 0 && dy === 0,
    edge: Math.hypot(dx, dy),
    center: Math.hypot(x - (box.left + box.width / 2), y - (box.top + box.height / 2)),
  };
}

/**
 * Word index for a click on the rendered page. A point inside a word wins;
 * otherwise the nearest word with a box. Coordinates match rectToViewport.
 * Returns -1 when nothing on the page has a position.
 */
export function nearestWordIndex(words, x, y, viewport) {
  if (!viewport || !Array.isArray(words)) return -1;
  let best = -1;
  let bestInside = false;
  let bestEdge = Infinity;
  let bestCenter = Infinity;
  words.forEach((word, index) => {
    for (const rect of word?.rects || []) {
      if (!rect || !(rect.width > 0) || !(rect.height > 0)) continue;
      const box = rectToViewport(rect, viewport);
      if (!(box.width > 0) || !(box.height > 0)) continue;
      const hit = boxHit(box, x, y);
      const better = best < 0 || (hit.inside
        ? !bestInside || hit.center < bestCenter || (hit.center === bestCenter && index < best)
        : !bestInside && (hit.edge < bestEdge || (hit.edge === bestEdge && (hit.center < bestCenter || (hit.center === bestCenter && index < best)))));
      if (!better) continue;
      best = index;
      bestInside = hit.inside;
      bestEdge = hit.edge;
      bestCenter = hit.center;
    }
  });
  return best;
}

/** Playing or paused: skip to the word and keep going. Otherwise start there. */
export function pdfWordAction(transport) {
  return transport === 'playing' || transport === 'paused' ? 'skip' : 'start';
}
