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
  const words = itemsToWords(items);
  if (!words.length) return [];
  const grouped = new Map();
  for (const word of words) {
    if (!grouped.has(word.line)) grouped.set(word.line, []);
    grouped.get(word.line).push(word);
  }
  const lines = [...grouped.keys()]
    .sort((a, b) => a - b)
    .map((key) => {
      const lineWords = grouped.get(key);
      return {
        height: Math.max(...lineWords.map((word) => word.height || 0)),
        words: lineWords.map((word) => ({ text: word.text, rects: word.rects })),
      };
    });
  const rest = lines.slice(1).map((line) => line.height).sort((a, b) => a - b);
  const typical = rest[Math.floor(rest.length / 2)] || 0;
  return lines.map((line, index) => ({
    role: index === 0 && typical > 0 && line.height >= typical * 1.15 ? 'title' : 'body',
    words: line.words,
  }));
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
