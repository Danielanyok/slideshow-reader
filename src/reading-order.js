/**
 * Order boxes the way a person reads a page: rows from top to bottom, and inside a row,
 * columns from left to right, each column read to the end before the next (recursive XY-cut).
 * Items are { box: { x, y, w, h } } with y growing downward. Items without a box keep
 * their relative order and go last.
 */
export function readingOrder(items) {
  const placed = items.filter((item) => validBox(item.box)).map((item, order) => ({ item, box: item.box, order }));
  const loose = items.filter((item) => !validBox(item.box));
  return [...cut(placed, 0).map((entry) => entry.item), ...loose];
}

function validBox(box) {
  return box && [box.x, box.y, box.w, box.h].every(Number.isFinite) && box.w >= 0 && box.h >= 0;
}

const MAX_DEPTH = 64;

function cut(items, depth) {
  if (items.length <= 1 || depth > MAX_DEPTH) return inFileOrder(items);
  const rows = split(items, 'y', 'h');
  const columns = split(items, 'x', 'w');
  // Cut where the whitespace is widest for the size of the text around it: a gutter between
  // columns of single lines beats the small gaps between their rows, and the reverse holds
  // for a grid of cards laid out in rows.
  const best = [rows, columns]
    .filter((option) => option.groups.length > 1)
    .sort((a, b) => b.score - a.score)[0];
  if (!best) return inFileOrder(items);
  return best.groups.flatMap((group) => cut(group, depth + 1));
}

/**
 * Split along one axis wherever nothing spans the gap. Boxes may overlap by a small
 * fraction of their own size, since text boxes on slides often touch.
 */
function split(items, pos, size) {
  const sorted = [...items].sort((a, b) => a.box[pos] - b.box[pos] || a.box[size] - b.box[size]);
  const runs = [];
  const gaps = [];
  let current = [];
  let end = -Infinity;
  for (const item of sorted) {
    const start = item.box[pos];
    const slack = Math.min(item.box[size], end - (current[0]?.box[pos] ?? start)) * 0.2;
    if (current.length && start >= end - Math.max(0, slack)) {
      gaps.push(start - end);
      runs.push(current);
      current = [];
      end = -Infinity;
    }
    current.push(item);
    end = Math.max(end, start + item.box[size]);
  }
  if (current.length) runs.push(current);
  if (runs.length < 2) return { groups: runs, score: -Infinity };

  // Only cut at the widest gaps; narrower ones are handled further down, inside each part.
  const widest = Math.max(...gaps);
  const groups = [runs[0]];
  gaps.forEach((gap, i) => {
    if (gap >= widest * 0.8) groups.push(runs[i + 1]);
    else groups[groups.length - 1] = groups[groups.length - 1].concat(runs[i + 1]);
  });
  const sizes = items.map((item) => item.box[size]).sort((a, b) => a - b);
  const typical = sizes[Math.floor(sizes.length / 2)] || 1;
  return { groups, score: widest / typical };
}

/** Boxes that overlap with no clean cut (a badge on a card, say) keep the order they were made in. */
function inFileOrder(items) {
  return [...items].sort((a, b) => a.order - b.order);
}
