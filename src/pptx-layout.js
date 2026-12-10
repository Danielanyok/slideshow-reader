import { child, numAttr, path } from './xml.js';

export const HEADER_TYPES = new Set(['dt', 'ftr', 'sldNum', 'hdr']);

export const IDENTITY = { a: 0, b: 1, c: 0, d: 1 };

export function normType(type) {
  if (type === 'title' || type === 'ctrTitle') return 'title';
  if (HEADER_TYPES.has(type)) return type;
  return 'body';
}

/** The layout or master placeholder a slide placeholder inherits from. `list` holds { el, ph } entries. */
export function matchPlaceholder(list, ph, { useIdx }) {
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

/** Transforms are x' = a + x * b, y' = c + y * d, in EMU. */
export function compose(parent, local) {
  return {
    a: parent.a + local.a * parent.b,
    b: local.b * parent.b,
    c: parent.c + local.c * parent.d,
    d: local.d * parent.d,
  };
}

/** Map a group's child coordinate space onto its parent's. */
export function groupTransform(group, t) {
  const xfrm = path(group, 'grpSpPr', 'xfrm');
  if (!xfrm) return t;
  const off = child(xfrm, 'off');
  const ext = child(xfrm, 'ext');
  const chOff = child(xfrm, 'chOff');
  const chExt = child(xfrm, 'chExt');
  const sx = numAttr(chExt, 'cx', 0) ? numAttr(ext, 'cx', 0) / numAttr(chExt, 'cx', 1) : 1;
  const sy = numAttr(chExt, 'cy', 0) ? numAttr(ext, 'cy', 0) / numAttr(chExt, 'cy', 1) : 1;
  return compose(t, {
    a: numAttr(off, 'x', 0) - numAttr(chOff, 'x', 0) * sx,
    b: sx,
    c: numAttr(off, 'y', 0) - numAttr(chOff, 'y', 0) * sy,
    d: sy,
  });
}

/** The first xfrm with a position along the shape's inheritance chain. */
export function chainXfrm(chain, kind) {
  for (const node of chain) {
    const xfrm = kind === 'frame' ? child(node, 'xfrm') : path(node, kind === 'group' ? 'grpSpPr' : 'spPr', 'xfrm');
    if (xfrm && child(xfrm, 'off') && child(xfrm, 'ext')) return xfrm;
  }
  return null;
}

/** Slide-space box of an xfrm, in EMU. */
export function xfrmBox(xfrm, t = IDENTITY) {
  const off = child(xfrm, 'off');
  const ext = child(xfrm, 'ext');
  if (!off || !ext) return null;
  return {
    x: t.a + numAttr(off, 'x', 0) * t.b,
    y: t.c + numAttr(off, 'y', 0) * t.d,
    w: numAttr(ext, 'cx', 0) * t.b,
    h: numAttr(ext, 'cy', 0) * t.d,
  };
}
