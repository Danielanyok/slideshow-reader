export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export function localName(node) {
  if (!node) return '';
  if (node.localName) return node.localName;
  const name = String(node.nodeName || '');
  const idx = name.indexOf(':');
  return idx >= 0 ? name.slice(idx + 1) : name;
}

export function elementChildren(node) {
  const out = [];
  const kids = node?.childNodes || [];
  for (let i = 0; i < kids.length; i += 1) {
    if (kids[i].nodeType === 1) out.push(kids[i]);
  }
  return out;
}

export function child(node, name) {
  if (!node) return null;
  return elementChildren(node).find((el) => localName(el) === name) || null;
}

export function children(node, name) {
  if (!node) return [];
  return elementChildren(node).filter((el) => localName(el) === name);
}

/** First match along a path of direct children, e.g. path(sp, 'spPr', 'xfrm', 'off'). */
export function path(node, ...names) {
  let cur = node;
  for (const name of names) {
    cur = child(cur, name);
    if (!cur) return null;
  }
  return cur;
}

export function descendants(root, name) {
  const out = [];
  const walk = (node) => {
    for (const el of elementChildren(node)) {
      if (localName(el) === name) out.push(el);
      walk(el);
    }
  };
  walk(root);
  return out;
}

export function nearest(el, name) {
  let node = el?.parentNode;
  while (node && node.nodeType === 1) {
    if (localName(node) === name) return node;
    node = node.parentNode;
  }
  return null;
}

export function attr(el, local) {
  const attrs = el?.attributes;
  if (!attrs) return null;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i];
    const n = a.localName || a.name || '';
    if (n === local || n.endsWith(`:${local}`)) return a.value;
  }
  return null;
}

export function numAttr(el, local, fallback = null) {
  const raw = attr(el, local);
  if (raw == null || raw === '') return fallback;
  const n = Number(raw);
  return Number.isFinite(n) ? n : fallback;
}

export function boolAttr(el, local) {
  const raw = attr(el, local);
  if (raw == null) return null;
  return raw === '1' || raw === 'true';
}

export function relationshipId(el, local = 'id') {
  if (typeof el?.getAttributeNS === 'function') {
    const value = el.getAttributeNS(REL_NS, local);
    if (value) return value;
  }
  const attrs = el?.attributes;
  if (!attrs) return null;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i];
    const name = a.name || '';
    const ln = a.localName || name.split(':').pop();
    if (ln !== local) continue;
    const ns = a.namespaceURI || '';
    if (name.includes(':') || ns.includes('relationships')) return a.value;
  }
  return null;
}

/** Text of one a:p, with line breaks as "\n". Renderer and reader both rely on this exact string. */
export function paragraphText(p) {
  let out = '';
  const walk = (node) => {
    for (const el of elementChildren(node)) {
      const name = localName(el);
      if (name === 't') out += el.textContent || '';
      else if (name === 'br' || name === 'cr') out += '\n';
      else walk(el);
    }
  };
  walk(p);
  return out;
}

/** Every a:p of a shape in document order. Paragraph keys are indexes into this list. */
export function shapeParagraphs(shape) {
  const out = [];
  for (const body of descendants(shape, 'txBody')) {
    for (const el of elementChildren(body)) {
      if (localName(el) === 'p') out.push(el);
    }
  }
  return out;
}

/**
 * Visit the drawable children of a shape tree or group, giving each a stable path.
 * mc:AlternateContent resolves to its Choice, the same way in every caller.
 */
export function forEachShape(container, visit, prefix = '') {
  let index = 0;
  const step = (node) => {
    for (const el of elementChildren(node)) {
      const name = localName(el);
      if (name === 'AlternateContent') {
        const choice = child(el, 'Choice');
        const fallback = child(el, 'Fallback');
        step(choice || fallback || el);
        continue;
      }
      let kind = null;
      if (name === 'sp' || name === 'cxnSp') kind = 'shape';
      else if (name === 'pic') kind = 'pic';
      else if (name === 'graphicFrame') kind = 'frame';
      else if (name === 'grpSp') kind = 'group';
      if (!kind) continue;
      visit(el, kind, `${prefix}${index}`);
      index += 1;
    }
  };
  step(container);
}

export function findSpTree(doc) {
  return descendants(doc, 'spTree')[0] || doc.documentElement || doc;
}

export function placeholder(shape) {
  const nv = child(shape, 'nvSpPr') || child(shape, 'nvPicPr') || child(shape, 'nvGraphicFramePr') || child(shape, 'nvCxnSpPr');
  const ph = nv ? path(nv, 'nvPr', 'ph') : null;
  if (!ph) return null;
  return { type: attr(ph, 'type') || null, idx: attr(ph, 'idx') };
}

export function parseRels(doc) {
  const map = new Map();
  if (!doc) return map;
  for (const rel of descendants(doc, 'Relationship')) {
    const id = attr(rel, 'Id');
    if (!id) continue;
    map.set(id, {
      type: attr(rel, 'Type') || '',
      target: attr(rel, 'Target') || '',
      external: attr(rel, 'TargetMode') === 'External',
    });
  }
  return map;
}

export function relsPathFor(filePath) {
  const parts = filePath.split('/');
  const file = parts.pop();
  return [...parts, '_rels', `${file}.rels`].join('/');
}

export function resolvePath(fromFile, target) {
  const raw = String(target || '');
  if (raw.startsWith('/')) return raw.replace(/^\/+/, '');
  const dir = fromFile.split('/').slice(0, -1);
  for (const part of raw.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') dir.pop();
    else dir.push(part);
  }
  return dir.join('/');
}

export async function zipText(zip, filePath) {
  const file = zip.file(String(filePath || '').replace(/^\/+/, ''));
  if (!file) return null;
  let text = await file.async('string');
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  return text;
}
