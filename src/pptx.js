import JSZip from 'jszip';
import { slideFromBlocks } from './model.js';

export class FileReadError extends Error {
  constructor(message) {
    super(message);
    this.name = 'FileReadError';
  }
}

const SKIP_PLACEHOLDERS = new Set(['ftr', 'dt', 'sldNum', 'hdr', 'sldImg']);
const ROLE_RANK = { title: 0, subtitle: 1, body: 2, notes: 3 };

function localName(node) {
  if (!node) return '';
  if (node.localName) return node.localName;
  const name = String(node.nodeName || '');
  const idx = name.indexOf(':');
  return idx >= 0 ? name.slice(idx + 1) : name;
}

function elementChildren(node) {
  const out = [];
  const kids = node?.childNodes || [];
  for (let i = 0; i < kids.length; i += 1) {
    if (kids[i].nodeType === 1) out.push(kids[i]);
  }
  return out;
}

function descendants(root, name) {
  const out = [];
  const walk = (node) => {
    for (const child of elementChildren(node)) {
      if (localName(child) === name) out.push(child);
      walk(child);
    }
  };
  walk(root);
  return out;
}

function nearest(el, name) {
  let node = el?.parentNode;
  while (node && node.nodeType === 1) {
    if (localName(node) === name) return node;
    node = node.parentNode;
  }
  return null;
}

function attr(el, local) {
  const attrs = el?.attributes;
  if (!attrs) return null;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i];
    const n = a.localName || a.name || '';
    if (n === local || n.endsWith(`:${local}`)) return a.value;
  }
  return null;
}

function paragraphText(p) {
  let out = '';
  const walk = (node) => {
    for (const child of elementChildren(node)) {
      const name = localName(child);
      if (name === 't') out += child.textContent || '';
      else if (name === 'br' || name === 'cr') out += '\n';
      else walk(child);
    }
  };
  walk(p);
  return out;
}

function paragraphsIn(root) {
  const lines = [];
  for (const p of descendants(root, 'p')) {
    if (nearest(p, 'p')) continue;
    const text = paragraphText(p).trim();
    if (text) lines.push(text);
  }
  return lines;
}

function textFromBodies(root) {
  const lines = [];
  for (const body of descendants(root, 'txBody')) {
    for (const child of elementChildren(body)) {
      if (localName(child) !== 'p') continue;
      const text = paragraphText(child).trim();
      if (text) lines.push(text);
    }
  }
  return lines.join('\n');
}

function placeholderType(shape) {
  const ph = descendants(shape, 'ph')[0];
  if (!ph) return null;
  return ph.getAttribute('type') || attr(ph, 'type') || 'body';
}

function roleForPlaceholder(ph) {
  if (ph == null) return 'body';
  if (SKIP_PLACEHOLDERS.has(ph)) return null;
  if (ph === 'title' || ph === 'ctrTitle') return 'title';
  if (ph === 'subTitle') return 'subtitle';
  return 'body';
}

function tableLines(frame) {
  const lines = [];
  for (const row of descendants(frame, 'tr')) {
    if (nearest(row, 'tr')) continue;
    const cells = [];
    for (const cell of descendants(row, 'tc')) {
      if (nearest(cell, 'tr') !== row) continue;
      const text = textFromBodies(cell).trim();
      if (text) cells.push(text.replace(/\s+/g, ' '));
    }
    if (cells.length) lines.push(cells.join('\n'));
  }
  return lines.join('\n');
}

function walkShapes(node, visit) {
  for (const child of elementChildren(node)) {
    const name = localName(child);
    if (name === 'AlternateContent') {
      const choice = elementChildren(child).find((el) => localName(el) === 'Choice');
      const fallback = elementChildren(child).find((el) => localName(el) === 'Fallback');
      walkShapes(choice || fallback || child, visit);
      continue;
    }
    if (name === 'sp' || name === 'cxnSp') {
      visit(child, 'shape');
      continue;
    }
    if (name === 'graphicFrame') {
      visit(child, 'frame');
      continue;
    }
    if (name === 'grpSp' || name === 'spTree') walkShapes(child, visit);
  }
}

function blocksFromTree(root) {
  const blocks = [];
  if (!root) return blocks;
  walkShapes(root, (shape, kind) => {
    if (kind === 'frame') {
      const table = tableLines(shape);
      if (table) blocks.push({ role: 'body', text: table });
      return;
    }
    const role = roleForPlaceholder(placeholderType(shape));
    if (!role) return;
    const text = textFromBodies(shape).trim();
    if (text) blocks.push({ role, text });
  });
  return blocks;
}

function orderBlocks(blocks) {
  return blocks
    .map((block, index) => ({ block, index }))
    .sort((a, b) => (ROLE_RANK[a.block.role] - ROLE_RANK[b.block.role]) || (a.index - b.index))
    .map((entry) => entry.block);
}

function dedupe(blocks) {
  const seen = new Set();
  return blocks.filter((block) => {
    const key = block.text.trim();
    if (!key) return false;
    if (block.role === 'notes') return true;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function relationshipId(el) {
  const ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  if (typeof el?.getAttributeNS === 'function') {
    const value = el.getAttributeNS(ns, 'id');
    if (value) return value;
  }
  const attrs = el?.attributes;
  if (!attrs) return null;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i];
    const name = a.name || '';
    const local = a.localName || name.split(':').pop();
    if (local !== 'id') continue;
    const ns = a.namespaceURI || '';
    if (name.includes(':') || ns.includes('relationships')) return a.value;
  }
  return null;
}

function findSpTree(doc) {
  return descendants(doc, 'spTree')[0] || doc.documentElement || doc;
}

function parseRels(doc) {
  const map = new Map();
  if (!doc) return map;
  for (const rel of descendants(doc, 'Relationship')) {
    const id = rel.getAttribute('Id') || attr(rel, 'Id');
    if (!id) continue;
    map.set(id, {
      type: rel.getAttribute('Type') || attr(rel, 'Type') || '',
      target: rel.getAttribute('Target') || attr(rel, 'Target') || '',
    });
  }
  return map;
}

function relsPathFor(filePath) {
  const parts = filePath.split('/');
  const file = parts.pop();
  return [...parts, '_rels', `${file}.rels`].join('/');
}

function resolvePath(fromFile, target) {
  const raw = String(target || '');
  if (raw.startsWith('/')) return raw.replace(/^\/+/, '');
  const dir = fromFile.split('/').slice(0, -1);
  for (const part of String(target || '').split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') dir.pop();
    else dir.push(part);
  }
  return dir.join('/');
}

function browserParse(xml) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const root = doc.documentElement;
  if (root && localName(root) === 'parsererror') {
    throw new FileReadError('Couldn’t read this PowerPoint file. It may be damaged.');
  }
  return doc;
}

async function zipText(zip, path) {
  const file = zip.file(String(path || '').replace(/^\/+/, ''));
  if (!file) return null;
  let text = await file.async('string');
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  return text;
}

/**
 * Read titles, body text, tables, grouped text, chart and SmartArt labels, and speaker notes.
 * Footer, date, and slide-number placeholders are left out.
 */
export async function extractPptx(data, options = {}) {
  const parseXml = options.parseXml || browserParse;
  let zip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    throw new FileReadError('Couldn’t open this file as a PowerPoint .pptx.');
  }

  const presentationXml = await zipText(zip, 'ppt/presentation.xml');
  const presentationRelsXml = await zipText(zip, 'ppt/_rels/presentation.xml.rels');
  if (!presentationXml || !presentationRelsXml) {
    throw new FileReadError('This isn’t a PowerPoint .pptx file. Choose a .pptx or a .pdf.');
  }

  let presentation;
  let presentationRels;
  try {
    presentation = parseXml(presentationXml);
    presentationRels = parseRels(parseXml(presentationRelsXml));
  } catch (error) {
    if (error instanceof FileReadError) throw error;
    throw new FileReadError('Couldn’t read this PowerPoint file. It may be damaged.');
  }

  const slideIds = descendants(presentation, 'sldId');
  const slides = [];

  for (let i = 0; i < slideIds.length; i += 1) {
    const relId = relationshipId(slideIds[i]);
    const rel = relId ? presentationRels.get(relId) : null;
    if (!rel || !/\/slide$/.test(rel.type)) {
      slides.push({ number: i + 1, ...slideFromBlocks([]) });
      continue;
    }
    const slidePath = resolvePath('ppt/presentation.xml', rel.target);
    const slideXml = await zipText(zip, slidePath);
    if (!slideXml) {
      slides.push({ number: i + 1, ...slideFromBlocks([]) });
      continue;
    }

    let blocks = [];
    try {
      const slideDoc = parseXml(slideXml);
      blocks = blocksFromTree(findSpTree(slideDoc));
    } catch (error) {
      if (error instanceof FileReadError) throw error;
      throw new FileReadError('Couldn’t read this PowerPoint file. It may be damaged.');
    }

    const relXml = await zipText(zip, relsPathFor(slidePath));
    let rels = new Map();
    if (relXml) {
      try {
        rels = parseRels(parseXml(relXml));
      } catch {
        rels = new Map();
      }
    }

    for (const relEntry of rels.values()) {
      const kind = relEntry.type.split('/').pop();
      if (kind !== 'chart' && kind !== 'diagramData') continue;
      const extraXml = await zipText(zip, resolvePath(slidePath, relEntry.target));
      if (!extraXml) continue;
      try {
        const extraDoc = parseXml(extraXml);
        const text = paragraphsIn(extraDoc).join('\n');
        if (text) blocks.push({ role: 'body', text });
      } catch {
        // A chart we can't parse shouldn't hide the rest of the slide.
      }
    }

    const notesRel = [...rels.values()].find((entry) => entry.type.endsWith('/notesSlide'));
    if (notesRel) {
      const notesXml = await zipText(zip, resolvePath(slidePath, notesRel.target));
      if (notesXml) {
        try {
          const notesDoc = parseXml(notesXml);
          const noteBlocks = blocksFromTree(findSpTree(notesDoc)).filter((block) => block.role === 'body');
          const noteText = noteBlocks.map((block) => block.text).join('\n').trim();
          if (noteText) blocks.push({ role: 'notes', text: `Notes.\n${noteText}` });
        } catch {
          // Notes are optional.
        }
      }
    }

    const ordered = dedupe(orderBlocks(blocks));
    slides.push({ number: i + 1, ...slideFromBlocks(ordered) });
  }

  if (!slides.length) {
    throw new FileReadError('This presentation has no slides.');
  }
  return { slides };
}
