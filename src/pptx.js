import JSZip from 'jszip';
import { slideFromBlocks } from './model.js';
import {
  attr,
  child,
  children,
  descendants,
  findSpTree,
  forEachShape,
  localName,
  nearest,
  paragraphText,
  parseRels,
  placeholder,
  relationshipId,
  relsPathFor,
  resolvePath,
  shapeParagraphs,
  zipText,
} from './xml.js';

export class FileReadError extends Error {
  constructor(message) {
    super(message);
    this.name = 'FileReadError';
  }
}

const SKIP_PLACEHOLDERS = new Set(['ftr', 'dt', 'sldNum', 'hdr', 'sldImg']);
const ROLE_RANK = { title: 0, subtitle: 1, body: 2, notes: 3 };

function roleForPlaceholder(ph) {
  if (!ph) return 'body';
  const type = ph.type || 'body';
  if (SKIP_PLACEHOLDERS.has(type)) return null;
  if (type === 'title' || type === 'ctrTitle') return 'title';
  if (type === 'subTitle') return 'subtitle';
  return 'body';
}

/** Paragraph lines of a shape, each keyed so the renderer can find the same words on the slide. */
function shapeLines(shape, shapePath) {
  const lines = [];
  shapeParagraphs(shape).forEach((p, index) => {
    const text = paragraphText(p);
    if (text.trim()) lines.push({ text, key: shapePath == null ? null : `${shapePath}#${index}` });
  });
  return lines;
}

function blocksFromTree(root, { keyed }) {
  const blocks = [];
  if (!root) return blocks;
  const visit = (el, kind, shapePath) => {
    if (kind === 'group') {
      forEachShape(el, visit, `${shapePath}.`);
      return;
    }
    if (kind === 'pic') return;
    const key = keyed ? shapePath : null;
    if (kind === 'frame') {
      if (!descendants(el, 'tbl').length) return;
      const lines = shapeLines(el, key);
      if (lines.length) blocks.push({ role: 'body', lines });
      return;
    }
    const role = roleForPlaceholder(placeholder(el));
    if (!role) return;
    const lines = shapeLines(el, key);
    if (lines.length) blocks.push({ role, lines });
  };
  forEachShape(root, visit);
  return blocks;
}

function looseParagraphs(root) {
  const lines = [];
  for (const p of descendants(root, 'p')) {
    if (localName(p.parentNode) === 'p' || nearest(p, 'p')) continue;
    const text = paragraphText(p);
    if (text.trim()) lines.push({ text, key: null });
  }
  return lines;
}

function blockText(block) {
  return block.lines.map((line) => line.text.trim()).join('\n');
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
    const text = blockText(block);
    if (!text) return false;
    if (block.role === 'notes') return true;
    if (seen.has(text)) return false;
    seen.add(text);
    return true;
  });
}

function slideTitle(blocks) {
  const title = blocks.find((block) => block.role === 'title') || blocks.find((block) => block.role !== 'notes');
  if (!title) return '';
  return blockText(title).replace(/\s+/g, ' ').trim().slice(0, 90);
}

function browserParse(xml) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const root = doc.documentElement;
  if (root && localName(root) === 'parsererror') {
    throw new FileReadError('Couldn’t read this PowerPoint file. It may be damaged.');
  }
  return doc;
}

/** PowerPoint sections (Insert ▸ Section) map slide ids onto named groups. */
function readSections(presentation, slideIdToIndex) {
  const sections = [];
  for (const section of descendants(presentation, 'section')) {
    const name = attr(section, 'name') || 'Untitled section';
    const indexes = descendants(section, 'sldId')
      .map((el) => slideIdToIndex.get(el.getAttribute('id') || attr(el, 'id')))
      .filter((index) => index != null)
      .sort((a, b) => a - b);
    if (indexes.length) sections.push({ name, start: indexes[0], slides: indexes });
  }
  return sections;
}

/**
 * Read titles, body text, tables, grouped text, chart and SmartArt labels, and speaker notes.
 * Footer, date, and slide-number placeholders are left out.
 * The returned package is what the slide renderer draws from.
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

  const slideIds = children(child(presentation.documentElement, 'sldIdLst'), 'sldId');
  const slideIdToIndex = new Map();
  const slides = [];
  const slidePaths = [];

  for (let i = 0; i < slideIds.length; i += 1) {
    slideIdToIndex.set(slideIds[i].getAttribute('id') || attr(slideIds[i], 'id'), i);
    const relId = relationshipId(slideIds[i]);
    const rel = relId ? presentationRels.get(relId) : null;
    if (!rel || !/\/slide$/.test(rel.type)) {
      slidePaths.push(null);
      slides.push({ number: i + 1, title: '', ...slideFromBlocks([]) });
      continue;
    }
    const slidePath = resolvePath('ppt/presentation.xml', rel.target);
    slidePaths.push(slidePath);
    const slideXml = await zipText(zip, slidePath);
    if (!slideXml) {
      slides.push({ number: i + 1, title: '', ...slideFromBlocks([]) });
      continue;
    }

    let blocks = [];
    try {
      blocks = blocksFromTree(findSpTree(parseXml(slideXml)), { keyed: true });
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
        const lines = looseParagraphs(parseXml(extraXml));
        if (lines.length) blocks.push({ role: 'body', lines });
      } catch {
        // A chart we can't parse shouldn't hide the rest of the slide.
      }
    }

    const notesRel = [...rels.values()].find((entry) => entry.type.endsWith('/notesSlide'));
    if (notesRel) {
      const notesXml = await zipText(zip, resolvePath(slidePath, notesRel.target));
      if (notesXml) {
        try {
          const noteBlocks = blocksFromTree(findSpTree(parseXml(notesXml)), { keyed: false })
            .filter((block) => block.role === 'body');
          const lines = noteBlocks.flatMap((block) => block.lines);
          if (lines.length) blocks.push({ role: 'notes', lines: [{ text: 'Notes.', key: null }, ...lines] });
        } catch {
          // Notes are optional.
        }
      }
    }

    const ordered = dedupe(orderBlocks(blocks));
    slides.push({ number: i + 1, title: slideTitle(ordered), ...slideFromBlocks(ordered) });
  }

  if (!slides.length) {
    throw new FileReadError('This presentation has no slides.');
  }
  return {
    slides,
    sections: readSections(presentation, slideIdToIndex),
    pkg: { zip, parseXml, presentation, slidePaths },
  };
}
