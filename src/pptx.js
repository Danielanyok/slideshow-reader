import JSZip from 'jszip';
import { slideFromBlocks } from './model.js';
import { IDENTITY, chainXfrm, groupTransform, matchPlaceholder, xfrmBox } from './pptx-layout.js';
import { readingOrder } from './reading-order.js';
import {
  attr,
  boolAttr,
  child,
  children,
  descendants,
  findSpTree,
  forEachShape,
  localName,
  nearest,
  numAttr,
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
const PICTURE_TYPES = /\.(png|jpe?g|gif|bmp|webp)$/i;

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

function placeholderList(doc) {
  const list = [];
  if (!doc) return list;
  forEachShape(findSpTree(doc), (shape) => {
    const ph = placeholder(shape);
    if (ph) list.push({ el: shape, ph });
  });
  return list;
}

/**
 * Text blocks of a shape tree, each with its slide-space box (EMU) so they can be put in
 * reading order. Placeholders that don't set a position take it from the layout, then the master.
 * `geo` also collects pictures and the boxes of chart and SmartArt frames.
 */
function blocksFromTree(root, { keyed, layout = [], master = [], geo = null }) {
  const blocks = [];
  if (!root) return blocks;
  const visit = (el, kind, shapePath, t) => {
    if (kind === 'group') {
      const inner = groupTransform(el, t);
      forEachShape(el, (kid, kidKind, kidPath) => visit(kid, kidKind, kidPath, inner), `${shapePath}.`);
      return;
    }
    const ph = placeholder(el);
    const layoutPh = ph ? matchPlaceholder(layout, ph, { useIdx: true }) : null;
    const masterPh = ph ? matchPlaceholder(master, placeholder(layoutPh) || ph, { useIdx: false }) : null;
    const xfrm = chainXfrm([el, layoutPh, masterPh].filter(Boolean), kind);
    const box = xfrm ? xfrmBox(xfrm, t) : null;
    const key = keyed ? shapePath : null;
    if (kind === 'pic') {
      if (!geo || !box || boolAttr(descendants(el, 'cNvPr')[0], 'hidden') === true) return;
      const blipFill = child(el, 'blipFill');
      const embed = relationshipId(child(blipFill, 'blip'), 'embed');
      const crop = child(blipFill, 'srcRect');
      if (embed) {
        geo.pictures.push({
          key, box, embed,
          crop: ['l', 't', 'r', 'b'].reduce((out, side) => ({ ...out, [side]: numAttr(crop, side, 0) / 100000 }), {}),
        });
      }
      return;
    }
    if (kind === 'frame') {
      if (!descendants(el, 'tbl').length) {
        if (geo && box) {
          const graphic = descendants(el, 'graphicData')[0];
          for (const ref of graphic ? [...descendants(graphic, 'chart'), ...descendants(graphic, 'relIds')] : []) {
            const ids = [relationshipId(ref), relationshipId(ref, 'dm')].filter(Boolean);
            for (const id of ids) geo.frames.set(id, box);
          }
        }
        return;
      }
      const lines = shapeLines(el, key);
      if (lines.length) blocks.push({ role: 'body', lines, box });
      return;
    }
    const role = roleForPlaceholder(ph);
    if (!role) return;
    const lines = shapeLines(el, key);
    if (lines.length) blocks.push({ role, lines, box });
  };
  forEachShape(root, (el, kind, shapePath) => visit(el, kind, shapePath, IDENTITY));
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

/** Titles first, speaker notes last, everything else by where it sits on the slide. */
export function arrangeBlocks(blocks) {
  const titles = blocks.filter((block) => block.role === 'title');
  const notes = blocks.filter((block) => block.role === 'notes');
  const rest = blocks.filter((block) => block.role !== 'title' && block.role !== 'notes');
  return [...readingOrder(titles), ...readingOrder(rest), ...notes];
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

/**
 * Build the readable slide from its raw blocks, plus any blocks found later (text in pictures).
 * With `notes: false`, speaker notes are left out.
 */
export function composeSlide(number, source, extra = [], { notes = true } = {}) {
  const blocks = [...source.blocks, ...extra].filter((block) => notes || block.role !== 'notes');
  const ordered = dedupe(arrangeBlocks(blocks));
  return { number, title: slideTitle(ordered), source, ...slideFromBlocks(ordered) };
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

  const parts = new Map();
  const loadPart = (partPath) => {
    if (!parts.has(partPath)) {
      parts.set(partPath, (async () => {
        const xml = await zipText(zip, partPath);
        if (!xml) return null;
        try {
          const doc = parseXml(xml);
          const relsXml = await zipText(zip, relsPathFor(partPath));
          const partRels = relsXml ? parseRels(parseXml(relsXml)) : new Map();
          const masterRel = [...partRels.values()].find((entry) => entry.type.endsWith('/slideMaster'));
          return {
            placeholders: placeholderList(doc),
            masterPath: masterRel ? resolvePath(partPath, masterRel.target) : null,
          };
        } catch {
          return null;
        }
      })());
    }
    return parts.get(partPath);
  };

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
      slides.push(composeSlide(i + 1, { blocks: [], pictures: [] }));
      continue;
    }
    const slidePath = resolvePath('ppt/presentation.xml', rel.target);
    slidePaths.push(slidePath);
    const slideXml = await zipText(zip, slidePath);
    if (!slideXml) {
      slides.push(composeSlide(i + 1, { blocks: [], pictures: [] }));
      continue;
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

    const geo = { pictures: [], frames: new Map() };
    let blocks = [];
    try {
      const layoutRel = [...rels.values()].find((entry) => entry.type.endsWith('/slideLayout'));
      const layoutPath = layoutRel ? resolvePath(slidePath, layoutRel.target) : null;
      const layout = layoutPath ? await loadPart(layoutPath) : null;
      const master = layout?.masterPath ? await loadPart(layout.masterPath) : null;
      blocks = blocksFromTree(findSpTree(parseXml(slideXml)), {
        keyed: true, layout: layout?.placeholders || [], master: master?.placeholders || [], geo,
      });
    } catch (error) {
      if (error instanceof FileReadError) throw error;
      throw new FileReadError('Couldn’t read this PowerPoint file. It may be damaged.');
    }

    for (const [relId, relEntry] of rels) {
      const kind = relEntry.type.split('/').pop();
      if (kind !== 'chart' && kind !== 'diagramData') continue;
      const extraXml = await zipText(zip, resolvePath(slidePath, relEntry.target));
      if (!extraXml) continue;
      try {
        const lines = looseParagraphs(parseXml(extraXml));
        if (lines.length) blocks.push({ role: 'body', lines, box: geo.frames.get(relId) || null });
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

    const pictures = geo.pictures
      .map((picture) => {
        const rel = rels.get(picture.embed);
        if (!rel || rel.external) return null;
        const target = resolvePath(slidePath, rel.target);
        return PICTURE_TYPES.test(target) ? { ...picture, target } : null;
      })
      .filter(Boolean);
    slides.push(composeSlide(i + 1, { blocks, pictures }));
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
