import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { DOMParser } from '@xmldom/xmldom';
import { buildSamplePdf, buildSamplePptx } from '../scripts/fixtures.mjs';
import { createEngine } from '../src/engine.js';
import { slideFromBlocks, slideFromLines } from '../src/model.js';
import { itemsToWords, linesFromItems, nearestWordIndex, pdfWordAction, rectToViewport } from '../src/pdf-text.js';
import { arrangeBlocks, composeSlide, extractPptx } from '../src/pptx.js';
import { readingOrder } from '../src/reading-order.js';
import { css, DEFAULT_CLR_MAP, luminance, readClrMap, resolveColorElement } from '../src/pptx-color.js';
import { isLinePreset, presetPath } from '../src/pptx-geometry.js';
import { elementChildren } from '../src/xml.js';
import {
  fallbackMarks,
  isSentenceEnd,
  maxWordsForRate,
  nextChunkEnd,
  utterancePieces,
  wordIndexForChar,
} from '../src/timing.js';
import { classifyFile } from '../src/validate.js';
import { defaultVoice, pickVoices } from '../src/voices.js';

const parseXml = (xml) => new DOMParser().parseFromString(xml, 'application/xml');

function wordsOf(slide) {
  return slide.words.map((word) => word.text);
}

const SITE = 'https://danielanyok.github.io/slideshow-reader/';
const TITLE = 'Read PowerPoint and PDF slides aloud | Slideshow Reader';
const DESCRIPTION = 'Open a PowerPoint or PDF in the browser and hear every slide read aloud, with the spoken word highlighted. The file stays on your computer.';

test('home page names one canonical GitHub Pages address', () => {
  const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
  assert.ok(TITLE.length >= 30 && TITLE.length <= 60, TITLE.length);
  assert.ok(DESCRIPTION.length >= 110 && DESCRIPTION.length <= 160, DESCRIPTION.length);
  assert.equal(html.match(/<title>/g).length, 1);
  assert.match(html, new RegExp(`<title>${TITLE}</title>`));
  assert.match(html, new RegExp(`<link rel="canonical" href="${SITE}" />`));
  assert.match(html, new RegExp(`<meta property="og:url" content="${SITE}" />`));
  assert.match(html, /<meta name="twitter:card" content="summary_large_image" \/>/);
  assert.match(html, /<meta property="og:image" content="https:\/\/danielanyok\.github\.io\/slideshow-reader\/og\.jpg" \/>/);
  assert.match(html, /"@type": "WebApplication"/);
  assert.match(html, /<h1 id="hero-title">/);
  assert.match(html, /<h2 class="facts-title">What it reads<\/h2>/);
  assert.match(html, /alt="A slide being read, with the spoken word highlighted in yellow"/);
  assert.doesNotMatch(html, /noindex/);

  const robots = readFileSync(new URL('../public/robots.txt', import.meta.url), 'utf8');
  assert.match(robots, /^User-agent: \*\nAllow: \/\n\nSitemap: https:\/\/danielanyok\.github\.io\/slideshow-reader\/sitemap\.xml\n$/);

  const sitemap = readFileSync(new URL('../public/sitemap.xml', import.meta.url), 'utf8');
  assert.match(sitemap, /<loc>https:\/\/danielanyok\.github\.io\/slideshow-reader\/<\/loc>/);
  assert.equal(sitemap.match(/<loc>/g).length, 1);
});

test('rejects everything except pptx and pdf', () => {
  const pdf = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d]);
  const zip = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
  const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]);
  const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);

  assert.equal(classifyFile('Deck.PDF', pdf).kind, 'pdf');
  assert.equal(classifyFile('deck.pptx', zip).kind, 'pptx');
  assert.match(classifyFile('notes.docx', zip).message, /isn’t supported/);
  assert.match(classifyFile('photo.png', png).message, /isn’t supported/);
  assert.match(classifyFile('old.ppt', ole).message, /\.pptx/);
  assert.match(classifyFile('renamed.pptx', ole).message, /old \.ppt/i);
  assert.match(classifyFile('deck.pdf', zip).message, /isn’t one/);
  assert.match(classifyFile('deck.pptx', png).message, /isn’t a \.pptx/);
});

test('reads titles, body, tables, groups, charts, notes, and skips empty slides', async () => {
  const deck = await extractPptx(await buildSamplePptx(), { parseXml });
  assert.equal(deck.slides.length, 3);

  assert.deepEqual(wordsOf(deck.slides[0]), [
    'Welcome',
    'This', 'deck', 'is', 'read', 'aloud', 'in', 'the', 'browser.',
    'Notes.',
    'Point', 'out', 'that', 'nothing', 'is', 'uploaded.',
  ]);
  assert.equal(deck.slides[0].blocks[0].role, 'title');
  assert.equal(deck.slides[0].blocks.at(-1).role, 'notes');
  assert.equal(wordsOf(deck.slides[0]).includes('Confidential'), false);
  assert.equal(deck.slides[0].words[0].breakAfter, true);

  assert.equal(deck.slides[1].empty, true);
  assert.equal(deck.slides[1].number, 2);

  assert.deepEqual(wordsOf(deck.slides[2]), [
    'Highlights',
    'Three', 'things',
    'Sentences', 'land', 'on', 'their', 'own.',
    'The', 'highlight', 'follows', 'the', 'voice.',
    'Word', 'timing',
    'Stays', 'in', 'sync',
    'Grouped', 'caption',
    'Shown', 'text',
    'Chart', 'label',
    'SmartArt', 'point',
  ]);
  assert.equal(wordsOf(deck.slides[2]).includes('Hidden'), false);
  assert.equal(deck.slides[2].blocks[0].role, 'title');
  assert.equal(deck.slides[2].blocks[1].role, 'subtitle');
});

test('sections come from the section list without adding slides', async () => {
  const deck = await extractPptx(await buildSamplePptx(), { parseXml });
  assert.equal(deck.slides.length, 3);
  assert.deepEqual(deck.sections, [
    { name: 'Opening', start: 0, slides: [0, 1] },
    { name: 'Details', start: 2, slides: [2] },
  ]);
  assert.equal(deck.pkg.slidePaths.length, 3);
});

test('each slide word carries the id of the drawn word it lights up', async () => {
  const deck = await extractPptx(await buildSamplePptx(), { parseXml });
  const [title, firstBody] = deck.slides[0].words;
  assert.match(title.vis, /^[\d.]+#0:0$/);
  assert.match(firstBody.vis, /^[\d.]+#0:0$/);
  assert.notEqual(title.vis, firstBody.vis);
  const notes = deck.slides[0].words.filter((word) => !word.vis).map((word) => word.text);
  assert.deepEqual(notes, ['Notes.', 'Point', 'out', 'that', 'nothing', 'is', 'uploaded.']);

  const slide = slideFromBlocks([{ role: 'body', lines: [{ text: 'One two\nthree', key: '4#1' }] }]);
  assert.deepEqual(slide.words.map((word) => word.vis), ['4#1:0', '4#1:1', '4#1:2']);
});

test('theme colors resolve through the color map and modifiers', () => {
  const doc = parseXml(`<a:root xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <a:schemeClr val="tx1"/>
    <a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>
    <a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr>
    <a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr>
  </a:root>`);
  const [tx, accent, red, placeholder] = elementChildren(doc.documentElement);
  const theme = { colors: { dk1: '000000', lt1: 'FFFFFF', accent1: '4472C4' } };
  const dark = { theme, clrMap: readClrMap(null) };
  const flipped = { theme, clrMap: readClrMap(null, { ...DEFAULT_CLR_MAP, tx1: 'lt1' }) };

  assert.equal(css(resolveColorElement(tx, dark)), 'rgb(0, 0, 0)');
  assert.equal(css(resolveColorElement(tx, flipped)), 'rgb(255, 255, 255)');
  assert.ok(luminance(resolveColorElement(accent, dark)) < luminance({ r: 0x44, g: 0x72, b: 0xc4 }));
  assert.equal(css(resolveColorElement(red, dark)), 'rgba(255, 0, 0, 0.5)');
  assert.equal(resolveColorElement(placeholder, dark), null);
  assert.equal(css(resolveColorElement(placeholder, { ...dark, phClr: { r: 200, g: 100, b: 0, a: 1 } })), 'rgb(100, 50, 0)');
});

test('preset shapes become SVG paths', () => {
  assert.match(presetPath('rect', 100, 50), /^M\s*0[ ,]0/);
  assert.ok(presetPath('ellipse', 100, 50).length > 0);
  assert.ok(presetPath('rightArrow', 100, 50).length > 0);
  assert.equal(isLinePreset('line'), true);
  assert.equal(isLinePreset('rect'), false);
});

test('a zip that is not a presentation is rejected', async () => {
  const JSZip = (await import('jszip')).default;
  const zip = new JSZip();
  zip.file('hello.txt', 'nope');
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  await assert.rejects(() => extractPptx(bytes, { parseXml }), /isn’t a PowerPoint/);
});

test('chunking stays on sentence boundaries and survives abbreviations', () => {
  const words = 'Dr. Smith stays here. Then more words follow the first idea.'.split(/\s+/).map((text) => ({ text }));
  assert.equal(isSentenceEnd('Dr.'), false);
  assert.equal(isSentenceEnd('here.'), true);
  const end = nextChunkEnd(words, 0, maxWordsForRate(1));
  assert.equal(words.slice(0, end).map((word) => word.text).join(' '), 'Dr. Smith stays here.');

  const title = [{ text: 'Welcome', breakAfter: true }, { text: 'Body', breakAfter: true }];
  assert.equal(nextChunkEnd(title, 0, 20), 1);
});

test('boundary indexes map back onto the spoken words', () => {
  const words = ['Hello', 'world', 'again.'].map((text) => ({ text }));
  const { text, pieces } = utterancePieces(words, 0, 3);
  assert.equal(text, 'Hello world again.');
  assert.equal(wordIndexForChar(pieces, 0), 0);
  assert.equal(wordIndexForChar(pieces, 4), 0);
  assert.equal(wordIndexForChar(pieces, 6), 1);
  assert.equal(wordIndexForChar(pieces, 12), 2);
});

test('estimated timings move forward with the words', () => {
  const slow = [{ text: 'extraordinary' }, { text: 'day' }];
  const fast = [{ text: 'a' }, { text: 'day' }];
  const slowMark = fallbackMarks(slow, 0, 2, 0, 1)[0].at;
  const fastMark = fallbackMarks(fast, 0, 2, 0, 1)[0].at;
  assert.ok(slowMark > fastMark);
  assert.equal(fallbackMarks(slow, 0, 2, 0, 1).some((mark) => mark.index === 0), false);
  assert.ok(maxWordsForRate(0.6) < maxWordsForRate(1.4));
});

test('pdf text items become positioned words and a larger first line is the title', () => {
  const items = [
    { str: 'Quarterly notes', transform: [28, 0, 0, 28, 72, 720], width: 220, height: 28, hasEOL: true },
    { str: 'The first', transform: [14, 0, 0, 14, 72, 680], width: 70, height: 14, hasEOL: false },
    { str: 'page', transform: [14, 0, 0, 14, 150, 680], width: 36, height: 14, hasEOL: true },
  ];
  const words = itemsToWords(items);
  assert.deepEqual(words.map((word) => word.text), ['Quarterly', 'notes', 'The', 'first', 'page']);
  assert.equal(words[0].line, 0);
  assert.equal(words[2].line, 1);
  assert.ok(words[0].rects[0].x < words[1].rects[0].x);
  assert.ok(words[3].rects[0].x > words[2].rects[0].x);

  const lines = linesFromItems(items);
  assert.equal(lines[0].role, 'title');
  assert.equal(lines[1].role, 'body');

  const box = rectToViewport(words[0].rects[0], {
    convertToViewportPoint(x, y) {
      return [x * 2, (792 - y) * 2];
    },
  });
  assert.equal(box.left, words[0].rects[0].x * 2);
  assert.ok(box.width > 0);
  assert.ok(box.height > 0);
});

test('block text keeps paragraph breaks as separate highlight groups', () => {
  const slide = slideFromBlocks([
    { role: 'body', text: 'Line one\nLine two' },
  ]);
  assert.equal(slide.blocks.length, 2);
  assert.deepEqual(wordsOf(slide), ['Line', 'one', 'Line', 'two']);
  assert.equal(slide.words[1].breakAfter, true);
});

test('sample pdf is a real PDF document', () => {
  const bytes = buildSamplePdf();
  assert.equal(String.fromCharCode(...bytes.slice(0, 5)), '%PDF-');
  const text = new TextDecoder().decode(bytes);
  assert.match(text, /Quarterly notes/);
  assert.match(text, /Empty pages are skipped/);
});

test('the voice list keeps the five most natural voices and always Samantha', () => {
  const voice = (name, lang = 'en-US', localService = true) => ({ name, lang, localService });
  const voices = [
    voice('Zarvox'), voice('Bad News'), voice('Fred'), voice('Albert'),
    voice('Microsoft Aria Online (Natural) - English (United States)', 'en-US', false),
    voice('Microsoft Jenny Online (Natural) - English (United States)', 'en-US', false),
    voice('Microsoft Guy Online (Natural) - English (United States)', 'en-US', false),
    voice('Ava (Premium)'), voice('Evan (Enhanced)'), voice('Google US English', 'en-US', false),
    voice('Samantha'), voice('Daniel', 'en-GB'), voice('Amélie', 'fr-CA'),
  ];
  const picked = pickVoices(voices, 'en-US');
  const names = picked.map((v) => v.name);
  assert.equal(picked.length, 5);
  assert.ok(names.includes('Samantha'));
  assert.equal(defaultVoice(picked).name, 'Samantha');
  assert.ok(names.every((name) => !/Zarvox|Bad News|Fred|Albert|Amélie/.test(name)));
  assert.ok(names.includes('Microsoft Aria Online (Natural) - English (United States)'));

  const noSamantha = pickVoices(voices.filter((v) => v.name !== 'Samantha'), 'en-US');
  assert.equal(noSamantha.length, 5);
  assert.match(defaultVoice(noSamantha).name, /\(Natural\)/);

  const twice = pickVoices([voice('Samantha'), voice('Samantha'), voice('Karen', 'en-AU')], 'en-US');
  assert.deepEqual(twice.map((v) => v.name), ['Samantha', 'Karen']);
});

test('reading order goes down the page, and reads each column to the end', () => {
  const box = (name, x, y, w, h) => ({ name, box: { x, y, w, h } });
  const names = (items) => readingOrder(items).map((item) => item.name);

  assert.deepEqual(names([
    box('right column', 520, 120, 400, 400),
    box('footer', 40, 560, 880, 30),
    box('left top', 40, 120, 400, 180),
    box('heading', 40, 20, 880, 60),
    box('left bottom', 40, 320, 400, 200),
  ]), ['heading', 'left top', 'left bottom', 'right column', 'footer']);

  assert.deepEqual(names([
    box('b', 500, 100, 300, 100),
    box('a', 100, 104, 300, 100),
    box('d', 500, 260, 300, 100),
    box('c', 100, 258, 300, 100),
  ]), ['a', 'b', 'c', 'd']);

  assert.deepEqual(names([{ name: 'no box' }, box('only', 0, 0, 10, 10)]), ['only', 'no box']);
});

test('slide titles come first and speaker notes last, the rest by position', () => {
  const block = (role, text, box) => ({ role, box, lines: [{ text, key: null }] });
  const ordered = arrangeBlocks([
    block('notes', 'Notes.'),
    block('body', 'Right', { x: 6e6, y: 2e6, w: 4e6, h: 3e6 }),
    block('body', 'Caption', { x: 1e6, y: 5.5e6, w: 9e6, h: 5e5 }),
    block('body', 'Left', { x: 1e6, y: 2e6, w: 4e6, h: 3e6 }),
    block('title', 'Title', { x: 1e6, y: 6e6, w: 9e6, h: 1e6 }),
  ]);
  assert.deepEqual(ordered.map((entry) => entry.lines[0].text), ['Title', 'Left', 'Right', 'Caption', 'Notes.']);
});

test('pdf columns are read one after the other even when the file interleaves them', () => {
  const line = (str, x, y, width) => ({ str, transform: [12, 0, 0, 12, x, y], width, height: 12, hasEOL: true });
  const items = [
    { str: 'Two columns', transform: [24, 0, 0, 24, 72, 740], width: 160, height: 24, hasEOL: true },
    line('Left one', 72, 700, 60),
    line('Right one', 320, 700, 64),
    line('Left two', 72, 685, 60),
    line('Right two', 320, 685, 64),
  ];
  const text = linesFromItems(items).map((entry) => entry.words.map((word) => word.text).join(' '));
  assert.deepEqual(text, ['Two columns', 'Left one', 'Left two', 'Right one', 'Right two']);

  const rowWise = [
    { str: 'Left one', transform: [12, 0, 0, 12, 72, 700], width: 60, height: 12, hasEOL: false },
    { str: 'Right one', transform: [12, 0, 0, 12, 320, 700], width: 64, height: 12, hasEOL: true },
    { str: 'Left two', transform: [12, 0, 0, 12, 72, 685], width: 60, height: 12, hasEOL: false },
    { str: 'Right two', transform: [12, 0, 0, 12, 320, 685], width: 64, height: 12, hasEOL: true },
  ];
  const rowText = linesFromItems(rowWise).map((entry) => entry.words.map((word) => word.text).join(' '));
  assert.deepEqual(rowText, ['Left one', 'Left two', 'Right one', 'Right two']);
});

test('a real deck is read in layout order, and pictures are listed for text recognition', async () => {
  const { readFile } = await import('node:fs/promises');
  const deck = await extractPptx(await readFile(new URL('../samples/design-demo.pptx', import.meta.url)), { parseXml });
  const columns = deck.slides[6];
  assert.equal(columns.title, 'Before and after');
  const text = wordsOf(columns).join(' ');
  assert.ok(text.startsWith('Before and after Before You read'), text);
  assert.ok(text.indexOf('After You hear') > text.indexOf('clumsy parts.'), text);

  const sign = deck.slides[7];
  assert.equal(sign.source.pictures.length, 1);
  assert.match(sign.source.pictures[0].target, /^ppt\/media\/.+\.png$/);
  assert.ok(sign.source.pictures[0].box.w > 0);
  assert.ok(sign.source.blocks.find((block) => block.role === 'title').box.w > 0, 'title box comes from the layout');
});

test('recognized words below the confidence bar are dropped', async () => {
  const { linesFromResult } = await import('../src/ocr.js');
  const word = (text, confidence) => ({ text, confidence, bbox: { x0: 0, y0: 0, x1: 10, y1: 10 } });
  const lines = linesFromResult({
    blocks: [{ paragraphs: [{ lines: [
      { words: [word('Practice', 93), word('a', 91), word('little', 95)] },
      { words: [word('~', 30), word('|', 20)] },
      { words: [word('every', 88), word('dav', 41), word('day', 90)] },
    ] }] }],
  });
  assert.deepEqual(lines.map((line) => line.text), ['Practice a little', 'every day']);
});

test('a pdf click starts at that word, and a click while speaking skips there', async () => {
  const items = [
    { str: 'Quarterly notes', transform: [28, 0, 0, 28, 72, 720], width: 220, height: 28, hasEOL: true },
    { str: 'The first', transform: [14, 0, 0, 14, 72, 680], width: 70, height: 14, hasEOL: false },
    { str: 'page', transform: [14, 0, 0, 14, 150, 680], width: 36, height: 14, hasEOL: true },
  ];
  const viewport = { convertToViewportPoint: (x, y) => [x, 1000 - y] };
  const slide = slideFromLines(linesFromItems(items));
  const pageIndex = slide.words.findIndex((word) => word.text === 'page');
  const firstIndex = slide.words.findIndex((word) => word.text === 'first');
  assert.ok(pageIndex > 0);
  assert.ok(firstIndex > 0 && firstIndex < pageIndex);

  const boxOf = (index) => rectToViewport(slide.words[index].rects[0], viewport);
  const pageBox = boxOf(pageIndex);
  const firstBox = boxOf(firstIndex);
  const pageClick = nearestWordIndex(
    slide.words,
    pageBox.left + pageBox.width / 2,
    pageBox.top + pageBox.height / 2,
    viewport,
  );
  assert.equal(pageClick, pageIndex);
  assert.equal(pdfWordAction('idle'), 'start');
  assert.equal(
    nearestWordIndex(slide.words, firstBox.left + firstBox.width + 1, firstBox.top + firstBox.height / 2, viewport),
    firstIndex,
  );
  assert.equal(nearestWordIndex([{ text: 'Hi', rects: [] }], 1, 1, viewport), -1);
  assert.equal(nearestWordIndex(slide.words, 0, 0, null), -1);
  assert.equal(pdfWordAction('playing'), 'skip');
  assert.equal(pdfWordAction('paused'), 'skip');

  const spoken = [];
  const highlights = [];
  class FakeUtterance {
    constructor(text) { this.text = text; }
  }
  const previousWindow = globalThis.window;
  const previousUtterance = globalThis.SpeechSynthesisUtterance;
  globalThis.SpeechSynthesisUtterance = FakeUtterance;
  globalThis.window = {
    speechSynthesis: {
      paused: false,
      cancel() {},
      speak(utterance) {
        spoken.push(utterance.text);
        queueMicrotask(() => utterance.onstart?.());
      },
      resume() {},
      pause() {},
    },
    setTimeout(fn, ms, ...args) { return setTimeout(fn, ms, ...args); },
    clearTimeout(id) { return clearTimeout(id); },
  };
  let engine;
  try {
    engine = createEngine({ onWord: (index) => highlights.push(index) });
    assert.equal(pdfWordAction('idle'), 'start');
    engine.start(slide.words, pageClick);
    await new Promise((resolve) => setTimeout(resolve, 120));
    assert.equal(spoken.at(-1), 'page');
    assert.equal(highlights.at(-1), pageIndex);

    const skipTo = nearestWordIndex(
      slide.words,
      firstBox.left + firstBox.width / 2,
      firstBox.top + firstBox.height / 2,
      viewport,
    );
    assert.equal(pdfWordAction('playing'), 'skip');
    assert.equal(skipTo, firstIndex);
    engine.start(slide.words, skipTo);
    await new Promise((resolve) => setTimeout(resolve, 120));
    assert.equal(spoken.at(-1), 'first page');
    assert.equal(highlights.at(-1), firstIndex);
    assert.ok(spoken.at(-1).startsWith('first'));
    assert.equal(spoken.filter((text) => text === 'The first page').length, 0);
  } finally {
    engine?.stop();
    if (previousWindow === undefined) delete globalThis.window;
    else globalThis.window = previousWindow;
    if (previousUtterance === undefined) delete globalThis.SpeechSynthesisUtterance;
    else globalThis.SpeechSynthesisUtterance = previousUtterance;
  }
});

test('speaker notes can be left out of what is read', async () => {
  const deck = await extractPptx(await buildSamplePptx(), { parseXml });
  const withNotes = deck.slides[0];
  const without = composeSlide(withNotes.number, withNotes.source, [], { notes: false });
  assert.ok(wordsOf(withNotes).includes('Notes.'));
  assert.deepEqual(wordsOf(without), ['Welcome', 'This', 'deck', 'is', 'read', 'aloud', 'in', 'the', 'browser.']);
  assert.equal(without.blocks.some((block) => block.role === 'notes'), false);
  assert.equal(without.title, withNotes.title);
});
