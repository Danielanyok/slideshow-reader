import assert from 'node:assert/strict';
import test from 'node:test';
import { DOMParser } from '@xmldom/xmldom';
import { buildSamplePdf, buildSamplePptx } from '../scripts/fixtures.mjs';
import { slideFromBlocks } from '../src/model.js';
import { itemsToWords, linesFromItems, rectToViewport } from '../src/pdf-text.js';
import { extractPptx } from '../src/pptx.js';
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
