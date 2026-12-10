import './styles.css';
import { createEngine } from './engine.js';
import { rectToViewport } from './pdf-text.js';
import { classifyFile } from './validate.js';
import { preferredVoice, rankVoices, voiceLabel } from './voices.js';

const canSpeak = 'speechSynthesis' in window && 'SpeechSynthesisUtterance' in window;

const els = {
  drop: document.querySelector('#drop'),
  file: document.querySelector('#file'),
  message: document.querySelector('#message'),
  reader: document.querySelector('#reader'),
  fileName: document.querySelector('#file-name'),
  status: document.querySelector('#status'),
  voice: document.querySelector('#voice'),
  voiceNote: document.querySelector('#voice-note'),
  rate: document.querySelector('#rate'),
  rateOut: document.querySelector('#rate-out'),
  play: document.querySelector('#play'),
  pause: document.querySelector('#pause'),
  resume: document.querySelector('#resume'),
  stop: document.querySelector('#stop'),
  prev: document.querySelector('#prev'),
  next: document.querySelector('#next'),
  keys: document.querySelector('#keys'),
  skip: document.querySelector('#skip-note'),
  timing: document.querySelector('#timing-note'),
  view: document.querySelector('#view'),
};

const ui = {
  deck: null,
  pdf: null,
  index: 0,
  word: -1,
  transport: 'idle',
  finished: false,
  viewport: null,
  renderToken: 0,
  pageTask: null,
  rateTimer: 0,
  openToken: 0,
};

const engine = createEngine({
  onWord: (index) => {
    if (ui.transport !== 'playing' && ui.transport !== 'paused') return;
    setWord(index);
  },
  onDone: () => {
    if (ui.transport !== 'playing') return;
    const found = locate(ui.index, 1);
    if (found.edge) {
      ui.transport = 'idle';
      ui.finished = true;
      if (found.skipped.length) showSkip(found.skipped);
      updateChrome();
      return;
    }
    showSlide(found.index, { play: true, skipped: found.skipped });
  },
  onTiming: (mode) => {
    if (mode === 'estimated') {
      els.timing.hidden = false;
      els.timing.textContent = 'This browser isn’t reporting each word, so the highlight is estimated and can drift.';
    } else {
      els.timing.hidden = true;
      els.timing.textContent = '';
    }
  },
  onError: (reason) => {
    ui.transport = 'idle';
    updateChrome();
    const text = reason === 'not-allowed'
      ? 'The browser blocked speech. Click Play again.'
      : reason === 'unsupported'
        ? 'This browser can’t speak text aloud.'
        : reason === 'synthesis-failed'
          ? 'This browser couldn’t start speech. Pick another voice, or check that a speech voice is installed.'
          : `Speech stopped (${reason}).`;
    setMessage(text, 'error');
  },
});

function current() {
  return ui.deck?.slides[ui.index] || null;
}

function unit(count) {
  const pdf = ui.deck?.kind === 'pdf';
  if (count === 1) return pdf ? 'page' : 'slide';
  return pdf ? 'pages' : 'slides';
}

function formatList(numbers) {
  if (numbers.length <= 1) return String(numbers[0] ?? '');
  if (numbers.length === 2) return `${numbers[0]} and ${numbers[1]}`;
  return `${numbers.slice(0, -1).join(', ')}, and ${numbers[numbers.length - 1]}`;
}

function setMessage(text, kind) {
  if (!text) {
    els.message.hidden = true;
    els.message.textContent = '';
    els.message.className = 'message';
    return;
  }
  els.message.hidden = false;
  els.message.textContent = text;
  els.message.className = `message is-${kind || 'info'}`;
}

function showSkip(numbers) {
  if (!numbers?.length || !ui.deck) {
    els.skip.hidden = true;
    els.skip.textContent = '';
    return;
  }
  const label = `${unit(numbers.length)} ${formatList(numbers)}`;
  els.skip.hidden = false;
  els.skip.textContent = `Skipped empty ${label}. Nothing to read there.`;
}

function locate(fromIndex, direction) {
  const slides = ui.deck?.slides || [];
  const skipped = [];
  let i = fromIndex + direction;
  while (i >= 0 && i < slides.length && slides[i].empty) {
    skipped.push(slides[i].number);
    i += direction;
  }
  if (i < 0 || i >= slides.length) return { edge: true, skipped };
  return { edge: false, index: i, skipped };
}

function voiceKey(voice) {
  return `${voice.name}:::${voice.lang}:::${voice.localService ? '1' : '0'}`;
}

function selectedVoice() {
  if (!canSpeak) return null;
  const voices = window.speechSynthesis.getVoices();
  return voices.find((voice) => voiceKey(voice) === els.voice.value) || null;
}

function applyVoice({ restart = false } = {}) {
  const voice = selectedVoice();
  engine.setVoice(voice);
  if (!canSpeak) {
    els.voiceNote.textContent = 'This browser can’t speak text aloud. You can still open a deck and read it on screen.';
    return;
  }
  if (!voice) {
    els.voiceNote.textContent = 'Using the browser default voice.';
  } else if (voice.localService) {
    els.voiceNote.textContent = 'This voice is on this computer. The file and the speech stay here.';
  } else {
    els.voiceNote.textContent = 'This voice is online. Your browser may send the spoken words to the voice provider. The file stays on this computer.';
  }
  if (restart && ui.transport === 'playing') {
    const from = ui.word >= 0 ? ui.word : 0;
    engine.start(current()?.words || [], from);
  }
}

function populateVoices() {
  if (!canSpeak) {
    els.voice.replaceChildren(new Option('Speech not available', ''));
    els.voice.disabled = true;
    applyVoice();
    return;
  }
  const lang = navigator.language || 'en-US';
  const voices = rankVoices(window.speechSynthesis.getVoices(), lang);
  const previous = els.voice.value;
  els.voice.replaceChildren();
  if (!voices.length) {
    els.voice.append(new Option('Default browser voice', ''));
    applyVoice();
    return;
  }
  for (const voice of voices) {
    const option = new Option(voiceLabel(voice), voiceKey(voice));
    els.voice.append(option);
  }
  const keep = voices.find((voice) => voiceKey(voice) === previous);
  const chosen = keep || preferredVoice(voices, lang);
  if (chosen) els.voice.value = voiceKey(chosen);
  applyVoice({ restart: Boolean(previous && previous !== els.voice.value && ui.transport === 'playing') });
}

function updateChrome() {
  const deck = ui.deck;
  const slide = current();
  const playing = ui.transport === 'playing';
  const paused = ui.transport === 'paused';
  els.play.disabled = !deck || !canSpeak || playing;
  els.pause.disabled = !playing;
  els.resume.disabled = !paused || !canSpeak;
  els.stop.disabled = !deck || (!playing && !paused && ui.word < 0);
  els.prev.disabled = !deck;
  els.next.disabled = !deck;
  els.rate.disabled = !deck;
  if (!deck || !slide) {
    els.fileName.textContent = '';
    els.status.textContent = '';
    return;
  }
  const name = deck.kind === 'pdf' ? 'Page' : 'Slide';
  const mode = playing ? 'Playing' : paused ? 'Paused' : ui.finished ? 'Finished' : 'Ready';
  els.fileName.textContent = deck.name;
  els.status.textContent = `${name} ${slide.number} of ${deck.slides.length} · ${mode}`;
  els.prev.setAttribute('aria-label', `Previous ${name.toLowerCase()}`);
  els.next.setAttribute('aria-label', `Next ${name.toLowerCase()}`);
  const noun = deck.kind === 'pdf' ? 'pages' : 'slides';
  els.keys.replaceChildren();
  const space = document.createElement('kbd');
  space.textContent = 'Space';
  const left = document.createElement('kbd');
  left.textContent = '←';
  const right = document.createElement('kbd');
  right.textContent = '→';
  els.keys.append(space, ' play or pause ', left, ' ', right, ` change ${noun}`);
}

function renderReading(slide) {
  const article = document.createElement('article');
  article.className = 'reading';
  if (slide.empty) {
    const p = document.createElement('p');
    p.className = 'block';
    p.textContent = 'Nothing to read on this one.';
    article.append(p);
    return article;
  }
  for (const block of slide.blocks) {
    const el = document.createElement(block.role === 'title' ? 'h2' : 'p');
    el.className = `block block-${block.role}`;
    for (let i = block.wordStart; i < block.wordEnd; i += 1) {
      if (i !== block.wordStart) el.append(document.createTextNode(' '));
      const span = document.createElement('span');
      span.className = 'word';
      span.dataset.word = String(i);
      span.textContent = slide.words[i].text;
      el.append(span);
    }
    article.append(el);
  }
  return article;
}

function paintPdfHighlight(word) {
  const layer = document.getElementById('page-highlights');
  if (!layer) return;
  layer.replaceChildren();
  if (!word || !ui.viewport) return;
  for (const rect of word.rects || []) {
    if (!rect || rect.width <= 0 || rect.height <= 0) continue;
    const box = rectToViewport(rect, ui.viewport);
    const mark = document.createElement('div');
    mark.className = 'page-hl';
    mark.style.left = `${box.left}px`;
    mark.style.top = `${box.top}px`;
    mark.style.width = `${Math.max(box.width, 2)}px`;
    mark.style.height = `${Math.max(box.height, 2)}px`;
    layer.append(mark);
  }
}

function setWord(index) {
  const previous = els.view.querySelector('.word.is-current');
  if (previous) {
    previous.classList.remove('is-current');
    previous.removeAttribute('aria-current');
  }
  ui.word = index;
  if (index < 0) {
    paintPdfHighlight(null);
    return;
  }
  const span = els.view.querySelector(`[data-word="${index}"]`);
  if (span) {
    span.classList.add('is-current');
    span.setAttribute('aria-current', 'true');
    span.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  paintPdfHighlight(current()?.words[index]);
  const mark = document.querySelector('#page-highlights .page-hl');
  if (mark) mark.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

async function drawPage(slide) {
  const token = ++ui.renderToken;
  if (ui.pageTask) {
    try { ui.pageTask.cancel(); } catch { /* already finished */ }
    ui.pageTask = null;
  }
  ui.viewport = null;
  const frame = document.getElementById('page-frame');
  const canvas = document.getElementById('page-canvas');
  const column = document.getElementById('page-column');
  if (!frame || !canvas || !ui.pdf || !slide?.pageNumber) return;
  try {
    const page = await ui.pdf.getPage(slide.pageNumber);
    if (token !== ui.renderToken) return;
    const base = page.getViewport({ scale: 1 });
    const width = Math.max(280, column.clientWidth - 32);
    const scale = width / base.width;
    const viewport = page.getViewport({ scale });
    const outputScale = Math.min(window.devicePixelRatio || 1, 2);
    canvas.width = Math.floor(viewport.width * outputScale);
    canvas.height = Math.floor(viewport.height * outputScale);
    canvas.style.width = `${viewport.width}px`;
    canvas.style.height = `${viewport.height}px`;
    frame.style.width = `${viewport.width}px`;
    frame.style.height = `${viewport.height}px`;
    const task = page.render({
      canvas,
      viewport,
      transform: outputScale === 1 ? null : [outputScale, 0, 0, outputScale, 0, 0],
    });
    ui.pageTask = task;
    await task.promise;
    if (token !== ui.renderToken) return;
    ui.viewport = viewport;
    paintPdfHighlight(ui.word >= 0 ? slide.words[ui.word] : null);
  } catch (error) {
    if (error?.name === 'RenderingCancelledException' || token !== ui.renderToken) return;
    if (!frame) return;
    const note = document.createElement('p');
    note.className = 'page-fallback';
    note.textContent = 'This page couldn’t be drawn. The extracted text below is still read aloud.';
    frame.replaceChildren(note);
  }
}

function renderView() {
  const slide = current();
  ui.viewport = null;
  els.view.replaceChildren();
  if (!slide) return;
  if (ui.deck.kind === 'pdf') {
    const grid = document.createElement('div');
    grid.className = 'view-pdf';
    const pageCol = document.createElement('div');
    pageCol.className = 'page-column';
    pageCol.id = 'page-column';
    const frame = document.createElement('div');
    frame.className = 'page-frame';
    frame.id = 'page-frame';
    const canvas = document.createElement('canvas');
    canvas.id = 'page-canvas';
    canvas.setAttribute('aria-label', `Page ${slide.number}`);
    const layer = document.createElement('div');
    layer.className = 'page-highlights';
    layer.id = 'page-highlights';
    frame.append(canvas, layer);
    pageCol.append(frame);
    const textCol = document.createElement('div');
    textCol.className = 'text-column';
    textCol.append(renderReading(slide));
    const caption = document.createElement('p');
    caption.className = 'text-caption';
    caption.textContent = 'Extracted text, so highlighting still works when the page text layer is sparse.';
    textCol.append(caption);
    grid.append(pageCol, textCol);
    els.view.append(grid);
    drawPage(slide);
  } else {
    const card = document.createElement('div');
    card.className = 'slide-card';
    card.append(renderReading(slide));
    els.view.append(card);
  }
  if (ui.word >= 0) setWord(ui.word);
}

function showSlide(index, { play, skipped }) {
  ui.index = index;
  ui.word = -1;
  ui.finished = false;
  renderView();
  showSkip(skipped);
  if (play) {
    ui.transport = 'playing';
    setMessage('', null);
    engine.start(current()?.words || [], 0);
  } else {
    engine.load(current()?.words || []);
  }
  updateChrome();
}

function settle(deck) {
  const skipped = [];
  let index = 0;
  while (index < deck.slides.length && deck.slides[index].empty) {
    skipped.push(deck.slides[index].number);
    index += 1;
  }
  const anyText = index < deck.slides.length;
  ui.deck = deck;
  ui.index = anyText ? index : 0;
  ui.word = -1;
  ui.transport = 'idle';
  ui.finished = false;
  engine.load(current()?.words || []);
  els.reader.hidden = false;
  els.drop.classList.add('is-compact');
  renderView();
  if (!anyText) {
    showSkip([]);
    const why = deck.kind === 'pdf'
      ? 'No selectable text was found. Scanned pages and text baked into pictures can’t be read.'
      : 'No readable text was found. Text that is baked into pictures isn’t read.';
    setMessage(why, 'error');
  } else {
    showSkip(skipped);
    setMessage('', null);
  }
  updateChrome();
  els.view.focus();
}

async function closePdf() {
  if (ui.pageTask) {
    try { ui.pageTask.cancel(); } catch { /* ignore */ }
    ui.pageTask = null;
  }
  if (ui.pdf) {
    try { await ui.pdf.destroy(); } catch { /* ignore */ }
    ui.pdf = null;
  }
}

async function openFile(file) {
  if (!file) return;
  const token = ++ui.openToken;
  const head = new Uint8Array(await file.slice(0, 8).arrayBuffer());
  const classified = classifyFile(file.name, head);
  if (!classified.ok) {
    setMessage(classified.message, 'error');
    return;
  }
  setMessage(`Opening ${file.name}…`, 'info');
  els.timing.hidden = true;
  let nextPdf = null;
  try {
    const buffer = await file.arrayBuffer();
    if (token !== ui.openToken) return;
    let deck;
    if (classified.kind === 'pdf') {
      const { loadPdf } = await import('./pdf-load.js');
      const loaded = await loadPdf(new Uint8Array(buffer), (page, total) => {
        if (token === ui.openToken) setMessage(`Reading page ${page} of ${total}…`, 'info');
      });
      nextPdf = loaded.doc;
      deck = { kind: 'pdf', name: file.name, slides: loaded.slides };
    } else {
      const { extractPptx } = await import('./pptx.js');
      const loaded = await extractPptx(buffer);
      deck = { kind: 'pptx', name: file.name, slides: loaded.slides };
    }
    if (token !== ui.openToken) {
      try { await nextPdf?.destroy(); } catch { /* ignore */ }
      return;
    }
    engine.stop();
    await closePdf();
    ui.pdf = nextPdf;
    settle(deck);
  } catch (error) {
    try { await nextPdf?.destroy(); } catch { /* ignore */ }
    if (token !== ui.openToken) return;
    setMessage(error?.message || 'Couldn’t open that file.', 'error');
  }
}

function playFromStart() {
  const slide = current();
  if (!slide || !canSpeak) return;
  if (slide.empty) {
    ui.transport = 'playing';
    engine.stop();
    const found = locate(ui.index, 1);
    if (found.edge) {
      ui.transport = 'idle';
      ui.finished = true;
      showSkip(found.skipped);
      updateChrome();
      return;
    }
    showSlide(found.index, { play: true, skipped: found.skipped });
    return;
  }
  ui.finished = false;
  ui.transport = 'playing';
  setMessage('', null);
  updateChrome();
  engine.start(slide.words, 0);
}

function pause() {
  if (ui.transport !== 'playing') return;
  ui.transport = 'paused';
  engine.pause();
  updateChrome();
}

function resume() {
  if (!canSpeak || !current()) return;
  ui.finished = false;
  ui.transport = 'playing';
  setMessage('', null);
  updateChrome();
  engine.resume();
}

function stop() {
  engine.stop();
  ui.transport = 'idle';
  ui.finished = false;
  setWord(-1);
  updateChrome();
}

function move(direction) {
  if (!ui.deck) return;
  const wasPlaying = ui.transport === 'playing';
  const found = locate(ui.index, direction);
  if (found.edge) {
    if (wasPlaying) {
      engine.stop();
      ui.transport = 'idle';
      ui.finished = direction > 0;
    }
    if (found.skipped.length) showSkip(found.skipped);
    else setMessage(direction > 0 ? `That’s the last ${unit(1)}.` : `That’s the first ${unit(1)}.`, 'info');
    updateChrome();
    return;
  }
  if (!wasPlaying) {
    showSlide(found.index, { play: false, skipped: found.skipped });
    return;
  }
  showSlide(found.index, { play: true, skipped: found.skipped });
}

function hasFiles(event) {
  return [...(event.dataTransfer?.types || [])].includes('Files');
}

els.file.addEventListener('change', () => {
  const [file] = els.file.files || [];
  els.file.value = '';
  openFile(file);
});

els.drop.addEventListener('dragover', (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  els.drop.classList.add('is-hot');
});

els.drop.addEventListener('dragleave', () => {
  els.drop.classList.remove('is-hot');
});

els.drop.addEventListener('drop', (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  els.drop.classList.remove('is-hot');
  const { files } = event.dataTransfer;
  if (files.length > 1) setMessage('Opening the first file only.', 'info');
  openFile(files[0]);
});

window.addEventListener('dragover', (event) => {
  if (hasFiles(event)) event.preventDefault();
});

window.addEventListener('drop', (event) => {
  if (hasFiles(event)) event.preventDefault();
});

els.play.addEventListener('click', playFromStart);
els.pause.addEventListener('click', pause);
els.resume.addEventListener('click', resume);
els.stop.addEventListener('click', stop);
els.prev.addEventListener('click', () => move(-1));
els.next.addEventListener('click', () => move(1));

els.voice.addEventListener('change', () => applyVoice({ restart: true }));

els.rate.addEventListener('input', () => {
  const value = Number(els.rate.value);
  els.rateOut.textContent = `${value.toFixed(1)}×`;
  engine.setRate(value);
  window.clearTimeout(ui.rateTimer);
  ui.rateTimer = window.setTimeout(() => {
    if (ui.transport === 'playing') {
      engine.start(current()?.words || [], Math.max(0, ui.word));
    }
  }, 160);
});

document.addEventListener('keydown', (event) => {
  if (!ui.deck) return;
  const tag = event.target?.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
  if (event.metaKey || event.ctrlKey || event.altKey) return;
  if (event.code === 'Space') {
    event.preventDefault();
    if (ui.transport === 'playing') pause();
    else if (ui.transport === 'paused') resume();
    else playFromStart();
  } else if (event.code === 'ArrowRight') {
    event.preventDefault();
    move(1);
  } else if (event.code === 'ArrowLeft') {
    event.preventDefault();
    move(-1);
  }
});

let resizeTimer = 0;
window.addEventListener('resize', () => {
  window.clearTimeout(resizeTimer);
  resizeTimer = window.setTimeout(() => {
    const slide = current();
    if (ui.deck?.kind === 'pdf' && slide && !slide.empty) drawPage(slide);
  }, 150);
});

if (canSpeak) {
  populateVoices();
  window.speechSynthesis.addEventListener('voiceschanged', populateVoices);
  engine.setRate(Number(els.rate.value));
} else {
  populateVoices();
}

updateChrome();
