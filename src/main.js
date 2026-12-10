import '@fontsource/atkinson-hyperlegible/latin-400.css';
import '@fontsource/atkinson-hyperlegible/latin-700.css';
import './styles.css';
import { createEngine } from './engine.js';
import { rectToViewport } from './pdf-text.js';
import { classifyFile } from './validate.js';
import { defaultVoice, pickVoices, voiceLabel } from './voices.js';
import demoDeckUrl from '../samples/design-demo.pptx?url';

const canSpeak = 'speechSynthesis' in window && 'SpeechSynthesisUtterance' in window;
const THUMB_WIDTH = 168;

const els = {
  drop: document.querySelector('#drop'),
  demo: document.querySelector('#demo'),
  file: document.querySelector('#file'),
  message: document.querySelector('#message'),
  reader: document.querySelector('#reader'),
  toolbar: document.querySelector('#toolbar'),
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
  jump: document.querySelector('#jump'),
  keys: document.querySelector('#keys'),
  skip: document.querySelector('#skip-note'),
  timing: document.querySelector('#timing-note'),
  view: document.querySelector('#view'),
};

const ui = {
  deck: null,
  pdf: null,
  renderer: null,
  index: 0,
  word: -1,
  transport: 'idle',
  finished: false,
  viewport: null,
  stageSize: null,
  renderToken: 0,
  pageTask: null,
  rateTimer: 0,
  openToken: 0,
  parts: null,
  thumbObserver: null,
  thumbQueue: [],
  thumbBusy: false,
};

const engine = createEngine({
  onWord: (index) => {
    if (ui.transport !== 'playing' && ui.transport !== 'paused') return;
    setWord(index);
  },
  onDone: () => {
    if (ui.transport !== 'playing') return;
    const found = locate(ui.index, 1, true);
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

function showNote(text) {
  els.skip.hidden = !text;
  els.skip.textContent = text || '';
}

/** Next slide in a direction. While reading, slides with no text are skipped. */
function locate(fromIndex, direction, skipEmpty) {
  const slides = ui.deck?.slides || [];
  const skipped = [];
  let i = fromIndex + direction;
  while (skipEmpty && i >= 0 && i < slides.length && slides[i].empty) {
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
    els.voiceNote.textContent = 'This voice runs on your device, so the speech stays here too.';
  } else {
    els.voiceNote.textContent = 'Online voice: your browser may send the spoken words to its provider. Your file stays here.';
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
  const voices = pickVoices(window.speechSynthesis.getVoices(), lang);
  const previous = els.voice.value;
  els.voice.replaceChildren();
  if (!voices.length) {
    els.voice.append(new Option('Default browser voice', ''));
    applyVoice();
    return;
  }
  for (const voice of voices) {
    els.voice.append(new Option(voiceLabel(voice), voiceKey(voice)));
  }
  const keep = voices.find((voice) => voiceKey(voice) === previous);
  const chosen = keep || defaultVoice(voices);
  if (chosen) els.voice.value = voiceKey(chosen);
  applyVoice({ restart: Boolean(previous && previous !== els.voice.value && ui.transport === 'playing') });
}

function slideLabel(slide) {
  const name = ui.deck?.kind === 'pdf' ? 'Page' : 'Slide';
  return slide.title ? `${slide.number}. ${slide.title}` : `${name} ${slide.number}${slide.empty ? ' (no text)' : ''}`;
}

function fillJumpMenu(deck) {
  els.jump.replaceChildren();
  els.jump.append(new Option('Jump to…', ''));
  if (deck.sections?.length) {
    const group = document.createElement('optgroup');
    group.label = deck.kind === 'pdf' ? 'Bookmarks' : 'Sections';
    for (const section of deck.sections) {
      group.append(new Option(`${section.name} (${unit(1)} ${section.start + 1})`, String(section.start)));
    }
    els.jump.append(group);
  }
  const group = document.createElement('optgroup');
  group.label = deck.kind === 'pdf' ? 'Pages' : 'Slides';
  deck.slides.forEach((slide, index) => group.append(new Option(slideLabel(slide), String(index))));
  els.jump.append(group);
  els.jump.value = '';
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
  els.prev.disabled = !deck || ui.index <= 0;
  els.next.disabled = !deck || ui.index >= deck.slides.length - 1;
  els.rate.disabled = !deck;
  els.jump.disabled = !deck;
  els.toolbar.dataset.state = playing ? 'playing' : paused ? 'paused' : 'idle';
  if (!deck || !slide) {
    els.fileName.textContent = '';
    els.status.textContent = '';
    return;
  }
  const name = deck.kind === 'pdf' ? 'Page' : 'Slide';
  const mode = playing ? 'playing' : paused ? 'paused' : ui.finished ? 'finished' : '';
  els.fileName.textContent = deck.name;
  els.status.textContent = `${name} ${slide.number} of ${deck.slides.length}${mode ? `, ${mode}` : ''}`;
  els.prev.setAttribute('aria-label', `Previous ${name.toLowerCase()}`);
  els.next.setAttribute('aria-label', `Next ${name.toLowerCase()}`);
  const noun = deck.kind === 'pdf' ? 'pages' : 'slides';
  const kbd = (text) => {
    const node = document.createElement('kbd');
    node.textContent = text;
    return node;
  };
  els.keys.replaceChildren(kbd('Space'), ' play or pause ', kbd('←'), ' ', kbd('→'), ` change ${noun}`);
  for (const item of els.view.querySelectorAll('.nav-item')) {
    const active = Number(item.dataset.index) === ui.index;
    item.classList.toggle('is-active', active);
    if (active) item.setAttribute('aria-current', 'true');
    else item.removeAttribute('aria-current');
  }
}

// ---------- reading text ----------

function renderReading(slide) {
  const article = document.createElement('article');
  article.className = 'reading';
  if (slide.empty) {
    const p = document.createElement('p');
    p.className = 'block block-empty';
    p.textContent = ui.deck?.kind === 'pdf'
      ? 'This page has no text to read.'
      : 'This slide has no text to read.';
    article.append(p);
    return article;
  }
  for (const block of slide.blocks) {
    const node = document.createElement(block.role === 'title' ? 'h2' : 'p');
    node.className = `block block-${block.role}`;
    for (let i = block.wordStart; i < block.wordEnd; i += 1) {
      if (i !== block.wordStart) node.append(document.createTextNode(' '));
      const span = document.createElement('span');
      span.className = 'word';
      span.dataset.word = String(i);
      span.textContent = slide.words[i].text;
      node.append(span);
    }
    article.append(node);
  }
  return article;
}

function scrollWithin(container, target) {
  if (!container || !target) return;
  const top = target.offsetTop - container.offsetTop;
  const bottom = top + target.offsetHeight;
  if (top < container.scrollTop + 8) container.scrollTop = Math.max(0, top - 24);
  else if (bottom > container.scrollTop + container.clientHeight - 8) container.scrollTop = bottom - container.clientHeight + 24;
}

// ---------- highlight ----------

function paintPdfHighlight(word) {
  const layer = ui.parts?.highlights;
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

function paintSlideHighlight(word) {
  const stage = ui.parts?.scale;
  if (!stage) return;
  for (const node of stage.querySelectorAll('.w.is-speaking')) node.classList.remove('is-speaking');
  if (!word?.vis) return;
  for (const node of stage.querySelectorAll(`[data-vis="${CSS.escape(word.vis)}"]`)) node.classList.add('is-speaking');
}

function setWord(index) {
  const panel = ui.parts?.reading;
  const previous = panel?.querySelector('.word.is-current');
  if (previous) {
    previous.classList.remove('is-current');
    previous.removeAttribute('aria-current');
  }
  ui.word = index;
  const word = index >= 0 ? current()?.words[index] : null;
  if (ui.deck?.kind === 'pdf') paintPdfHighlight(word);
  else paintSlideHighlight(word);
  if (index < 0 || !panel) return;
  const span = panel.querySelector(`[data-word="${index}"]`);
  if (span) {
    span.classList.add('is-current');
    span.setAttribute('aria-current', 'true');
    scrollWithin(panel, span);
  }
}

// ---------- stage ----------

function availableStage() {
  const wrap = ui.parts?.wrap;
  if (!wrap) return { w: 800, h: 450 };
  const style = getComputedStyle(wrap);
  if (document.fullscreenElement === wrap) {
    return {
      w: wrap.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight),
      h: wrap.clientHeight - parseFloat(style.paddingTop) - parseFloat(style.paddingBottom),
    };
  }
  const w = wrap.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
  // Measured from the top of the page, so the slide fits on first view and doesn't resize while scrolling.
  const top = wrap.getBoundingClientRect().top + window.scrollY;
  const pad = parseFloat(style.paddingTop) + parseFloat(style.paddingBottom);
  const dock = els.toolbar.parentElement === wrap.parentElement ? els.toolbar.offsetHeight + 12 : 0;
  const h = Math.max(220, window.innerHeight - top - pad - dock - 16);
  return { w: Math.max(200, w), h };
}

function fitStage() {
  const parts = ui.parts;
  if (!parts || !ui.stageSize || ui.deck?.kind !== 'pptx') return;
  const room = availableStage();
  const fit = Math.min(room.w / ui.stageSize.w, room.h / ui.stageSize.h);
  parts.scale.style.transform = `scale(${fit})`;
  parts.fit.style.width = `${ui.stageSize.w * fit}px`;
  parts.fit.style.height = `${ui.stageSize.h * fit}px`;
}

async function drawPptxSlide(index) {
  const token = ++ui.renderToken;
  const parts = ui.parts;
  if (!parts || !ui.renderer) return;
  parts.wrap.classList.add('is-loading');
  let slideEl;
  try {
    slideEl = await ui.renderer.render(index);
  } catch {
    slideEl = null;
  }
  if (token !== ui.renderToken || parts !== ui.parts) return;
  parts.wrap.classList.remove('is-loading');
  parts.scale.replaceChildren();
  if (!slideEl) {
    const note = document.createElement('p');
    note.className = 'page-fallback';
    note.textContent = 'This slide couldn’t be drawn. Its text below is still read aloud.';
    parts.scale.append(note);
    return;
  }
  slideEl.setAttribute('role', 'img');
  slideEl.setAttribute('aria-label', `Slide ${index + 1}${current()?.title ? `: ${current().title}` : ''}`);
  parts.scale.append(slideEl);
  const { fitText } = await import('./pptx-render.js');
  fitText(slideEl);
  fitStage();
  if (ui.word >= 0) paintSlideHighlight(current()?.words[ui.word]);
}

async function drawPage(slide) {
  const token = ++ui.renderToken;
  if (ui.pageTask) {
    try { ui.pageTask.cancel(); } catch { /* already finished */ }
    ui.pageTask = null;
  }
  ui.viewport = null;
  const parts = ui.parts;
  if (!parts || !ui.pdf || !slide?.pageNumber) return;
  const { frame, canvas } = parts;
  try {
    const page = await ui.pdf.getPage(slide.pageNumber);
    if (token !== ui.renderToken) return;
    const base = page.getViewport({ scale: 1 });
    const room = availableStage();
    const scale = Math.min(room.w / base.width, room.h / base.height);
    const viewport = page.getViewport({ scale });
    const outputScale = Math.min(window.devicePixelRatio || 1, 2);
    canvas.width = Math.floor(viewport.width * outputScale);
    canvas.height = Math.floor(viewport.height * outputScale);
    canvas.style.width = `${viewport.width}px`;
    canvas.style.height = `${viewport.height}px`;
    frame.style.width = `${viewport.width}px`;
    frame.style.height = `${viewport.height}px`;
    parts.fit.style.width = `${viewport.width}px`;
    parts.fit.style.height = `${viewport.height}px`;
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
    const note = document.createElement('p');
    note.className = 'page-fallback';
    note.textContent = 'This page couldn’t be drawn. The extracted text below is still read aloud.';
    frame.replaceChildren(note);
  }
}

// ---------- slide list ----------

function pumpThumbs() {
  if (ui.thumbBusy) return;
  const job = ui.thumbQueue.shift();
  if (!job) return;
  ui.thumbBusy = true;
  const done = () => {
    ui.thumbBusy = false;
    pumpThumbs();
  };
  drawThumb(job).then(done, done);
}

async function drawThumb({ index, holder, deck }) {
  if (deck !== ui.deck) return;
  if (deck.kind === 'pptx' && ui.renderer) {
    const slideEl = await ui.renderer.render(index);
    if (deck !== ui.deck) return;
    const scale = (holder.clientWidth || THUMB_WIDTH) / ui.renderer.width;
    const inner = document.createElement('div');
    inner.className = 'thumb-scale';
    inner.style.transform = `scale(${scale})`;
    inner.append(slideEl);
    holder.replaceChildren(inner);
    const { fitText } = await import('./pptx-render.js');
    fitText(slideEl);
  } else if (deck.kind === 'pdf' && ui.pdf) {
    const page = await ui.pdf.getPage(index + 1);
    if (deck !== ui.deck) return;
    const base = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: (THUMB_WIDTH * 2) / base.width });
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width);
    canvas.height = Math.floor(viewport.height);
    holder.style.aspectRatio = `${base.width} / ${base.height}`;
    await page.render({ canvas, viewport }).promise;
    if (deck !== ui.deck) return;
    holder.replaceChildren(canvas);
  }
}

function buildNav(deck) {
  const nav = document.createElement('nav');
  nav.className = 'slide-nav';
  nav.setAttribute('aria-label', deck.kind === 'pdf' ? 'Pages' : 'Slides');
  const list = document.createElement('ol');
  list.className = 'nav-list';
  const sectionStarts = new Map((deck.kind === 'pptx' ? deck.sections || [] : []).map((section) => [section.start, section.name]));
  const ratio = deck.kind === 'pptx' && ui.renderer ? `${ui.renderer.width} / ${ui.renderer.height}` : '4 / 3';

  ui.thumbObserver?.disconnect();
  ui.thumbQueue = [];
  ui.thumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      ui.thumbObserver.unobserve(entry.target);
      ui.thumbQueue.push({ index: Number(entry.target.dataset.index), holder: entry.target, deck });
    }
    ui.thumbQueue.sort((a, b) => Math.abs(a.index - ui.index) - Math.abs(b.index - ui.index));
    pumpThumbs();
  }, { root: nav, rootMargin: '200px' });

  deck.slides.forEach((slide, index) => {
    if (sectionStarts.has(index)) {
      const heading = document.createElement('li');
      heading.className = 'nav-section';
      heading.textContent = sectionStarts.get(index);
      list.append(heading);
    }
    const li = document.createElement('li');
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'nav-item';
    button.dataset.index = String(index);
    const thumb = document.createElement('span');
    thumb.className = 'thumb';
    thumb.dataset.index = String(index);
    thumb.style.aspectRatio = ratio;
    const label = document.createElement('span');
    label.className = 'nav-label';
    const number = document.createElement('span');
    number.className = 'nav-number';
    number.textContent = String(slide.number);
    const title = document.createElement('span');
    title.className = 'nav-title';
    title.textContent = slide.title || (slide.empty ? 'No text' : '');
    label.append(number, title);
    button.append(thumb, label);
    button.setAttribute('aria-label', slideLabel(slide));
    button.addEventListener('click', () => jumpTo(index));
    li.append(button);
    list.append(li);
    ui.thumbObserver.observe(thumb);
  });
  nav.append(list);
  return nav;
}

function revealActiveNav() {
  const nav = ui.parts?.nav;
  const active = nav?.querySelector('.nav-item.is-active');
  if (!nav || !active) return;
  if (nav.scrollWidth > nav.clientWidth + 4 && nav.scrollHeight <= nav.clientHeight + 4) {
    const left = active.offsetLeft - nav.offsetLeft;
    if (left < nav.scrollLeft || left + active.offsetWidth > nav.scrollLeft + nav.clientWidth) {
      nav.scrollLeft = Math.max(0, left - 16);
    }
    return;
  }
  scrollWithin(nav, active);
}

// ---------- workspace ----------

function buildWorkspace(deck) {
  const workspace = document.createElement('div');
  workspace.className = 'workspace';
  const nav = buildNav(deck);
  const main = document.createElement('div');
  main.className = 'main-col';

  const wrap = document.createElement('div');
  wrap.className = 'stage-wrap';
  const fit = document.createElement('div');
  fit.className = 'stage-fit';
  const scale = document.createElement('div');
  scale.className = 'stage-scale';
  fit.append(scale);
  const full = document.createElement('button');
  full.type = 'button';
  full.className = 'fullscreen-btn';
  full.textContent = 'Full screen';
  full.addEventListener('click', toggleFullscreen);
  wrap.append(fit, full);

  const parts = { workspace, nav, wrap, fit, scale, full };
  if (deck.kind === 'pdf') {
    const frame = document.createElement('div');
    frame.className = 'page-frame';
    const canvas = document.createElement('canvas');
    const highlights = document.createElement('div');
    highlights.className = 'page-highlights';
    frame.append(canvas, highlights);
    scale.append(frame);
    Object.assign(parts, { frame, canvas, highlights });
  }

  const reading = document.createElement('section');
  reading.className = 'reading-panel';
  reading.setAttribute('aria-label', 'Text being read');
  parts.reading = reading;

  main.append(wrap, els.toolbar, reading);
  workspace.append(nav, main);
  return parts;
}

function renderView() {
  const slide = current();
  if (!slide || !ui.parts) return;
  ui.parts.reading.replaceChildren(renderReading(slide));
  if (ui.deck.kind === 'pdf') {
    const caption = document.createElement('p');
    caption.className = 'text-caption';
    caption.textContent = 'Extracted text, so highlighting still works when the page text layer is sparse.';
    ui.parts.reading.append(caption);
    ui.parts.canvas.setAttribute('aria-label', `Page ${slide.number}`);
    drawPage(slide);
  } else {
    drawPptxSlide(ui.index);
  }
  ui.parts.reading.scrollTop = 0;
  updateChrome();
  revealActiveNav();
  if (ui.word >= 0) setWord(ui.word);
}

async function toggleFullscreen() {
  const wrap = ui.parts?.wrap;
  if (!wrap) return;
  try {
    if (document.fullscreenElement) await document.exitFullscreen();
    else await wrap.requestFullscreen();
  } catch {
    setMessage('Full screen isn’t available here.', 'info');
  }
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
  ui.deck = deck;
  ui.index = 0;
  ui.word = -1;
  ui.transport = 'idle';
  ui.finished = false;
  ui.stageSize = deck.kind === 'pptx' && ui.renderer ? { w: ui.renderer.width, h: ui.renderer.height } : null;
  engine.load(current()?.words || []);
  els.reader.hidden = false;
  document.body.classList.add('has-deck');
  fillJumpMenu(deck);
  ui.parts = buildWorkspace(deck);
  els.view.replaceChildren(ui.parts.workspace);
  showSkip([]);
  if (deck.slides.every((slide) => slide.empty)) {
    const why = deck.kind === 'pdf'
      ? 'No selectable text was found. Scanned pages and text baked into pictures can’t be read.'
      : 'No readable text was found. Text that is baked into pictures isn’t read.';
    setMessage(why, 'error');
  } else {
    setMessage('', null);
  }
  renderView();
  els.view.focus({ preventScroll: true });
}

async function closeDeck() {
  if (ui.pageTask) {
    try { ui.pageTask.cancel(); } catch { /* ignore */ }
    ui.pageTask = null;
  }
  ui.thumbObserver?.disconnect();
  ui.thumbObserver = null;
  ui.thumbQueue = [];
  if (ui.pdf) {
    try { await ui.pdf.destroy(); } catch { /* ignore */ }
    ui.pdf = null;
  }
  ui.renderer?.destroy();
  ui.renderer = null;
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
  let nextRenderer = null;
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
      deck = { kind: 'pdf', name: file.name, slides: loaded.slides, sections: loaded.sections };
    } else {
      const [{ extractPptx }, { createPptxRenderer }] = await Promise.all([import('./pptx.js'), import('./pptx-render.js')]);
      const loaded = await extractPptx(buffer);
      nextRenderer = await createPptxRenderer(loaded.pkg);
      deck = { kind: 'pptx', name: file.name, slides: loaded.slides, sections: loaded.sections };
    }
    if (token !== ui.openToken) {
      try { await nextPdf?.destroy(); } catch { /* ignore */ }
      nextRenderer?.destroy();
      return;
    }
    engine.stop();
    if (document.fullscreenElement) await document.exitFullscreen().catch(() => {});
    await closeDeck();
    ui.pdf = nextPdf;
    ui.renderer = nextRenderer;
    settle(deck);
  } catch (error) {
    try { await nextPdf?.destroy(); } catch { /* ignore */ }
    nextRenderer?.destroy();
    if (token !== ui.openToken) return;
    setMessage(error?.message || 'Couldn’t open that file.', 'error');
  }
}

// ---------- transport ----------

function playFromStart() {
  const slide = current();
  if (!slide || !canSpeak) return;
  if (slide.empty) {
    const found = locate(ui.index, 1, true);
    if (found.edge) {
      ui.transport = 'idle';
      ui.finished = true;
      showSkip([slide.number, ...found.skipped]);
      updateChrome();
      return;
    }
    showSlide(found.index, { play: true, skipped: [slide.number, ...found.skipped] });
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
  const found = locate(ui.index, direction, wasPlaying);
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
  setMessage('', null);
  showSlide(found.index, { play: wasPlaying, skipped: found.skipped });
}

/** Go straight to a slide. Reading carries on from there if it was already playing. */
function jumpTo(index) {
  if (!ui.deck || index < 0 || index >= ui.deck.slides.length) return;
  const wasPlaying = ui.transport === 'playing';
  setMessage('', null);
  const target = ui.deck.slides[index];
  if (wasPlaying && target.empty) {
    engine.stop();
    ui.transport = 'idle';
    showSlide(index, { play: false, skipped: [] });
    showNote(`${unit(1) === 'page' ? 'Page' : 'Slide'} ${target.number} has no text to read. Press Play to continue from the next one.`);
    return;
  }
  showSlide(index, { play: wasPlaying, skipped: [] });
}

// ---------- events ----------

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

window.addEventListener('dragover', (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  document.body.classList.add('is-dragging');
});

window.addEventListener('dragleave', (event) => {
  if (!event.relatedTarget) document.body.classList.remove('is-dragging');
});

window.addEventListener('drop', (event) => {
  if (!hasFiles(event)) return;
  event.preventDefault();
  els.drop.classList.remove('is-hot');
  document.body.classList.remove('is-dragging');
  const { files } = event.dataTransfer;
  if (files.length > 1) setMessage('Opening the first file only.', 'info');
  openFile(files[0]);
});

els.demo.addEventListener('click', async () => {
  els.demo.disabled = true;
  try {
    const response = await fetch(demoDeckUrl);
    if (!response.ok) throw new Error(String(response.status));
    const blob = await response.blob();
    await openFile(new File([blob], 'design-demo.pptx', { type: blob.type }));
  } catch {
    setMessage('Couldn’t load the demo deck.', 'error');
  } finally {
    els.demo.disabled = false;
  }
});

els.play.addEventListener('click', playFromStart);
els.pause.addEventListener('click', pause);
els.resume.addEventListener('click', resume);
els.stop.addEventListener('click', stop);
els.prev.addEventListener('click', () => move(-1));
els.next.addEventListener('click', () => move(1));

els.jump.addEventListener('change', () => {
  const value = els.jump.value;
  els.jump.value = '';
  if (value === '') return;
  jumpTo(Number(value));
  els.view.focus({ preventScroll: true });
});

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
  } else if (event.code === 'ArrowRight' || event.code === 'PageDown') {
    event.preventDefault();
    move(1);
  } else if (event.code === 'ArrowLeft' || event.code === 'PageUp') {
    event.preventDefault();
    move(-1);
  }
});

document.addEventListener('fullscreenchange', () => {
  const full = ui.parts?.full;
  if (full) full.textContent = document.fullscreenElement ? 'Exit full screen' : 'Full screen';
  refit();
});

let resizeTimer = 0;
function refit() {
  fitStage();
  window.clearTimeout(resizeTimer);
  resizeTimer = window.setTimeout(() => {
    const slide = current();
    if (ui.deck?.kind === 'pdf' && slide) drawPage(slide);
    fitStage();
  }, 150);
}
window.addEventListener('resize', refit);

new ResizeObserver(() => fitStage()).observe(els.toolbar);

if (canSpeak) {
  populateVoices();
  window.speechSynthesis.addEventListener('voiceschanged', populateVoices);
  engine.setRate(Number(els.rate.value));
} else {
  populateVoices();
}

updateChrome();
