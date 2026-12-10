const ABBREVIATIONS = /^(?:mr|mrs|ms|dr|prof|sr|jr|st|vs|etc|e\.g|i\.e)\.$/i;

export function clampRate(rate) {
  const n = Number(rate);
  if (!Number.isFinite(n)) return 1;
  return Math.min(1.6, Math.max(0.6, n));
}

/** Keep each utterance short enough that Chrome does not cut it off (~15s). */
export function maxWordsForRate(rate) {
  const safe = clampRate(rate);
  return Math.max(6, Math.min(32, Math.floor(2.5 * safe * 8)));
}

export function isSentenceEnd(text) {
  if (ABBREVIATIONS.test(text)) return false;
  return /[A-Za-z0-9]{2,}[.!?]+["')\]]*$/.test(text);
}

/**
 * Exclusive end index of the next utterance, starting at `start`.
 * Breaks after a sentence, or after a word marked breakAfter (end of a title or paragraph).
 */
export function nextChunkEnd(words, start, maxWords) {
  const last = Math.min(words.length, start + Math.max(1, maxWords));
  let end = start + 1;
  while (end < last) {
    const word = words[end - 1];
    if (word.breakAfter || isSentenceEnd(word.text)) return end;
    end += 1;
  }
  return last;
}

export function utterancePieces(words, start, end) {
  const pieces = [];
  let cursor = 0;
  const slice = [];
  for (let i = start; i < end; i += 1) {
    const text = words[i].text;
    pieces.push({ index: i, start: cursor, end: cursor + text.length });
    slice.push(text);
    cursor += text.length + 1;
  }
  return { text: slice.join(' '), pieces };
}

/** Map a speechSynthesis boundary charIndex onto a word index. */
export function wordIndexForChar(pieces, charIndex) {
  if (!pieces.length) return 0;
  const c = Math.max(0, charIndex || 0);
  for (let i = 0; i < pieces.length; i += 1) {
    const nextStart = i + 1 < pieces.length ? pieces[i + 1].start : Infinity;
    if (c < nextStart) return pieces[i].index;
  }
  return pieces[pieces.length - 1].index;
}

/**
 * Millisecond offsets, from `fromWord`, when each later word in the chunk should highlight
 * if the browser never reports word boundaries. The current word is not included.
 */
export function fallbackMarks(words, start, end, fromWord, rate) {
  const charsPerSec = 13.5 * clampRate(rate);
  const marks = [];
  let elapsed = 0;
  const from = Math.max(start, fromWord);
  for (let i = from; i < end; i += 1) {
    if (i > from) marks.push({ index: i, at: Math.round(elapsed) });
    const dur = Math.max(90, ((words[i].text.length + 1) / charsPerSec) * 1000);
    elapsed += dur;
  }
  return marks;
}
