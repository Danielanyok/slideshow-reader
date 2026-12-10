import {
  clampRate,
  fallbackMarks,
  maxWordsForRate,
  nextChunkEnd,
  utterancePieces,
  wordIndexForChar,
} from './timing.js';

/**
 * Speak a word list with speechSynthesis.
 * Word highlights follow boundary events. When a browser omits them, a timer
 * estimates the current word and a later sentence boundary (if any) resyncs it.
 * Pause uses the engine's pause when it sticks; otherwise speech restarts at
 * the current word so the highlight stays with what is spoken.
 */
export function createEngine({ onWord, onDone, onTiming, onError }) {
  let generation = 0;
  let state = 'idle';
  let words = [];
  let wordIndex = 0;
  let voice = null;
  let rate = 1;
  let dirty = false;
  let timingMode = 'boundary';
  let active = null;
  let held = null;
  let fallbackIds = [];
  let watchdogId = 0;
  let lastEvent = 0;
  let sawWordBoundary = false;

  function clearTimers() {
    for (const id of fallbackIds) window.clearTimeout(id);
    fallbackIds = [];
    if (watchdogId) window.clearTimeout(watchdogId);
    watchdogId = 0;
  }

  function cancelSpeech() {
    clearTimers();
    generation += 1;
    active = null;
    held = null;
    const synth = window.speechSynthesis;
    if (!synth) return;
    try {
      synth.cancel();
    } catch {
      // ignore
    }
  }

  function reportTiming(mode) {
    if (timingMode === mode) return;
    timingMode = mode;
    onTiming?.(mode);
  }

  function highlight(index) {
    wordIndex = index;
    onWord?.(index);
  }

  function scheduleFallback(gen, from) {
    if (!active || gen !== generation) return;
    clearTimers();
    reportTiming('estimated');
    const marks = fallbackMarks(words, active.start, active.end, from, rate);
    for (const mark of marks) {
      const id = window.setTimeout(() => {
        if (gen !== generation || state !== 'playing') return;
        if (timingMode === 'boundary') return;
        highlight(mark.index);
      }, mark.at);
      fallbackIds.push(id);
    }
  }

  function armWatchdog(gen) {
    if (watchdogId) window.clearTimeout(watchdogId);
    watchdogId = window.setTimeout(() => {
      watchdogId = 0;
      if (gen !== generation || state !== 'playing' || !active) return;
      if (performance.now() - lastEvent < 2000) {
        armWatchdog(gen);
        return;
      }
      scheduleFallback(gen, wordIndex);
    }, 2200);
  }

  function speakChunk(from, gen) {
    if (gen !== generation || state !== 'playing') return;
    if (from >= words.length) {
      state = 'idle';
      active = null;
      held = null;
      onDone?.();
      return;
    }

    const end = nextChunkEnd(words, from, maxWordsForRate(rate));
    const { text, pieces } = utterancePieces(words, from, end);
    const utterance = new SpeechSynthesisUtterance(text);
    utterance.rate = clampRate(rate);
    utterance.pitch = 1;
    utterance.volume = 1;
    if (voice) {
      try {
        utterance.voice = voice;
      } catch {
        // The browser rejects a voice that is no longer installed.
      }
      if (voice.lang) utterance.lang = voice.lang;
    }
    held = utterance;
    active = { start: from, end, pieces };
    sawWordBoundary = false;
    lastEvent = performance.now();

    utterance.onboundary = (event) => {
      if (gen !== generation || state === 'idle') return;
      const name = event.name || 'word';
      if (name !== 'word' && name !== 'sentence') return;
      lastEvent = performance.now();
      const index = wordIndexForChar(pieces, event.charIndex);
      if (name === 'word') {
        sawWordBoundary = true;
        clearTimers();
        reportTiming('boundary');
        highlight(index);
        armWatchdog(gen);
        return;
      }
      if (sawWordBoundary) return;
      highlight(index);
      scheduleFallback(gen, index);
    };

    utterance.onstart = () => {
      if (gen !== generation) return;
      highlight(from);
      lastEvent = performance.now();
      const id = window.setTimeout(() => {
        if (gen !== generation || state !== 'playing' || sawWordBoundary) return;
        scheduleFallback(gen, wordIndex);
      }, 700);
      fallbackIds.push(id);
      armWatchdog(gen);
    };

    utterance.onend = () => {
      if (gen !== generation) return;
      if (state !== 'playing') return;
      clearTimers();
      speakChunk(end, gen);
    };

    utterance.onerror = (event) => {
      if (gen !== generation) return;
      const reason = event.error || 'failed';
      if (reason === 'canceled' || reason === 'interrupted') return;
      generation += 1;
      clearTimers();
      state = 'idle';
      active = null;
      held = null;
      onError?.(reason);
    };

    const synth = window.speechSynthesis;
    if (synth.paused) {
      try {
        synth.resume();
      } catch {
        // restart path below still calls speak
      }
    }
    synth.speak(utterance);
  }

  function kick(from) {
    const synth = window.speechSynthesis;
    if (!synth) {
      state = 'idle';
      onError?.('unsupported');
      return;
    }
    cancelSpeech();
    const gen = generation;
    state = 'playing';
    dirty = false;
    wordIndex = from;
    const id = window.setTimeout(() => {
      if (gen !== generation || state !== 'playing') return;
      if (synth.paused) {
        try {
          synth.resume();
        } catch {
          // speak anyway
        }
      }
      speakChunk(from, gen);
    }, 70);
    fallbackIds.push(id);
  }

  return {
    get state() {
      return state;
    },
    get wordIndex() {
      return wordIndex;
    },
    setVoice(next) {
      const same = !!voice && !!next && voice.name === next.name && voice.lang === next.lang;
      voice = next || null;
      if (!same) dirty = true;
    },
    setRate(next) {
      rate = clampRate(next);
      dirty = true;
    },
    start(nextWords, from = 0) {
      words = nextWords || [];
      const index = Math.min(Math.max(0, from), Math.max(0, words.length));
      if (!words.length || index >= words.length) {
        cancelSpeech();
        state = 'playing';
        wordIndex = 0;
        window.setTimeout(() => {
          if (state === 'playing') {
            state = 'idle';
            onDone?.();
          }
        }, 0);
        return;
      }
      kick(index);
    },
    pause() {
      if (state !== 'playing') return;
      state = 'paused';
      clearTimers();
      const synth = window.speechSynthesis;
      if (!synth) return;
      try {
        synth.pause();
      } catch {
        dirty = true;
      }
      window.setTimeout(() => {
        if (state !== 'paused') return;
        if (!synth.paused) {
          dirty = true;
          try {
            synth.cancel();
          } catch {
            // ignore
          }
          generation += 1;
          active = null;
          held = null;
        }
      }, 90);
    },
    resume() {
      const synth = window.speechSynthesis;
      if (state === 'paused' && !dirty && synth?.paused && active && held) {
        state = 'playing';
        try {
          synth.resume();
        } catch {
          kick(wordIndex);
          return;
        }
        if (timingMode === 'estimated') scheduleFallback(generation, wordIndex);
        else armWatchdog(generation);
        return;
      }
      kick(Math.min(wordIndex, Math.max(0, words.length - 1)));
    },
    /** Point the engine at a slide without speaking. Used when the reader jumps slides while paused or idle. */
    load(nextWords) {
      cancelSpeech();
      words = nextWords || [];
      wordIndex = 0;
      dirty = false;
      state = 'idle';
    },
    stop() {
      cancelSpeech();
      state = 'idle';
      dirty = false;
      wordIndex = 0;
    },
  };
}
