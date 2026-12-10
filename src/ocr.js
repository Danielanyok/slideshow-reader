/**
 * Text recognition for pictures and scanned pages, using Tesseract compiled to WebAssembly.
 * It runs in a Web Worker on this device; the engine and the English model are served
 * from this site's own `ocr/` folder and only downloaded the first time they're needed.
 */

const WORD_CONFIDENCE = 60;
const LINE_CONFIDENCE = 70;
const MIN_SIDE = 900;
const MAX_SIDE = 2600;

let workerPromise = null;

export function canRecognize() {
  return typeof Worker === 'function' && typeof WebAssembly === 'object' && typeof createImageBitmap === 'function';
}

function getWorker() {
  if (!workerPromise) {
    workerPromise = (async () => {
      const { createWorker, OEM } = await import('tesseract.js');
      const base = new URL('./ocr/', document.baseURI).href;
      return createWorker('eng', OEM.LSTM_ONLY, {
        workerPath: `${base}worker.min.js`,
        corePath: base,
        langPath: base.replace(/\/$/, ''),
        workerBlobURL: false,
      });
    })();
    workerPromise.catch(() => {
      workerPromise = null;
    });
  }
  return workerPromise;
}

export async function stopRecognizer() {
  const pending = workerPromise;
  workerPromise = null;
  if (pending) await pending.then((worker) => worker.terminate()).catch(() => {});
}

/**
 * Lines of confident words from a Tesseract result, in Tesseract's own reading order
 * (it finds columns and blocks itself). Each word keeps its pixel box.
 */
export function linesFromResult(data) {
  const lines = [];
  for (const block of data?.blocks || []) {
    for (const paragraph of block.paragraphs || []) {
      for (const line of paragraph.lines || []) {
        const words = (line.words || [])
          .filter((word) => word.confidence >= WORD_CONFIDENCE && /[\p{L}\p{N}]/u.test(word.text || ''))
          .map((word) => ({ text: word.text.trim(), bbox: word.bbox, confidence: word.confidence }))
          .filter((word) => word.text);
        if (!words.length) continue;
        const mean = words.reduce((sum, word) => sum + word.confidence, 0) / words.length;
        const letters = words.map((word) => word.text).join('').replace(/[^\p{L}\p{N}]/gu, '');
        if (mean < LINE_CONFIDENCE || letters.length < 2) continue;
        lines.push({ text: words.map((word) => word.text).join(' '), words });
      }
    }
  }
  return lines;
}

/** Recognize text in a canvas, image bitmap, or image blob. */
export async function recognize(image) {
  const worker = await getWorker();
  const { data } = await worker.recognize(image, {}, { blocks: true, text: false });
  return linesFromResult(data);
}

/**
 * Prepare a slide picture for recognition: apply its crop, scale it to a size Tesseract
 * reads well, and put transparent areas on a background that keeps light text visible.
 */
export async function pictureCanvas(blob, crop = {}) {
  const bitmap = await createImageBitmap(blob);
  const sx = bitmap.width * (crop.l || 0);
  const sy = bitmap.height * (crop.t || 0);
  const sw = Math.max(1, bitmap.width * (1 - (crop.l || 0) - (crop.r || 0)));
  const sh = Math.max(1, bitmap.height * (1 - (crop.t || 0) - (crop.b || 0)));
  const long = Math.max(sw, sh);
  const scale = long < MIN_SIDE ? MIN_SIDE / long : long > MAX_SIDE ? MAX_SIDE / long : 1;
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(sw * scale);
  canvas.height = Math.round(sh * scale);
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = backgroundFor(bitmap, sx, sy, sw, sh);
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(bitmap, sx, sy, sw, sh, 0, 0, canvas.width, canvas.height);
  bitmap.close?.();
  return canvas;
}

function backgroundFor(bitmap, sx, sy, sw, sh) {
  const probe = document.createElement('canvas');
  probe.width = 48;
  probe.height = 48;
  const ctx = probe.getContext('2d', { willReadFrequently: true });
  ctx.drawImage(bitmap, sx, sy, sw, sh, 0, 0, 48, 48);
  const { data } = ctx.getImageData(0, 0, 48, 48);
  let clear = 0;
  let ink = 0;
  let weight = 0;
  for (let i = 0; i < data.length; i += 4) {
    const alpha = data[i + 3] / 255;
    if (alpha < 0.5) clear += 1;
    ink += alpha * (0.2126 * data[i] + 0.7152 * data[i + 1] + 0.0722 * data[i + 2]) / 255;
    weight += alpha;
  }
  const lightInk = weight > 0 && ink / weight > 0.65;
  return clear > (48 * 48) / 5 && lightInk ? '#000' : '#fff';
}
