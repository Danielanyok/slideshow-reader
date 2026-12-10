import * as pdfjs from 'pdfjs-dist';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { linesFromItems } from './pdf-text.js';
import { slideFromLines } from './model.js';

let workerReady = false;

function ensureWorker() {
  if (workerReady) return;
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
  workerReady = true;
}

export class PdfReadError extends Error {
  constructor(message) {
    super(message);
    this.name = 'PdfReadError';
  }
}

export async function loadPdf(data, onProgress) {
  ensureWorker();
  let doc;
  try {
    const task = pdfjs.getDocument({
      data,
      verbosity: 0,
      useSystemFonts: true,
      isEvalSupported: false,
    });
    doc = await task.promise;
  } catch (error) {
    const name = error?.name || '';
    if (name === 'PasswordException') {
      throw new PdfReadError('This PDF is password-protected, so it can’t be opened here.');
    }
    if (name === 'InvalidPDFException') {
      throw new PdfReadError('This file isn’t a readable PDF.');
    }
    throw new PdfReadError('Couldn’t read this PDF. It may be damaged.');
  }

  const slides = [];
  for (let number = 1; number <= doc.numPages; number += 1) {
    onProgress?.(number, doc.numPages);
    const page = await doc.getPage(number);
    const content = await page.getTextContent();
    const lines = linesFromItems(content.items || []);
    const first = lines[0]?.words.map((word) => word.text).join(' ') || '';
    slides.push({
      number,
      pageNumber: number,
      title: first.slice(0, 90),
      ...slideFromLines(lines),
    });
  }
  return { doc, slides, sections: await readOutline(doc) };
}

/** Top-level PDF bookmarks, as jump targets. */
async function readOutline(doc) {
  let outline;
  try {
    outline = await doc.getOutline();
  } catch {
    return [];
  }
  const sections = [];
  for (const item of outline || []) {
    try {
      let dest = item.dest;
      if (typeof dest === 'string') dest = await doc.getDestination(dest);
      if (!Array.isArray(dest) || !dest[0]) continue;
      const index = typeof dest[0] === 'number' ? dest[0] : await doc.getPageIndex(dest[0]);
      if (Number.isInteger(index)) sections.push({ name: item.title || `Page ${index + 1}`, start: index });
    } catch {
      // A broken bookmark shouldn't hide the others.
    }
  }
  return sections;
}

export { pdfjs };
