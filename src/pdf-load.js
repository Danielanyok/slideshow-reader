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
    slides.push({
      number,
      pageNumber: number,
      ...slideFromLines(lines),
    });
  }
  return { doc, slides };
}

export { pdfjs };
