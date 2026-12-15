import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vite';

// Text recognition runs from copies served by this site, so nothing is fetched from a CDN.
const OCR_FILES = {
  'worker.min.js': 'tesseract.js/dist/worker.min.js',
  'tesseract-core-lstm.wasm.js': 'tesseract.js-core/tesseract-core-lstm.wasm.js',
  'tesseract-core-simd-lstm.wasm.js': 'tesseract.js-core/tesseract-core-simd-lstm.wasm.js',
  'eng.traineddata.gz': '@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz',
};

const ocrSource = (name) => fileURLToPath(new URL(`./node_modules/${OCR_FILES[name]}`, import.meta.url));

function ocrAssets() {
  return {
    name: 'ocr-assets',
    configureServer(server) {
      server.middlewares.use((req, res, next) => {
        const name = /\/ocr\/([^/?#]+)/.exec(req.url || '')?.[1];
        if (!name || !OCR_FILES[name]) return next();
        res.setHeader('Content-Type', name.endsWith('.gz') ? 'application/gzip' : 'text/javascript');
        res.end(readFileSync(ocrSource(name)));
      });
    },
    generateBundle() {
      for (const name of Object.keys(OCR_FILES)) {
        this.emitFile({ type: 'asset', fileName: `ocr/${name}`, source: readFileSync(ocrSource(name)) });
      }
    },
  };
}

export default defineConfig({
  // Project site on GitHub Pages: https://danielanyok.github.io/slideshow-reader/
  base: '/slideshow-reader/',
  plugins: [ocrAssets()],
  server: {
    port: 5173,
  },
  build: {
    target: 'es2022',
  },
});
