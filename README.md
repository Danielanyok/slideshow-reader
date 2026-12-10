# Slideshow Reader

A single-page site that reads a PowerPoint deck or a PDF aloud in the browser. The word being spoken is highlighted. The file stays on your computer: nothing is uploaded and there is no API key.

It accepts **.pptx** and **.pdf** only. Other files, including older **.ppt** decks, are refused with a short explanation.

## Run it locally

You need Node.js 20 or newer.

```bash
npm install
npm run dev
```

Vite prints a local address, usually [http://localhost:5173](http://localhost:5173). Open that in Chrome.

To serve the built files instead:

```bash
npm run build
npm run preview
```

Opening `index.html` directly from the file system will not work. The PDF reader loads a worker, which needs a local server.

Two small decks are in `samples/` if you want something to try immediately: `samples/welcome.pptx` and `samples/welcome.pdf`. Regenerate them with `npm run samples`.

## What you can do

- Pick a voice. A local voice in your language is selected when the browser has one. Online voices are labeled, because the browser may send the spoken words to that voice's provider. The file itself is still not uploaded.
- Play, pause, resume, and stop.
- Move with Previous and Next, or with the left and right arrow keys. Space plays or pauses.
- Change the reading speed. The highlight stays on the word you were hearing.
- Empty slides and empty PDF pages are skipped. A note on the page says so, and reading continues.

PowerPoint text includes titles, subtitles, body text, tables, grouped text, chart labels, SmartArt labels, and speaker notes. Text that is only a picture is not read. PDF pages are drawn with PDF.js, and the spoken word is marked on the page when the PDF has positions for it. The extracted text is shown beside the page so the highlight still works when that text layer is sparse.

## Word highlight

Word-level highlight is most reliable in Chrome, which reports each spoken word as it happens. The page says this too.

Other browsers often leave those word events out. The highlight is then estimated from the reading speed and can drift. If the browser later reports a sentence boundary, the highlight snaps back to that sentence.

Chrome also stops a single spoken passage after about fifteen seconds. Slides are read in short pieces so the voice is not cut off. Pausing uses the browser's pause when it holds; if the browser drops the paused speech, reading continues from the current word instead of jumping back to the start.

## Checks

```bash
npm test
```
