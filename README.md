# Slideshow Reader

A single-page site that reads a PowerPoint deck or a PDF aloud in the browser. The word being spoken is highlighted. The file stays on your computer: nothing is uploaded and there is no API key.

It accepts **.pptx** and **.pdf** only. Other files, including older **.ppt** decks, are refused with a short explanation.

## Run it locally

You need Node.js 20 or newer.

```bash
npm install
npm run dev
```

Vite prints a local address, usually [http://localhost:5173/slideshow-reader/](http://localhost:5173/slideshow-reader/). Open that in Chrome. The `/slideshow-reader/` part matches the GitHub Pages project path.

To serve the built files instead:

```bash
npm run build
npm run preview
```

Opening `index.html` directly from the file system will not work. The PDF reader loads a worker, which needs a local server.

## Publish on GitHub Pages

The site is static: `npm run build` writes plain files to `dist/`. Vite’s `base` is `/slideshow-reader/`, so scripts, images, and the text-recognition files resolve on the GitHub Pages project address `https://danielanyok.github.io/slideshow-reader/`.

`.github/workflows/pages.yml` tests, builds, and publishes the site on every push to `main`. In the GitHub repository, open **Settings → Pages** and set **Source** to **GitHub Actions** once. After the next push to `main`, or a manual run from the **Actions** tab, the site is live at `https://<user>.github.io/<repo>/`.

Sample files are in `samples/` if you want something to try immediately:

- `samples/design-demo.pptx` has a theme, pictures, shapes, a table, a chart, speaker notes, and three sections. Slide 7 has two cards stored right to left, to show reading order, and slide 8 has words that exist only in a picture. It is built by `scripts/make-design-sample.py`, which needs Python and `python-pptx`. The site itself doesn't use Python.
- `samples/scanned-page.pdf` is a page that is only an image of text, in two columns. The same script builds it.
- `samples/welcome.pptx` and `samples/welcome.pdf` are small test decks. Regenerate them with `npm run samples`.

## What you can do

- See each slide as it is read: backgrounds, pictures, shapes, tables, and charts are drawn in the page, and the spoken word lights up on the slide itself. The slide list on the left shows thumbnails.
- Jump to any section or slide with the **Jump to** menu, or click a thumbnail. Sections come from the deck's PowerPoint sections. For a PDF, the menu lists the document's bookmarks when it has them. If you jump while reading, reading carries on from the new slide.
- Use **Full screen** to show just the slide. The controls and keys still work.
- Pick from the five most natural-sounding voices your browser offers in your language. Samantha is always in the list, and selected first, when your system has her (macOS and iOS do). Novelty voices such as Zarvox or Bad News are left out, and duplicates are merged. Online voices are labeled, because the browser may send the spoken words to that voice's provider. The file itself is still not uploaded.
- Choose **Open the sample deck** on the start page to open `samples/design-demo.pptx` without picking a file.
- Play, pause, resume, and stop.
- Move with Previous and Next, or with the left and right arrow keys. Space plays or pauses.
- Change the reading speed. The highlight stays on the word you were hearing.
- Turn off **Read speaker notes** to hear only what's on the slides. It appears when the deck has notes, works mid-reading, and is remembered next time.
- Empty slides and empty PDF pages are skipped while reading. A note on the page says so, and reading continues. When you move with Previous and Next while stopped, a picture-only slide is still shown so you can look at it.

## How slides are drawn

Slides are drawn in the browser from the file's own layout: the slide master and layout, the theme colors and fonts, positions, fills, outlines, and cropping. Fonts the computer doesn't have are swapped for similar ones, so text can wrap a little differently. Animations, transitions, video, 3D effects, and WordArt effects aren't drawn. Charts are redrawn as simple bar, line, area, or pie charts.

PowerPoint text includes titles, subtitles, body text, tables, grouped text, chart labels, SmartArt labels, speaker notes, and words inside pictures (see below). PDF pages are drawn with PDF.js, and the spoken word is marked on the page when the PDF has positions for it. The extracted text is shown beside the page so the highlight still works when that text layer is sparse.

## Reading order

Text is read the way a person would read the slide, not in the order the file happens to store it. The title comes first and speaker notes last. Everything else is ordered by where it sits: top to bottom, and side-by-side columns one at a time, each read to the end before the next. Positions a slide inherits from its layout or master count, and so do groups.

PDF text gets the same treatment. Lines that sit together form paragraphs, and paragraphs are ordered by position, so two-column pages and side boxes read correctly even when the PDF lists the lines across the columns.

## Text in pictures

With **Read text in pictures** on (the default), the site also reads words that are only pixels: text in slide pictures, and scanned PDF pages with no text layer. It uses [Tesseract.js](https://github.com/naptha/tesseract.js), the open-source Tesseract OCR engine compiled to WebAssembly. It runs in a background worker on your device, so the file still never leaves the browser, and it costs nothing.

- The engine and its English model (about 5 MB compressed) are part of this site under `ocr/`. They are not fetched from a CDN, and they only download the first time a deck has a picture to read. After that the browser caches them.
- Pictures are read in the background, starting from the slide on screen. If you press Play on a slide whose pictures aren't done yet, reading waits for them. The first picture takes a second or two while the engine starts.
- While picture text is read, the picture is outlined and the spoken word is highlighted on it. On a scanned PDF page, the highlight sits on the page like it does for regular PDF text.
- Words the engine isn't confident about are dropped, so decorative pictures stay silent. It reads English best; handwriting, stylized lettering, and very small text are often missed or misread.
- Turn the setting off to read only real slide text. The choice is remembered.

## Word highlight

Word-level highlight is most reliable in Chrome, which reports each spoken word as it happens. The page says this too.

Other browsers often leave those word events out. The highlight is then estimated from the reading speed and can drift. If the browser later reports a sentence boundary, the highlight snaps back to that sentence.

Chrome also stops a single spoken passage after about fifteen seconds. Slides are read in short pieces so the voice is not cut off. Pausing uses the browser's pause when it holds; if the browser drops the paused speech, reading continues from the current word instead of jumping back to the start.

## Checks

```bash
npm test
```
