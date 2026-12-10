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

## Publish on GitHub Pages

The site is static: `npm run build` writes plain files to `dist/`, and asset paths are relative, so it works from any address, including `https://<user>.github.io/<repo>/`.

`.github/workflows/pages.yml` tests, builds, and publishes the site on every push to `main`. In the GitHub repository, open **Settings → Pages** and set **Source** to **GitHub Actions** once. After the next push to `main`, or a manual run from the **Actions** tab, the site is live at `https://<user>.github.io/<repo>/`.

Sample files are in `samples/` if you want something to try immediately:

- `samples/design-demo.pptx` has a theme, pictures, shapes, a table, a chart, speaker notes, and three sections. It is built by `scripts/make-design-sample.py`, which needs Python and `python-pptx`. The site itself doesn't use Python.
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
- Empty slides and empty PDF pages are skipped while reading. A note on the page says so, and reading continues. When you move with Previous and Next while stopped, a picture-only slide is still shown so you can look at it.

## How slides are drawn

Slides are drawn in the browser from the file's own layout: the slide master and layout, the theme colors and fonts, positions, fills, outlines, and cropping. Fonts the computer doesn't have are swapped for similar ones, so text can wrap a little differently. Animations, transitions, video, 3D effects, and WordArt effects aren't drawn. Charts are redrawn as simple bar, line, area, or pie charts.

PowerPoint text includes titles, subtitles, body text, tables, grouped text, chart labels, SmartArt labels, and speaker notes. Text that is only a picture is not read. PDF pages are drawn with PDF.js, and the spoken word is marked on the page when the PDF has positions for it. The extracted text is shown beside the page so the highlight still works when that text layer is sparse.

## Word highlight

Word-level highlight is most reliable in Chrome, which reports each spoken word as it happens. The page says this too.

Other browsers often leave those word events out. The highlight is then estimated from the reading speed and can drift. If the browser later reports a sentence boundary, the highlight snaps back to that sentence.

Chrome also stops a single spoken passage after about fifteen seconds. Slides are read in short pieces so the voice is not cut off. Pausing uses the browser's pause when it holds; if the browser drops the paused speech, reading continues from the current word instead of jumping back to the start.

## Checks

```bash
npm test
```
