# Pitview

A light viewer and editor for Word, Excel and PowerPoint files. It opens `.docx`, `.xlsx` and `.pptx`, and the older `.doc`, `.xls` and `.ppt`, without Microsoft Office, starts fast and installs in a few MB. It is part of the same small-app family as Pitstamp and Pitnotes, with its own mascot: an original drawing of a blue-grey pitbull in reading glasses (no photos used).

![Home screen](screenshots/02-home.png)

Version 0.5.0. See [What changed in 0.5.0](#what-changed-in-050) for rows, columns, pictures, headers and notes, [What changed in 0.4.0](#what-changed-in-040) for editing, [What changed in 0.3.0](#what-changed-in-030) for charts and the old Office formats, and [What changed in 0.2.0](#what-changed-in-020) for the fixes from the code review.

## What it does

- **Word** (`.docx`, `.docm`): pages laid out like Word, with headers, footers, footnotes, tables, lists and images. **Word 97-2003** (`.doc`): text, headings, bold, italic, colours, sizes, lists with their bullets and numbers, tables and page breaks.
- **Excel** (`.xlsx`, `.xlsm`, `.xls`, `.csv`): charts (bar, column, line, area, pie, doughnut, scatter) and pictures drawn over the grid, grid with sheet tabs (in their own colours), number, date, elapsed-time and fraction formats, fonts, fills, borders, merged cells, frozen rows and columns, a formula bar (shows the formula behind a cell), range selection (`Shift`+click or arrows) with `Ctrl+C` copy as tab-separated text, and only the rows on screen drawn, so 200,000-row sheets scroll smoothly.
- **PowerPoint** (`.pptx`, `.pptm`, `.ppt`): slides with a thumbnail strip, speaker notes, shapes, pictures, tables, charts and theme colours, plus a full-screen slideshow (`F5`).
- **Everywhere:** tabs for several files, find in the document (`Ctrl+F`, stops at 5,000 matches), zoom and fit, print, file details, light and dark themes, drag and drop, "Open with", a recent files list, and "Reopen last files" on the home screen.
- **Safe with hostile files:** files over 100 MB, zip bombs, huge or overlapping merged ranges, very wide or tall sheets, password-protected and old binary files each get a plain message or a trimmed view instead of a freeze.
- **Editing:** press Edit (Ctrl+E) to change `.docx`, `.docm`, `.xlsx`, `.xlsm`, `.csv`, `.pptx` and `.pptm` files. The first save offers a copy named "(edited)", so the original stays as it was unless you pick it.
- **Offline:** nothing is uploaded, and macros in `.docm`/`.xlsm`/`.pptm` files never run.

## Install

**Windows 10/11:** download the setup file from the
[latest release](https://github.com/Mack-641/pitview/releases/latest) and run it.
It installs for your user only (no administrator rights) and adds Pitview to
the "Open with" list without changing your default apps.
Builds are not code-signed, so Windows SmartScreen warns on first run: choose
*More info > Run anyway*.

**macOS and Linux:** build from source, below.

## Run it

You need [Node.js](https://nodejs.org) 20+ and, for the desktop app, [Rust](https://rustup.rs) plus the [Tauri prerequisites](https://tauri.app/start/prerequisites/) for your OS (on Windows that's the MSVC build tools and WebView2, which Windows 10/11 already has).

```bash
npm install
npm run app:dev      # desktop app with live reload
npm run app:build    # installer in src-tauri/target/release/bundle/
```

To try it in a browser only (no desktop features such as "Open with" or the recent list):

```bash
npm run dev          # then open http://localhost:5173
```

Other scripts:

```bash
npm test             # unit tests: formats, CSV, zip-bomb and merge guards, grid windowing, charts, old formats
npm run samples      # rebuild samples/ (needs: pip install python-docx openpyxl python-pptx; LibreOffice optional)
npm run samples:hostile  # build samples/hostile/ (zip bomb, huge merge, 200k-row sheet and CSV, ...)
npm run notices      # regenerate THIRD-PARTY-NOTICES.md after changing dependencies
npm run icons        # rebuild the app icons from assets/mascot.svg (needs rsvg-convert)
cd src-tauri && cargo test   # Rust tests (file types, size cap, window navigation)
```

## Shortcuts

| Keys | Action |
| --- | --- |
| `Ctrl+O` | Open files |
| `Ctrl+F`, `Enter`, `Shift+Enter` | Find, next, previous |
| `Ctrl+=` / `Ctrl+-` / `Ctrl+0` | Zoom in / out / actual size (the toolbar button fits) |
| `Ctrl+wheel` | Zoom |
| `Ctrl+Tab`, `Ctrl+W` | Next tab, close tab |
| `Ctrl+P` | Print |
| `F5` | Slideshow (PowerPoint); `Esc` ends it |
| Arrow keys | Move between cells or slides |
| `Shift`+arrows or click, `Ctrl+A`, `Ctrl+C` | Select a range, select all, copy (Excel) |
| `Ctrl+Home` / `Ctrl+End`, `PageUp` / `PageDown` | Jump around a sheet |
| `Ctrl+click` a link | Open it in your browser |

On macOS use `Cmd`.

## How it's built

[Tauri 2](https://tauri.app) with a Vite + plain JavaScript front end, the same stack as Pitstamp.

- Word: [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) (Apache-2.0)
- Excel: [ExcelJS](https://github.com/exceljs/exceljs) browser build (MIT), with Pitview's own number-format code (`src/lib/numfmt.js`) and CSV parser (`src/lib/csv.js`)
- PowerPoint: Pitview's own renderer (`src/viewers/pptx-render.js`) on [JSZip](https://stuk.github.io/jszip/) (MIT or GPLv3, used under MIT)
- Charts (Excel and PowerPoint): Pitview's own chart reader and SVG drawing (`src/lib/chart.js`, `src/lib/ooxmldraw.js`)
- Old formats: Pitview's own readers, written for hostile input: `src/lib/cfb.js` (the compound-file container), `src/lib/doc.js` (Word 97), `src/lib/xls.js` (Excel 97, BIFF8) and `src/lib/ppt.js` with `src/viewers/ppt-render.js` (PowerPoint 97). No new dependencies: SheetJS, the usual `.xls` library, has known security issues in its npm release, so it isn't used.
- Rust side (`src-tauri/src/lib.rs`): reads only the supported file types (100 MB cap, read off the main thread), passes files from the command line or a second launch to the open window, and handles macOS "Open with".

Security: a strict content security policy (no remote scripts, frames or network; the dev-server socket is added only by `npm run dev`), document text is inserted as text, Word output is stripped of scripts and event handlers, pictures are local `blob:`/`data:` URLs, the window refuses to navigate away from the app or open new windows, and links open only when you `Ctrl+click` them (http, https and mailto only, also enforced in the Tauri capability). Before parsing, every Office file's zip directory is checked (total size, part sizes, compression ratio, part count), and merged ranges are clamped before ExcelJS sees them.

**File types are registered for "Open with" only.** Installing Pitview never makes it the default app for Word, Excel or PowerPoint files. On Windows a small NSIS hook (`src-tauri/windows/open-with.nsh`) adds Pitview to the "Open with" list; on macOS the types are declared with rank "Alternate"; on Linux the `.desktop` file lists the types.

`npm audit` reports issues in some of ExcelJS's Node-only dependencies (archiver, unzipper and others). Those packages are not in the browser build Pitview uses, so they aren't part of the app.

## What changed in 0.5.0

- **Excel:** insert and delete rows and columns (toolbar, right-click, or `Ctrl` with `+` and `-` on whole rows or columns). Formulas, names, charts, merged cells, colour rules, drop-down lists, tables, filters, links and comments on every sheet move with them.
- **Word:** pictures (toolbar or paste, resized by their corners), headers and footers, shown above and below the pages, and page numbers.
- **PowerPoint:** pictures, and speaker notes under each slide. Copying a slide now copies its notes.
- **Fixes:** redo in Word puts typing and table changes back in the right order, and a new part in a file never takes a name that differs from another only in capitals, which Office calls corrupted.

## What changed in 0.4.0

Pitview can now edit the newer Office formats and CSV. The old formats (`.doc`, `.xls`, `.ppt`) stay view-only.

- **How saving works:** Pitview changes only the parts of the file you edited and copies everything else across as it was, so features it doesn't understand survive. It writes to a temporary file first, then swaps it in. It won't overwrite a file another program changed since your last save.
- **Word:** text, font, size, colour, bold/italic/underline/strikethrough, styles, alignment, bullets and numbering, table rows, pictures, headers, footers and page numbers. Not editable: footnotes, text inside drawn shapes, table columns, and how text wraps around a picture. Protected documents are refused.
- **Excel:** values, formulas, fonts, fills, alignment and number formats, with copy, paste and undo. Formulas are worked out as you type; one that uses a function Pitview doesn't know keeps its last result until the file is opened in Excel. Rows and columns can be inserted and deleted, unless that would break something Pitview can't rewrite (an array formula, a pivot table, an active filter, a protected sheet); it then says why. Not possible: adding or deleting sheets, adding pictures or charts, and changing array formulas or protected sheets.
- **CSV:** cells, rows and columns. Rows you don't touch are written back exactly as they were.
- **PowerPoint:** text, text boxes, fills, moving, resizing and deleting objects, and adding, copying, moving and deleting slides, pictures and speaker notes. Not editable: charts, SmartArt, master slides, animations.
- **Also fixed:** workbooks with threaded comments, with prefixed tags (`<x:workbook>`) or with tables linked by full path now open.

## What changed in 0.3.0

- **Charts:** Excel and PowerPoint charts are drawn from the values saved in the file (bar, column, line, area, pie, doughnut and scatter, with titles, legends and axes). If a workbook has no saved values, they're read from the cells. Other chart types (radar, stock, surface, bubble) show a labelled box.
- **Excel pictures** (PNG, JPEG, GIF, BMP, WebP) are drawn where the file anchors them; charts and pictures in frozen rows stay in place when you scroll, and they print with the sheet.
- **Old Office formats:** `.doc`, `.xls` and `.ppt` open. Pitview looks inside a file to decide how to open it, so a `.doc` saved with a `.xls` name still opens as Word. Password-protected files say so.
- **Fix:** some valid workbooks (for example those written by openpyxl) failed to open because of how ExcelJS reads drawing parts. They open now.
- **Tests:** 39 in `npm test` (was 22), including a fuzz test that damages the three old-format samples 180 times and checks each read ends quickly with a view or a plain error.

Not done, and why:

- **Code signing** still needs a certificate in your name (see below).
- **Charts and pictures in `.doc`, `.xls` and `.ppt` files.** In `.ppt` files pictures in JPEG, PNG and BMP show; EMF and WMF pictures (which is how old charts and clip art are usually stored) show a labelled box, because drawing those formats is a project of its own. Charts inside `.doc` and `.xls` files aren't shown.
- **Formula text in `.xls`.** Cells show the result saved in the file; the formula bar is empty for `.xls` cells.
- **Word charts** (`.docx`): docx-preview, the Word renderer, has no chart support, so a chart in a Word document still doesn't show.

## What changed in 0.2.0

Fixed from the code review:

- **Big and hostile files:** 100 MB cap in both Rust and the front end (Rust reads off the main thread); zip-bomb check before parsing; merged ranges clamped, capped and de-overlapped before ExcelJS expands them; columns capped at ZZ with a note; CSV parsing rewritten to slice instead of building strings a character at a time, with row and cell caps.
- **Large sheets:** only the rows on screen are drawn (with spacer rows), so scrolling stays fast; find, copy and print have caps.
- **PowerPoint:** slides and thumbnails are drawn as they scroll into view instead of all at once; find still searches every slide.
- **Windows install:** "Open with" only (see above); per-user install; SHA-256 signing digest set; licence and third-party notices shipped with the app.
- **Window and links:** navigation and new windows blocked; middle-click on links blocked; opener limited to http, https and mailto.
- **Smaller fixes:** `[h]`, `[m]`, `[s]` elapsed times were off by one day's worth of hours; fraction formats (`# ?/?`); fractional seconds; Windows paths compared without case; the debug `window.pitview` hook is left out of release builds; Word files are unzipped once.
- **Gaps closed for v1:** frozen rows and columns, range selection and copy, sheet tab colours, password-protected and old-binary files explained, "Reopen last files", printing a sheet as a table.
- **Logo:** redrawn as a clearer pitbull: blockier head with the jaw wider than the skull, side rose ears, smaller almond eyes, thinner glasses, broad muzzle with a wide grin, thick neck and white chest.

Not fixed, and why:

- **Code signing.** It needs a certificate bought in your name (an OV or EV code-signing certificate, or Azure Trusted Signing). Until then Windows SmartScreen warns on first run. To sign: set `bundle.windows.certificateThumbprint` (or a `signCommand`) in `src-tauri/tauri.conf.json`; the SHA-256 digest is already set.
- **Charts, conditional formatting, SmartArt and recalculating formulas.** Each is a large feature; they stay out of v1.
- **Opening `.doc`, `.xls`, `.ppt` and password-protected files.** These needed a different parser (done in 0.3.0) or the password. Pitview says plainly when a file has a password.
- **The 100 MB cap**, where the review suggested about 50 MB: real workbooks with pictures pass 50 MB, and the zip checks above guard against the expensive cases.
- **The zip check trusts the sizes the zip declares.** A file that lies about its sizes is still stopped by the other limits (row, cell, merge and column caps), but not before unzipping starts.

The licence is MIT, a default chosen for you; change `LICENSE`, `package.json` and `src-tauri/Cargo.toml` if you want another.

## Limits in this version

- Password-protected files don't open. Remove the password in Office first.
- Old formats: Word 97 files show text, tables and lists but not pictures (a labelled box), text boxes, headers or footers; Excel 97 files show values and formatting but not charts, pictures or formula text; PowerPoint 97 files show EMF/WMF pictures and old embedded charts as a labelled box, and shapes drawn with formulas (common in files saved by LibreOffice) as rectangles. Files from Office 95 or older don't open.
- Files over 100 MB don't open. Sheets show up to column ZZ (702 columns), 1 million CSV rows and 10,000 merged ranges per sheet.
- PowerPoint SmartArt, video and EMF/WMF pictures show as a labelled placeholder. Animations and transitions don't play.
- Excel shapes and text boxes aren't drawn (a note says so). Formula cells show the result saved in the file. If the file has none, Pitview works it out on opening (across sheets) with its own calculator, which covers everyday functions; a formula it can't work out shows a grey `#?` marker, and its tooltip says why. The formula itself is in the formula bar and the cell's tooltip. For .xls files only saved results are read.
- Word layout is close to Word but not identical, especially for complex text boxes and floating images.

## Tested so far

- Unit tests: 39 in `npm test` (number formats, CSV, zip bombs built in memory, merge clamping, grid windowing, find and copy caps, path matching, charts, the compound-file reader with looping and oversized files, the three old-format readers, and a fuzz test) and 7 in `cargo test` (file types including `.doc`, `.xls` and `.ppt`, the size cap, reading off the main thread, window navigation).
- Hostile files in `samples/hostile/` (1 GB zip bomb packed to 1 MB, whole-sheet merge, 50,000 merges, 1,000 columns, 200,000-row sheet and CSV, old binary, plain text renamed): each opens with a message or a trimmed view and none freezes the app. The 200,000-row sheet opens in about 3.5 seconds and scrolls in one frame; the 200,000-row CSV opens in about 0.1 seconds.
- The release desktop build (0.3.0) was compiled on Linux and opened `.doc`, `.xls` and `.ppt` samples from the command line, as "Open with" does.
- Screenshots in `screenshots/` come from that build and from the same front end in WebKitGTK (the engine Tauri uses on Linux, close to macOS).
- Not yet tested: macOS builds, and printing on paper.

## Project layout

```
pitview/
├── index.html            App shell (top bar, tabs, toolbar, home screen, status bar)
├── src/
│   ├── main.js           Tabs, toolbar, find, zoom, keyboard, drag and drop
│   ├── platform.js       Desktop vs browser: open dialog, read file, recent files
│   ├── mascot.js, icons.js, style.css
│   ├── lib/              find.js, numfmt.js, csv.js, props.js, filecheck.js (zip checks),
│   │                     xlsxsafe.js (merge clamping), gridwin.js (row windowing, find, copy),
│   │                     chart.js, ooxmldraw.js (charts, pictures), cfb.js, doc.js, xls.js, ppt.js
│   └── viewers/          word.js, excel.js, powerpoint.js, pptx-render.js, ppt-render.js
├── assets/               mascot.svg (source drawing), icon.svg
├── src-tauri/            Rust shell, config (per-platform files), capabilities, icons,
│                         windows/open-with.nsh (Windows "Open with" hook)
├── samples/              Test files, made by scripts/make-samples.py
├── scripts/              make-samples.py, make-hostile.py, make-icons.mjs, make-notices.mjs
├── tests/                Unit tests
├── LICENSE, THIRD-PARTY-NOTICES.md
└── screenshots/
```
