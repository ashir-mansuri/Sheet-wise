# Sheetwise

A free, interactive trainer for learning Microsoft Excel by doing, from beginner to advanced. Short lessons, a real spreadsheet that runs in the browser, and automatic grading, plus a story mode set at a fictional US company.

Free for everyone, forever: no accounts, no ads, no tracking, no backend. Progress is stored in the browser (`localStorage`).

*Sheetwise is a working name. Not affiliated with or endorsed by Microsoft. "Microsoft Excel" is a trademark of Microsoft Corporation.*

## Status: Phase 3 (complete course)

- App shell, four themes (light, dark, sepia and high contrast), home screen with Learn and Story doors, level map, and a **Practice** tab
- Practice grid with formula bar, point-and-click references with coloured borders, F4, fill handle, Fill down/right, copy/paste, undo, sort/filter, freeze top row, number formats by region, chart picker, Evaluate Formula, Tables with structured references, names from the Name Box, **dynamic arrays that spill (thin outline, `#SPILL!` when blocked, `A1#` references) and Define Name for ranges, values and LAMBDA functions**
- Formula engine with 501 test cases (`tests.html`), now including FILTER, SORT, UNIQUE, SEQUENCE, TAKE/DROP/CHOOSECOLS/VSTACK/HSTACK/TEXTSPLIT, LET, LAMBDA, MAP/REDUCE/BYROW, GROUPBY/PIVOTBY, the finance functions (PMT, IPMT, PPMT, FV, PV, NPV, IRR, XNPV, XIRR), forecasting (FORECAST.LINEAR, TREND), NORM.S.INV and the REGEX functions
- Grader with hint ladder, stars, fill-down test and mistake detectors (new: PMT sign, rate per period, blocked spill, wrong spill size, bare LAMBDA, regex case)
- Levels 1–5: 38 lessons, each level with a capstone. The Level 5 capstone is an interview-style case with an optional 60-minute clock
- Real Excel labs (9): download a starter file, do the step in Excel, upload the result, and it is checked in the browser
- Story Chapters 1–5: *The Intern*, *Paperwork Panic*, *Follow the Money*, *Black Friday*, *The Board Meeting*
- Practice: spaced-repetition flashcards from your recap cards, timed interview sets, a shortcut trainer, the cheat sheet and the placement test
- Export and import progress (a JSON file, story included) in Settings
- Installable app with offline support (service worker), including from the iPhone Home Screen

## Deploy to GitHub Pages

1. Create a **public** repository on github.com, for example `sheetwise`.
2. Choose **Add file → Upload files**, drag in **every file in this folder** (no subfolders), and commit.
3. Go to **Settings → Pages**. Under *Build and deployment*, set **Source: Deploy from a branch**, **Branch: main**, folder **/ (root)**, then **Save**.
4. After a minute or two the site is live at `https://<your-username>.github.io/<repo-name>/`.

To update, upload the changed files again with the same names; GitHub replaces them. Pages can take a minute to refresh, so if you still see the old version, do a hard refresh (Shift+Reload).

**Offline copy:** after any upload, also change `VERSION` at the top of `sw.js` (for example `sheetwise-v3.0.1`) and upload `sw.js`. That tells installed copies to fetch the new files. Online, the app always asks the server first, so new files show up straight away either way.

**Install on iPhone:** open the site in Safari, tap Share → **Add to Home Screen**. Open it once while online; after that it works offline.

## Files

| File | What it does |
| --- | --- |
| `index.html`, `site.css`, `site.js`, `front-*` | Front page. It sends installed copies and old bookmarks on to `app.html` |
| `app.html` | The app; loads `styles.css` and `app.js` |
| `legal.html`, `404.html` | Privacy and terms, and the page for wrong addresses |
| `geist.woff2`, `geist-license.txt` | The typeface of the front page and its licence |
| `styles.css` | Both themes, layout, grid, story, diagrams, motion and reduced-motion rules |
| `app.js` | Progress and settings, motion system (spring curves), router with view transitions, every screen, concept diagrams |
| `grid.js` | The practice spreadsheet UI and the Watch demo player |
| `engine.js` | Formula tokenizer, parser and evaluator, dates, number formats, reference shifting, Evaluate Formula trace |
| `grader.js` | Builds task workbooks, applies reference solutions, checks work, mistake detectors |
| `lessons-1.js` … `lessons-5.js` | Levels 1–5: lessons, capstones, labs and placement questions (pure data) |
| `xlsx.js` | Writes the lab starter files and reads uploaded .xlsx files (no library) |
| `story.js` | Story engine: scenes, meters, choices, saving, performance review, avatars |
| `story-1.js` … `story-5.js` | Chapter scripts (pure data) |
| `practice.js` | Interview sets and the shortcut list (pure data) |
| `sw.js` | Service worker: offline copy of the app (bump `VERSION` inside it after each upload) |
| `datasets.js` | Business datasets, written once in US dollars |
| `regions.js` | US, India and Europe packs: currency, grouping, dates, tax, names; text tokens |
| `strings.js` | All UI text, plus the app name and company name constants |
| `tests.html`, `tests.js` | Engine test suite and lesson content checks |
| `manifest.json`, `icon-192.png`, `icon-512.png`, `apple-touch-icon.png` | Home Screen install |

## Licence

Sheetwise is released under the MIT licence: see `LICENSE`. It covers the code and the lesson and story content. Anyone may use, change and share it, including commercially, as long as the copyright notice and the licence text are kept. Chart.js, loaded from the CDN, keeps its own MIT licence.

## Libraries and licences

Everything is permissively licensed. No GPL code is used.

| Library | Version | Licence | Loaded from | Used for |
| --- | --- | --- | --- | --- |
| Chart.js | 4.6.3 | MIT | cdn.jsdelivr.net (only when a chart is needed) | The chart picker |

The app uses the device's own system fonts. The front page uses Geist (SIL Open Font License), which is served from this repository. No new libraries were added in Phase 3. The formula engine, grader, grid, `.xlsx` reader and writer, service worker and all motion code are original to this project.

**Why no SheetJS:** the lab checker has to see data validation, conditional formatting, PivotTables, slicers, combo charts, sparklines, Data Tables, scenarios, Solver settings, Power Query connections, Data Model relationships and measures, and macros. SheetJS Community Edition doesn't read most of these, and its current releases aren't on jsDelivr or cdnjs (they stop at 0.18.5). `xlsx.js` reads the parts of the file the labs need with the browser's own `DecompressionStream` and `DOMParser`, and writes starter files as plain uncompressed ZIPs. Uploaded files never leave the browser.

## Renaming

- App name: `APP_NAME` in `strings.js`, plus `name` and `short_name` in `manifest.json`, `<title>` and `apple-mobile-web-app-title` in `app.html`, and the front page text in `index.html`.
- Story company: `COMPANY` in `strings.js`. Story text uses `{company}`, so it follows automatically. "Copperline" was the first working name; it was changed because a real brand called Copperline sells through the wholesale site Faire.

## Adding or editing lessons

Lessons are data in `lessons-N.js`. Each lesson has `hook`, `concept` (with a `diagram` name), `watch` (a workbook and a script of actions), `guided` and `challenge` tasks, a three-question `quiz` (one with `spot: true`) and a `recap`.

A task looks like this:

```js
{
  id: '1.4-g',
  prompt: 'Work out the **shipping cost** … fill it down to C10.',
  book: { sheets: [{ name: 'Shipping', data: shipments, formats: { 'C2:C10': 'currency' }, answers: ['C2:C10'] }] },
  start: 'C2',
  answers: [{ cell: 'C2', solution: '=B2*$G$1' }],   // expected values come from running the solution
  fill: { from: 'C2', to: 'C2:C10' },                 // fill-down test (catches a missing $)
  checks: [{ type: 'format', range: 'C2:C10', format: 'currency' }], // also: sorted, filtered, frozen, chart, table, name
  hints: ['nudge in words', 'names the function', 'formula with blanks'],
}
```

Answer options: `require: ['SUMIFS']` (a function that must appear), `accept: [['XLOOKUP'], ['INDEX', 'MATCH']]` (alternatives that also count), `forbid: ['OFFSET']` (a function that must not appear), `struct: true` (must use a table column name), `useName: 'FreightRate'` (a named range or a LAMBDA name). `fill` can be a list when several columns are filled. `matchBy: 'A'` compares rows by a key column, for tasks that end with a sort.

Level 4 and 5 workbooks set `dynamic: true`, so formulas spill like Excel 2021 and later; spilled answers are compared cell by cell. A book can define names, including LAMBDA functions: `names: { MARGIN: '=LAMBDA(price,cost,(price-cost)/price)' }`. `tools: { names: true }` shows the Define Name button.

More task options:
- `live: true` with `editable: ['B6:C6']`: the student chooses those inputs (a product mix, a shipping plan) and the expected answers are worked out from the student's own choices.
- `checks: [{ type: 'expr', formula: '=B11<=2700', key: 'g.shipCost', vars: { target: '$2,700' } }]`: a rule that must come out TRUE on the student's sheet, with its own message.
- `checks: [{ type: 'lambdaName', name: 'MARGIN' }]`: the name must exist and hold a LAMBDA.

### Real Excel labs

A lesson with a `lab` gets an extra step between Challenge and Quick check:

```js
lab: {
  id: '2.7-lab', where: 'web',            // 'web' = works in free Excel for the web; 'desktop' = desktop Excel only
  title: '…', intro: '…', steps: ['…'],
  book: { sheets: [...] },                // the starter file, built like a task workbook
  names: { answer_over: 'Orders!G1' },    // named, highlighted answer cells in the starter file
  solve: [{ do: 'type', cell: 'G1', text: '=COUNTIF(D2:D15,">{m:1000}")' }], // expected values
  checks: [{ type: 'validation', range: 'C2:C15', list: [...] }, { type: 'conditional', range: 'D2:D15' }, { type: 'named', name: 'answer_over', formula: true }],
  rubric: ['self-check items the student ticks'],
  walkthrough: [{ tab: 'Insert', button: 'PivotTable', say: '…' }, { pane: ['City', 'Rows'], say: '…' }], // desktop-only labs
  check: [{ q: '…', options: [...], answer: 1 }],  // two questions after the walkthrough
}
```

Other check types: `pivot` (rows and values), `pivotGrouped`, `pivotShowAs`, `slicer`, `combo`, `secondaryAxis`, `sparklines`, `unique` (duplicates removed), `column` (values typed or flash-filled, compared row by row with a reference formula), and for Levels 4–5: `dataTable`, `scenarios` (`min`), `solver`, `query` (Power Query connections), `tableShape` (`headers`, `rows`), `relationships` (`min`), `measure` (an explicit Data Model measure), `vba` (a macro module in an .xlsm) and `sortedCol` (`range`, `col`, `order`).

Walkthrough steps can also show a dialog, `{ dialog: { title, fields: [[label, value]], list: [...] } }`, or a code window, `{ code: { title, lines: [...] } }`.

Text can use region tokens: `{money:1200}` (formatted), `{m:1000}` (the plain number, for formulas), `{date:2026-01-15}`, `{dateFmt}`, `{num:46023}`, `{pct:0.4}`, `{city:0}`, `{person:0}`, `{unit}`, `{tax}`, `{taxl}` (the tax name mid-sentence: "sales tax", "GST"), `{taxRate}`. Datasets are functions of the region pack, so names, cities and currency switch automatically.

After any content change, open `tests.html`. It runs every task's reference solution through the grader in all three regions, and checks that an untouched sheet does **not** pass.

Watch scripts use the same actions as reference solutions: `select`, `say`, `type` (use `|F4|` inside the text to show an F4 press), `autosum`, `fill`, `format`, `evaluate`, `sort`, `filter`, `freeze`, `chart`, `table`, `name`, `pause`.

Concept diagrams are either a named diagram in `app.js` (Level 4–5 adds `spill`, `forecast`, `sawtooth` and `star`) or data: `{ type: 'anatomy', formula, parts: [[piece, label]], result }`, `{ type: 'transform', rows: [[before, formula, after]] }` or `{ type: 'lookup', head, rows, find, hitRow, col }`.

Each `lessons-N.js` also has `placement`: two or three questions for the 12-question placement test. Getting two-thirds or more right (2 of 2, or 2 of 3) skips that level.

A capstone can set `timer: 60` for an optional interview clock. Story text can use `{$:key}` (money), `{#:key}` (a whole number) and `{%:key}` (a percentage) from cells a task captures, and lines can depend on those numbers: `if: { value: 'npv', gt: 0 }`.

## Version tags

Tags were checked against Microsoft's support pages, lesson by lesson.

- **All versions** (Excel 2016 and later, Excel for the web, Microsoft 365): all of Level 1; IF, AND, OR, NOT, COUNTIF(S), SUMIF(S), AVERAGEIF(S), the text and date functions used, ROUND family, IFERROR, IFNA, Tables, data validation, conditional formatting, VLOOKUP, HLOOKUP, INDEX, MATCH, SUMPRODUCT, named ranges, PivotTables, combo charts, sparklines.
- **Excel 2019+**: IFS, CONCAT and TEXTJOIN (lessons 2.1 and 2.3). This tag is an addition to the original four, because those functions arrived in Excel 2019 rather than 2021.
- **Excel 2021+**: XLOOKUP and XMATCH (lesson 3.3); FILTER, SORT, SORTBY, UNIQUE, SEQUENCE and spilling (4.1); LET (4.3).
- **Excel 2024+** (and Microsoft 365): TAKE, DROP, CHOOSECOLS, VSTACK, HSTACK, TEXTSPLIT (4.2); LAMBDA, MAP, REDUCE, BYROW (5.1).
- **Microsoft 365 only**: GROUPBY and PIVOTBY (5.2); REGEXTEST, REGEXEXTRACT, REGEXREPLACE (5.5); the Level 5 capstone. Each of these lessons says what to use in older versions.
- **All versions**, Level 4–5: PMT, IPMT, PPMT, FV, PV, NPV, IRR, XNPV, XIRR, FORECAST.LINEAR, TREND, NORM.S.INV, SQRT, OFFSET, INDIRECT, ISFORMULA, Goal Seek, Data Tables, Scenario Manager, Solver, Power Query, macros.

FORECAST.ETS is taught but not calculated in the practice grid (it shows a note); it works in desktop Excel.

Lab labels:

| Lab | Label | Why |
| --- | --- | --- |
| 2.7 Drop-downs and highlight rules | Works in Excel for the web | Data validation and conditional formatting are both documented for the web |
| 3.4 PivotTables | Desktop Excel only | Grouping dates in a PivotTable isn't available in Excel for the web |
| 3.5 Combo chart and sparklines | Desktop Excel only | Sparklines can't be added in Excel for the web |
| 3.6 Flash Fill and Remove Duplicates | Works in Excel for the web | Both are documented for the web; Text to Columns is taught as formulas instead |
| 4.5 Goal Seek, a Data Table and scenarios | Desktop Excel only | What-If Analysis isn't available in Excel for the web |
| 4.6 Solver | Desktop Excel only | Solver is a desktop add-in |
| 5.3 Power Query: unpivot and merge | Desktop Excel only | Power Query runs on Windows and Mac; Excel for the web has a smaller version, so the steps are written for desktop |
| 5.4 Data Model and a measure | Desktop Excel only (Windows) | Power Pivot isn't available in Excel for Mac or Excel for the web |
| 5.8 Record a macro | Desktop Excel only | VBA macros don't run in Excel for the web; the lesson explains Office Scripts as the web alternative (work or school licences) |

Desktop-only labs include an animated walkthrough and two questions, so students without desktop Excel can still finish the lesson.

## Testing

Open `tests.html` on the deployed site, or from a local server. It must show every engine test and every content check passing. Expected results follow Microsoft's documented behaviour; spot-checking a few in Excel for the web is a good habit.

To run locally, serve the folder rather than opening the files directly (ES modules need http): `python3 -m http.server` in this folder, then open `http://localhost:8000`.

## Accessibility and motion

- The grid uses ARIA grid roles, an active-cell descendant and announcements. Every action works from the keyboard, and focus is always visible.
- Motion follows a shared spring system: perceived duration plus bounce, sampled into CSS `linear()` curves, so it can be interrupted. Reduced motion (the system setting, or Settings → Motion) turns transitions instant and nothing plays automatically. Watch demos become a step-through.
- Both themes target WCAG AA contrast.

## Practice tab

- **Flashcards:** every finished lesson adds three cards (its key formula, its shortcut and its classic mistake). Cards move up a box each time you know them (due again after 1, 3, 7, 16 and 35 days) and go back to the start when you press Again. Up to 20 cards a session.
- **Interview practice:** timed sets of five tasks (lookups, SUMIFS, IF logic, a PivotTable-style summary, text cleaning, then a harder set). No hints. Score and time are saved; the best result is kept.
- **Shortcut trainer:** shows Windows or Mac keys automatically (Settings → Keyboard shortcuts can override). Shortcuts the browser keeps for itself, such as Ctrl+T, Ctrl+W, Ctrl+N and Cmd+T, are picked on an on-screen keyboard; on phones and tablets every shortcut is picked that way.

## Privacy

Nothing leaves the browser. There are no analytics and no cookies. Files uploaded to a lab are read in the browser and never sent anywhere. Export progress saves a file to your device and nowhere else. Clearing site data, or Settings → Reset, removes all progress.
