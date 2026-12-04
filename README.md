# 🔥 DataFurnace

**Version 1.2** · Developed by **Bimbo**

**Drop in a messy spreadsheet, Word document or PDF. Get back a clean table you can turn into graphs.**

DataFurnace is a local, browser-only web app. It takes an Excel, Word or PDF file, finds the real data table in it, fixes spelling mistakes, and shows the table so you can explore it at your own pace: click any column to see it as a graph, or drag a few column names into the **graph box** to combine them. Your file never leaves your computer: there is no server, no upload and no tracking.

The furnace theme is in the look (a warm, light page that is easy to read in daylight, molten orange accents, the fire and the melting animation); the words on screen stay plain:

1. **Drop in your file** (the ore goes into the furnace)
2. **It gets cleaned** (titles, notes, totals and typos melt away)
3. **Shape your graphs** (cast the result)

---

## Quick start

No install and no build step.

1. Download or clone this repository.
2. Open `index.html` in a modern browser (Chrome, Edge, Firefox, Safari).
3. Drop an Excel file onto the furnace, or click **Try a sample file**. (Opening `index.html?sample` loads the sample straight away.)

You can also serve the folder if you prefer:

```bash
# any static server works, for example:
npx serve .
# or
python -m http.server 8080
```

> The libraries are bundled in `js/vendor/`, so it runs offline. Only the Google Fonts are loaded from the internet, and the page falls back to system fonts without them.

---

## What it does

### 1. Finding the real table
- Reads `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`, `.csv`, `.tsv` and delimited `.txt`.
- Reads the tables in **Word** (`.docx`) and **PDF** files too. They are turned into a grid of cells first, then go through exactly the same clean-up as a spreadsheet (see below).
- Scans **every sheet**. A sheet can hold **several tables**, which are detected separately (each needs two or more blank rows between it and the next). Switch between them with the tabs above the table.
- Finds the **row of column names** by scoring candidate rows on fill, text ratio, uniqueness, known column vocabulary, and the type contrast with the rows below.
- Leaves out extra rows: report titles, logo text, instructions, repeated header rows, `TOTAL`/`Grand Total` rows (totals are worked out again from the data), notes and signature blocks ("Prepared by: … Noted by: …").
- Handles **merged cells**, **two-row group headers** (`Population` over `Male | Female` becomes `Population – Male`, `Population – Female`) and **section rows** (`DISTRICT 1` on a row of its own becomes a `Section` column).

### 2. Fixing typos
- **Column names**: `Benificiary` → `Beneficiary`, `Ammount Recieved` → `Amount Received`.
- **Values**: `female `, `FEMALE`, `F` → `Female`; rare misspellings merge into a much more common close neighbour (`Brigthwater` → `Brightwater`); known words are corrected (`Livelihod` → `Livelihood`, `agre` → `Agree`).
- Names, IDs and free text are never touched, and values whose numbers differ (`Zone 1` vs `Zone 2`) are never merged.
- A one-line note above the table says what was cleaned. **See what changed** lists every fix with a switch to undo it, plus every row that was left out.

### 3. Exploring the table
- The table appears first, rising in from the bottom, so you see your file's own structure before any graph.
- **First visit:** a short walkthrough plays once. The page pauses, glides down to the table, and a pointer shows a column lighting up and opening its graph, then drags that column's name into the graph box so the graph box draws it. **Skip** or **Esc** ends it at any time, and **Show me how** above the table replays it.
- **Hover** a column and the whole column glows softly.
- Each column name shows what kind of data it holds (Money, Number, Category, Place, Date, Name, ID…). A small orange dot marks columns that make good graphs.
- Wide tables get two always-visible sideways scrollbars, one **above** and one **below** the table (the bottom one stays at the bottom of the screen). Drag them or click their track; there are also arrow buttons and edge shadows. The column names and row numbers stay in place while you scroll.
- Search, sort and page through the rows. Fixed cells are shown in green (hover to see the original).

### 4. Click a column: its own graph
Clicking a column (its name or any cell) opens a side panel with:
- three plain numbers (for example Total, Average, Lowest – highest; or Different values, Most common, Empty cells)
- a graph that fits the column: counts per value for categories, a trend for dates, totals per group or how the values are spread for numbers
- simple controls: what to count or total, Top 10/15/25/all, and the chart shape (bars, horizontal bars, line, doughnut, pie)
- **Add to graph box**, **Sort table**, **Bigger** view and **Picture** (PNG download)

Close the panel with its **Close** button, **Esc**, clicking outside it, or clicking the same column again.

Clicking a bar or slice filters the table to just those rows.

### 5. The graph box: combine columns
Drag column names from the table into the graph box (or pick them from its menu, which also works with a keyboard or on a phone). Up to 3 columns:
- a category + a number → total (or average, highest, lowest) per group
- two categories → counts per group, split by colour
- category + category + number → totals per group, split by colour
- a date + a number → a trend over time
- two numbers → a scatter plot
- several numbers + a category → side-by-side bars

Each chip shows the column's job ("by", "split", "add up"). The box suggests good starting combinations when it's empty.

### 6. Downloads
- The cleaned table as `.xlsx` (with a *What changed* sheet) or `.csv`.
- Any graph as a PNG picture.

### Crash handling
- Files are checked before smelting: type, size limit (60 MB), empty files, password-protected and corrupt workbooks.
- Each results panel and each chart renders inside its own error boundary, so one failure shows a small notice and the rest of the page keeps working.
- Global error handlers turn unexpected errors into friendly notices instead of a frozen page.

---

### Word and PDF files
- **Word (`.docx`)**: tables made with *Insert › Table* come across exactly, including merged cells. Lines laid out with tabs (`Name⇥Age⇥City`) are read as table rows too. A short heading right above a table becomes that table's name. Signature lines under a table ("Prepared by: …") are left out like in a spreadsheet. Old `.doc` files are not supported: save them as `.docx` first.
- **PDF**: a PDF doesn't store tables, only where each word sits on the page, so DataFurnace rebuilds them: words on the same line make a row, and words that line up down the page make a column. It also:
  - joins text that wrapped onto two or more lines inside one cell
  - leaves out page headers and footers that repeat on every page ("Page 2 of 5", report titles)
  - joins a table that runs over several pages into one table, dropping the header row repeated on each page
- PDFs work best when they were made from Word or Excel (*Save as PDF* / *Print to PDF*). **Scanned PDFs** (pictures of pages) have no text in them and can't be read yet; you get a message saying so. Password-protected files are refused with a clear message.
- Row numbers point back to the original: `3` is row 3 of the Word table, `2·14` is page 2, line 14 of the PDF (hover for the full description).
- PDF reading uses [pdf.js](https://mozilla.github.io/pdf.js/), loaded only when a PDF is dropped in, so the page stays light for everything else.

## Project structure

```
DATA_FURNACE/
├── index.html            Page layout and inline SVG icon set
├── css/styles.css        Light forge theme: colours, furnace, animations, responsive layout
├── assets/favicon.svg
└── js/
    ├── library.js        Dataset types, column-role rules, vocabularies
    ├── autocorrect.js    Typo fixing: edit distance, header fixes, value clustering
    ├── parser.js         Workbook → tables (header detection, extra-row removal)
    ├── documents.js      Word (.docx) and PDF files → a grid of cells for parser.js
    ├── analyzer.js       Column types and roles, stats, grouping
    ├── charts.js         Themed Chart.js rendering
    ├── graphs.js         Picks the graph for a clicked column or a graph-box combination
    ├── sample.js         Builds the messy sample workbook in memory
    ├── effects.js        Embers, reveal-on-scroll, count-ups, toasts
    ├── app.js            UI: loading screen, table, column panel, drag and drop, graph box
    └── vendor/           SheetJS (xlsx), Chart.js and pdf.js, bundled for offline use
```

All scripts are plain browser JavaScript with no build step. That is why the page works when opened straight from disk (`file://`).

### Adding dataset types
The "Looks like: …" label comes from a small library of known dataset shapes. Add an entry to `ORE_TYPES` in `js/library.js`:

```js
{
  id: 'library-loans', name: 'Library Loans', icon: 'book',
  blurb: 'Books borrowed and returned.',
  keywords: { borrower: 4, 'due date': 3, isbn: 4, returned: 2, title: 1 }
}
```

Keywords are matched against the column headers, and weights add up to the match score. To teach the typo fixer new words, add them to `HEADER_VOCAB` (for column names) or `VALUE_VOCAB` (for cell values).

### Testing
More than 100 tricky spreadsheets (merged headers, totals and subtotals, formulas without saved results, European numbers, broken files and more), plus hundreds of randomly built ones, are checked against their right answers. You need sc, a click outside, or clicking the same column again
- A one-time walkthrough on first use (skippable, replay with **Show me how**)

### 1.1
- Table-first results: hover glows a column, clicking opens its graph panel
- The **graph box**: drag up to 3 column names in to combine them
- Plain wording throughout; the furnace theme lives in the look

### 1.0
- First version: reads Excel/CSV/ODS, finds the real table, fixes typos and draws graphs automatically

## Roadmap
- [x] Excel / CSV / ODS files
- [x] Word (`.docx`) tables
- [x] PDF tables (made from Word or Excel)
- [ ] Scanned PDFs (would need text recognition, OCR)
- [ ] Plain-text reports
- [ ] Combine tables across sheets
- [ ] Save and share graphs as an image report

## Credits
- [SheetJS Community Edition](https://sheetjs.com/) (Apache 2.0): spreadsheet parsing
- [Chart.js](https://www.chartjs.org/) (MIT): charts
- [pdf.js](https://mozilla.github.io/pdf.js/) by Mozilla (Apache 2.0): reading PDF text
- Fonts: Big Shoulders Display and IBM Plex, via Google Fonts (OFL)

## License
MIT © 2026 Bimbo. See [LICENSE](LICENSE).
