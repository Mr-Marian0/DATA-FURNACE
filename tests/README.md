# Furnace tests

These tests throw a pile of tricky spreadsheets into the furnace and check that each one melts into the right table. They run the site's real reading code (`js/library.js`, `autocorrect.js`, `parser.js`, `analyzer.js`, `graphs.js`) in Node, with no browser.

## Run them

You only need [Node.js](https://nodejs.org) (version 16 or newer). From the project folder:

```
node tests/run.js
```

You should see something like:

```
round1: 64/64   round2: 42/42   random: 400/400   ✓ all melted right
```

If anything fails, the file is listed with the reason, and the command exits with code 1.

| Command | What it does |
| --- | --- |
| `node tests/run.js` | All three rounds |
| `node tests/run.js round1` | Only round 1 (also `round2` or `random`) |
| `node tests/run.js random --count 2000 --seed 7` | More random workbooks, with a different seed |
| `node tests/run.js round2 --verbose` | Also print each file's columns, typo fixes and notes |

Nothing is written to disk.

## What is tested

**Round 1** (`files/round1`, 64 files) covers:

- **Layouts:** titles and logo text above the table, totals, "Prepared by" signatures, merged group headers, categories merged down a column, data far from A1, two tables in one sheet, hidden and empty sheets, sideways tables, form-style sheets.
- **Values:** many date styles, numbers stored as text (`₱1,250.00`, `(2,500)`, `45%`, `1.234,50`), errors, typos, zip codes, `N/A`, times and durations, formulas with no saved results.
- **File types:** every supported file type (.xlsx .xls .xlsb .xlsm .ods .fods .csv .tsv), a web page saved as .xls, odd text encodings, and broken files (empty, cut short, random bytes, password-protected).

**Round 2** (`files/round2`, 42 files) covers different patterns:

- **Real-world exports:** Excel's *Data › Subtotal* output, PivotTable copies, page-by-page printouts.
- **Headers:** header rows made of dates or years, three-level merged headers, a units row under the header.
- **Values:** merged number cells, Average/Highest/Lowest rows, numbers with units (`2 kg`, `1.5M`), accounting signs (`1,200.00-`), Filipino month names, pipe-, tab- and semicolon-separated text, UTF-16 text.

**Random** builds new workbooks every run and checks the answer exactly: the column names, the row count and the totals. Each workbook has a random mix of titles, offsets, merged titles, totals, signatures, page numbers and blank rows. It also uses tricky values such as a product called "Total Gym" or a rating of "Average".

Each round's `expect.json` holds the right answer for every file: how many tables, which column names, how many rows, what each column should be read as, and what the totals should add up to. The `note` field explains anything unusual about a file.

## Add a test

1. Add a case to `generate/round1.py` or `generate/round2.py`. Each case builds a workbook and states its answer, for example `save(wb, 'name.xlsx', tables=1, rows=5, sums={'Amount': 1500})`. The answer keys are listed at the top of `check()` in `run.js`.
2. Make the files again (below) and run the tests.

To test one of your own spreadsheets, copy it into `files/round2/` and add an entry for it to `files/round2/expect.json`.

## Make the test files again

The files are already in the repo, so you only need this after changing a generator. It takes Python 3 and two libraries:

```
pip install openpyxl msoffcrypto-tool
python tests/generate/round1.py
python tests/generate/password.py
python tests/generate/round2.py
node tests/generate/derive.js
```

`derive.js` saves some workbooks again as .xls / .xlsb / .ods / .csv / .tsv, and writes the hand-made text and broken files. The 60,000-row workbook is not stored in the repo, because `run.js` builds it in memory each time.
