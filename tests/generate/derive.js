/* Step 2 of making the test files (after round1.py / round2.py / password.py):
   saves some workbooks again as .xls / .xlsb / .ods / .csv ..., writes the
   hand-made text and broken files, and adds their answers to expect.json.

   node tests/generate/derive.js */
'use strict';
const fs = require('fs');
const path = require('path');

const SITE = process.env.DF_SITE || path.resolve(__dirname, '..', '..');
const XLSX = require(path.join(SITE, 'js/vendor/xlsx.full.min.js'));
const FILES = path.resolve(__dirname, '..', 'files');

const BOOK_TYPE = { xls: 'biff8', xlsb: 'xlsb', ods: 'ods', csv: 'csv', xlsm: 'xlsm', fods: 'fods' };
const CONVERT = {
  round1: [
    ['01_plain.xlsx', ['xls', 'xlsb', 'ods', 'csv', 'xlsm', 'fods', 'tsv']],
    ['02_titles_totals_signatures.xlsx', ['xls', 'ods', 'csv']],
    ['03_merged_group_header.xlsx', ['xls', 'xlsb', 'ods']],
    ['09_dates_many_formats.xlsx', ['xls', 'csv']]
  ],
  round2: [
    ['01_excel_subtotal_feature.xlsx', ['xls', 'ods', 'csv']],
    ['04_years_under_group_header.xlsx', ['xls', 'ods']],
    ['10_merged_number_cells.xlsx', ['xls', 'ods']],
    ['16_three_level_header.xlsx', ['xlsb', 'ods']]
  ]
};

for (const [round, list] of Object.entries(CONVERT)) {
  const dir = path.join(FILES, round);
  const expFile = path.join(dir, 'expect.json');
  const exp = JSON.parse(fs.readFileSync(expFile, 'utf8'));
  for (const [src, exts] of list) {
    const wb = XLSX.read(fs.readFileSync(path.join(dir, src)), { cellDates: true, cellNF: true });
    for (const ext of exts) {
      const name = src.replace('.xlsx', `__as.${ext}`);
      const buf = ext === 'tsv'
        ? Buffer.from(XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]], { FS: '\t' }))
        : XLSX.write(wb, { bookType: BOOK_TYPE[ext], type: 'buffer' });
      fs.writeFileSync(path.join(dir, name), buf);
      exp[name] = { ...exp[src], derived_from: src };
    }
  }

  if (round === 'round1') {
    const put = (name, content, e) => { fs.writeFileSync(path.join(dir, name), content); exp[name] = e; };
    put('60_semicolon_eu.csv', ['Name;Age;City;Amount', 'Ana;34;Cebu;1.234,50', 'Ben;41;Manila;2.000,00', 'Carla;29;Davao;750,25'].join('\r\n'),
      { tables: 1, rows: 3, headers: ['Name', 'Age', 'City', 'Amount'], types: { Amount: 'number', Age: 'number' }, sums: { Amount: 3984.75 } });
    put('61_utf8_bom.csv', '﻿Pangalan,Lungsod,Halaga\r\nJosé,Parañaque,100\r\nNiño,Biñan,200\r\n',
      { tables: 1, rows: 2, headers: ['Pangalan', 'Lungsod', 'Halaga'], col_values: { Lungsod: ['Parañaque', 'Biñan'] } });
    put('62_latin1.csv', Buffer.from('Name,City,Amount\nJos\xe9,Para\xf1aque,100\nNi\xf1o,Bi\xf1an,200\n', 'latin1'),
      { tables: 1, rows: 2, col_values: { City: ['Parañaque', 'Biñan'] } });
    put('63_quoted_multiline.csv', 'Name,Note,Amount\n"Cruz, Ana","line one\nline two",100\n"Reyes, Ben","said ""hi""",200\n',
      { tables: 1, rows: 2, col_values: { Name: ['Cruz, Ana', 'Reyes, Ben'] } });
    put('64_empty_file.xlsx', Buffer.alloc(0), { expect_error: true });
    const good = fs.readFileSync(path.join(dir, '01_plain.xlsx'));
    put('65_truncated.xlsx', good.subarray(0, Math.floor(good.length / 2)), { expect_error: true });
    put('66_random_bytes.xlsx', Buffer.from(Array.from({ length: 4096 }, (_, i) => (i * 7919) % 256)), { expect_error: true });
    put('67_html_table_saved_as.xls', '<html><body><table><tr><th>Name</th><th>Amount</th></tr><tr><td>Ana</td><td>10</td></tr><tr><td>Ben</td><td>20</td></tr></table></body></html>',
      { tables: 1, rows: 2, headers: ['Name', 'Amount'], note: 'Web page table saved with an .xls name (common from portals)' });
  }
  fs.writeFileSync(expFile, JSON.stringify(exp, null, 1));
  console.log(`${round}: ${Object.keys(exp).length} files in expect.json`);
}
