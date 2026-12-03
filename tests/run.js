/* DataFurnace — furnace tests
   Runs the site's real reading code (library, autocorrect, parser, analyzer, graphs)
   over test workbooks and checks each result against the answer in expect.json.

   node tests/run.js              all rounds
   node tests/run.js round1       one round (round1 | round2 | random)
   node tests/run.js random --count 1000 --seed 7
   node tests/run.js round2 --verbose     also print columns, notes and fixes

   Nothing is written to disk. Exit code 1 if anything fails. */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const SITE = process.env.DF_SITE || path.resolve(__dirname, '..');
const FILES = path.join(__dirname, 'files');
const args = process.argv.slice(2);
const flag = (name, dflt) => { const i = args.indexOf('--' + name); return i >= 0 ? args[i + 1] : dflt; };
const VERBOSE = args.includes('--verbose');
const which = [];
for (let i = 0; i < args.length; i++) {
  if (args[i] === '--count' || args[i] === '--seed') { i++; continue; }
  if (!args[i].startsWith('--')) which.push(args[i]);
}
const rounds = which.length ? which : ['round1', 'round2', 'random'];

/* ---- load the site's scripts the way index.html does ---- */
const XLSX = require(path.join(SITE, 'js/vendor/xlsx.full.min.js'));
globalThis.XLSX = XLSX;
for (const f of ['library', 'autocorrect', 'parser', 'analyzer', 'graphs']) {
  vm.runInThisContext(fs.readFileSync(path.join(SITE, 'js', f + '.js'), 'utf8'), { filename: `js/${f}.js` });
}
const DF = globalThis.DF;

/* ---- workbooks too big to keep in the repo are built in memory ---- */
const BUILDERS = {
  big60k() {
    const regions = ['Manila', 'Cebu City', 'Davao City', 'Iloilo', 'Baguio'];
    const aoa = [['Row', 'Region', 'Date', 'Sex', 'Age', ...Array.from({ length: 7 }, (_, k) => `Metric ${k}`)]];
    for (let i = 0; i < 60000; i++) {
      aoa.push([i, regions[i % 5], new Date(2025, 0, 1 + (i % 365)), i % 2 ? 'Male' : 'Female', 18 + (i % 60), ...Array.from({ length: 7 }, (_, k) => ((i % 97) * k))]);
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa, { cellDates: true }), 'Big');
    return new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' }));
  }
};

/* ---- one workbook against its expected answer ----
   Answer keys (all optional) in expect.json:
     tables        number of tables found          rows          data rows in the main (biggest) table
     table_sheets  sheets the tables come from     rows_each     data rows of every table, in order
     headers       exact column names              header_count  number of columns
     hasHeader     true / false                    headerRow     row number of the header in the file
     main_rows     same as rows (main table only)  types         { column: 'number' | 'date' | 'text' }
     roles         { column: 'percent', ... }      roles_not     { column: 'measure' }  (must not be added up)
     sums          { column: expected total }      col_values    { column: [every value, in order] }
     notes_like    words that must appear in the table's notes
     expect_error  true when the file should be refused     error_like  text the error must contain
     build         make the workbook in memory (see BUILDERS)  max_ms  time limit (default 15000)
     note          a human explanation, not checked */
function check(file, buf, e) {
  const problems = [];
  const out = { file, problems, note: e.note || '' };
  const t0 = Date.now();
  let book;
  try {
    book = DF.Parser.parseWorkbook(buf, file, XLSX);
  } catch (err) {
    out.error = String(err.message || err);
    if (!e.expect_error) problems.push('Could not open: ' + out.error);
    else if (e.error_like && !new RegExp(e.error_like, 'i').test(out.error)) problems.push('Unhelpful error: ' + out.error);
    out.ms = Date.now() - t0;
    return out;
  }
  out.tables = book.tables;
  book.sheets.filter((s) => s.error).forEach((s) => problems.push(`Sheet "${s.name}" crashed: ${s.error}`));
  if (e.expect_error && book.tables.length) problems.push(`Expected "no table found" but got ${book.tables.length} table(s)`);
  if (e.tables !== undefined && !e.expect_error && book.tables.length !== e.tables) problems.push(`Expected ${e.tables} table(s), got ${book.tables.length}`);
  if (e.table_sheets) { const got = book.tables.map((t) => t.sheet); if (JSON.stringify(got) !== JSON.stringify(e.table_sheets)) problems.push(`Tables on sheets ${JSON.stringify(got)}, expected ${JSON.stringify(e.table_sheets)}`); }
  if (e.rows_each) { const got = book.tables.map((t) => t.rows.length); if (JSON.stringify(got) !== JSON.stringify(e.rows_each)) problems.push(`Row counts ${JSON.stringify(got)}, expected ${JSON.stringify(e.rows_each)}`); }

  // The site shows the biggest table first; most checks are about that one.
  let best = null;
  for (const t of book.tables) if (!best || t.rows.length * t.headers.length > best.rows.length * best.headers.length) best = t;
  if (best) {
    if (e.rows !== undefined && best.rows.length !== e.rows) problems.push(`Expected ${e.rows} data rows, got ${best.rows.length}`);
    if (e.main_rows !== undefined && best.rows.length !== e.main_rows) problems.push(`Main table has ${best.rows.length} rows, expected ${e.main_rows}`);
    if (e.headers && JSON.stringify(best.headers) !== JSON.stringify(e.headers)) problems.push(`Column names ${JSON.stringify(best.headers)}, expected ${JSON.stringify(e.headers)}`);
    if (e.header_count !== undefined && best.headers.length !== e.header_count) problems.push(`Expected ${e.header_count} columns, got ${best.headers.length}: ${JSON.stringify(best.headers)}`);
    if (e.hasHeader !== undefined && best.hasHeader !== e.hasHeader) problems.push(`Header row ${best.hasHeader ? 'found' : 'not found'}, expected ${e.hasHeader ? 'found' : 'none'}`);
    if (e.headerRow !== undefined && best.headerRow !== e.headerRow) problems.push(`Header found on row ${best.headerRow}, expected ${e.headerRow}`);
    for (const w of e.notes_like || []) if (!(best.notes || []).some((n) => (n.text + ' ' + n.reason).toLowerCase().includes(w))) problems.push(`Missing note about "${w}"`);

    for (const t of book.tables) {
      let a;
      try { a = DF.Analyzer.analyze(t, { rejected: new Set() }); }
      catch (err) { problems.push(`Analyzer crashed on ${t.name}: ${err.stack.split('\n').slice(0, 2).join(' | ')}`); continue; }
      if (t === best) {
        out.columns = a.columns.map((c) => `${c.header} [${c.type}/${c.role}]`);
        out.corrections = a.corrections.map((c) => `${c.column}: "${c.from}" → "${c.to}"`);
        const col = (h) => a.columns.find((c) => c.header === h || c.originalHeader === h);
        for (const [h, ty] of Object.entries(e.types || {})) { const c = col(h); if (!c) problems.push(`Column "${h}" missing`); else if (c.type !== ty) problems.push(`"${h}" read as ${c.type}, expected ${ty}`); }
        for (const [h, ro] of Object.entries(e.roles || {})) { const c = col(h); if (c && c.role !== ro) problems.push(`"${h}" is a ${c.role} column, expected ${ro}`); }
        for (const [h, kind] of Object.entries(e.roles_not || {})) { const c = col(h); if (c && c.kind === kind) problems.push(`"${h}" treated as a ${kind} (it would be added up)`); }
        for (const [h, s] of Object.entries(e.sums || {})) { const c = col(h); const got = c && c.stats && c.stats.sum; if (got === undefined || Math.abs(got - s) > 0.01) problems.push(`Total of "${h}" = ${got}, expected ${s}`); }
        for (const [h, vals] of Object.entries(e.col_values || {})) { const c = col(h); const got = c && c.values.map((v) => (v instanceof Date ? v.toISOString() : v)); if (JSON.stringify(got) !== JSON.stringify(vals)) problems.push(`"${h}" values ${JSON.stringify(got)}, expected ${JSON.stringify(vals)}`); }
      }
      try {
        DF.Graphs.suggestions(a);
        for (let ci = 0; ci < a.columns.length; ci++) {
          const g = DF.Graphs.forColumn(a, ci);
          if (g.spec && /NaN|Infinity/.test(JSON.stringify(g.spec))) problems.push(`Graph for "${a.columns[ci].header}" contains NaN/Infinity`);
        }
        if (a.columns.length > 1) DF.Graphs.forCombo(a, [0, 1]);
      } catch (err) { problems.push(`Graph maker crashed on ${t.name}: ${err.stack.split('\n').slice(0, 2).join(' | ')}`); }
    }
  }
  out.ms = Date.now() - t0;
  const limit = e.max_ms || 15000;
  if (out.ms > limit) problems.push(`Slow: ${out.ms} ms (limit ${limit})`);
  return out;
}

function report(r) {
  console.log(`${r.problems.length ? 'FAIL' : 'ok  '} ${r.file} (${r.ms} ms)${r.error ? '  → ' + r.error : ''}`);
  for (const p of r.problems) console.log('       - ' + p);
  if (VERBOSE && r.tables) {
    for (const t of r.tables) console.log(`       table "${t.name}": ${t.rows.length} rows · ${t.headers.join(' | ').slice(0, 120)}`);
    if (r.columns) console.log('       columns: ' + r.columns.join(', ').slice(0, 300));
    if (r.corrections && r.corrections.length) console.log('       fixes: ' + r.corrections.join('; '));
    const notes = (r.tables || []).flatMap((t) => t.notes || []);
    if (notes.length) console.log('       notes: ' + notes.map((n) => n.text).join('; '));
  }
}

function runRound(name) {
  const dir = path.join(FILES, name);
  const exp = JSON.parse(fs.readFileSync(path.join(dir, 'expect.json'), 'utf8'));
  let pass = 0, total = 0;
  for (const file of Object.keys(exp).sort()) {
    const e = exp[file];
    const buf = e.build ? BUILDERS[e.build]() : new Uint8Array(fs.readFileSync(path.join(dir, file)));
    const r = check(file, buf, e);
    report(r);
    total++;
    if (!r.problems.length) pass++;
  }
  return { pass, total };
}

/* ---- round 3: random layouts with known answers ---- */
function runRandom(count, seed) {
  let s = seed;
  const rnd = () => ((s = (s * 1103515245 + 12345) % 2147483648) / 2147483648);
  const pick = (a) => a[Math.floor(rnd() * a.length)];
  const COLS = [
    { h: 'Name', gen: (i) => `${pick(['Ana', 'Ben', 'Carla', 'Dan', 'Ella', 'Fe'])} ${pick(['Cruz', 'Reyes', 'Santos', 'Lim'])} ${i}` },
    { h: 'Barangay', gen: () => pick(['Lahug', 'Mabolo', 'Guadalupe', 'Talamban', 'Banilad']) },
    { h: 'Sex', gen: () => pick(['Male', 'Female']) },
    { h: 'Age', gen: () => 18 + Math.floor(rnd() * 60), num: true },
    { h: 'Amount', gen: () => Math.round(rnd() * 100000) / 100, num: true },
    { h: 'Quantity', gen: () => Math.floor(rnd() * 50), num: true },
    { h: 'Status', gen: () => pick(['Approved', 'Pending', 'Released']) },
    { h: 'Rating', gen: () => pick(['Poor', 'Average', 'Good', 'Excellent']) },                     // "Average" as a real value
    { h: 'Product', gen: () => pick(['Total Gym', 'Rice', 'Sardines', 'Count Chocula', 'Soap']) },   // words that look like totals
    { h: 'Date Released', gen: () => new Date(2026, Math.floor(rnd() * 12), 1 + Math.floor(rnd() * 27)) },
    { h: 'Remarks', gen: () => (rnd() < 0.4 ? pick(['ok', 'for follow-up', 'complete']) : null) }
  ];
  let pass = 0;
  const fails = [];
  for (let k = 0; k < count; k++) {
    const pool = COLS.slice();
    const cols = [pool.splice(0, 1)[0]];
    const ncol = 2 + Math.floor(rnd() * 5);
    while (cols.length < ncol) cols.push(pool.splice(Math.floor(rnd() * pool.length), 1)[0]);
    if (!cols.some((c) => c.num)) cols.push(COLS[4]);
    const nrow = 1 + Math.floor(rnd() * 40);
    const data = Array.from({ length: nrow }, (_, i) => cols.map((c) => c.gen(i)));
    const aoa = [], layout = [], merges = [];
    const r0 = rnd() < 0.3 ? Math.floor(rnd() * 6) : 0, c0 = rnd() < 0.3 ? Math.floor(rnd() * 4) : 0;
    if (rnd() < 0.5) { aoa.push(['QUARTERLY REPORT OF ' + pick(['BENEFICIARIES', 'SALES', 'STOCK'])]); layout.push('title'); if (rnd() < 0.5) merges.push({ s: { r: r0, c: c0 }, e: { r: r0, c: c0 + cols.length - 1 } }); }
    if (rnd() < 0.3) { aoa.push(['As of ' + pick(['June 30, 2026', 'December 2026'])]); layout.push('as-of'); }
    if (aoa.length) { aoa.push([]); if (rnd() < 0.5) aoa.push([]); }
    aoa.push(cols.map((c) => c.h));
    const blankAt = rnd() < 0.3 && nrow > 4 ? 1 + Math.floor(rnd() * (nrow - 2)) : -1;
    data.forEach((row, i) => { aoa.push(row); if (i === blankAt) { aoa.push([]); layout.push('blank-in-data'); } });
    if (rnd() < 0.4) { aoa.push(cols.map((c, i) => (i === 0 ? pick(['TOTAL', 'Grand Total', 'Total:']) : c.num ? data.reduce((sum, r) => sum + r[i], 0) : null))); layout.push('total'); }
    if (rnd() < 0.3) { aoa.push([]); aoa.push(['Prepared by:', null, 'Noted by:']); aoa.push(['J. Cruz', null, 'M. Santos']); layout.push('signature'); }
    if (rnd() < 0.15) { aoa.push(['Page 1 of 1']); layout.push('page'); }
    const ws = XLSX.utils.aoa_to_sheet(aoa, { origin: { r: r0, c: c0 }, cellDates: true });
    if (merges.length) ws['!merges'] = merges;
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
    const fmt = pick(['xlsx', 'xlsx', 'xlsx', 'xls', 'ods', 'csv']);
    const buf = new Uint8Array(XLSX.write(wb, { bookType: fmt === 'xls' ? 'biff8' : fmt, type: 'buffer' }));

    const problems = [];
    try {
      const book = DF.Parser.parseWorkbook(buf, 'random.' + fmt, XLSX);
      if (book.tables.length !== 1) problems.push(`${book.tables.length} tables`);
      const t = book.tables[0];
      if (t) {
        const want = cols.map((c) => c.h).filter((h, i) => data.some((r) => r[i] !== null && r[i] !== undefined));
        const got = t.headers.filter((h) => h !== 'Section');
        if (JSON.stringify(got) !== JSON.stringify(want)) problems.push(`column names ${JSON.stringify(t.headers)}`);
        if (t.rows.length !== nrow) problems.push(`rows ${t.rows.length} of ${nrow}`);
        const a = DF.Analyzer.analyze(t, { rejected: new Set() });
        cols.forEach((c, i) => {
          if (!c.num) return;
          const col = a.columns.find((x) => x.originalHeader === c.h);
          const sum = data.reduce((acc, r) => acc + r[i], 0);
          if (!col || !col.stats || Math.abs(col.stats.sum - sum) > 0.01) problems.push(`total of ${c.h} ${col && col.stats && col.stats.sum}, expected ${sum}`);
        });
        for (let ci = 0; ci < a.columns.length; ci++) DF.Graphs.forColumn(a, ci);
      }
    } catch (err) { problems.push('CRASH ' + err.message); }
    if (problems.length) fails.push({ k, fmt, layout: layout.join(', ') || 'plain', cols: cols.map((c) => c.h).join(' | '), nrow, problems });
    else pass++;
  }
  console.log(`${pass}/${count} random workbooks melted exactly right (seed ${seed})`);
  for (const f of fails.slice(0, 25)) console.log(`FAIL #${f.k} [${f.fmt}] ${f.layout} · ${f.nrow} rows · ${f.cols}\n       - ${f.problems.join('\n       - ')}`);
  return { pass, total: count };
}

const summary = [];
for (const r of rounds) {
  console.log(`\n=== ${r} ===`);
  const res = r === 'random' ? runRandom(+flag('count', 400), +flag('seed', 42)) : runRound(r);
  summary.push(`${r}: ${res.pass}/${res.total}`);
  if (res.pass !== res.total) process.exitCode = 1;
}
console.log(`\n${summary.join('   ')}${process.exitCode ? '   ← some files did not melt right' : '   ✓ all melted right'}`);
