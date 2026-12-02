/* ==========================================================================
   DataFurnace — Smelter (workbook parser)
   Reads any spreadsheet SheetJS understands and locates the real data tables
   inside each sheet. Titles, logos' alt text, instructions, signature lines,
   notes and pre-computed totals are skimmed off as "slag".
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});

  const MAX_ROWS = 250000;      // safety cap per sheet
  const MAX_COLS = 400;
  const MAX_MERGE_FILL = 20000; // cells; giant merges are not filled

  const isBlank = (v) => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
  const isNumberLike = (v) => typeof v === 'number' || (typeof v === 'string' && /^[\s(₱$€£¥-]*(php|usd)?\s*[\d,]+(\.\d+)?\s*%?\)?\s*$/i.test(v));
  const isDateLike = (v) => v instanceof Date;
  const isTextCell = (v) => typeof v === 'string' && !isNumberLike(v);

  function colLetter(i) {
    let s = '';
    i += 1;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }

  /* ---------- Sheet → grid --------------------------------------------- */
  function sheetToGrid(ws, XLSX) {
    let minR = Infinity, minC = Infinity, maxR = -1, maxC = -1;
    const cells = [];
    for (const key in ws) {
      if (key[0] === '!') continue;
      const cell = ws[key];
      if (!cell || cell.t === 'z' || cell.t === 'e') continue;
      let v = cell.v;
      if (v === undefined || v === null) continue;
      if (typeof v === 'string') { v = v.replace(/[ \s]+/g, ' ').trim(); if (!v) continue; }
      if (cell.t === 'n' && typeof v === 'number' && cell.z && XLSX.SSF && XLSX.SSF.is_date && XLSX.SSF.is_date(cell.z)) {
        const d = XLSX.SSF.parse_date_code(v);
        if (d && d.y > 1899 && d.y < 2200) v = new Date(d.y, d.m - 1, d.d, d.H || 0, d.M || 0, Math.floor(d.S || 0));
      }
      if (typeof v === 'boolean') v = v ? 'Yes' : 'No';
      let a;
      try { a = XLSX.utils.decode_cell(key); } catch (e) { continue; }
      if (a.r < 0 || a.c < 0) continue;
      const pct = cell.t === 'n' && typeof cell.z === 'string' && cell.z.includes('%');
      cells.push({ r: a.r, c: a.c, v, pct });
      if (a.r < minR) minR = a.r; if (a.r > maxR) maxR = a.r;
      if (a.c < minC) minC = a.c; if (a.c > maxC) maxC = a.c;
    }
    if (!cells.length) return { grid: [], pct: new Set(), rowOffset: 0, colOffset: 0, truncated: false };

    let truncated = false;
    if (maxR - minR + 1 > MAX_ROWS) { maxR = minR + MAX_ROWS - 1; truncated = true; }
    if (maxC - minC + 1 > MAX_COLS) { maxC = minC + MAX_COLS - 1; truncated = true; }
    const H = maxR - minR + 1, W = maxC - minC + 1;
    const grid = new Array(H);
    for (let r = 0; r < H; r++) grid[r] = new Array(W).fill(null);
    const pct = new Set();
    for (const cell of cells) {
      if (cell.r > maxR || cell.c > maxC) continue;
      grid[cell.r - minR][cell.c - minC] = cell.v;
      if (cell.pct) pct.add(cell.c - minC);
    }

    // Fill merged ranges with their top-left value (group headers, vertically
    // merged category cells, etc.)
    for (const m of ws['!merges'] || []) {
      const r0 = Math.max(m.s.r, minR), r1 = Math.min(m.e.r, maxR);
      const c0 = Math.max(m.s.c, minC), c1 = Math.min(m.e.c, maxC);
      if (r1 < r0 || c1 < c0) continue;
      if ((r1 - r0 + 1) * (c1 - c0 + 1) > MAX_MERGE_FILL) continue;
      if (m.s.r < minR || m.s.c < minC) continue;
      const v = grid[m.s.r - minR][m.s.c - minC];
      if (isBlank(v)) continue;
      for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
        if (isBlank(grid[r - minR][c - minC])) grid[r - minR][c - minC] = v;
      }
    }
    return { grid, pct, rowOffset: minR, colOffset: minC, truncated };
  }

  /* ---------- Helpers --------------------------------------------------- */
  function rowInfo(row) {
    let cnt = 0, text = 0, num = 0, first = -1, last = -1;
    const distinct = new Set();
    let lenSum = 0;
    for (let c = 0; c < row.length; c++) {
      const v = row[c];
      if (isBlank(v)) continue;
      cnt++;
      if (first < 0) first = c;
      last = c;
      distinct.add(typeof v === 'string' ? v.toLowerCase() : String(v));
      if (isTextCell(v)) { text++; lenSum += v.length; }
      else num++;
    }
    return { cnt, text, num, first, last, distinct: distinct.size, avgLen: text ? lenSum / text : 0 };
  }

  function percentile(arr, p) {
    if (!arr.length) return 0;
    const s = [...arr].sort((a, b) => a - b);
    return s[Math.min(s.length - 1, Math.floor(p * (s.length - 1)))];
  }

  function rowText(row, max = 140) {
    const parts = row.filter((v) => !isBlank(v)).map((v) => (v instanceof Date ? v.toISOString().slice(0, 10) : String(v)));
    const s = parts.filter((p, i) => p !== parts[i - 1]).join('  ·  '); // merged cells repeat their value
    return s.length > max ? s.slice(0, max - 1) + '…' : s;
  }

  /* ---------- Block segmentation ---------------------------------------- */
  function splitBlocks(grid) {
    const blocks = [];
    let cur = null, blankRun = 0;
    for (let r = 0; r < grid.length; r++) {
      const info = rowInfo(grid[r]);
      if (!info.cnt) {
        blankRun++;
        if (blankRun >= 2 && cur) { blocks.push(cur); cur = null; }
        continue;
      }
      blankRun = 0;
      if (!cur) cur = { rows: [] };
      cur.rows.push({ r, info });
    }
    if (cur) blocks.push(cur);
    return blocks;
  }

  /* ---------- Header detection ------------------------------------------ */
  function scoreHeader(block, idx, grid, width) {
    const { r, info } = block.rows[idx];
    if (info.cnt < Math.min(2, width)) return -Infinity;
    const row = grid[r];
    const fill = info.cnt / width;
    const strRatio = info.text / info.cnt;
    const uniq = info.distinct / info.cnt;
    let keyword = 0;
    if (DF.Library) {
      for (const v of row) if (typeof v === 'string' && DF.Library.looksLikeHeader(v)) keyword++;
      keyword /= info.cnt;
    }
    // Rows beneath: are they consistently filled, and do types differ from the header?
    let belowFill = 0, contrast = 0, n = 0, firstContrast = 0;
    for (let k = idx + 1; k < Math.min(block.rows.length, idx + 12); k++) {
      const b = block.rows[k];
      belowFill += Math.min(1, b.info.cnt / width);
      const brow = grid[b.r];
      let cols = 0, diff = 0;
      for (let c = 0; c < row.length; c++) {
        if (isBlank(row[c]) || isBlank(brow[c])) continue;
        cols++;
        if (isTextCell(row[c]) && !isTextCell(brow[c])) diff++;
      }
      if (cols) contrast += diff / cols;
      if (k === idx + 1 && cols) firstContrast = diff / cols; // data should start right under a header
      n++;
    }
    if (n) { belowFill /= n; contrast /= n; }
    else belowFill = 0;
    let score = fill * 3 + strRatio * 3 + uniq * 1.5 + belowFill * 2.5 + contrast * 2 + firstContrast * 2 + keyword * 2.5;
    if (info.avgLen > 45) score -= 3;                // sentences, not headers
    if (info.distinct === 1 && info.cnt > 1) score -= 3; // merged title spread across a row
    if (!n) score -= 4;                              // nothing beneath it
    score -= idx * 0.03;                              // prefer earlier rows on ties
    return score;
  }

  function detectTable(block, grid, sheetName, tableNo, ctx) {
    const counts = block.rows.map((x) => x.info.cnt);
    const width = Math.max(1, percentile(counts, 0.9));
    const slag = [];

    // Pure text blurbs (titles, instructions) — not a table.
    const multi = block.rows.filter((x) => x.info.cnt >= 2).length;
    if (multi === 0 && (block.rows.length < 3 || block.rows.some((x) => x.info.avgLen > 30))) {
      for (const x of block.rows) slag.push({ row: x.r + ctx.rowOffset + 1, text: rowText(grid[x.r]), reason: 'Title / instruction text' });
      return { table: null, slag };
    }

    // Find header row among the first rows of the block.
    let best = -1, bestScore = -Infinity;
    const scan = Math.min(block.rows.length, 30);
    for (let i = 0; i < scan; i++) {
      const s = scoreHeader(block, i, grid, width);
      if (s > bestScore) { bestScore = s; best = i; }
    }

    let headerIdx = best;
    let hasHeader = true;
    if (best < 0) { hasHeader = false; headerIdx = -1; }
    else {
      const hi = block.rows[best].info;
      if (hi.text / hi.cnt < 0.5) hasHeader = false; // mostly numbers → no header row
    }

    // Column span = union of columns used by header + data rows.
    const startData = hasHeader ? headerIdx + 1 : Math.max(0, best);
    const dataRows = block.rows.slice(startData);
    const usedCols = new Set();
    const headerRow = hasHeader ? grid[block.rows[headerIdx].r] : null;
    if (headerRow) headerRow.forEach((v, c) => { if (!isBlank(v)) usedCols.add(c); });
    for (const x of dataRows) grid[x.r].forEach((v, c) => { if (!isBlank(v)) usedCols.add(c); });
    let cols = [...usedCols].sort((a, b) => a - b);

    // Rows before the header are slag (titles, logos, instructions, dates of report).
    for (let i = 0; i < (hasHeader ? headerIdx : startData); i++) {
      const x = block.rows[i];
      // part of a multi-row header? handled below
      slag.push({ row: x.r + ctx.rowOffset + 1, text: rowText(grid[x.r]), reason: 'Heading above the table', _idx: i });
    }

    // Signature blocks ("Prepared by:  Noted by:") are not tables.
    if (hasHeader && headerRow.some((v) => typeof v === 'string' && DF.Library.NOTE_ROW_RE.test(v.trim()))) {
      for (const x of block.rows) slag.push({ row: x.r + ctx.rowOffset + 1, text: rowText(grid[x.r]), reason: 'Signature / notes block' });
      return { table: null, slag: slag.filter((s) => s.reason === 'Signature / notes block').map(clean) };
    }

    // Headers (with optional 2-row group header merge).
    let headers;
    if (hasHeader) {
      headers = cols.map((c) => (isBlank(headerRow[c]) ? '' : String(headerRow[c] instanceof Date ? headerRow[c].toISOString().slice(0, 10) : headerRow[c]).trim()));
      if (headerIdx > 0) {
        const above = block.rows[headerIdx - 1];
        const arow = grid[above.r];
        const ai = above.info;
        const covers = cols.filter((c) => !isBlank(arow[c])).length;
        if (ai.cnt >= 2 && ai.text === ai.cnt && ai.distinct >= 2 && ai.distinct < ai.cnt && covers >= cols.length * 0.4) {
          headers = headers.map((h, i) => {
            const top = isBlank(arow[cols[i]]) ? '' : String(arow[cols[i]]).trim();
            if (!top || top.toLowerCase() === h.toLowerCase()) return h || top;
            return h ? `${top} – ${h}` : top;
          });
          const s = slag.find((x) => x._idx === headerIdx - 1);
          if (s) s.reason = 'Group header (merged into column names)';
        }
      }
    } else {
      headers = cols.map((c) => `Column ${colLetter(c + ctx.colOffset)}`);
    }

    // Data rows: skim totals, repeated headers, notes; capture section labels.
    const rows = [];
    const rowNumbers = [];
    const sections = [];
    let pendingSection = null;
    let afterNotes = false;
    const headerKeys = headers.map((h) => h.toLowerCase());
    const firstCol = cols[0];
    for (const x of dataRows) {
      const row = grid[x.r];
      const info = x.info;
      const excelRow = x.r + ctx.rowOffset + 1;
      const vals = cols.map((c) => row[c]);
      const filled = vals.filter((v) => !isBlank(v));
      if (!filled.length) continue;

      // repeated header (tables that were pasted page by page)
      if (hasHeader) {
        const same = vals.filter((v, i) => !isBlank(v) && String(v).toLowerCase() === headerKeys[i]).length;
        if (same >= Math.max(2, filled.length * 0.7)) { slag.push({ row: excelRow, text: rowText(row), reason: 'Repeated header row' }); continue; }
      }

      // totals
      if (afterNotes) { slag.push({ row: excelRow, text: rowText(row), reason: 'Below the table (signatures / notes)' }); continue; }

      const firstTexts = filled.filter((v) => typeof v === 'string').slice(0, 2);
      const isTotalWord = (t) => /^(grand\s*total|sub-?\s*total|totals?|overall(\s*total)?|sum|kabuuan)\s*[:.\-]?\s*$/i.test(t.trim()) ||
        (DF.Library.TOTAL_ROW_RE.test(t.trim()) && filled.length < cols.length * 0.8);
      if (firstTexts.some(isTotalWord) && filled.some((v) => isNumberLike(v))) {
        slag.push({ row: excelRow, text: rowText(row), reason: 'Totals row (totals are worked out again from the data)' });
        continue;
      }

      // single-cell rows: notes, signatures or section labels
      if (filled.length === 1 && cols.length >= 3) {
        const v = filled[0];
        const s = String(v instanceof Date ? v.toISOString().slice(0, 10) : v);
        if (isTotalWord(s)) { slag.push({ row: excelRow, text: rowText(row), reason: 'Totals row (totals are worked out again from the data)' }); continue; }
        if (DF.Library.NOTE_ROW_RE.test(s)) { slag.push({ row: excelRow, text: rowText(row), reason: 'Note / signature line' }); if (rows.length) afterNotes = true; continue; }
        if (s.length > 45) { slag.push({ row: excelRow, text: rowText(row), reason: 'Note / long text line' }); continue; }
        if (typeof v === 'string') { pendingSection = { label: s, row: excelRow, text: rowText(row), used: false }; sections.push(pendingSection); continue; }
      }

      // sparse rows below data with note-like text
      if (filled.length <= Math.max(2, cols.length / 2) && cols.length >= 3 && typeof filled[0] === 'string' && DF.Library.NOTE_ROW_RE.test(filled[0])) {
        slag.push({ row: excelRow, text: rowText(row), reason: 'Note / signature line' });
        if (rows.length) afterNotes = true;
        continue;
      }

      if (pendingSection) pendingSection.used = true;
      rows.push({ vals, section: pendingSection ? pendingSection.label : null });
      rowNumbers.push(excelRow);
    }

    // Section labels that never had data after them are trailing notes / signatures.
    const usedSections = sections.filter((s) => s.used);
    for (const s of sections) {
      slag.push({ row: s.row, text: s.text, reason: s.used ? 'Section label (kept as a "Section" column)' : 'Trailing text / signature' });
    }

    // Trailing signature block: e.g. last rows that are names under "Prepared by"
    // were already removed by NOTE_ROW_RE. Remove rows after a note that look sparse.

    if (!rows.length) {
      // Not really a table — keep everything as slag.
      if (hasHeader) slag.push({ row: block.rows[headerIdx].r + ctx.rowOffset + 1, text: rowText(headerRow), reason: 'Header with no data beneath' });
      return { table: null, slag: slag.map(clean) };
    }

    let finalHeaders = headers.slice();
    let finalRows = rows.map((x) => x.vals);
    if (usedSections.length) {
      finalHeaders = ['Section', ...finalHeaders];
      finalRows = rows.map((x) => [x.section, ...x.vals]);
    }

    // Drop columns that are completely empty in the data.
    const keep = finalHeaders.map((_, i) => finalRows.some((r) => !isBlank(r[i])));
    const droppedEmpty = finalHeaders.filter((h, i) => !keep[i] && h);
    finalHeaders = finalHeaders.filter((_, i) => keep[i]);
    finalRows = finalRows.map((r) => r.filter((_, i) => keep[i]));
    const pctCols = new Set();
    const shift = usedSections.length ? 1 : 0;
    cols.forEach((c, i) => { if (ctx.pct.has(c)) pctCols.add(i + shift); });
    // remap pct columns after dropping
    const remap = [];
    let k = 0;
    keep.forEach((kp, i) => { if (kp) remap[i] = k++; });
    const pctFinal = new Set([...pctCols].filter((i) => keep[i]).map((i) => remap[i]));

    // Fill blank header names and de-duplicate.
    const seen = new Map();
    finalHeaders = finalHeaders.map((h, i) => {
      let name = h || `Column ${i + 1}`;
      const key = name.toLowerCase();
      if (seen.has(key)) { const n = seen.get(key) + 1; seen.set(key, n); name = `${name} (${n})`; }
      else seen.set(key, 1);
      return name;
    });

    const table = {
      id: `${sheetName}::${tableNo}`,
      sheet: sheetName,
      tableNo,
      name: tableNo > 1 ? `${sheetName} · Table ${tableNo}` : sheetName,
      headers: finalHeaders,
      rows: finalRows,
      rowNumbers,
      pctCols: pctFinal,
      hasHeader,
      headerRow: hasHeader ? block.rows[headerIdx].r + ctx.rowOffset + 1 : null,
      droppedEmpty
    };
    return { table, slag: slag.map(clean) };
  }

  const clean = (s) => ({ row: s.row, text: s.text, reason: s.reason });

  /* ---------- Public API ----------------------------------------------- */
  /**
   * Parse a workbook from an ArrayBuffer.
   * Returns { fileName, sheets: [{ name, tables, slag, truncated, empty }], tables: [...] }
   */
  function parseWorkbook(buffer, fileName, XLSXlib) {
    const XLSX = XLSXlib || root.XLSX;
    if (!XLSX) throw new Error('The spreadsheet reader (SheetJS) did not load.');
    let wb;
    try {
      wb = XLSX.read(buffer, { type: 'array', cellDates: true, cellNF: true, cellText: false, dense: false });
    } catch (e) {
      const msg = String(e && e.message || e);
      if (/password|encrypt/i.test(msg)) throw new Error('This workbook is password-protected. Remove the password in Excel and feed it again.');
      throw new Error('This file could not be read as a spreadsheet. (' + msg.slice(0, 120) + ')');
    }
    const out = { fileName, sheets: [], tables: [] };
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      const sheet = { name, tables: [], slag: [], truncated: false, empty: false, hidden: false };
      try {
        const meta = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets.find((s) => s.name === name);
        if (meta && meta.Hidden) sheet.hidden = true;
        if (!ws) { sheet.empty = true; out.sheets.push(sheet); continue; }
        const { grid, pct, rowOffset, colOffset, truncated } = sheetToGrid(ws, XLSX);
        sheet.truncated = truncated;
        if (!grid.length) { sheet.empty = true; out.sheets.push(sheet); continue; }
        const ctx = { rowOffset, colOffset, pct };
        const blocks = splitBlocks(grid);
        let no = 0;
        for (const block of blocks) {
          const { table, slag } = detectTable(block, grid, name, no + 1, ctx);
          sheet.slag.push(...slag);
          if (table) {
            no++;
            table.slag = slag;
            sheet.tables.push(table);
          }
        }
        // Slag found outside any table belongs to the first table's report too.
        if (sheet.tables.length) {
          const inTables = new Set(sheet.tables.flatMap((t) => t.slag.map((s) => s.row)));
          const orphan = sheet.slag.filter((s) => !inTables.has(s.row));
          sheet.tables[0].slag = [...orphan, ...sheet.tables[0].slag].sort((a, b) => a.row - b.row);
        }
      } catch (e) {
        sheet.error = String(e && e.message || e);
      }
      if (sheet.hidden && !sheet.tables.length) continue;
      out.sheets.push(sheet);
      out.tables.push(...sheet.tables);
    }
    return out;
  }

  DF.Parser = { parseWorkbook, colLetter, isBlank, _sheetToGrid: sheetToGrid, _splitBlocks: splitBlocks };
})(typeof window !== 'undefined' ? window : globalThis);
