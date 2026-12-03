/* ==========================================================================
   DataFurnace — Word & PDF reader
   Turns the tables inside a Word (.docx) or PDF file into a plain grid of
   cells, then hands that grid to the same table finder and clean-up that
   spreadsheets go through (DF.Parser.parseBook). Nothing leaves the browser.

   • Word: a .docx is a zip of XML. Tables there are marked out as rows and
     cells, so they come across exactly (merged cells included). Lines laid
     out with tabs are read as rows too.
   • PDF: a PDF only knows where each word sits on the page. Rows are rebuilt
     from words on the same line and columns from where words line up.
     pdf.js (Mozilla) does the reading; it is loaded only when a PDF arrives.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});

  // js/vendor/ next to this script, so it works from any page URL (and from file://)
  const SELF = (root.document && root.document.currentScript && root.document.currentScript.src) || '';
  const VENDOR = SELF ? SELF.replace(/[^/]*$/, '') + 'vendor/' : 'js/vendor/';

  const MAX_PDF_PAGES = 300;
  const clean = (s) => String(s == null ? '' : s).replace(/[\s ]+/g, ' ').trim();

  /* ---------- rows of text → a one-sheet workbook ----------------------- */
  function toBook(sheetName, rows, merges, XLSX) {
    const ws = {};
    let maxC = 0;
    rows.forEach((row, r) => (row || []).forEach((v, c) => {
      const t = clean(v);
      if (!t) return;
      ws[XLSX.utils.encode_cell({ r, c })] = { t: 's', v: t };
      if (c > maxC) maxC = c;
    }));
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, rows.length - 1), c: maxC } });
    const real = merges.filter((m) => m.e.r > m.s.r || m.e.c > m.s.c);
    if (real.length) ws['!merges'] = real;
    return { SheetNames: [sheetName], Sheets: { [sheetName]: ws } };
  }

  /* Row numbers in the result point back to the Word table row or PDF page and line. */
  function finalize(book, src) {
    const label = (n) => (typeof n === 'number' && src.labels[n - 1]) || null;
    const used = new Map();
    book.source = src.kind;
    for (const t of book.tables) {
      const first = t.headerRow || t.rowNumbers[0];
      t.name = uniqueName(src.nameFor(first, t), used);
      t.rowTitles = t.rowNumbers.map((n) => { const l = label(n); return l ? l.title : null; });
      t.rowNumbers = t.rowNumbers.map((n) => { const l = label(n); return l ? l.short : n; });
      t.slag = (t.slag || []).map((s) => { const l = label(s.row); return l ? { ...s, row: l.slag } : s; });
      t.headerRow = null;
      t.notes = [...(t.notes || []), ...src.notes];
    }
    for (const s of book.sheets) s.slag = (s.slag || []).map((x) => { const l = label(x.row); return l ? { ...x, row: l.slag } : x; });
    return book;
  }
  function uniqueName(name, used) {
    const n = (used.get(name) || 0) + 1;
    used.set(name, n);
    return n > 1 ? `${name} (${n})` : name;
  }
  const shortCaption = (s) => { const t = clean(s).replace(/[:.]\s*$/, ''); return t.length > 48 ? t.slice(0, 47) + '…' : t; };

  /* ======================================================================
     Word (.docx)
     ====================================================================== */
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const kids = (el, name) => { const out = []; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.namespaceURI === W && c.localName === name) out.push(c); return out; };
  const kid = (el, name) => kids(el, name)[0] || null;
  const wval = (el) => (el ? el.getAttributeNS(W, 'val') || el.getAttribute('w:val') : null);

  /* Plain text of a paragraph or cell: tabs kept (they separate columns), line breaks become spaces. */
  function textOf(el) {
    let out = '';
    (function walk(n) {
      for (let c = n.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        const ln = c.localName;
        if (ln === 'Fallback') continue;                 // a second copy of a text box
        if (c.namespaceURI === W) {
          if (ln === 't') { out += c.textContent; continue; }
          if (ln === 'tab') { out += '\t'; continue; }
          if (ln === 'br' || ln === 'cr') { out += ' '; continue; }
          if (ln === 'delText' || ln === 'instrText' || ln === 'del') continue; // deleted text, field codes
          if (ln === 'p' && out && !/\s$/.test(out)) out += ' ';
        }
        walk(c);
      }
    })(el);
    return out;
  }

  /* Cells of a row, including ones wrapped in content controls. */
  function rowCells(tr) {
    const out = [];
    for (let c = tr.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1 || c.namespaceURI !== W) continue;
      if (c.localName === 'tc') out.push(c);
      else if (c.localName === 'sdt') { const sc = kid(c, 'sdtContent'); if (sc) out.push(...rowCells(sc)); }
    }
    return out;
  }
  function tableRows(tbl) {
    const out = [];
    for (let c = tbl.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1 || c.namespaceURI !== W) continue;
      if (c.localName === 'tr') out.push(c);
      else if (c.localName === 'sdt') { const sc = kid(c, 'sdtContent'); if (sc) out.push(...tableRows(sc)); }
    }
    return out;
  }

  function readDocx(u8, XLSX) {
    if (u8[0] === 0xd0 && u8[1] === 0xcf) {
      const s = new TextDecoder('latin1').decode(u8.subarray(0, Math.min(u8.length, 4096 * 64)));
      if (/E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e/.test(s)) throw new Error('This Word file is password-protected. Open it in Word, remove the password, save, and try again.');
      throw new Error('This is an old-style Word file (.doc). Open it in Word, choose File › Save As › Word Document (.docx), and drop in the new file.');
    }
    if (!(u8[0] === 0x50 && u8[1] === 0x4b)) throw new Error("This file isn't really a Word document. Try opening it in Word and saving it again as .docx.");
    let entry;
    try {
      const zip = XLSX.CFB.read(u8, { type: 'array' });
      entry = XLSX.CFB.find(zip, 'word/document.xml') || XLSX.CFB.find(zip, '/word/document.xml');
    } catch (e) {
      throw new Error('This Word file looks damaged. Try opening it in Word and saving it again.');
    }
    if (!entry || !entry.content) throw new Error("This file isn't a Word document (it has no document text inside).");
    const xml = new TextDecoder('utf-8').decode(entry.content instanceof Uint8Array ? entry.content : Uint8Array.from(entry.content));
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('This Word file looks damaged (its text could not be read).');
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    if (!body) throw new Error('This Word file has no text in it.');

    const rows = [], merges = [], labels = [], tables = [];
    let paraNo = 0, lastTableEnd = 0, tabRun = null;
    const blank = () => { rows.push([]); labels.push(null); };

    /* Start a new table here: keep up to two lines of text right above it (its title /
       caption) with it, and put two empty rows before them so it is read on its own.
       Returns the caption. */
    function startTable() {
      let k = rows.length;
      while (k > lastTableEnd && rows.length - k < 2 && rows[k - 1].length && labels[k - 1] && labels[k - 1].para && !labels[k - 1].tabs) k--;
      const headRows = rows.splice(k), headLabels = labels.splice(k);
      if (rows.length) { blank(); blank(); }
      rows.push(...headRows); labels.push(...headLabels);
      return headRows.map((r) => r.join(' ')).filter((t) => clean(t).length <= 80).pop() || '';
    }

    function addPara(p) {
      paraNo++;
      const text = textOf(p);
      if (!clean(text)) { tabRun = null; return blank(); }
      // Lines laid out with tabs ("Name<tab>Age<tab>City") become rows with columns.
      const cells = text.includes('\t') ? text.replace(/^\t+|\t+$/g, '').split(/\t+/) : [text];
      const tabs = cells.length > 1;
      if (tabs && !tabRun) {
        tabRun = { no: null, caption: startTable(), start: rows.length, end: rows.length };
        tables.push(tabRun);
      } else if (!tabs && tabRun) {
        lastTableEnd = rows.length;
        tabRun = null;
      }
      rows.push(cells);
      labels.push({ short: `¶${paraNo}`, title: `Paragraph ${paraNo} in your file`, slag: 'text', para: true, tabs });
      if (tabRun) tabRun.end = rows.length - 1;
    }

    function addTable(tbl) {
      if (tabRun) { lastTableEnd = rows.length; tabRun = null; }
      const no = tables.filter((t) => t.no).length + 1;
      const caption = startTable();

      const start = rows.length;
      const open = new Map(); // column → vertical merge still running
      tableRows(tbl).forEach((tr, i) => {
        const r = rows.length;
        const row = [];
        const trPr = kid(tr, 'trPr');
        let col = trPr ? +(wval(kid(trPr, 'gridBefore')) || 0) : 0;
        for (const tc of rowCells(tr)) {
          const pr = kid(tc, 'tcPr');
          const span = Math.max(1, pr ? +(wval(kid(pr, 'gridSpan')) || 1) : 1);
          const vm = pr ? kid(pr, 'vMerge') : null;
          const vmVal = vm ? wval(vm) : null;
          if (vm && vmVal !== 'restart') {
            // continues the merged cell above: no text of its own
            const m = open.get(col);
            if (m) m.e.r = r;
          } else {
            row[col] = textOf(tc).replace(/\t+/g, ' ');
            const m = { s: { r, c: col }, e: { r, c: col + span - 1 } };
            merges.push(m);
            if (vm) open.set(col, m); else open.delete(col);
          }
          col += span;
        }
        rows.push(row);
        labels.push({ short: String(i + 1), title: `Row ${i + 1} of table ${no} in your file`, slag: `row ${i + 1}` });
      });
      tables.push({ no, start, end: rows.length - 1, caption });
      // Lines right under the table (signatures, notes) stay with it: the table finder sorts them out.
      lastTableEnd = rows.length;
    }

    (function walkBlock(parent) {
      for (let n = parent.firstChild; n; n = n.nextSibling) {
        if (n.nodeType !== 1 || n.namespaceURI !== W) continue;
        if (n.localName === 'p') addPara(n);
        else if (n.localName === 'tbl') addTable(n);
        else if (n.localName === 'sdt') { const c = kid(n, 'sdtContent'); if (c) walkBlock(c); }
        else if (n.localName === 'customXml') walkBlock(n);
      }
    })(body);

    const sheet = 'Word document';
    return {
      kind: 'word',
      wb: toBook(sheet, rows, merges, XLSX),
      labels,
      notes: [],
      stats: { tables: tables.length },
      nameFor(rowNo) {
        const t = tables.find((x) => rowNo - 1 >= x.start && rowNo - 1 <= x.end);
        if (t && t.caption) return shortCaption(t.caption);
        return t && t.no ? `Table ${t.no}` : 'Text laid out with tabs';
      }
    };
  }

  /* ======================================================================
     PDF
     ====================================================================== */
  let pdfReady = null;
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = src;
      s.onload = resolve;
      s.onerror = () => reject(new Error('The PDF reader could not be loaded. Make sure js/vendor/pdf.min.js and pdf.worker.min.js are present.'));
      document.head.appendChild(s);
    });
  }
  function loadPdfJs() {
    if (root.pdfjsLib && root.pdfjsLib.getDocument) return Promise.resolve(root.pdfjsLib);
    if (!pdfReady) {
      pdfReady = (async () => {
        // Pages opened straight from disk (file://) can't start a background worker,
        // so the reader runs on the page itself there.
        if (root.location && root.location.protocol === 'file:') await loadScript(VENDOR + 'pdf.worker.min.js');
        await loadScript(VENDOR + 'pdf.min.js');
        const lib = root.pdfjsLib;
        if (!lib || !lib.getDocument) throw new Error('The PDF reader did not start.');
        lib.GlobalWorkerOptions.workerSrc = VENDOR + 'pdf.worker.min.js';
        return lib;
      })().catch((e) => { pdfReady = null; throw e; });
    }
    return pdfReady;
  }

  /* Words on one page → lines → pieces of text separated by wide gaps.
     Each piece keeps the separate bits of text it was made from (parts), so a piece
     can be split again later where another line shows a column starts. */
  // a then b → one matrix (pdf.js / PDF order: [a b c d e f])
  const mul = (a, b) => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];
  /* The page as it shows on screen, y going up: undoes a page turned with /Rotate
     (landscape pages from some printers) and an offset page box. */
  function uprightOf(page) {
    try {
      const vp = page.getViewport({ scale: 1 });
      return mul([1, 0, 0, -1, 0, vp.height], vp.transform);
    } catch (e) { return [1, 0, 0, 1, 0, 0]; }
  }

  function pageLines(items, upright) {
    const words = [];
    for (const it of items) {
      if (!it || typeof it.str !== 'string' || !it.str.trim()) continue;
      const t = upright ? mul(upright, it.transform) : it.transform;
      if (Math.abs(t[1]) > 0.01 || Math.abs(t[2]) > 0.01 || t[0] < 0) continue; // turned text (watermarks, side labels)
      const h = Math.abs(t[3]) || it.height || 10;
      words.push({ x: t[4], y: t[5], w: it.width || 0, h, s: it.str });
    }
    words.sort((a, b) => b.y - a.y || a.x - b.x);
    const lines = [];
    for (const w of words) {
      const line = lines[lines.length - 1];
      if (line && Math.abs(line.y - w.y) <= Math.max(line.h, w.h) * 0.5) { line.words.push(w); line.h = Math.max(line.h, w.h); }
      else lines.push({ y: w.y, h: w.h, words: [w] });
    }
    for (const line of lines) {
      line.words.sort((a, b) => a.x - b.x);
      const chunks = [];
      for (const w of line.words) {
        const c = chunks[chunks.length - 1];
        const gap = c ? w.x - c.x1 : Infinity;
        const part = { x0: w.x, x1: w.x + w.w, s: w.s };
        // A number one letter's width from the next text ('45 Lahug', '12,350.00 Oct 1') is two columns.
        const numEdge = gap > line.h * 0.45 && (/\d[%)]?$/.test(c ? c.text : '') || /^[(₱$\-−]?\d/.test(w.s));
        if (c && gap <= line.h * 0.75 && !numEdge) {
          if (gap > line.h * 0.12 && !/\s$/.test(c.text) && !/^\s/.test(w.s)) { c.text += ' '; part.space = true; }
          c.text += w.s;
          c.x1 = Math.max(c.x1, part.x1);
          c.parts.push(part);
        } else chunks.push({ x0: w.x, x1: part.x1, text: w.s, parts: [part] });
      }
      line.chunks = chunks.map((c) => ({ ...c, text: clean(c.text) })).filter((c) => c.text);
      delete line.words;
    }
    return lines.filter((l) => l.chunks.length);
  }

  /* Lines drawn on a page (table borders, cell boxes): only the flat ones matter, as
     y positions with the stretch of page they cover. Text positions from pdf.js are in
     the same page space, so the two can be compared directly. */
  function drawnRules(opList, OPS, upright) {
    const rules = [];
    if (!opList || !OPS) return rules;
    const fns = opList.fnArray, args = opList.argsArray;
    const base = upright || [1, 0, 0, 1, 0, 0];
    let ctm = base;
    const stack = [];
    const pt = (x, y) => [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]];
    const flat = (x0, y0, x1, y1) => { if (Math.abs(y1 - y0) < 1 && Math.abs(x1 - x0) > 4) rules.push({ y: (y0 + y1) / 2, x0: Math.min(x0, x1), x1: Math.max(x0, x1) }); };
    for (let i = 0; i < fns.length && rules.length < 50000; i++) {
      const fn = fns[i];
      if (fn === OPS.save) stack.push(ctm);
      else if (fn === OPS.restore) ctm = stack.pop() || base;
      else if (fn === OPS.transform) ctm = mul(ctm, args[i]);
      else if (fn === OPS.constructPath) {
        const square = (Math.abs(ctm[1]) < 0.01 && Math.abs(ctm[2]) < 0.01) || (Math.abs(ctm[0]) < 0.01 && Math.abs(ctm[3]) < 0.01);
        if (!square) continue; // drawing at a slant
        const ops = args[i][0], co = args[i][1];
        let k = 0, cx = 0, cy = 0, sx = 0, sy = 0;
        for (const op of ops) {
          if (op === OPS.rectangle) {
            const [ax, ay] = pt(co[k], co[k + 1]), [bx, by] = pt(co[k] + co[k + 2], co[k + 1] + co[k + 3]);
            k += 4;
            const x0 = Math.min(ax, bx), x1 = Math.max(ax, bx), y0 = Math.min(ay, by), y1 = Math.max(ay, by);
            if (x1 - x0 <= 4) continue;
            if (y1 - y0 < 2.5) rules.push({ y: (y0 + y1) / 2, x0, x1 });
            else { rules.push({ y: y0, x0, x1 }); rules.push({ y: y1, x0, x1 }); }
          } else if (op === OPS.moveTo) { [cx, cy] = pt(co[k], co[k + 1]); sx = cx; sy = cy; k += 2; }
          else if (op === OPS.lineTo) { const [x, y] = pt(co[k], co[k + 1]); k += 2; flat(cx, cy, x, y); cx = x; cy = y; }
          else if (op === OPS.curveTo) { [cx, cy] = pt(co[k + 4], co[k + 5]); k += 6; }
          else if (op === OPS.curveTo2 || op === OPS.curveTo3) { [cx, cy] = pt(co[k + 2], co[k + 3]); k += 4; }
          else if (op === OPS.closePath) { flat(cx, cy, sx, sy); cx = sx; cy = sy; }
        }
      }
    }
    return rules;
  }

  const median = (arr) => { if (!arr.length) return 0; const s = [...arr].sort((a, b) => a - b); return s[Math.floor(s.length / 2)]; };
  const lineText = (l) => l.chunks.map((c) => c.text).join(' ');
  const isNumberText = (s) => /^[\s(+\-−]*[₱$€£¥]?\s*[\d.,]+\s*%?\)?-?$/.test(s);

  function buildPdfGrid(pages, pageRules) {
    const notes = [];
    pageRules = pageRules || [];
    // 1) Page headers / footers that repeat on most pages (titles, "Page 3 of 9", dates) are dropped.
    if (pages.length >= 2) {
      const key = (l) => lineText(l).toLowerCase().replace(/\d+/g, '#');
      const seen = new Map();
      pages.forEach((lines) => {
        const edge = new Set([...lines.slice(0, 2), ...lines.slice(-2)].map(key));
        for (const k of edge) seen.set(k, (seen.get(k) || 0) + 1);
      });
      const need = Math.max(2, Math.ceil(pages.length * 0.5));
      let dropped = 0;
      pages.forEach((lines, p) => {
        const n = lines.length;
        // Lines with several columns (a repeated table header) stay: the table finder removes those itself.
        const repeated = lines.map((l, i) => (i < 2 || i >= n - 2) && l.chunks.length <= 2 && (seen.get(key(l)) || 0) >= need);
        // A real header / footer sits apart from the page's content (or next to another one);
        // a repeated word right against the table ("Assistance" wrapped in the last row) is content.
        const apart = (i, j) => !lines[j] || Math.abs(lines[i].y - lines[j].y) > Math.max(lines[i].h, lines[j].h) * 1.45 || repeated[j];
        pages[p] = lines.filter((l, i) => {
          if (repeated[i] && apart(i, i < 2 ? i + 1 : i - 1)) { dropped++; return false; }
          return true;
        });
      });
      if (dropped) notes.push({ text: `${dropped} page header / footer line${dropped === 1 ? '' : 's'} left out`, reason: 'They repeat on every page' });
    }

    // 2) Pieces that ran two columns together (a narrow gap, like "47 Educational Assistance")
    //    are split where other table lines show a column starts.
    const tableLines = () => { const multi = pages.flat().filter((l) => l.chunks.length >= 2); const m = median(multi.map((l) => l.chunks.length)); return { multi, m }; };
    {
      const { multi, m } = tableLines();
      const starts = multi.filter((l) => l.chunks.length >= m).flatMap((l) => l.chunks.map((c) => c.x0));
      for (const l of multi) {
        const out = [];
        for (const c of l.chunks) {
          let cur = null;
          c.parts.forEach((p, k) => {
            const prev = c.parts[k - 1];
            const cut = prev && p.x0 - prev.x1 > l.h * 0.15 && starts.some((s) => s > prev.x1 + 0.5 && s <= p.x0 + 1.5);
            if (!cur || cut) { cur = { x0: p.x0, x1: p.x1, text: p.s, parts: [p] }; out.push(cur); }
            else { cur.text += (p.space ? ' ' : '') + p.s; cur.x1 = Math.max(cur.x1, p.x1); cur.parts.push(p); }
          });
        }
        if (out.length > l.chunks.length) l.chunks = out.map((c) => ({ ...c, text: clean(c.text) })).filter((c) => c.text);
      }
    }

    // 3) Columns. A page that starts a different table (its header has other columns)
    //    begins a new stretch of pages, and each stretch gets its own columns.
    const rows = [], labels = [], merges = [], rowRange = [];
    const blank = () => { for (let k = 0; k < 2 && rows.length && (rows[rows.length - 1].length || (rows[rows.length - 2] || [1]).length); k++) { rows.push([]); labels.push(null); rowRange.push(null); } };
    const whole = makeColumns(pages.flat());
    const runs = [];
    let lastHead = null;
    pages.forEach((lines, p) => {
      const multi = lines.filter((l) => l.chunks.length >= 2);
      const pm = median(multi.map((l) => l.chunks.length));
      const L = multi.find((l) => l.chunks.length >= Math.max(2, pm));
      const head = L && !L.chunks.some((c) => isNumberText(c.text)) ? new Set(L.chunks.map(whole.bandOf)) : null;
      const differs = head && lastHead && (head.size !== lastHead.size || [...head].some((x) => !lastHead.has(x)));
      if (!runs.length || differs) runs.push([]);
      runs[runs.length - 1].push(p);
      if (head) lastHead = head;
    });
    for (const run of runs) {
      blank();
      readRun(run, makeColumns(run.flatMap((p) => pages[p])));
    }

    // Columns from where the pieces of text on table-like lines line up. Two pieces on the
    // same line are never one column, even when a long label reaches under the next header.
    function makeColumns(all) {
      const multi = all.filter((l) => l.chunks.length >= 2);
      const m = median(multi.map((l) => l.chunks.length));
      const hMed = median(all.map((l) => l.h)) || 10;
      const seeds = [];
      // Lines with most of the columns set them (header lines with group names included; short form lines left out).
      const seedMin = m >= 3 ? Math.max(3, Math.ceil(m * 0.6)) : m;
      multi.filter((l) => l.chunks.length >= seedMin).forEach((l, li) => l.chunks.forEach((c) => seeds.push({ c, li })));
      seeds.sort((a, b) => a.c.x0 - b.c.x0);
      let bands = [];
      for (const l of all) for (const c of l.chunks) c.band = null;
      for (const { c, li } of seeds) {
        let home = null;
        for (let k = bands.length - 1; k >= 0 && bands[k].x1 + 1 >= c.x0; k--) if (!bands[k].lines.has(li)) { home = bands[k]; break; }
        if (!home) { home = { x0: c.x0, x1: c.x1, lines: new Set(), into: null }; bands.push(home); }
        home.x1 = Math.max(home.x1, c.x1);
        home.lines.add(li);
        c.band = home;
      }
      const res = (b) => { while (b.into) b = b.into; return b; };
      const nearest = (c) => {
        let best = 0, bestOv = -Infinity;
        bands.forEach((b, i) => {
          const ov = Math.min(b.x1, c.x1) - Math.max(b.x0, c.x0);
          const score = ov > 0 ? ov : -Math.abs((b.x0 + b.x1) / 2 - (c.x0 + c.x1) / 2) - 1e6;
          if (score > bestOv) { bestOv = score; best = i; }
        });
        return best;
      };
      const idx = (c) => (c.band ? bands.indexOf(res(c.band)) : nearest(c));
      const into = (from, to) => { to.x0 = Math.min(to.x0, from.x0); to.x1 = Math.max(to.x1, from.x1); from.into = to; bands.splice(bands.indexOf(from), 1); };
      // Accounting format prints the currency sign at the far left of the cell: a column of
      // nothing but "₱" belongs to the numbers on its right.
      for (let i = bands.length - 2; i >= 0; i--) {
        const cs = multi.flatMap((l) => l.chunks.filter((c) => idx(c) === i));
        const cur = cs.filter((c) => /^([₱$€£¥₹]|php|usd|eur)$/i.test(c.text)).length;
        if (cur >= 2 && cur >= cs.length * 0.6) into(bands[i], bands[i + 1]);
      }
      // A header lined up differently from its values ("Amount" left of right-aligned numbers)
      // makes two columns that never share a line: those are one column.
      for (let again = true; again && bands.length > 1;) {
        again = false;
        const used = multi.map((l) => new Set(l.chunks.map(idx)));
        for (let i = 0; i + 1 < bands.length; i++) {
          if (bands[i + 1].x0 - bands[i].x1 < hMed * 4 && !used.some((s) => s.has(i) && s.has(i + 1))) { into(bands[i + 1], bands[i]); again = true; break; }
        }
      }
      // Two tables side by side: a wide empty gutter that some table lines stop at.
      // An empty column is left there so the table finder sees two tables.
      const colOf = bands.map((_, i) => i);
      if (bands.length >= 4) {
        const used = multi.map((l) => new Set(l.chunks.map(idx)));
        const gaps = bands.slice(1).map((b, i) => b.x0 - bands[i].x1);
        const gm = median(gaps);
        let shift = 0;
        gaps.forEach((g, i) => {
          if (i < 1 || bands.length - i - 1 < 2 || g <= Math.max(hMed * 8, gm * 2)) return;
          const left = (s) => [...s].every((b) => b <= i), right = (s) => [...s].every((b) => b > i);
          const across = used.filter((s) => !left(s) && !right(s)).length;
          const oneSide = used.filter((s) => s.size >= 2 && (left(s) || right(s))).length;
          if (across >= 2 && oneSide >= 2) { shift++; for (let k = i + 1; k < colOf.length; k++) colOf[k] = k + shift; }
        });
      }
      const colRange = [];
      bands.forEach((b, i) => { colRange[colOf[i]] = [b.x0, b.x1]; });
      return { m, hMed, colRange, count: bands.length, bandOf: (c) => (bands.length ? colOf[idx(c)] : 0) };
    }

    // 4) Lines → rows of cells.
    function readRun(run, cols) {
      const { m, hMed, colRange, bandOf } = cols;
      const anchorMin = Math.max(2, Math.ceil(m * 0.5));
      // Joining text that wrapped inside a cell: "two-" + "classroom" → "two-classroom";
      // a word cut because it didn't fit the cell ("Progra" + "m") joins back without a space.
      const join = (a, b) => {
        const lastLine = a.lastText != null ? a.lastText : a.text;
        const tight = (/[A-Za-z]-$/.test(a.text) && /^[A-Za-z]/.test(b.text)) ||
          (!/\s/.test(lastLine) && /^[a-z]/.test(b.text) && a.right != null && a.x1 >= a.right - hMed * 0.6);
        return { text: a.text + (tight ? '' : ' ') + b.text, x0: Math.min(a.x0, b.x0), x1: b.x1, lastText: b.text, right: a.right };
      };
      for (const p of run) {
        const lines = pages[p];
        const rules = pageRules[p] || [];
        const cellsOf = (l) => {
          const row = [];
          for (const c of l.chunks) {
            const i = bandOf(c);
            row[i] = row[i] ? { ...row[i], text: `${row[i].text} ${c.text}`, x1: c.x1, lastText: `${row[i].lastText} ${c.text}` }
              : { text: c.text, x0: c.x0, x1: c.x1, lastText: c.text, right: colRange[i] ? colRange[i][1] : null };
          }
          return row;
        };
        const filled = (row) => row.filter(Boolean).length;
        const prose = (l) => l.chunks.length === 1 && colRange.filter((b) => b && Math.min(b[1], l.chunks[0].x1) - Math.max(b[0], l.chunks[0].x0) > 0).length >= 2;
        const items = lines.map((l, i) => ({
          y: l.y, h: l.h, row: cellsOf(l), line: i + 1, prose: cols.count >= 2 && prose(l),
          x0: Math.min(...l.chunks.map((c) => c.x0)), x1: Math.max(...l.chunks.map((c) => c.x1))
        }));
        // A drawn line between two text lines (a ↑, b ↓) over the same stretch of page.
        const between = (a, b, x0, x1) => rules.some((r) => r.y < a.y - a.h * 0.1 && r.y > b.y + b.h * 0.6 && r.x0 < x1 && r.x1 > x0);
        const ruled = (a, b) => between(a, b, Math.min(a.x0, b.x0), Math.max(a.x1, b.x1));
        const boxed = (g) => {
          const top = g[0], bot = g[g.length - 1], x0 = Math.min(...g.map((it) => it.x0)), x1 = Math.max(...g.map((it) => it.x1));
          const over = (r) => r.x0 < x1 && r.x1 > x0;
          return rules.some((r) => over(r) && r.y > top.y && r.y < top.y + top.h * 2.5) && rules.some((r) => over(r) && r.y < bot.y && r.y > bot.y - bot.h * 2.5);
        };
        const groups = [];
        items.forEach((it, i) => {
          const prev = items[i - 1];
          if (prev && !it.prose && !prev.prose && prev.y - it.y < Math.max(prev.h, it.h) * 1.45 && !ruled(prev, it)) groups[groups.length - 1].push(it);
          else groups.push([it]);
        });
        // Usual distance from one line to the next on this page; lines packed much closer
        // than that are one row's text wrapping (like a two-line header).
        const pitch = median(items.slice(1).map((it, i) => items[i].y - it.y).filter((d) => d > 0));
        const combine = (ms) => {
          const row = [];
          for (const it of ms) it.row.forEach((v, c) => { if (v) row[c] = row[c] ? join(row[c], v) : { ...v }; });
          return { top: ms[0].top != null ? ms[0].top : ms[0].y, bottom: ms[ms.length - 1].bottom != null ? ms[ms.length - 1].bottom : ms[ms.length - 1].y,
            h: Math.max(...ms.map((x) => x.h)), x0: Math.min(...ms.map((x) => x.x0)), x1: Math.max(...ms.map((x) => x.x1)), row, line: ms[0].line, prose: ms[0].prose };
        };
        const merged = [];
        for (const g of groups) {
          // Inside a table with drawn lines, text between the same lines is one row.
          if (g.length === 1 || boxed(g)) { merged.push(combine(g)); continue; }
          const units = [];
          g.forEach((it, i) => {
            if (i && pitch && g[i - 1].y - it.y < pitch * 0.8) units[units.length - 1].push(it);
            else units.push([it]);
          });
          const us = units.map(combine);
          // Each short line joins the nearest full line (wrapped text can sit above or below it).
          const anchors = us.filter((u) => filled(u.row) >= anchorMin);
          if (!anchors.length) { merged.push(...us); continue; }
          const members = new Map(anchors.map((a) => [a, [a]]));
          for (const u of us) {
            if (members.has(u)) continue;
            let best = anchors[0];
            for (const a of anchors) if (Math.abs(a.top - u.top) < Math.abs(best.top - u.top)) best = a;
            members.get(best).push(u);
          }
          for (const a of anchors) merged.push(combine(members.get(a).sort((x, y) => y.top - x.top))); // top line first
        }
        merged.sort((x, y) => y.top - x.top);
        // Empty rows where the page has a clear vertical gap, so separate tables stay apart;
        // a paragraph between tables gets empty rows around it too.
        const gaps = merged.slice(1).map((it, i) => merged[i].bottom - it.top).filter((d) => d > 0);
        const spacing = median(gaps) || 14;
        let above = null;            // the row above, for cells merged down a column
        const runTop = [];           // per column: the row that holds the value of a merged run
        merged.forEach((it, i) => {
          const gap = i ? merged[i - 1].bottom - it.top : 0;
          const start = rows.length;
          if (gap > spacing * 2.2) { rows.push([], []); labels.push(null, null); rowRange.push(null, null); }
          else if (gap > spacing * 1.6) { rows.push([]); labels.push(null); rowRange.push(null); }
          if (it.prose || (i && merged[i - 1].prose)) blank();
          if (rows.length > start) { above = null; runTop.length = 0; }
          const r = rows.length;
          // In a table with drawn lines, an empty cell with no line above it belongs to the cell
          // above (merged down, like "District 1" covering three rows).
          if (above && between({ y: above.bottom, h: above.h }, { y: it.top, h: it.h }, Math.min(above.x0, it.x0), Math.max(above.x1, it.x1))) {
            colRange.forEach((b, c) => {
              if (!b || it.row[c] || runTop[c] == null) return;
              if (!between({ y: above.bottom, h: above.h }, { y: it.top, h: it.h }, b[0] + 1, b[1] - 1)) {
                const mg = merges.find((x) => x.s.c === c && x.s.r === runTop[c]);
                if (mg) mg.e.r = r; else merges.push({ s: { r: runTop[c], c }, e: { r, c } });
              } else runTop[c] = null;
            });
          } else runTop.length = 0;
          it.row.forEach((v, c) => { if (v) runTop[c] = r; });
          rows.push(it.row.map((v) => (v ? v.text : v)));
          rowRange.push({ cells: it.row, colRange });
          labels.push({ short: `${p + 1}·${it.line}`, title: `Page ${p + 1}, line ${it.line} in your file`, slag: `p.${p + 1}`, page: p + 1 });
          above = it;
        });
      }
    }

    // 5) A two-line header whose top line has group names over several columns
    //    ("Enrolled" over Male / Female) becomes merged cells, as in a spreadsheet.
    //    A group name covers the columns it sits over (centred names) or, when it sits at the
    //    left of its group, the empty columns after it that the line below fills.
    const cellsIn = (row) => (row || []).filter(Boolean);
    for (let r = 0; r + 1 < rows.length; r++) {
      const a = rows[r], b = rows[r + 1];
      if (cellsIn(rows[r - 1]).length >= 2 || cellsIn(a).length < 2 || cellsIn(b).length < 2) continue;
      if ([...cellsIn(a), ...cellsIn(b)].some(isNumberText)) continue;
      const geo = rowRange[r];
      const width = Math.max(a.length, b.length);
      const open = (k) => k >= 0 && k < width && !a[k] && b[k];
      const found = [];
      const taken = new Set();
      for (let c = 0; c < width; c++) {
        if (!a[c]) continue;
        let s = c, e = c;
        const cell = geo && geo.cells[c], cr = geo && geo.colRange;
        const under = (k) => cell && cr[k] && Math.min(cr[k][1], cell.x1 + 1) - Math.max(cr[k][0], cell.x0 - 1) > 0;
        while (open(s - 1) && !taken.has(s - 1) && under(s - 1)) s--;
        while (open(e + 1) && under(e + 1)) e++;
        if (s === c && e === c) while (open(e + 1)) e++;
        if (e > s && b[c]) {
          for (let k = s; k <= e; k++) taken.add(k);
          if (s < c) { a[s] = a[c]; a[c] = null; }
          found.push({ s: { r, c: s }, e: { r, c: e } });
        }
      }
      if (!found.length) continue;
      merges.push(...found);
      for (let c = 0; c < width; c++) if (a[c] && !b[c] && !merges.some((x) => x.s.c === c && x.s.r === r)) merges.push({ s: { r, c }, e: { r: r + 1, c } });
    }
    return { rows, labels, notes, merges };
  }

  async function readPdf(u8, XLSX, onProgress) {
    const lib = await loadPdfJs();
    let pdf;
    try {
      // isEvalSupported: false keeps pdf.js from compiling code out of font data (safer with unknown files).
      pdf = await lib.getDocument({ data: u8.slice(), isEvalSupported: false, disableFontFace: true, stopAtErrors: false, verbosity: 0 }).promise;
    } catch (e) {
      if (e && e.name === 'PasswordException') throw new Error('This PDF is password-protected. Open it, save a copy without the password, and try again.');
      throw new Error('This PDF could not be opened. It may be damaged or not really a PDF. (' + String(e && e.message || e).slice(0, 100) + ')');
    }
    const pages = [], rules = [];
    const total = Math.min(pdf.numPages, MAX_PDF_PAGES);
    let chars = 0;
    try {
      for (let p = 1; p <= total; p++) {
        const page = await pdf.getPage(p);
        const content = await page.getTextContent();
        const upright = uprightOf(page);
        const lines = pageLines(content.items, upright);
        chars += lines.reduce((n, l) => n + lineText(l).length, 0);
        pages.push(lines);
        // Table borders tell rows apart exactly; a page that can't be drawn just goes without.
        let drawn = [];
        if (lines.length) { try { drawn = drawnRules(await page.getOperatorList(), lib.OPS, upright); } catch (e) { drawn = []; } }
        rules.push(drawn);
        page.cleanup();
        if (onProgress) onProgress(p, total);
      }
    } finally {
      pdf.destroy();
    }
    if (chars < 10) throw new Error("This PDF has no text in it. It looks like a scanned picture of a page, which DataFurnace can't read yet. If you have the original Word or Excel file, drop that in instead.");
    const { rows, labels, notes, merges } = buildPdfGrid(pages, rules);
    if (pdf.numPages > total) notes.push({ text: `Only the first ${total} of ${pdf.numPages} pages were read`, reason: 'Very long PDF' });
    notes.push({ text: 'Rows and columns were rebuilt from where the words sit on each page', reason: 'PDFs do not store tables; check the table looks right' });
    return {
      kind: 'pdf',
      wb: toBook('PDF', rows, merges, XLSX),
      labels,
      notes,
      stats: { pages: total },
      nameFor(rowNo, t) {
        const l = labels[rowNo - 1];
        return l && l.page ? `Table ${t.tableNo} · page ${l.page}` : `Table ${t.tableNo}`;
      }
    };
  }

  /* ======================================================================
     Public
     ====================================================================== */
  const KIND = { docx: 'word', pdf: 'pdf' };
  const kindOf = (fileName) => KIND[(String(fileName).split('.').pop() || '').toLowerCase()] || null;

  /** Read a Word or PDF file into the same shape DF.Parser.parseWorkbook returns. */
  async function read(buffer, fileName, XLSXlib, onProgress) {
    const XLSX = XLSXlib || root.XLSX;
    if (!XLSX) throw new Error('The spreadsheet reader (SheetJS) did not load.');
    const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    if (!u8.length) throw new Error('The file is empty (0 bytes).');
    const kind = kindOf(fileName);
    let src;
    if (kind === 'word') src = readDocx(u8, XLSX);
    else if (kind === 'pdf') {
      if (!(u8[0] === 0x25 && u8[1] === 0x50 && u8[2] === 0x44 && u8[3] === 0x46)) throw new Error("This file isn't really a PDF. Try opening it and saving or exporting it as PDF again.");
      src = await readPdf(u8, XLSX, onProgress);
    } else throw new Error('Not a Word or PDF file.');
    const book = DF.Parser.parseBook(src.wb, fileName, XLSX, { textFile: false });
    book.stats = src.stats;
    return finalize(book, src);
  }

  DF.Documents = { read, kindOf, _readDocx: readDocx, _buildPdfGrid: buildPdfGrid, _pageLines: pageLines };
})(typeof window !== 'undefined' ? window : globalThis);
