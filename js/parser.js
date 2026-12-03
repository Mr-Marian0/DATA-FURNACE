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
  // 1,234.50 · 1.234,50 · ₱ 1,000 · (2,500) · 45%
  const isNumberLike = (v) => typeof v === 'number' || (typeof v === 'string' && /^[\s(₱$€£¥-]*(php|usd)?\s*(\d{1,3}([.,]\d{3})+|\d+)([.,]\d+)?\s*%?\)?\s*$/i.test(v));
  const isTextCell = (v) => typeof v === 'string' && !isNumberLike(v);
  const kindOfCell = (v) => (isBlank(v) ? null : v instanceof Date ? 'date' : isTextCell(v) ? 'text' : 'num');
  const isYearCell = (v) => typeof v === 'number' && Number.isInteger(v) && v >= 1900 && v <= 2100;
  const EXCEL_EPOCH = () => new Date(1899, 11, 30).getTime();

  /* ---------- Formulas without saved results ----------------------------
     Files written by scripts or some apps keep the formula but not its result.
     We work out the common ones (arithmetic, SUM, AVERAGE, IF, ...) ourselves. */
  class FormulaError extends Error {}
  const FAIL = (why) => { throw new FormulaError(why || 'unsupported'); };

  function tokenize(src) {
    const out = [];
    const re = /\s+|("(?:[^"]|"")*")|((?:(?:'(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)(?![\w(])|(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\.\d+)|([A-Za-z_][A-Za-z0-9_.]*)\s*\(|(TRUE|FALSE)\b|(<=|>=|<>|[-+*/^&=<>(),;%])/iy;
    let i = 0;
    while (i < src.length) {
      re.lastIndex = i;
      const m = re.exec(src);
      if (!m) FAIL('token');
      i = re.lastIndex;
      if (m[1]) out.push({ k: 'str', v: m[1].slice(1, -1).replace(/""/g, '"') });
      else if (m[2]) out.push({ k: 'ref', v: m[2] });
      else if (m[3]) out.push({ k: 'num', v: parseFloat(m[3]) });
      else if (m[4]) out.push({ k: 'fn', v: m[4].toUpperCase() });
      else if (m[5]) out.push({ k: 'bool', v: m[5].toUpperCase() === 'TRUE' });
      else if (m[6]) out.push({ k: 'op', v: m[6] === ';' ? ',' : m[6] });
    }
    return out;
  }

  function parseFormula(src) {
    const t = tokenize(String(src).replace(/^=/, ''));
    let p = 0;
    const isOp = (v) => t[p] && t[p].k === 'op' && t[p].v === v;
    const eat = (v) => { if (!isOp(v)) FAIL('expected ' + v); p++; };
    const bin = (next, ops) => () => {
      let l = next();
      while (t[p] && t[p].k === 'op' && ops.includes(t[p].v)) { const op = t[p++].v; l = { t: 'bin', op, l, r: next() }; }
      return l;
    };
    let compare;
    const primary = () => {
      const tk = t[p++];
      if (!tk) FAIL('end');
      if (tk.k === 'num' || tk.k === 'str' || tk.k === 'bool') return { t: 'val', v: tk.v };
      if (tk.k === 'ref') return { t: 'ref', v: tk.v };
      if (tk.k === 'fn') {
        const args = [];
        if (!isOp(')')) {
          for (;;) {
            args.push(isOp(',') || isOp(')') ? { t: 'val', v: null } : compare());
            if (!isOp(',')) break;
            p++;
          }
        }
        eat(')');
        return { t: 'fn', name: tk.v, args };
      }
      if (tk.k === 'op' && tk.v === '(') { const e = compare(); eat(')'); return e; }
      return FAIL('unexpected');
    };
    const postfix = () => { let x = primary(); while (isOp('%')) { p++; x = { t: 'bin', op: '/', l: x, r: { t: 'val', v: 100 } }; } return x; };
    const unary = () => {
      if (isOp('-')) { p++; return { t: 'neg', x: unary() }; }
      if (isOp('+')) { p++; return unary(); }
      return postfix();
    };
    const power = bin(unary, ['^']);
    const mul = bin(power, ['*', '/']);
    const add = bin(mul, ['+', '-']);
    const concat = bin(add, ['&']);
    compare = bin(concat, ['=', '<>', '<', '>', '<=', '>=']);
    const tree = compare();
    if (p !== t.length) FAIL('trailing');
    return tree;
  }

  function computeFormulas(wb, XLSX) {
    const perSheet = {};
    const memo = new Map();
    const busy = new Set();
    const pending = (cell) => !!(cell && cell.f && (cell.t === 'z' || cell.v === undefined));

    function splitRef(ref, sheet) {
      const bang = ref.lastIndexOf('!');
      if (bang < 0) return { sheet, addr: ref.replace(/\$/g, '').toUpperCase() };
      let s = ref.slice(0, bang);
      if (s[0] === "'") s = s.slice(1, -1).replace(/''/g, "'");
      return { sheet: s, addr: ref.slice(bang + 1).replace(/\$/g, '').toUpperCase() };
    }
    function cellValue(sheet, addr) {
      const ws = wb.Sheets[sheet];
      if (!ws) FAIL('sheet');
      const cell = ws[addr];
      if (!cell) return null;
      if (pending(cell)) return evalCell(sheet, addr, cell);
      if (cell.t === 'e') FAIL('#ERROR');
      if (cell.t === 'z') return null;
      if (cell.v instanceof Date) return (cell.v.getTime() - EXCEL_EPOCH()) / 864e5;
      return cell.v === undefined ? null : cell.v;
    }
    function evalCell(sheet, addr, cell) {
      const key = sheet + '!' + addr;
      if (memo.has(key)) { const m = memo.get(key); if (m instanceof FormulaError) throw m; return m; }
      if (busy.has(key)) FAIL('circular');
      busy.add(key);
      let out;
      try { out = single(evalNode(parseFormula(cell.f), sheet)); }
      catch (e) { out = e instanceof FormulaError ? e : new FormulaError(String(e)); }
      busy.delete(key);
      memo.set(key, out);
      if (out instanceof FormulaError) throw out;
      return out;
    }
    function rangeValues(rg) {
      const r = XLSX.utils.decode_range(rg.addr);
      if ((r.e.r - r.s.r + 1) * (r.e.c - r.s.c + 1) > 200000) FAIL('range too big');
      const vals = [];
      for (let R = r.s.r; R <= r.e.r; R++) for (let C = r.s.c; C <= r.e.c; C++) vals.push(cellValue(rg.sheet, XLSX.utils.encode_cell({ r: R, c: C })));
      return vals;
    }
    function single(x) {
      if (!x || !x.range) return x;
      const v = rangeValues(x);
      if (v.length !== 1) FAIL('range as value');
      return v[0];
    }
    function num(x) {
      x = single(x);
      if (x === null || x === '') return 0;
      if (typeof x === 'boolean') return x ? 1 : 0;
      if (typeof x === 'number') return x;
      const n = Number(String(x).replace(/,/g, '').trim());
      if (!Number.isFinite(n)) FAIL('#VALUE!');
      return n;
    }
    const str = (x) => { x = single(x); return x === null ? '' : typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x); };
    const truthy = (x) => { x = single(x); if (typeof x === 'string') { if (/^true$/i.test(x)) return true; if (/^false$/i.test(x)) return false; FAIL('#VALUE!'); } return !!num(x); };
    // Numbers from arguments: ranges skip text and blanks (like Excel); direct values are converted.
    function nums(args, sheet) {
      const out = [];
      for (const a of args) {
        const v = evalNode(a, sheet);
        if (v && v.range) { for (const x of rangeValues(v)) if (typeof x === 'number') out.push(x); }
        else if (v !== null) out.push(num(v));
      }
      return out;
    }
    const roundTo = (n, d, mode) => {
      const f = Math.pow(10, d), x = n * f;
      const r = mode === 'up' ? Math.sign(x) * Math.ceil(Math.abs(x) - 1e-9) : mode === 'down' ? Math.trunc(x) : Math.sign(x) * Math.round(Math.abs(x) + 1e-9);
      return r / f;
    };
    const arg = (a, i, s, dflt) => (a[i] ? num(evalNode(a[i], s)) : dflt);
    const FN = {
      SUM: (a, s) => nums(a, s).reduce((x, y) => x + y, 0),
      AVERAGE: (a, s) => { const v = nums(a, s); if (!v.length) FAIL('#DIV/0!'); return v.reduce((x, y) => x + y, 0) / v.length; },
      MIN: (a, s) => { const v = nums(a, s); return v.length ? Math.min(...v) : 0; },
      MAX: (a, s) => { const v = nums(a, s); return v.length ? Math.max(...v) : 0; },
      COUNT: (a, s) => nums(a, s).length,
      COUNTA: (a, s) => a.reduce((n, x) => { const v = evalNode(x, s); return n + (v && v.range ? rangeValues(v).filter((y) => y !== null && y !== '').length : v === null ? 0 : 1); }, 0),
      PRODUCT: (a, s) => nums(a, s).reduce((x, y) => x * y, 1),
      ROUND: (a, s) => roundTo(arg(a, 0, s), arg(a, 1, s, 0)),
      ROUNDUP: (a, s) => roundTo(arg(a, 0, s), arg(a, 1, s, 0), 'up'),
      ROUNDDOWN: (a, s) => roundTo(arg(a, 0, s), arg(a, 1, s, 0), 'down'),
      INT: (a, s) => Math.floor(arg(a, 0, s)),
      ABS: (a, s) => Math.abs(arg(a, 0, s)),
      SQRT: (a, s) => { const n = arg(a, 0, s); if (n < 0) FAIL('#NUM!'); return Math.sqrt(n); },
      MOD: (a, s) => { const d = arg(a, 1, s); if (!d) FAIL('#DIV/0!'); const n = arg(a, 0, s); return n - d * Math.floor(n / d); },
      IF: (a, s) => (truthy(evalNode(a[0], s)) ? (a[1] ? evalNode(a[1], s) : true) : (a[2] ? evalNode(a[2], s) : false)),
      IFERROR: (a, s) => {
        try { return single(evalNode(a[0], s)); }
        catch (e) { if (e instanceof FormulaError && /^#/.test(e.message)) return evalNode(a[1], s); throw e; }
      },
      AND: (a, s) => a.every((x) => truthy(evalNode(x, s))),
      OR: (a, s) => a.some((x) => truthy(evalNode(x, s))),
      NOT: (a, s) => !truthy(evalNode(a[0], s)),
      CONCATENATE: (a, s) => a.map((x) => str(evalNode(x, s))).join(''),
      CONCAT: (a, s) => a.map((x) => str(evalNode(x, s))).join(''),
      UPPER: (a, s) => str(evalNode(a[0], s)).toUpperCase(),
      LOWER: (a, s) => str(evalNode(a[0], s)).toLowerCase(),
      TRIM: (a, s) => str(evalNode(a[0], s)).replace(/\s+/g, ' ').trim(),
      LEN: (a, s) => str(evalNode(a[0], s)).length
    };
    function evalNode(n, sheet) {
      switch (n.t) {
        case 'val': return n.v;
        case 'ref': {
          const { sheet: sh, addr } = splitRef(n.v, sheet);
          return addr.includes(':') ? { range: true, sheet: sh, addr } : cellValue(sh, addr);
        }
        case 'neg': return -num(evalNode(n.x, sheet));
        case 'fn': { const f = FN[n.name.replace(/^_XLFN\./, '')]; if (!f) FAIL('unsupported'); return f(n.args, sheet); }
        case 'bin': {
          const l = evalNode(n.l, sheet), r = evalNode(n.r, sheet);
          switch (n.op) {
            case '+': return num(l) + num(r);
            case '-': return num(l) - num(r);
            case '*': return num(l) * num(r);
            case '/': { const d = num(r); if (!d) FAIL('#DIV/0!'); return num(l) / d; }
            case '^': return Math.pow(num(l), num(r));
            case '&': return str(l) + str(r);
            default: {
              let a = single(l), b = single(r);
              if (typeof a === 'string' || typeof b === 'string') { a = str(a).toLowerCase(); b = str(b).toLowerCase(); }
              else { a = num(a); b = num(b); }
              switch (n.op) { case '=': return a === b; case '<>': return a !== b; case '<': return a < b; case '>': return a > b; case '<=': return a <= b; default: return a >= b; }
            }
          }
        }
      }
      return FAIL('node');
    }

    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      if (!ws) continue;
      let done = 0, failed = 0;
      for (const addr in ws) {
        if (addr[0] === '!') continue;
        const cell = ws[addr];
        if (!pending(cell)) continue;
        try {
          const v = evalCell(name, addr, cell);
          if (typeof v === 'number' && !Number.isFinite(v)) FAIL('#NUM!');
          if (v === null || v === '') { cell.t = 'z'; delete cell.v; delete cell.f; done++; continue; }
          cell.v = v;
          cell.t = typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 's';
          done++;
        } catch (e) {
          if (!(e instanceof FormulaError)) throw e;
          failed++;
        }
      }
      if (done || failed) perSheet[name] = { done, failed };
    }
    return perSheet;
  }

  /* ---------- Is this even a spreadsheet? -------------------------------- */
  function sniff(u8) {
    if (!u8 || !u8.length) return { junk: true, why: 'The file is empty (0 bytes).' };
    const b0 = u8[0], b1 = u8[1];
    if (b0 === 0x50 && b1 === 0x4b) return { text: false };                           // zip: xlsx, xlsm, xlsb, ods
    if (b0 === 0xd0 && b1 === 0xcf) return { text: false };                           // .xls, or a password-protected file
    if (b0 === 0x09 && [0x00, 0x02, 0x04, 0x08].includes(b1)) return { text: false }; // very old .xls
    if ((b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff)) return { text: true }; // UTF-16 text
    const n = Math.min(u8.length, 8192);
    let bad = 0;
    for (let i = 0; i < n; i++) {
      const c = u8[i];
      if (c === 0) return { junk: true };
      if (c < 9 || (c > 13 && c < 32 && c !== 27)) bad++;
    }
    return bad / n > 0.02 ? { junk: true } : { text: true };
  }

  function colLetter(i) {
    let s = '';
    i += 1;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }

  /* ---------- Sheet → grid --------------------------------------------- */
  // A number format that shows only hours / minutes / seconds (a time of day or a duration).
  const timeFormatCache = new Map();
  function timeFormat(z) {
    if (typeof z !== 'string' || z === 'General') return null;
    if (timeFormatCache.has(z)) return timeFormatCache.get(z);
    const bare = z.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi, '');
    const out = !/[hs]/i.test(bare) || /[dy]/i.test(bare) ? null : /\[h+\]|\[m+\]|\[s+\]/i.test(bare) ? 'duration' : 'time';
    timeFormatCache.set(z, out);
    return out;
  }

  function sheetToGrid(ws, XLSX, opts = {}) {
    let minR = Infinity, minC = Infinity, maxR = -1, maxC = -1;
    const cells = [];
    for (const key in ws) {
      if (key[0] === '!') continue;
      const cell = ws[key];
      if (!cell || cell.t === 'z' || cell.t === 'e') continue;
      let v = cell.v;
      if (v === undefined || v === null) continue;
      if (typeof v === 'string') { v = v.replace(/[ \s]+/g, ' ').trim(); if (!v) continue; }
      let dur = false;
      // CSV / text files: keep "1.234,50" or "1,234" as written so the whole column can be
      // read together (the reader would otherwise guess each cell's separators on its own).
      if (opts.textFile && cell.t === 'n' && typeof cell.w === 'string' && (cell.w.includes(',') || /^\s*-?\d{1,3}(\.\d{3})+\s*$/.test(cell.w))) v = cell.w.trim();
      const tf = (cell.t === 'n' || cell.t === 'd') && timeFormat(cell.z);
      if (tf) {
        const serial = v instanceof Date ? (v.getTime() - EXCEL_EPOCH()) / 864e5 : typeof v === 'number' ? v : null;
        if (serial !== null && Number.isFinite(serial)) {
          if (tf === 'duration' || serial >= 1) { v = Math.round(serial * 24 * 100) / 100; dur = true; }
          else {
            const secs = Math.round((serial - Math.floor(serial)) * 86400);
            const hh = Math.floor(secs / 3600) % 24, mm = Math.floor(secs / 60) % 60, ss = secs % 60;
            v = String(hh).padStart(2, '0') + ':' + String(mm).padStart(2, '0') + (ss ? ':' + String(ss).padStart(2, '0') : '');
          }
        }
      } else if (cell.t === 'n' && typeof v === 'number' && cell.z && XLSX.SSF && XLSX.SSF.is_date && XLSX.SSF.is_date(cell.z)) {
        const d = XLSX.SSF.parse_date_code(v);
        if (d && d.y > 1899 && d.y < 2200) v = new Date(d.y, d.m - 1, d.d, d.H || 0, d.M || 0, Math.floor(d.S || 0));
      }
      if (typeof v === 'boolean') v = v ? 'Yes' : 'No';
      let a;
      try { a = XLSX.utils.decode_cell(key); } catch (e) { continue; }
      if (a.r < 0 || a.c < 0) continue;
      const pct = cell.t === 'n' && typeof cell.z === 'string' && cell.z.includes('%');
      cells.push({ r: a.r, c: a.c, v, pct, dur });
      if (a.r < minR) minR = a.r; if (a.r > maxR) maxR = a.r;
      if (a.c < minC) minC = a.c; if (a.c > maxC) maxC = a.c;
    }
    if (!cells.length) return { grid: [], pct: new Set(), dur: new Set(), rowOffset: 0, colOffset: 0, truncated: false };

    let truncated = false;
    if (maxR - minR + 1 > MAX_ROWS) { maxR = minR + MAX_ROWS - 1; truncated = true; }
    if (maxC - minC + 1 > MAX_COLS) { maxC = minC + MAX_COLS - 1; truncated = true; }
    const H = maxR - minR + 1, W = maxC - minC + 1;
    const grid = new Array(H);
    for (let r = 0; r < H; r++) grid[r] = new Array(W).fill(null);
    const pct = new Set(), dur = new Set();
    for (const cell of cells) {
      if (cell.r > maxR || cell.c > maxC) continue;
      grid[cell.r - minR][cell.c - minC] = cell.v;
      if (cell.pct) pct.add(cell.c - minC);
      if (cell.dur) dur.add(cell.c - minC);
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
      // Numbers are not copied: one merged budget shared by 3 rows is still one budget.
      if (isBlank(v) || typeof v === 'number') continue;
      for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
        if (isBlank(grid[r - minR][c - minC])) grid[r - minR][c - minC] = v;
      }
    }
    return { grid, pct, dur, rowOffset: minR, colOffset: minC, truncated };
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

  // Local calendar date (toISOString would shift it a day in UTC+ time zones).
  const pad2 = (n) => String(n).padStart(2, '0');
  const ymd = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const dateLabel = (d) => (d.getDate() === 1 && !d.getHours() && !d.getMinutes() ? `${MON[d.getMonth()]} ${d.getFullYear()}` : ymd(d));

  function rowText(row, max = 140) {
    const parts = row.filter((v) => !isBlank(v)).map((v) => (v instanceof Date ? ymd(v) : String(v)));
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

  const sameRow = (a, b) => a.length === b.length && a.every((v, c) => String(v == null ? '' : v).trim().toLowerCase() === String(b[c] == null ? '' : b[c]).trim().toLowerCase());

  /* A table broken by a few blank rows carries on below them: the next block
     starts with ordinary data in the same columns (or repeats the header). */
  function continues(a, b, grid) {
    if (a.rows.length < 3) return false;
    const first = b.rows[0], frow = grid[first.r];
    const last = a.rows[a.rows.length - 1], lrow = grid[last.r];
    if (first.r - last.r - 1 > 12 || first.info.cnt < 2) return false;
    for (const x of a.rows.slice(0, 30)) if (x.info.cnt === first.info.cnt && sameRow(grid[x.r], frow)) return true; // repeated header
    const texts = frow.filter((v) => isTextCell(v));
    if (texts.length >= 2 && DF.Library && texts.filter((v) => DF.Library.looksLikeHeader(v)).length >= texts.length * 0.5) return false; // a new header
    const aCols = new Set();
    for (const x of a.rows.slice(-10)) grid[x.r].forEach((v, c) => { if (!isBlank(v)) aCols.add(c); });
    let outside = 0, cmp = 0, same = 0;
    frow.forEach((v, c) => {
      if (isBlank(v)) return;
      if (!aCols.has(c)) outside++;
      if (!isBlank(lrow[c])) { cmp++; if (kindOfCell(v) === kindOfCell(lrow[c])) same++; }
    });
    return !outside && cmp >= 2 && same / cmp >= 0.8;
  }

  function joinContinuations(blocks, grid) {
    const out = [];
    for (const b of blocks) {
      const prev = out[out.length - 1];
      if (prev && continues(prev, b, grid)) { prev.rows.push(...b.rows); continue; }
      out.push(b);
    }
    return out;
  }

  /* Tables placed side by side, with an empty column between them. */
  function splitSideBySide(blocks, grid) {
    const out = [];
    for (const b of blocks) {
      const used = new Set();
      for (const x of b.rows) grid[x.r].forEach((v, c) => { if (!isBlank(v)) used.add(c); });
      const cols = [...used].sort((x, y) => x - y);
      const runs = [];
      for (const c of cols) {
        const run = runs[runs.length - 1];
        if (run && c === run[1] + 1) run[1] = c; else runs.push([c, c]);
      }
      const pieces = runs.map(([c0, c1]) => ({ c0, c1, rows: b.rows.filter((x) => { for (let c = c0; c <= c1; c++) if (!isBlank(grid[x.r][c])) return true; return false; }) }));
      // A one-column "Legend" / "Notes" box beside a table.
      pieces.forEach((p) => { const v = p.rows.length && grid[p.rows[0].r][p.c0]; p.legend = p.c0 === p.c1 && typeof v === 'string' && /^(legend|key|notes?|remarks?|codes?)\b/i.test(v.trim()); });
      if (pieces.length < 2 || pieces.some((p) => !p.legend && (p.c1 - p.c0 < 1 || p.rows.length < 2))) { out.push(b); continue; }
      const inPiece = (p) => (c) => c >= p.c0 && c <= p.c1;
      const legends = pieces.filter((p) => p.legend);
      const tables = pieces.filter((p) => !p.legend);
      // Same rows on every side: one table with an empty spacer column, not separate tables.
      const sig = (p) => p.rows.map((x) => x.r).join(',');
      let groups = pieces.map((p) => ({ has: inPiece(p), rows: p.rows, legend: p.legend }));
      if (tables.length > 1 && tables.every((p) => sig(p) === sig(tables[0]))) {
        if (!legends.length) { out.push(b); continue; }
        const tcols = tables.map(inPiece);
        groups = [{ has: (c) => tcols.some((f) => f(c)), rows: tables[0].rows, legend: false }, ...legends.map((p) => ({ has: inPiece(p), rows: p.rows, legend: true }))];
      }
      for (const p of groups) {
        const g = new Array(grid.length);
        const rows = p.rows.map((x) => {
          const row = grid[x.r].map((v, c) => (p.has(c) ? v : null));
          g[x.r] = row;
          return { r: x.r, info: rowInfo(row) };
        });
        out.push({ rows, grid: g, legend: p.legend });
      }
    }
    return out;
  }

  /* Labels with values ("Name: Juan", "Age: 34"): a filled-in form, not a table. */
  function isFormBlock(block, grid) {
    if (block.rows.length < 2) return false;
    const labelled = block.rows.filter((x) => {
      const v = grid[x.r][x.info.first];
      return typeof v === 'string' && v.length <= 40 && /:\s*$/.test(v) && x.info.cnt <= 4;
    }).length;
    return labelled / block.rows.length >= 0.6;
  }

  /* A table that runs sideways: column names down the first column, one record per column. */
  function sidewaysFirstCol(block, grid) {
    const n = block.rows.length;
    if (n < 2 || n > 40 || !DF.Library) return -1;
    const fc = Math.min(...block.rows.map((x) => x.info.first));
    const lc = Math.max(...block.rows.map((x) => x.info.last));
    if (lc - fc < 2) return -1;
    const labels = block.rows.map((x) => grid[x.r][fc]);
    if (!labels.every(isTextCell)) return -1;
    if (new Set(labels.map((v) => v.trim().toLowerCase())).size !== n) return -1;
    const rowKinds = [];
    for (const x of block.rows) {
      const ks = {};
      let k = 0;
      for (let c = fc + 1; c <= lc; c++) { const t = kindOfCell(grid[x.r][c]); if (t) { ks[t] = (ks[t] || 0) + 1; k++; } }
      if (k < 2) return -1;
      const top = Object.entries(ks).sort((p, q) => q[1] - p[1])[0];
      if (top[1] / k < 0.85) return -1;
      rowKinds.push(top[0]);
    }
    if (new Set(rowKinds).size < 2) return -1;
    let mixed = 0, total = 0;
    for (let c = fc + 1; c <= lc; c++) {
      const ks = new Set(block.rows.slice(1).map((x) => kindOfCell(grid[x.r][c])).filter(Boolean));
      if (!ks.size) continue;
      total++;
      if (ks.size > 1) mixed++;
    }
    if (!total || mixed / total < 0.5) return -1;
    const named = labels.filter((l) => DF.Library.looksLikeHeader(l)).length;
    return named / n >= 0.34 ? fc : -1;
  }

  function turnSideways(block, grid, fc) {
    const lc = Math.max(...block.rows.map((x) => x.info.last));
    const tgrid = [];
    for (let c = fc; c <= lc; c++) tgrid.push(block.rows.map((x) => grid[x.r][c]));
    const rows = tgrid.map((row, j) => ({ r: j, info: rowInfo(row) })).filter((x) => x.info.cnt);
    return { block: { rows }, grid: tgrid };
  }

  /* Header cells: text, or a run of years ("2022 2023 2024") or month dates
     ("Jan-26 Feb-26") sitting over ordinary numbers. */
  const isPeriodCell = (v) => isYearCell(v) || v instanceof Date;
  function headerCells(block, idx, grid) {
    const { r, info } = block.rows[idx];
    const row = grid[r];
    const yearCols = new Set();
    const keys = new Set();
    let other = 0;
    row.forEach((v, c) => {
      if (isBlank(v) || isTextCell(v)) return;
      if (isPeriodCell(v)) { yearCols.add(c); keys.add(+v); } else other++;
    });
    if (keys.size >= 2 && !other) {
      let below = 0;
      for (const b of block.rows.slice(idx + 1, idx + 6)) for (const c of yearCols) { const w = grid[b.r][c]; if (!isBlank(w) && !isPeriodCell(w)) below++; }
      if (below >= 2) return { count: info.text + yearCols.size, yearCols };
    }
    return { count: info.text, yearCols: new Set() };
  }
  const UNIT_CELL = /^\(.*\)$|^\[.*\]$|^in\s+\S+$/i;

  /* ---------- Header detection ------------------------------------------ */
  function scoreHeader(block, idx, grid, width) {
    const { r, info } = block.rows[idx];
    if (info.cnt < Math.min(2, width)) return -Infinity;
    const row = grid[r];
    const fill = info.cnt / width;
    const hc = headerCells(block, idx, grid);
    const strRatio = hc.count / info.cnt;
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
        if ((isTextCell(row[c]) || hc.yearCols.has(c)) && !isTextCell(brow[c])) diff++;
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

    // Pure text blurbs (titles, instructions) — not a table. A merged title spread over
    // several cells is still one piece of text.
    const multi = block.rows.filter((x) => x.info.cnt >= 2 && x.info.distinct >= 2).length;
    if (multi === 0 && (block.rows.length < 3 || block.rows.some((x) => x.info.avgLen > 30))) {
      for (const x of block.rows) slag.push({ row: x.r + ctx.rowOffset + 1, text: rowText(grid[x.r]), reason: 'Title / instruction text' });
      return { table: null, slag };
    }

    // A legend / key box beside a table.
    if (block.legend) {
      for (const x of block.rows) slag.push({ row: x.r + ctx.rowOffset + 1, text: rowText(grid[x.r]), reason: 'Legend / notes beside the table' });
      return { table: null, slag };
    }

    // A filled-in form (labels with values) is not a table.
    if (isFormBlock(block, grid)) {
      ctx.formLike = true;
      for (const x of block.rows) slag.push({ row: x.r + ctx.rowOffset + 1, text: rowText(grid[x.r]), reason: 'Form field (a label with its value), not a table' });
      return { table: null, slag };
    }

    // A table that runs sideways is turned the right way first.
    if (!ctx.sideways) {
      const fc = sidewaysFirstCol(block, grid);
      if (fc >= 0) {
        const t = turnSideways(block, grid, fc);
        const res = detectTable(t.block, t.grid, sheetName, tableNo, { ...ctx, sideways: true, rowOffset: 0, colOffset: 0, pct: new Set(), dur: new Set() });
        if (res.table) {
          // "Rows" are columns in the file now: number them by column letter.
          res.table.rowNumbers = res.table.rowNumbers.map((n) => colLetter(fc + n - 1 + ctx.colOffset));
          res.table.headerRow = null;
          res.table.notes = [...(res.table.notes || []), { text: `Column names ran down column ${colLetter(fc + ctx.colOffset)}`, reason: 'This table was sideways, so it was turned the right way' }];
          return { table: res.table, slag: [] };
        }
      }
    }

    // Find header row among the first rows of the block.
    let best = -1, bestScore = -Infinity;
    const scan = Math.min(block.rows.length, 30);
    for (let i = 0; i < scan; i++) {
      const s = scoreHeader(block, i, grid, width);
      if (s > bestScore) { bestScore = s; best = i; }
    }

    // A merged group header ("Actual | Actual | Target | Target") sits above a row of
    // years or dates: the lower row holds the column names.
    if (best >= 0 && best + 1 < block.rows.length) {
      const cur = block.rows[best].info;
      if (cur.text === cur.cnt && cur.distinct < cur.cnt && headerCells(block, best + 1, grid).yearCols.size >= 2) best++;
    }

    let headerIdx = best;
    let hasHeader = true;
    if (best < 0) { hasHeader = false; headerIdx = -1; }
    else {
      const hi = block.rows[best].info;
      if (headerCells(block, best, grid).count / hi.cnt < 0.5) hasHeader = false; // mostly numbers → no header row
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
      headers = cols.map((c) => (isBlank(headerRow[c]) ? '' : String(headerRow[c] instanceof Date ? dateLabel(headerRow[c]) : headerRow[c]).trim()));
      if (headerIdx > 0) {
        const above = block.rows[headerIdx - 1];
        const arow = grid[above.r];
        const ai = above.info;
        const covers = cols.filter((c) => !isBlank(arow[c])).length;
        const unitsRow = headers.filter(Boolean).length >= 1 && headers.every((h) => !h || UNIT_CELL.test(h));
        if (unitsRow && ai.text === ai.cnt && ai.cnt >= headers.filter(Boolean).length) {
          // "Weight" over "(kg)" → "Weight (kg)"
          headers = headers.map((h, i) => {
            const top = isBlank(arow[cols[i]]) ? '' : String(arow[cols[i]]).trim();
            return top && h ? `${top} ${h}` : top || h;
          });
          const s = slag.find((x) => x._idx === headerIdx - 1);
          if (s) s.reason = 'Column names (joined with the units row under them)';
        } else if (ai.cnt >= 2 && ai.text === ai.cnt && ai.distinct >= 2 && ai.distinct < ai.cnt && covers >= cols.length * 0.4) {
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
    // Durations (e.g. 1:30 shown as [h]:mm) are turned into hours.
    if (ctx.dur && ctx.dur.size) headers = headers.map((h, i) => (ctx.dur.has(cols[i]) && !/hour|\bhrs?\b/i.test(h) ? `${h} (hours)` : h));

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
      // Only the label of a totals row is text: "Total for HR | | 63,000" yes, "Ana | Total Gym | 2" no.
      const onlyLabel = filled.filter(isTextCell).length === 1;
      const isTotalWord = (t) => /^(grand\s*total|sub-?\s*total|totals?|overall(\s*total)?|sum|kabuuan)\s*[:.\-]?\s*$/i.test(t.trim()) ||
        (DF.Library.TOTAL_ROW_RE.test(t.trim()) && onlyLabel && filled.length < cols.length * 0.8) ||
        // "HR Subtotal", "Cebu Total" (what Excel's Data › Subtotal writes)
        (t.trim().length <= 50 && /\S\s+(sub-?\s*total|totals?)\s*[:.\-]?\s*$/i.test(t.trim()) && onlyLabel);
      if (firstTexts.some(isTotalWord) && filled.some((v) => isNumberLike(v))) {
        slag.push({ row: excelRow, text: rowText(row), reason: 'Totals row (totals are worked out again from the data)' });
        continue;
      }

      if (filled.length === 1 && typeof filled[0] === 'string' && /^(page|pahina)\s*\d+(\s*(of|\/)\s*\d+)?$/i.test(filled[0].trim())) {
        slag.push({ row: excelRow, text: rowText(row), reason: 'Page number' });
        continue;
      }

      // single-cell rows: notes, signatures or section labels
      if (filled.length === 1 && cols.length >= 3) {
        const v = filled[0];
        const s = String(v instanceof Date ? ymd(v) : v);
        if (isTotalWord(s)) { slag.push({ row: excelRow, text: rowText(row), reason: 'Totals row (totals are worked out again from the data)' }); continue; }
        if (/^(page|pahina)\s*\d+(\s*(of|\/)\s*\d+)?$/i.test(s.trim())) { slag.push({ row: excelRow, text: rowText(row), reason: 'Page number' }); continue; }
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

    // Summary rows at the bottom ("Average", "Highest", "Lowest"): worked out again from the data.
    const SUMMARY_RE = /^(average|avg\.?|mean|median|highest|lowest|max(imum)?|min(imum)?|count|std\.?\s*dev\.?|standard deviation|range)\s*[:.\-]?\s*$/i;
    while (rows.length > 1) {
      const last = rows[rows.length - 1].vals;
      const texts = last.filter(isTextCell);
      if (!(texts.length === 1 && SUMMARY_RE.test(texts[0].trim()) && last.some((v) => !isBlank(v) && !isTextCell(v)))) break;
      rows.pop();
      slag.push({ row: rowNumbers.pop(), text: rowText(last), reason: 'Summary row (average / highest / lowest are worked out again)' });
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
      droppedEmpty,
      notes: []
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
    const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    const kind = sniff(bytes);
    if (kind.junk) throw new Error(kind.why || "This file isn't a spreadsheet (its contents look like a different kind of file). Try .xlsx, .xls, .csv or .ods.");
    let wb;
    try {
      wb = XLSX.read(bytes, { type: 'array', cellDates: true, cellNF: true, cellText: !!kind.text, dense: false, cellFormula: true, sheetStubs: !kind.text });
    } catch (e) {
      const msg = String(e && e.message || e);
      if (/password|encrypt/i.test(msg)) throw new Error('This workbook is password-protected. Remove the password in Excel and feed it again.');
      throw new Error('This file could not be read as a spreadsheet. (' + msg.slice(0, 120) + ')');
    }
    return parseBook(wb, fileName, XLSX, { textFile: !!kind.text });
  }

  /**
   * Find the tables in a workbook that is already open. Word and PDF files are
   * turned into a workbook first (see documents.js) and then come through here,
   * so they get exactly the same clean-up as spreadsheets.
   */
  function parseBook(wb, fileName, XLSXlib, opts = {}) {
    const XLSX = XLSXlib || root.XLSX;
    let formulas = {};
    try { formulas = computeFormulas(wb, XLSX); } catch (e) { formulas = {}; }
    const out = { fileName, sheets: [], tables: [], formLike: false, hiddenSkipped: [] };
    const hiddenSheets = [];
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      const sheet = { name, tables: [], slag: [], truncated: false, empty: false, hidden: false };
      try {
        const meta = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets.find((s) => s.name === name);
        if (meta && meta.Hidden) sheet.hidden = true;
        if (!ws) { sheet.empty = true; out.sheets.push(sheet); continue; }
        const { grid, pct, dur, rowOffset, colOffset, truncated } = sheetToGrid(ws, XLSX, { textFile: !!opts.textFile });
        sheet.truncated = truncated;
        if (!grid.length) { sheet.empty = true; if (!sheet.hidden) out.sheets.push(sheet); continue; }
        const ctx = { rowOffset, colOffset, pct, dur };
        const blocks = splitSideBySide(joinContinuations(splitBlocks(grid), grid), grid);
        let no = 0;
        for (const block of blocks) {
          const { table, slag } = detectTable(block, block.grid || grid, name, no + 1, ctx);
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
          const f = formulas[name];
          if (f && f.done) sheet.tables[0].notes.push({ text: `${f.done} formula result${f.done === 1 ? '' : 's'} worked out by DataFurnace`, reason: "The file kept the formulas but not their results (it was made by a program, not saved in Excel)" });
          if (f && f.failed) sheet.tables[0].notes.push({ text: `${f.failed} formula${f.failed === 1 ? '' : 's'} could not be worked out and ${f.failed === 1 ? 'is' : 'are'} left blank`, reason: 'Open the file in Excel and save it, then feed it again to include them' });
        }
        if (ctx.formLike) out.formLike = true;
      } catch (e) {
        sheet.error = String(e && e.message || e);
      }
      // Hidden sheets are usually lookup lists or helpers: leave them out when other sheets have tables.
      if (sheet.hidden) { if (sheet.tables.length) hiddenSheets.push(sheet); continue; }
      out.sheets.push(sheet);
      out.tables.push(...sheet.tables);
    }
    if (!out.tables.length && hiddenSheets.length) {
      for (const s of hiddenSheets) { out.sheets.push(s); out.tables.push(...s.tables); }
    } else if (hiddenSheets.length) {
      out.hiddenSkipped = hiddenSheets.map((s) => s.name);
      out.tables[0].notes.push({ text: `Hidden sheet${hiddenSheets.length === 1 ? '' : 's'}: ${out.hiddenSkipped.join(', ')}`, reason: 'Hidden sheets were left out (they are usually lookup lists or helpers)' });
    }
    return out;
  }

  DF.Parser = { parseWorkbook, parseBook, colLetter, isBlank, _sheetToGrid: sheetToGrid, _splitBlocks: splitBlocks, _parseFormula: parseFormula, _computeFormulas: computeFormulas };
})(typeof window !== 'undefined' ? window : globalThis);
