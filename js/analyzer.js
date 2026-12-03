/* ==========================================================================
   DataFurnace — Assayer (analysis engine)
   Takes a smelted table and works out: column types and roles, purified
   values, statistics, totals, the ore type, and which castings (charts)
   best explain the data.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});
  const L = () => DF.Library;
  const AC = () => DF.Autocorrect;

  const isBlank = (v) => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
  const BLANK_LABEL = '(blank)';

  /* ======================================================================
     Formatting
     ====================================================================== */
  const Fmt = {
    number(v, digits = 2) {
      if (v === null || v === undefined || Number.isNaN(v)) return '—';
      const abs = Math.abs(v);
      const d = abs >= 1000 || Number.isInteger(v) ? 0 : abs >= 1 ? Math.min(digits, 2) : Math.min(4, digits + 1);
      return v.toLocaleString(undefined, { maximumFractionDigits: d });
    },
    compact(v) {
      if (v === null || v === undefined || Number.isNaN(v)) return '—';
      const abs = Math.abs(v);
      const units = [[1e12, 'T'], [1e9, 'B'], [1e6, 'M'], [1e3, 'K']];
      for (const [n, u] of units) if (abs >= n) return (v / n).toFixed(abs / n >= 100 ? 0 : 1).replace(/\.0$/, '') + u;
      return Fmt.number(v);
    },
    value(v, format, compact = false) {
      if (v === null || v === undefined || Number.isNaN(v)) return '—';
      const f = format || {};
      if (f.type === 'percent') return (v * 100).toLocaleString(undefined, { maximumFractionDigits: 1 }) + '%';
      const body = compact ? Fmt.compact(v) : Fmt.number(v);
      if (f.type === 'currency' && f.symbol) return (v < 0 ? '-' : '') + f.symbol + body.replace(/^-/, '');
      return body;
    },
    date(d, grain = 'day') {
      if (!(d instanceof Date) || isNaN(d)) return '—';
      if (grain === 'year') return String(d.getFullYear());
      if (grain === 'month') return d.toLocaleDateString(undefined, { month: 'short', year: 'numeric' });
      return d.toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' });
    },
    pct(v) { return (v * 100).toLocaleString(undefined, { maximumFractionDigits: 1 }) + '%'; },
    plural(n, word, plural) { return `${Fmt.number(n)} ${n === 1 ? word : plural || word + 's'}`; }
  };
  DF.Fmt = Fmt;

  /* ======================================================================
     Value parsing
     ====================================================================== */
  const CURRENCY_RE = /(₱|php|\$|usd|€|eur|£|gbp|¥|jpy|₹|inr|rs\.?)/i;
  const SYMBOLS = { '₱': '₱', php: '₱', $: '$', usd: '$', '€': '€', eur: '€', '£': '£', gbp: '£', '¥': '¥', jpy: '¥', '₹': '₹', inr: '₹', rs: '₹', 'rs.': '₹' };

  /* "1.234,50" / "750,25" style (comma for decimals) — decided per column, since
     "1,234" alone could be either. True only with clear evidence and none against. */
  function commaDecimals(raw) {
    let eu = 0, us = 0;
    for (const v of raw) {
      if (typeof v !== 'string') continue;
      const s = v.replace(CURRENCY_RE, '').replace(/[\s()%\-−‒–﹣－]/g, '');
      if (/^\d{1,3}(\.\d{3})+,\d+$|^\d+,\d{1,2}$|^\d+,\d{4,}$|^\d{1,3}(\.\d{3}){2,}$/.test(s)) eu++;
      else if (/^\d{1,3}(,\d{3})+\.\d+$|^\d+\.\d{1,2}$|^\d+\.\d{4,}$|^\d{1,3}(,\d{3}){2,}$/.test(s)) us++;
    }
    return eu > 0 && us === 0;
  }

  const MULT = { k: 1e3, m: 1e6, mn: 1e6, b: 1e9, bn: 1e9 };
  const reEsc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

  /* A unit shared by a column ("12 kg", "5 pcs") or short amounts ("1.5M", "900K").
     Returns { unit: 'kg' | 'mult', count } for the most common one, or null. */
  function unitOf(raw) {
    const tally = new Map();
    for (const v of raw) {
      if (typeof v !== 'string') continue;
      const s = v.trim();
      let u = null;
      if (/^[-(]?\d[\d.,]*(K|M|B|k|bn|mn)\)?$/.test(s)) u = 'mult';
      else {
        const m = s.match(/^[-(]?\d[\d.,\s]*\)?\s*([A-Za-z]{1,6}|sq\.?\s?m)\.?$/);
        if (m && !/^(php|usd|eur|gbp|jpy|inr|rs|cr|dr|am|pm)$/i.test(m[1])) u = m[1].toLowerCase();
      }
      if (u) tally.set(u, (tally.get(u) || 0) + 1);
    }
    const top = [...tally].sort((a, b) => b[1] - a[1])[0];
    return top ? { unit: top[0], count: top[1] } : null;
  }

  function parseNumber(v, eu, unit) {
    if (typeof v === 'number') return Number.isFinite(v) ? { n: v } : null;
    if (typeof v !== 'string') return null;
    // The real minus sign (−), dashes and full-width minus count as a minus (PDFs and Word use them).
    let s = v.trim().replace(/[−‒–﹣－]/g, '-');
    if (!s || s.length > 30) return null;
    let mult = 1;
    if (unit === 'mult') {
      const mm = s.match(/^(.*\d\)?)\s*(k|m|b|bn|mn)$/i);
      if (mm) { s = mm[1]; mult = MULT[mm[2].toLowerCase()]; }
    } else if (unit) s = s.replace(new RegExp('\\s*' + reEsc(unit) + '\\.?$', 'i'), '');
    let cur = null;
    const cm = s.match(CURRENCY_RE);
    if (cm) { cur = SYMBOLS[cm[1].toLowerCase()] || cm[1]; s = s.replace(CURRENCY_RE, ''); }
    let neg = false;
    if (/^\(.*\)$/.test(s.trim())) { neg = true; s = s.trim().slice(1, -1); }
    s = s.replace(/\s/g, '');
    let pct = false;
    if (s.endsWith('%')) { pct = true; s = s.slice(0, -1); }
    if (s.startsWith('-')) { neg = !neg; s = s.slice(1); }
    else if (s.endsWith('-')) { neg = !neg; s = s.slice(0, -1); } // "1,200.00-" (accounting exports)
    if (eu) {
      if (!/^(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$/.test(s)) return null;
      s = s.replace(/\./g, '').replace(',', '.');
    } else if (!/^(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$|^\.\d+$/.test(s)) return null;
    let n = parseFloat(s.replace(/,/g, ''));
    if (!Number.isFinite(n)) return null;
    if (neg) n = -n;
    if (pct) n = n / 100;
    n *= mult;
    return { n, pct, cur };
  }

  const MONTH_IDX = (() => {
    const m = {};
    ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december']
      .forEach((name, i) => { m[name] = i; m[name.slice(0, 3)] = i; });
    // Filipino and Spanish month names
    [['enero'], ['pebrero', 'febrero'], ['marso', 'marzo'], ['abril'], ['mayo'], ['hunyo', 'junio'], ['hulyo', 'julio'], ['agosto'],
      ['setyembre', 'septiyembre', 'septiembre', 'setiembre'], ['oktubre', 'octubre'], ['nobyembre', 'noviembre'], ['disyembre', 'diciembre']]
      .forEach((names, i) => names.forEach((name) => { m[name] = i; }));
    m.sept = 8;
    return m;
  })();
  const validDate = (y, mo, d) => {
    if (y < 100) y += y < 50 ? 2000 : 1900;
    if (y < 1900 || y > 2200 || mo < 0 || mo > 11 || d < 1 || d > 31) return null;
    const dt = new Date(y, mo, d);
    return dt.getMonth() === mo ? dt : null;
  };

  function parseDate(v) {
    if (v instanceof Date) return isNaN(v) ? null : v;
    if (typeof v !== 'string') return null;
    const s = v.trim().toLowerCase().replace(/,/g, ' ').replace(/\s+/g, ' ');
    if (s.length < 6 || s.length > 32) return null;
    let m;
    if ((m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ t].*)?$/))) return validDate(+m[1], +m[2] - 1, +m[3]);
    if ((m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?: .*)?$/))) {
      let a = +m[1], b = +m[2];
      return a > 12 ? validDate(+m[3], b - 1, a) : validDate(+m[3], a - 1, b);
    }
    if ((m = s.match(/^([a-z]{3,11})\.? (\d{1,2})(?:st|nd|rd|th)? (\d{4})$/)) && m[1] in MONTH_IDX) return validDate(+m[3], MONTH_IDX[m[1]], +m[2]);
    if ((m = s.match(/^(\d{1,2})(?:st|nd|rd|th)? ([a-z]{3,11})\.? (\d{4})$/)) && m[2] in MONTH_IDX) return validDate(+m[3], MONTH_IDX[m[2]], +m[1]);
    if ((m = s.match(/^([a-z]{3,11})\.?[ -](\d{4})$/)) && m[1] in MONTH_IDX) return validDate(+m[2], MONTH_IDX[m[1]], 1);
    if ((m = s.match(/^(\d{1,2})[-/ ]([a-z]{3})[-/ ](\d{2,4})$/)) && m[2] in MONTH_IDX) return validDate(+m[3], MONTH_IDX[m[2]], +m[1]);
    return null;
  }

  // 20260201 → 1 Feb 2026 (or null when it isn't a real date)
  function ymdNumber(n) {
    if (!Number.isInteger(n) || n < 19000101 || n > 21001231) return null;
    return validDate(Math.floor(n / 10000), Math.floor(n / 100) % 100 - 1, n % 100);
  }

  function serialToDate(n) {
    // Excel serial (1900 system)
    const ms = Math.round((n - 25569) * 86400 * 1000);
    const d = new Date(ms);
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }

  // Local calendar date: toISOString() would show the day before in UTC+ time zones.
  const ymd = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const cellText = (v) => (v instanceof Date ? ymd(v) : String(v).trim());

  /* ======================================================================
     Column profiling
     ====================================================================== */
  const MEASURE_ROLES = ['currency', 'quantity', 'percent', 'age', 'numeric'];
  const DIM_ROLES = ['category', 'location', 'status', 'gender', 'boolean', 'year'];
  const AVG_HINT = /(score|grade|rating|average|\bavg\b|mean|\brate\b|gpa|temperature|bmi|weight|height|%|percent|ratio|price|unit cost)/i;

  // Words people type where a number is missing: they don't make a number column text.
  const MISSING_RE = /^(n\/?a|n\.a\.?|none|nil|null|-+|—|–|absent|tba|tbd|not available|no data|unknown|#n\/a|#div\/0!|#value!|#ref!|#name\?|#num!|#null!|\?+)$/i;

  function detectType(header, raw, pctHint) {
    let num = 0, date = 0, text = 0, curCount = 0, pctCount = 0, n = 0, missing = 0, lead0 = 0;
    const curSyms = {};
    const eu = commaDecimals(raw);
    for (const v of raw) {
      if (isBlank(v)) continue;
      n++;
      if (v instanceof Date) { date++; continue; }
      const p = parseNumber(v, eu);
      if (p) {
        num++;
        if (p.cur) { curCount++; curSyms[p.cur] = (curSyms[p.cur] || 0) + 1; }
        if (p.pct) pctCount++;
        if (typeof v === 'string' && /^0\d/.test(v.trim())) lead0++; // 01000, 0917...: a code, not an amount
        continue;
      }
      if (typeof v === 'string' && parseDate(v)) { date++; continue; }
      if (typeof v === 'string' && MISSING_RE.test(v.trim())) { missing++; continue; }
      text++;
    }
    if (!n) return { type: 'empty', n };
    const symbol = Object.entries(curSyms).sort((a, b) => b[1] - a[1])[0];
    const info = { n, num, date, text, missing, eu, symbol: symbol ? symbol[0] : null, pct: pctHint || pctCount / n > 0.5 };
    const known = n - missing; // cells that hold a real value
    if (lead0 && lead0 >= Math.max(1, num * 0.2) && num / Math.max(1, known) >= 0.85) return { ...info, type: 'text', code: true };
    if (known && num / known >= 0.85 && (num >= 2 || !missing)) return { ...info, type: 'number' };
    // "12 kg", "5 pcs", "1.5M": numbers sharing one unit
    const u = known && num / known < 0.85 ? unitOf(raw) : null;
    if (u && u.count >= 2 && (u.count + num) / known >= 0.85) {
      const ok = raw.filter((v) => !isBlank(v) && !(typeof v === 'string' && MISSING_RE.test(v.trim()))).every((v) => parseNumber(v, eu, u.unit));
      if (ok) return { ...info, num: known, unit: u.unit, type: 'number' };
    }
    if (known && date / known >= 0.8 && (date >= 2 || !missing)) return { ...info, type: 'date' };
    if (known && (date + num) / known >= 0.9 && date > num) return { ...info, type: 'date' };
    return { ...info, text: text + missing, type: 'text' };
  }

  function roleFor(header, type, values, info) {
    const Lib = L();
    const h = String(header).toLowerCase();
    const nonEmpty = values.filter((v) => v !== null);
    const n = nonEmpty.length;
    const uniq = new Set(nonEmpty.map((v) => (v instanceof Date ? +v : typeof v === 'string' ? v.toLowerCase() : v))).size;
    const uniqRatio = n ? uniq / n : 0;

    if (type === 'date') return 'date';
    if (type === 'number') {
      const ints = nonEmpty.every((v) => Number.isInteger(v));
      const hr = Lib.roleFromHeader(header, ['contact', 'age', 'percent', 'year', 'id', 'currency', 'quantity']);
      if (hr === 'contact' || (ints && nonEmpty.length && nonEmpty.every((v) => v >= 9e8 && v < 1e13) && /(phone|mobile|contact|cel)/.test(h))) return 'contact';
      if (hr === 'id' && (uniqRatio > 0.9 || ints)) return 'id';
      if (ints && n >= 3) {
        // 1,2,3,... row numbering
        const sorted = [...nonEmpty].sort((a, b) => a - b);
        let seq = true;
        for (let i = 1; i < sorted.length; i++) if (sorted[i] - sorted[i - 1] !== 1) { seq = false; break; }
        if (seq && sorted[0] <= 1 && uniqRatio === 1 && !hr) return 'id';
      }
      if ((hr === 'year' || /^(year|yr)$/i.test(h.trim())) && ints && nonEmpty.every((v) => v >= 1900 && v <= 2200)) return 'year';
      if (!hr && ints && n > 1 && nonEmpty.every((v) => v >= 1950 && v <= 2100) && uniq <= 30) return 'year';
      if (hr === 'percent' || info.pct) return 'percent';
      if (hr === 'age' && nonEmpty.every((v) => v >= 0 && v < 130)) return 'age';
      if (hr === 'currency' || info.symbol) return 'currency';
      if (hr === 'quantity') return 'quantity';
      if (hr === 'id' && uniqRatio > 0.8) return 'id';
      // Low-cardinality small integers (ratings 1–5, grade levels) behave like categories too,
      // but they still sum/average sensibly, so keep them as measures.
      return 'numeric';
    }
    // text
    const strs = nonEmpty.map(String);
    const lower = strs.map((s) => s.toLowerCase().trim());
    const avgLen = strs.reduce((a, s) => a + s.length, 0) / Math.max(1, n);
    const hr = Lib.roleFromHeader(header);
    const genderish = lower.filter((s) => s.replace(/\.$/, '') in Lib.GENDER_MAP).length / Math.max(1, n);
    if (hr === 'gender' || (genderish > 0.8 && uniq <= 8)) return 'gender';
    const boolish = lower.filter((s) => s in Lib.BOOLEAN_MAP).length / Math.max(1, n);
    if (boolish > 0.85 && uniq <= 6) return 'boolean';
    if (hr === 'contact' || strs.filter((s) => /@.+\./.test(s) || /^\+?[\d\s()-]{9,}$/.test(s)).length / Math.max(1, n) > 0.7) return 'contact';
    if (hr === 'id' && uniqRatio > 0.85) return 'id';
    if (hr === 'name' && uniqRatio > 0.5) return 'name';
    if (!hr && uniqRatio > 0.9 && n > 15 && strs.filter((s) => /^[A-Za-z][A-Za-z.'-]+(,)?\s+[A-Za-z][A-Za-z.' -]+$/.test(s)).length / n > 0.8) return 'name';
    if (avgLen > 60) return 'text';
    const maxCats = Math.max(25, Math.min(250, n * 0.6));
    if (hr === 'location' && uniq <= Math.max(maxCats, 60)) return 'location';
    if (hr === 'status' && uniq <= maxCats) return 'status';
    if (hr === 'year' && strs.filter((s) => /\b(19|20)\d{2}\b|^(fy|sy|cy)\b/i.test(s)).length / Math.max(1, n) >= 0.6) return 'year';
    if (uniq <= maxCats && (uniqRatio < 0.8 || n < 12)) return hr === 'location' ? 'location' : hr === 'status' ? 'status' : 'category';
    if (hr === 'id' || /^[A-Z0-9-]{4,}$/.test(strs[0] || '') && uniqRatio > 0.9) return 'id';
    return hr === 'name' ? 'name' : 'text';
  }

  const kindOf = (role) => (MEASURE_ROLES.includes(role) ? 'measure' : DIM_ROLES.includes(role) ? 'dimension' : role === 'date' ? 'time' : 'identity');

  const ROLE_LABEL = {
    currency: 'Money', quantity: 'Quantity', percent: 'Percentage', age: 'Age', numeric: 'Number', category: 'Category',
    location: 'Location', status: 'Status', gender: 'Gender', boolean: 'Yes / No', year: 'Year', date: 'Date', id: 'Identifier',
    name: 'Name', contact: 'Contact', text: 'Free text', empty: 'Empty'
  };

  /* Natural order for ordinal dimensions (months, weekdays, ratings, years). */
  function ordinalOrder(labels) {
    const Lib = L();
    const low = labels.map((l) => String(l).toLowerCase().trim());
    const tryList = (list) => (low.every((x) => x === BLANK_LABEL || list.includes(x)) ? labels.slice().sort((a, b) => list.indexOf(String(a).toLowerCase().trim()) - list.indexOf(String(b).toLowerCase().trim())) : null);
    let r = tryList(Lib.MONTHS) || tryList(Lib.MONTHS_SHORT) || tryList(Lib.WEEKDAYS);
    if (r) return r;
    for (const set of Lib.ORDINAL_SETS) { r = tryList(set); if (r) return r; }
    if (low.every((x) => x === BLANK_LABEL || /^-?\d+(\.\d+)?$/.test(x))) return labels.slice().sort((a, b) => parseFloat(a) - parseFloat(b));
    // ranges like "18-35", "0 - 17", "60+"
    if (low.every((x) => x === BLANK_LABEL || /^\d+\s*(-|–|to)\s*\d+$|^\d+\s*\+$|^(below|under|above|over)\s*\d+$/.test(x))) {
      return labels.slice().sort((a, b) => (parseInt(String(a).match(/\d+/)) || 0) - (parseInt(String(b).match(/\d+/)) || 0));
    }
    return null;
  }

  /* ======================================================================
     Main analysis
     ====================================================================== */
  function analyze(table, options = {}) {
    const rejected = options.rejected || new Set();
    const rows = table.rows;
    const nRows = rows.length;
    const corrections = [];

    // 1) Header purification
    const headers = table.headers.map((h, i) => {
      const fx = AC().fixHeader(h);
      if (fx.changed) {
        const id = `h|${i}`;
        const applied = !rejected.has(id);
        corrections.push({ id, kind: 'header', column: h, from: h, to: fx.text, count: 1, reason: 'Typo in column name', applied });
        return applied ? fx.text : h;
      }
      return h;
    });

    // 2) Columns
    const columns = headers.map((header, ci) => {
      let raw = rows.map((r) => r[ci]);
      const info = detectType(header, raw, table.pctCols && table.pctCols.has(ci));
      let type = info.type;
      // The shared unit goes into the column name: "Weight" → "Weight (kg)"
      if (info.unit && info.unit !== 'mult' && !header.toLowerCase().includes(info.unit)) header = `${header} (${info.unit})`;

      // Excel serial numbers (46000) or 20260201-style numbers in a date-named column
      if (type === 'number' && L().roleFromHeader(header) === 'date') {
        const nums = raw.filter((v) => !isBlank(v)).map((v) => parseNumber(v)).filter(Boolean).map((p) => p.n);
        if (nums.length && nums.every((n) => n > 20000 && n < 80000)) type = 'date-serial';
        else if (nums.length && nums.every((n) => ymdNumber(n))) type = 'date-ymd';
      }

      // Typed values
      let values;
      if (type === 'date-ymd') { values = raw.map((v) => { if (isBlank(v)) return null; const p = parseNumber(v); return p ? ymdNumber(p.n) : null; }); type = 'date'; }
      else if (type === 'number') values = raw.map((v) => { if (isBlank(v)) return null; const p = parseNumber(v, info.eu, info.unit); return p ? p.n : null; });
      else if (type === 'date') values = raw.map((v) => (isBlank(v) ? null : parseDate(v instanceof Date ? v : String(v))));
      else if (type === 'date-serial') { values = raw.map((v) => { if (isBlank(v)) return null; const p = parseNumber(v); return p ? serialToDate(p.n) : null; }); type = 'date'; }
      else if (type === 'empty') values = raw.map(() => null);
      else values = raw.map((v) => (isBlank(v) ? null : cellText(v).replace(/\s+/g, ' ')));

      const role = type === 'empty' ? 'empty' : roleFor(header, type, values, info);
      return { index: ci, header, originalHeader: table.headers[ci], type, role, values, symbol: info.symbol, rawTextValues: type === 'text' ? values : null };
    });

    // 3) Value purification for category-like text columns
    for (const col of columns) {
      if (col.type !== 'text' || !['gender', 'boolean', 'category', 'status', 'location', 'year'].includes(col.role)) continue;
      const list = AC().clusterValues(col.values, col.role);
      if (!list.length) continue;
      const map = new Map();
      for (const c of list) {
        const id = `v|${col.index}|${c.from}`;
        const applied = !rejected.has(id);
        corrections.push({ id, kind: 'value', column: col.header, from: c.from, to: c.to, count: c.count, reason: c.reason, applied });
        if (applied) map.set(c.from, c.to);
      }
      if (map.size) {
        col.correctedRows = new Set();
        col.values = col.values.map((v, ri) => {
          if (v !== null && map.has(v)) { col.correctedRows.add(ri); return map.get(v); }
          return v;
        });
      }
    }

    // 4) Stats per column
    for (const col of columns) {
      col.kind = kindOf(col.role);
      col.roleLabel = ROLE_LABEL[col.role] || col.role;
      const nonEmpty = col.values.filter((v) => v !== null);
      col.filled = nonEmpty.length;
      col.missing = nRows - nonEmpty.length;
      col.fillRate = nRows ? nonEmpty.length / nRows : 0;
      const keyOf = (v) => (v instanceof Date ? +v : typeof v === 'string' ? v.toLowerCase() : v);
      col.unique = new Set(nonEmpty.map(keyOf)).size;
      col.format = col.role === 'percent' ? { type: 'percent' } : col.role === 'currency' ? { type: 'currency', symbol: col.symbol || '' } : { type: 'number' };

      if (col.type === 'number') {
        const nums = nonEmpty.slice().sort((a, b) => a - b);
        const sum = nums.reduce((a, b) => a + b, 0);
        const mean = nums.length ? sum / nums.length : null;
        const median = nums.length ? (nums.length % 2 ? nums[(nums.length - 1) / 2] : (nums[nums.length / 2 - 1] + nums[nums.length / 2]) / 2) : null;
        const variance = nums.length > 1 ? nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (nums.length - 1) : 0;
        col.stats = { sum, mean, median, min: nums[0], max: nums[nums.length - 1], std: Math.sqrt(variance), count: nums.length, zeros: nums.filter((x) => x === 0).length, negatives: nums.filter((x) => x < 0).length };
        col.agg = ['percent', 'age'].includes(col.role) || AVG_HINT.test(col.header) ? 'avg' : 'sum';
        if (col.role === 'year') col.agg = 'count';
      } else if (col.type === 'date') {
        const t = nonEmpty.map((d) => +d).sort((a, b) => a - b);
        col.stats = { min: new Date(t[0]), max: new Date(t[t.length - 1]), spanDays: t.length ? (t[t.length - 1] - t[0]) / 864e5 : 0 };
      }
      if (col.type === 'text' || col.role === 'year') {
        const freq = new Map();
        const display = new Map();
        for (const v of col.values) {
          const label = v === null ? BLANK_LABEL : String(v);
          const k = label.toLowerCase();
          freq.set(k, (freq.get(k) || 0) + 1);
          if (!display.has(k)) display.set(k, label);
        }
        col.freq = [...freq.entries()].map(([k, n]) => [display.get(k), n]).sort((a, b) => b[1] - a[1]);
        col.topValues = col.freq.filter((f) => f[0] !== BLANK_LABEL).slice(0, 6).map((f) => f[0]);
        if (col.kind === 'dimension') col.order = ordinalOrder(col.freq.map((f) => f[0]));
      }
    }

    // 5) Ore type
    const ore = L().classify(columns.map((c) => ({ header: c.header, role: c.role, topValues: c.topValues || [] })));

    // 6) Quality
    const totalCells = nRows * columns.length;
    const filledCells = columns.reduce((a, c) => a + c.filled, 0);
    const seen = new Map();
    let duplicates = 0;
    for (let r = 0; r < nRows; r++) {
      const key = columns.map((c) => { const v = c.values[r]; return v instanceof Date ? +v : v; }).join('␟');
      if (seen.has(key)) duplicates++; else seen.set(key, r);
    }
    const quality = {
      totalCells, filledCells, purity: totalCells ? filledCells / totalCells : 0, duplicates,
      slag: (table.slag || []).length, corrections: corrections.filter((c) => c.applied).length
    };

    const analysis = { table, headers, columns, rowCount: nRows, corrections, ore, quality };
    analysis.measures = rankMeasures(columns);
    analysis.dimensions = rankDimensions(columns, nRows);
    analysis.times = columns.filter((c) => c.kind === 'time' && c.filled > 1);
    analysis.kpis = buildKpis(analysis);
    analysis.charts = buildCharts(analysis);
    analysis.highlights = buildHighlights(analysis);
    return analysis;
  }

  function rankMeasures(columns) {
    const pri = { currency: 0, quantity: 1, numeric: 2, percent: 3, age: 4 };
    return columns.filter((c) => c.kind === 'measure' && c.filled > 0 && c.unique > 1)
      .sort((a, b) => pri[a.role] - pri[b.role] || b.filled - a.filled || a.index - b.index);
  }

  function rankDimensions(columns, nRows) {
    const pri = { category: 0, status: 1, location: 2, gender: 3, boolean: 4, year: 5 };
    return columns.filter((c) => c.kind === 'dimension' && c.unique >= 2 && c.unique <= Math.max(200, nRows))
      .map((c) => {
        // prefer columns with 3–15 groups, well filled
        const u = c.unique;
        const sweet = u >= 3 && u <= 15 ? 0 : u === 2 ? 1 : u <= 40 ? 1.5 : 3;
        return { c, s: pri[c.role] * 0.6 + sweet + (1 - c.fillRate) * 2 };
      })
      .sort((a, b) => a.s - b.s).map((x) => x.c);
  }

  /* ======================================================================
     Aggregation
     ====================================================================== */
  function timeGrain(col) {
    const span = col.stats ? col.stats.spanDays : 0;
    if (span <= 62) return 'day';
    if (span <= 1100) return 'month';
    return 'year';
  }

  function timeKey(d, grain) {
    const y = d.getFullYear(), m = d.getMonth() + 1, day = d.getDate();
    if (grain === 'year') return `${y}`;
    if (grain === 'month') return `${y}-${String(m).padStart(2, '0')}`;
    return `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  }
  function timeLabel(key, grain) {
    const [y, m, d] = key.split('-').map(Number);
    return Fmt.date(new Date(y, (m || 1) - 1, d || 1), grain);
  }

  /**
   * Group rows by a column and aggregate a measure.
   * opts: { agg: 'count'|'sum'|'avg'|'min'|'max', topN, sort: 'value'|'label'|'natural', rowFilter: Set }
   * returns { labels, values, keys, counts, otherCount, grain }
   */
  function aggregate(analysis, dimIdx, measureIdx, opts = {}) {
    const dim = analysis.columns[dimIdx];
    const mea = measureIdx === null || measureIdx === undefined || measureIdx < 0 ? null : analysis.columns[measureIdx];
    const agg = mea ? opts.agg || mea.agg || 'sum' : 'count';
    const groups = new Map();
    const isTime = dim.type === 'date';
    const grain = isTime ? opts.grain || timeGrain(dim) : null;
    const isNumDim = dim.type === 'number';

    for (let r = 0; r < analysis.rowCount; r++) {
      if (opts.rowFilter && !opts.rowFilter.has(r)) continue;
      const dv = dim.values[r];
      let key, label;
      if (dv === null) { key = '\u0000blank'; label = BLANK_LABEL; if (isTime) continue; }
      else if (isTime) { key = timeKey(dv, grain); label = key; }
      else if (isNumDim) { key = String(dv); label = String(dv); }
      else { key = String(dv).toLowerCase(); label = String(dv); }
      let g = groups.get(key);
      if (!g) { g = { key, label, count: 0, sum: 0, n: 0, min: Infinity, max: -Infinity }; groups.set(key, g); }
      g.count++;
      if (mea) {
        const mv = mea.values[r];
        if (typeof mv === 'number') { g.sum += mv; g.n++; if (mv < g.min) g.min = mv; if (mv > g.max) g.max = mv; }
      }
    }
    const valueOf = (g) => (agg === 'count' ? g.count : agg === 'sum' ? g.sum : agg === 'avg' ? (g.n ? g.sum / g.n : null) : agg === 'min' ? (g.n ? g.min : null) : g.n ? g.max : null);
    let list = [...groups.values()];

    // Ordering
    let sortMode = opts.sort || 'auto';
    if (sortMode === 'auto') sortMode = isTime || isNumDim || (dim.order && dim.order.length) ? 'natural' : 'value';
    if (isTime) {
      list.sort((a, b) => (a.key < b.key ? -1 : 1));
      if (grain !== 'day' && list.length > 1 && list.length < 400) list = fillTimeGaps(list, grain);
      list.forEach((g) => { g.label = timeLabel(g.key, grain); });
    } else if (sortMode === 'natural') {
      const order = dim.order || ordinalOrder(list.map((g) => g.label)) || list.map((g) => g.label).sort();
      const pos = new Map(order.map((l, i) => [String(l).toLowerCase(), i]));
      list.sort((a, b) => (pos.has(a.label.toLowerCase()) ? pos.get(a.label.toLowerCase()) : 1e9) - (pos.has(b.label.toLowerCase()) ? pos.get(b.label.toLowerCase()) : 1e9));
    } else if (sortMode === 'label') {
      list.sort((a, b) => a.label.localeCompare(b.label, undefined, { numeric: true }));
    } else if (sortMode === 'asc') {
      list.sort((a, b) => (valueOf(a) ?? 0) - (valueOf(b) ?? 0));
    } else {
      list.sort((a, b) => (valueOf(b) ?? 0) - (valueOf(a) ?? 0));
    }
    // blanks last
    const bi = list.findIndex((g) => g.label === BLANK_LABEL);
    if (bi >= 0 && !isTime) list.push(list.splice(bi, 1)[0]);

    // Top-N with "Other"
    let otherCount = 0;
    const topN = opts.topN || 0;
    if (topN && list.length > topN && !isTime) {
      const keep = list.slice(0, topN - 1);
      const rest = list.slice(topN - 1);
      otherCount = rest.length;
      const o = { key: '\u0000other', label: `Other (${rest.length})`, count: 0, sum: 0, n: 0, min: Infinity, max: -Infinity, members: rest.map((g) => g.key) };
      for (const g of rest) { o.count += g.count; o.sum += g.sum; o.n += g.n; o.min = Math.min(o.min, g.min); o.max = Math.max(o.max, g.max); }
      list = [...keep, o];
    }
    return {
      labels: list.map((g) => g.label), values: list.map(valueOf), counts: list.map((g) => g.count),
      keys: list.map((g) => g.key), members: list.map((g) => g.members || null), otherCount, grain, agg, total: list.reduce((a, g) => a + (valueOf(g) || 0), 0)
    };
  }

  function fillTimeGaps(list, grain) {
    const out = [];
    const byKey = new Map(list.map((g) => [g.key, g]));
    let [y, m] = list[0].key.split('-').map(Number);
    const last = list[list.length - 1].key;
    let guard = 0;
    while (guard++ < 400) {
      const key = grain === 'year' ? `${y}` : `${y}-${String(m).padStart(2, '0')}`;
      out.push(byKey.get(key) || { key, label: key, count: 0, sum: 0, n: 0, min: Infinity, max: -Infinity });
      if (key === last) break;
      if (grain === 'year') y++; else { m++; if (m > 12) { m = 1; y++; } }
    }
    return out;
  }

  /** Rows (indices) that belong to a group key of a dimension. */
  function rowsForGroup(analysis, dimIdx, key, members, grain) {
    const dim = analysis.columns[dimIdx];
    const keys = members ? new Set(members) : new Set([key]);
    const out = [];
    for (let r = 0; r < analysis.rowCount; r++) {
      const dv = dim.values[r];
      let k;
      if (dv === null) k = '\u0000blank';
      else if (dim.type === 'date') k = timeKey(dv, grain || timeGrain(dim));
      else if (dim.type === 'number') k = String(dv);
      else k = String(dv).toLowerCase();
      if (keys.has(k)) out.push(r);
    }
    return out;
  }

  function histogram(values, maxBins = 12) {
    const nums = values.filter((v) => typeof v === 'number').sort((a, b) => a - b);
    if (nums.length < 2) return null;
    const min = nums[0], max = nums[nums.length - 1];
    if (min === max) return null;
    const k = Math.max(4, Math.min(maxBins, Math.ceil(Math.log2(nums.length) + 1)));
    const rough = (max - min) / k;
    const mag = Math.pow(10, Math.floor(Math.log10(rough)));
    const step = [1, 2, 2.5, 5, 10].map((s) => s * mag).find((s) => s >= rough) || rough;
    const start = Math.floor(min / step) * step;
    const bins = [];
    for (let x = start; x <= max + 1e-9; x += step) bins.push({ from: x, to: x + step, count: 0 });
    for (const v of nums) {
      const i = Math.min(bins.length - 1, Math.floor((v - start) / step));
      bins[i].count++;
    }
    return { bins, step };
  }

  function pearson(xs, ys) {
    const pts = [];
    for (let i = 0; i < xs.length; i++) if (typeof xs[i] === 'number' && typeof ys[i] === 'number') pts.push([xs[i], ys[i]]);
    const n = pts.length;
    if (n < 4) return null;
    const mx = pts.reduce((a, p) => a + p[0], 0) / n, my = pts.reduce((a, p) => a + p[1], 0) / n;
    let sxy = 0, sxx = 0, syy = 0;
    for (const [x, y] of pts) { sxy += (x - mx) * (y - my); sxx += (x - mx) ** 2; syy += (y - my) ** 2; }
    if (!sxx || !syy) return null;
    return { r: sxy / Math.sqrt(sxx * syy), n, pts };
  }

  /* ======================================================================
     KPIs & highlights
     ====================================================================== */
  function plural(header) {
    const h = String(header).trim();
    if (/s$/i.test(h)) return h;
    if (/y$/i.test(h) && !/(ay|ey|oy|uy)$/i.test(h)) return h.slice(0, -1) + 'ies';
    return h + 's';
  }

  function buildKpis(a) {
    const k = [];
    k.push({ icon: 'ingot', label: 'Refined records', value: a.rowCount, format: { type: 'number' }, sub: `${a.columns.length} columns cast` });
    for (const m of a.measures.slice(0, 3)) {
      if (m.agg === 'sum') k.push({ icon: m.role === 'currency' ? 'coins' : 'stack', label: `Total ${m.header}`, value: m.stats.sum, format: m.format, sub: `avg ${Fmt.value(m.stats.mean, m.format, true)} per record` });
      else k.push({ icon: 'gauge', label: `Average ${m.header}`, value: m.stats.mean, format: m.format, sub: `range ${Fmt.value(m.stats.min, m.format, true)} – ${Fmt.value(m.stats.max, m.format, true)}` });
    }
    for (const d of a.dimensions.slice(0, 2)) {
      if (k.length >= 6) break;
      const top = d.freq.find((f) => f[0] !== BLANK_LABEL);
      k.push({ icon: 'tag', label: `Distinct ${plural(d.header)}`, value: d.freq.filter((f) => f[0] !== BLANK_LABEL).length, format: { type: 'number' }, sub: top ? `most common: ${top[0]}` : '' });
    }
    const t = a.times[0];
    if (t && k.length < 7) k.push({ icon: 'calendar', label: `${t.header} range`, text: `${Fmt.date(t.stats.min)} → ${Fmt.date(t.stats.max)}`, sub: Fmt.plural(Math.round(t.stats.spanDays), 'day') + ' covered' });
    k.push({ icon: 'drop', label: 'Data purity', value: a.quality.purity, format: { type: 'percent' }, sub: `${Fmt.number(a.quality.totalCells - a.quality.filledCells)} empty cells` });
    return k;
  }

  function buildHighlights(a) {
    const out = [];
    try {
      const m = a.measures[0];
      const d = a.dimensions[0];
      if (m && d) {
        const g = aggregate(a, d.index, m.index, { agg: m.agg });
        const i = g.values.indexOf(Math.max(...g.values.filter((v) => v !== null)));
        if (i >= 0) out.push(`<b>${esc(g.labels[i])}</b> has the highest ${m.agg === 'avg' ? 'average' : 'total'} <b>${esc(m.header)}</b> at <b>${Fmt.value(g.values[i], m.format)}</b>${m.agg === 'sum' && g.total ? ` — ${Fmt.pct(g.values[i] / g.total)} of everything.` : '.'}`);
      }
      for (const dd of a.dimensions.slice(0, 2)) {
        const top = dd.freq.filter((f) => f[0] !== BLANK_LABEL);
        if (top.length) out.push(`Most common <b>${esc(dd.header)}</b>: <b>${esc(top[0][0])}</b> (${Fmt.plural(top[0][1], 'record')}, ${Fmt.pct(top[0][1] / a.rowCount)}).`);
      }
      if (m) {
        const outliers = m.values.filter((v) => typeof v === 'number' && m.stats.std && Math.abs(v - m.stats.mean) > 3 * m.stats.std).length;
        if (outliers) out.push(`${Fmt.plural(outliers, 'value')} in <b>${esc(m.header)}</b> ${outliers === 1 ? 'is' : 'are'} unusually far from the average — worth a second look.`);
      }
      const t = a.times[0];
      if (t) out.push(`Records span <b>${Fmt.date(t.stats.min)}</b> to <b>${Fmt.date(t.stats.max)}</b>.`);
      const gaps = a.columns.filter((c) => c.fillRate < 0.8 && c.fillRate > 0).sort((x, y) => x.fillRate - y.fillRate)[0];
      if (gaps) out.push(`<b>${esc(gaps.header)}</b> is only ${Fmt.pct(gaps.fillRate)} filled in.`);
      if (a.quality.duplicates) out.push(`${Fmt.plural(a.quality.duplicates, 'row')} ${a.quality.duplicates === 1 ? 'is an exact duplicate' : 'are exact duplicates'} of another row.`);
      const constant = a.columns.filter((c) => c.filled > 1 && c.unique === 1).slice(0, 2);
      for (const c of constant) out.push(`Every record shares the same <b>${esc(c.header)}</b>: ${esc(cellText(c.values.find((v) => v !== null) instanceof Date ? Fmt.date(c.values.find((v) => v !== null)) : c.values.find((v) => v !== null)))}.`);
    } catch (e) { /* highlights are optional */ }
    return out.slice(0, 7);
  }

  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  DF.esc = esc;

  /* ======================================================================
     Chart (casting) selection
     ====================================================================== */
  const SINGLE_TYPES = ['bar', 'hbar', 'line', 'doughnut', 'pie', 'polarArea'];

  function groupInsight(g, format, what) {
    const vals = g.values.map((v) => v || 0);
    if (!vals.length) return '';
    const iMax = vals.indexOf(Math.max(...vals));
    const total = vals.reduce((a, b) => a + b, 0);
    let s = `<b>${esc(g.labels[iMax])}</b> leads with <b>${Fmt.value(vals[iMax], format)}</b>`;
    if (g.agg === 'sum' || g.agg === 'count') {
      if (total) s += ` (${Fmt.pct(vals[iMax] / total)} of ${what})`;
      const top3 = [...vals].sort((a, b) => b - a).slice(0, 3).reduce((a, b) => a + b, 0);
      if (vals.length > 4 && total) s += `. The top 3 make up ${Fmt.pct(top3 / total)}`;
    }
    const realLabels = g.labels.filter((l) => !/^Other \(/.test(l) && l !== BLANK_LABEL);
    if (vals.length > 2) {
      const iMin = vals.indexOf(Math.min(...vals));
      s += `; lowest is <b>${esc(g.labels[iMin])}</b> (${Fmt.value(vals[iMin], format)})`;
    }
    s += `. ${Fmt.plural(realLabels.length + (g.otherCount || 0), 'group')} in total.`;
    return s;
  }

  function timeInsight(g, format) {
    const vals = g.values.map((v) => v || 0);
    if (vals.length < 2) return '';
    const iMax = vals.indexOf(Math.max(...vals));
    const first = vals.find((v) => v) || 0;
    const last = vals[vals.length - 1];
    let s = `Peak in <b>${esc(g.labels[iMax])}</b> at <b>${Fmt.value(vals[iMax], format)}</b>.`;
    if (first) {
      const ch = (last - first) / Math.abs(first);
      s += ` From the first to the last period it ${ch >= 0 ? 'rose' : 'fell'} by <b>${Fmt.pct(Math.abs(ch))}</b>.`;
    }
    return s;
  }

  function buildCharts(a) {
    const charts = [];
    const add = (c) => { if (c && c.labels && c.labels.length) { c.id = `c${charts.length}`; charts.push(c); } };
    const M = a.measures, D = a.dimensions, T = a.times;
    const longLabels = (labels) => labels.reduce((s, l) => s + String(l).length, 0) / Math.max(1, labels.length) > 10;
    const barType = (labels) => (labels.length > 8 || longLabels(labels) ? 'hbar' : 'bar');

    // 1) Measures by dimension
    for (const m of M.slice(0, 2)) {
      for (const d of D.slice(0, m === M[0] ? 3 : 1)) {
        if (d.unique > 60 && !d.order) continue;
        const g = aggregate(a, d.index, m.index, { agg: m.agg, topN: 15 });
        const what = m.agg === 'avg' ? `Average ${m.header}` : `Total ${m.header}`;
        add({
          kind: 'group', title: `${what} by ${d.header}`, subtitle: `${m.agg === 'avg' ? 'Average' : 'Sum'} of ${m.header}, grouped by ${d.header}`,
          labels: g.labels, datasets: [{ label: what, data: g.values }], keys: g.keys, members: g.members,
          format: m.format, insight: groupInsight(g, m.format, `all ${m.header}`), dim: d.index, measure: m.index, agg: m.agg,
          defaultType: barType(g.labels), types: SINGLE_TYPES
        });
      }
    }

    // 2) Record counts per dimension
    for (const d of D.slice(0, 5)) {
      if (d.unique > 60 && !d.order) continue;
      const pieOK = d.unique <= 6;
      if (d.freq && d.freq[0] && d.freq[0][1] <= 1) continue; // every value unique — counting is pointless
      const g = aggregate(a, d.index, null, { topN: pieOK ? 0 : 15 });
      add({
        kind: 'count', title: `Records by ${d.header}`, subtitle: `How many rows fall into each ${d.header}`,
        labels: g.labels, datasets: [{ label: 'Records', data: g.values }], keys: g.keys, members: g.members,
        format: { type: 'number' }, insight: groupInsight(g, { type: 'number' }, 'all records'), dim: d.index, measure: null, agg: 'count',
        defaultType: pieOK ? 'doughnut' : barType(g.labels), types: SINGLE_TYPES
      });
    }

    // 3) Over time
    for (const t of T.slice(0, 1)) {
      const m = M[0];
      const g = aggregate(a, t.index, m ? m.index : null, { agg: m ? m.agg : 'count' });
      if (g.labels.length >= 2) {
        const label = m ? (m.agg === 'avg' ? `Average ${m.header}` : `Total ${m.header}`) : 'Records';
        add({
          kind: 'time', title: `${label} over time`, subtitle: `By ${g.grain} of ${t.header}`,
          labels: g.labels, datasets: [{ label, data: g.values }], keys: g.keys, grain: g.grain,
          format: m ? m.format : { type: 'number' }, insight: timeInsight(g, m ? m.format : { type: 'number' }), dim: t.index, measure: m ? m.index : null, agg: g.agg,
          defaultType: g.labels.length > 2 ? 'area' : 'bar', types: ['area', 'line', 'bar']
        });
      }
    }

    // 4) Age brackets
    const age = a.columns.find((c) => c.role === 'age' && c.filled > 2);
    if (age) {
      const brackets = [['0–17', 0, 17], ['18–35', 18, 35], ['36–59', 36, 59], ['60+', 60, 200]];
      const counts = brackets.map(([, lo, hi]) => age.values.filter((v) => typeof v === 'number' && v >= lo && v <= hi).length);
      const total = counts.reduce((x, y) => x + y, 0);
      const iMax = counts.indexOf(Math.max(...counts));
      add({
        kind: 'bracket', title: `${age.header} brackets`, subtitle: 'Children · youth & adults · middle age · seniors',
        labels: brackets.map((b) => b[0]), datasets: [{ label: 'Records', data: counts }],
        format: { type: 'number' }, insight: `The <b>${brackets[iMax][0]}</b> bracket is the largest (${Fmt.pct(counts[iMax] / Math.max(1, total))}). Average ${esc(age.header)} is <b>${Fmt.number(age.stats.mean, 1)}</b>.`,
        dim: null, measure: age.index, bracketCol: age.index, brackets, defaultType: 'bar', types: ['bar', 'hbar', 'doughnut', 'pie']
      });
    }

    // 5) Stacked: main dimension × small dimension
    if (D.length >= 2) {
      const big = D.find((d) => d.unique >= 3 && d.unique <= 15) || D[0];
      const small = D.find((d) => d !== big && d.unique >= 2 && d.unique <= 6);
      if (big && small) {
        const gb = aggregate(a, big.index, null, { topN: 12 });
        const smallLabels = small.freq.map((f) => f[0]).filter((l) => l !== BLANK_LABEL).slice(0, 6);
        const ordered = small.order ? small.order.filter((l) => smallLabels.includes(l)) : smallLabels;
        const datasets = ordered.map((sl) => {
          const rowSet = new Set(rowsForGroup(a, small.index, String(sl).toLowerCase()));
          const g = aggregate(a, big.index, null, { rowFilter: rowSet });
          const map = new Map(g.keys.map((k, i) => [k, g.values[i]]));
          return { label: sl, data: gb.keys.map((k, i) => (gb.members[i] ? gb.members[i].reduce((s, mk) => s + (map.get(mk) || 0), 0) : map.get(k) || 0)) };
        });
        add({
          kind: 'stack', title: `${big.header} split by ${small.header}`, subtitle: `Record counts, each bar divided by ${small.header}`,
          labels: gb.labels, datasets, keys: gb.keys, members: gb.members, format: { type: 'number' },
          insight: `Each bar is one <b>${esc(big.header)}</b>; colours show the mix of <b>${esc(small.header)}</b>. Click a segment to inspect those rows.`,
          dim: big.index, splitDim: small.index, measure: null, agg: 'count', defaultType: gb.labels.length > 8 ? 'stacked-h' : 'stacked', types: ['stacked', 'stacked-h', 'grouped', 'grouped-h']
        });
      }
    }

    // 6) Distribution of main measure
    for (const m of M.slice(0, 1)) {
      const h = histogram(m.values);
      if (!h) continue;
      const labels = h.bins.map((b) => `${Fmt.value(b.from, m.format, true)}–${Fmt.value(b.to, m.format, true)}`);
      const counts = h.bins.map((b) => b.count);
      const iMax = counts.indexOf(Math.max(...counts));
      add({
        kind: 'hist', title: `Distribution of ${m.header}`, subtitle: 'How many records fall in each value range',
        labels, datasets: [{ label: 'Records', data: counts }], bins: h.bins, format: { type: 'number' },
        insight: `Most records fall between <b>${labels[iMax]}</b>. Median is <b>${Fmt.value(m.stats.median, m.format)}</b>, average <b>${Fmt.value(m.stats.mean, m.format)}</b>.`,
        dim: null, measure: m.index, histCol: m.index, defaultType: 'bar', types: ['bar', 'line', 'area']
      });
    }

    // 7) Relationship between two measures
    if (M.length >= 2) {
      let best = null;
      for (let i = 0; i < Math.min(M.length, 4); i++) for (let j = i + 1; j < Math.min(M.length, 4); j++) {
        const p = pearson(M[i].values, M[j].values);
        if (p && (!best || Math.abs(p.r) > Math.abs(best.p.r))) best = { x: M[i], y: M[j], p };
      }
      if (best) {
        const r = best.p.r;
        const strength = Math.abs(r) > 0.7 ? 'strong' : Math.abs(r) > 0.4 ? 'moderate' : 'weak';
        const pts = best.p.pts.slice(0, 2000).map(([x, y]) => ({ x, y }));
        add({
          kind: 'scatter', title: `${best.y.header} vs ${best.x.header}`, subtitle: 'Each dot is one record',
          labels: ['points'], datasets: [{ label: `${best.y.header} vs ${best.x.header}`, data: pts }],
          xFormat: best.x.format, format: best.y.format, xLabel: best.x.header, yLabel: best.y.header,
          insight: `Correlation r = <b>${r.toFixed(2)}</b> — a ${strength} ${r >= 0 ? 'positive' : 'negative'} relationship${strength !== 'weak' ? `: when ${esc(best.x.header)} goes up, ${esc(best.y.header)} tends to go ${r >= 0 ? 'up' : 'down'}` : ''}.`,
          dim: null, measure: null, defaultType: 'scatter', types: ['scatter']
        });
      }
    }

    // 8) Several money/quantity columns side by side (budget-style sheets)
    const sums = M.filter((m) => m.agg === 'sum' && m.role === (M[0] && M[0].role));
    if (sums.length >= 2 && D.length) {
      const d = D.find((x) => x.unique <= 15) || D[0];
      const series = sums.slice(0, 6);
      const base = aggregate(a, d.index, series[0].index, { agg: 'sum', topN: 12 });
      const datasets = series.map((m) => {
        const g = aggregate(a, d.index, m.index, { agg: 'sum' });
        const map = new Map(g.keys.map((k, i) => [k, g.values[i]]));
        return { label: m.header, data: base.keys.map((k, i) => (base.members[i] ? base.members[i].reduce((s, mk) => s + (map.get(mk) || 0), 0) : map.get(k) || 0)) };
      });
      add({
        kind: 'multi', title: `${series.map((m) => m.header).join(', ').slice(0, 60)}${series.length > 3 ? '…' : ''} by ${d.header}`,
        subtitle: `${series.length} ${series[0].roleLabel.toLowerCase()} columns compared across each ${d.header}`,
        labels: base.labels, datasets, keys: base.keys, members: base.members, format: series[0].format,
        insight: `Bars side by side compare <b>${series.map((m) => esc(m.header)).join('</b>, <b>')}</b> for every <b>${esc(d.header)}</b>. Switch to stacked to see combined totals.`,
        dim: d.index, measure: null, agg: 'sum', defaultType: base.labels.length > 8 ? 'grouped-h' : 'grouped', types: ['grouped', 'grouped-h', 'stacked', 'stacked-h', 'line']
      });
    }
    if (sums.length >= 3) {
      const vals = sums.map((m) => m.stats.sum);
      add({
        kind: 'compare', title: `Comparing ${sums.length} ${M[0].roleLabel.toLowerCase()} columns`, subtitle: 'Grand total of each column',
        labels: sums.map((m) => m.header), datasets: [{ label: 'Total', data: vals }], format: sums[0].format,
        insight: groupInsight({ labels: sums.map((m) => m.header), values: vals, agg: 'sum' }, sums[0].format, 'the combined total'),
        dim: null, measure: null, defaultType: barType(sums.map((m) => m.header)), types: SINGLE_TYPES
      });
    }

    // 9) Always: purity per column
    const cols = a.columns.filter((c) => c.role !== 'empty');
    add({
      kind: 'purity', title: 'Purity per column', subtitle: 'Share of cells that are filled in',
      labels: cols.map((c) => c.header), datasets: [{ label: 'Filled', data: cols.map((c) => c.fillRate) }], format: { type: 'percent' },
      insight: (() => {
        const worst = [...cols].sort((x, y) => x.fillRate - y.fillRate)[0];
        return worst && worst.fillRate < 1 ? `<b>${esc(worst.header)}</b> has the most gaps (${Fmt.pct(1 - worst.fillRate)} empty). Overall purity: <b>${Fmt.pct(a.quality.purity)}</b>.` : 'Every column is completely filled in.';
      })(),
      dim: null, measure: null, defaultType: 'hbar', types: ['hbar', 'bar'], fixedMax: 1
    });

    return charts;
  }

  DF.Analyzer = {
    analyze, aggregate, rowsForGroup, histogram, pearson, parseNumber, parseDate, timeGrain, ROLE_LABEL, BLANK_LABEL,
    SINGLE_TYPES, groupInsight, timeInsight
  };
})(typeof window !== 'undefined' ? window : globalThis);
