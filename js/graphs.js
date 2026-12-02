/* ==========================================================================
   DataFurnace — Graph maker
   Turns the columns a person picks (one by clicking, or several dropped into
   the graph box) into a chart spec for DF.Charts, plus a few plain-language
   facts. No DOM here, so it can be tested in Node.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});
  const A = () => DF.Analyzer;
  const F = () => DF.Fmt;
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* Plain words for what a column holds. */
  const TYPE_WORD = {
    currency: 'Money', quantity: 'Number', percent: 'Percent', age: 'Age', numeric: 'Number', category: 'Category',
    location: 'Place', status: 'Status', gender: 'Gender', boolean: 'Yes / No', year: 'Year', date: 'Date', id: 'ID',
    name: 'Name', contact: 'Contact', text: 'Text', empty: 'Empty'
  };
  const TYPE_ICON = {
    currency: 'coins', quantity: 'hash', percent: 'gauge', age: 'user', numeric: 'hash', category: 'tag', location: 'pin',
    status: 'flag', gender: 'gender', boolean: 'toggle', year: 'calendar', date: 'calendar', id: 'hash', name: 'user',
    contact: 'phone', text: 'text', empty: 'drop'
  };

  const SINGLE = ['bar', 'hbar', 'line', 'doughnut', 'pie'];
  const TIME = ['line', 'area', 'bar'];
  const SPLIT = ['stacked', 'stacked-h', 'grouped', 'grouped-h'];
  const MULTI = ['grouped', 'grouped-h', 'line'];

  /** What a column can do in a graph: 'cat' (group by it), 'num' (add it up), 'date', or 'list' (all different / not graphable). */
  function family(a, col) {
    if (!col || col.role === 'empty' || !col.filled) return 'list';
    if (col.type === 'date') return col.filled > 1 ? 'date' : 'list';
    if (col.kind === 'dimension') return col.unique >= 1 ? 'cat' : 'list';
    if (col.type === 'number' && col.kind === 'measure') return 'num';
    // free text / names that still repeat a lot can be counted
    if (col.type === 'text' && col.unique >= 2 && col.unique <= Math.min(60, Math.max(3, a.rowCount * 0.7))) return 'cat';
    return 'list';
  }

  const aggWord = (agg) => ({ sum: 'Total', avg: 'Average', min: 'Lowest', max: 'Highest', count: 'Number of rows' }[agg] || 'Total');

  function pickBarType(labels, agg) {
    const long = labels.some((l) => String(l).length > 14);
    if (labels.length <= 4 && (agg === 'count' || agg === 'sum') && labels.length >= 2) return 'doughnut';
    return labels.length > 8 || long ? 'hbar' : 'bar';
  }

  /* ------------------------------------------------------------------ */
  /* Facts (3 small numbers shown above a column's graph)                */
  /* ------------------------------------------------------------------ */
  function facts(a, col) {
    const fmt = F();
    const fam = family(a, col);
    const empty = a.rowCount - col.filled;
    const emptyFact = { label: 'Empty cells', value: fmt.number(empty), dim: !empty };
    if (fam === 'num' && col.stats) {
      const avg = col.agg === 'avg';
      return [
        { label: avg ? 'Average' : 'Total', value: fmt.value(avg ? col.stats.mean : col.stats.sum, col.format, true), title: fmt.value(avg ? col.stats.mean : col.stats.sum, col.format) },
        avg ? { label: 'Middle value', value: fmt.value(col.stats.median, col.format, true) } : { label: 'Average', value: fmt.value(col.stats.mean, col.format, true) },
        { label: 'Lowest – highest', value: `${fmt.value(col.stats.min, col.format, true)} – ${fmt.value(col.stats.max, col.format, true)}` }
      ];
    }
    if (fam === 'date' && col.stats) {
      return [{ label: 'Earliest', value: fmt.date(col.stats.min) }, { label: 'Latest', value: fmt.date(col.stats.max) }, emptyFact];
    }
    if (fam === 'cat' && col.freq) {
      const top = col.freq.find((f) => f[0] !== A().BLANK_LABEL);
      return [
        { label: 'Different values', value: fmt.number(col.unique) },
        { label: 'Most common', value: top ? top[0] : '—', sub: top ? fmt.plural(top[1], 'row') : '' },
        emptyFact
      ];
    }
    const ex = col.values.find((v) => v !== null);
    return [
      { label: 'Filled in', value: fmt.number(col.filled) },
      { label: 'Different values', value: fmt.number(col.unique) },
      { label: 'Example', value: ex instanceof Date ? fmt.date(ex) : ex == null ? '—' : String(ex) }
    ];
  }

  /* ------------------------------------------------------------------ */
  /* Spec builders                                                       */
  /* ------------------------------------------------------------------ */

  /** Group by one column, optionally adding up a number column. */
  function grouped(a, dimIdx, meaIdx, o = {}) {
    const dim = a.columns[dimIdx];
    const mea = meaIdx == null ? null : a.columns[meaIdx];
    const agg = mea ? o.agg || mea.agg || 'sum' : 'count';
    const isTime = dim.type === 'date';
    const g = A().aggregate(a, dimIdx, mea ? meaIdx : null, { agg: agg === 'count' ? undefined : agg, topN: isTime ? 0 : o.top == null ? 15 : o.top, sort: o.sort || 'auto' });
    const label = mea ? `${aggWord(agg)} ${mea.header}` : 'Number of rows';
    const format = mea ? (agg === 'count' ? { type: 'number' } : mea.format) : { type: 'number' };
    const title = isTime ? `${label} over time` : `${label} by ${dim.header}`;
    const spec = {
      id: `g-${dimIdx}-${meaIdx}-${agg}`, kind: isTime ? 'time' : 'group', title,
      subtitle: isTime ? `Grouped by ${g.grain}` : `${F().plural(g.labels.length, 'group')}${g.otherCount ? `, smallest ${g.otherCount} joined as “Other”` : ''}`,
      labels: g.labels, datasets: [{ label, data: g.values }], keys: g.keys, members: g.members, grain: g.grain,
      format, dim: dimIdx, measure: mea ? meaIdx : null, agg,
      types: isTime ? TIME : SINGLE, defaultType: isTime ? (g.labels.length > 24 ? 'area' : 'line') : pickBarType(g.labels, agg)
    };
    spec.note = isTime ? A().timeInsight(g, format) : A().groupInsight(g, format, mea ? `all ${esc(mea.header)}` : 'all rows');
    spec.pick = (i) => ({ rows: A().rowsForGroup(a, dimIdx, g.keys[i], g.members[i], g.grain), label: `${dim.header}: ${g.labels[i]}` });
    return spec;
  }

  /** Group by one column and split each bar by another. */
  function split(a, dimIdx, splitIdx, meaIdx, o = {}) {
    const dim = a.columns[dimIdx];
    const sp = a.columns[splitIdx];
    const mea = meaIdx == null ? null : a.columns[meaIdx];
    const agg = mea ? o.agg || mea.agg || 'sum' : 'count';
    const isTime = dim.type === 'date';
    const base = A().aggregate(a, dimIdx, mea ? meaIdx : null, { agg: agg === 'count' ? undefined : agg, topN: isTime ? 0 : o.top == null ? 12 : o.top, sort: o.sort || 'auto' });
    const blank = A().BLANK_LABEL;
    let values = (sp.freq || []).map((f) => f[0]).filter((l) => l !== blank);
    if (sp.order) values = sp.order.filter((l) => values.includes(l));
    const extra = values.length > 6 ? values.length - 6 : 0;
    values = values.slice(0, 6);
    const datasets = values.map((v) => {
      const rowSet = new Set(A().rowsForGroup(a, splitIdx, String(v).toLowerCase()));
      const g = A().aggregate(a, dimIdx, mea ? meaIdx : null, { agg: agg === 'count' ? undefined : agg, rowFilter: rowSet, grain: base.grain });
      const map = new Map(g.keys.map((k, i) => [k, g.values[i]]));
      const data = base.keys.map((k, i) => {
        if (!base.members[i]) return map.get(k) || 0;
        return agg === 'avg' ? null : base.members[i].reduce((s, mk) => s + (map.get(mk) || 0), 0);
      });
      return { label: String(v), data, rowSet };
    });
    const label = mea ? `${aggWord(agg)} ${mea.header}` : 'Number of rows';
    const stackable = agg === 'sum' || agg === 'count';
    const spec = {
      id: `s-${dimIdx}-${splitIdx}-${meaIdx}-${agg}`, kind: 'stack',
      title: `${label} by ${dim.header}, split by ${sp.header}`,
      subtitle: `Each colour is one ${sp.header} value${extra ? ` (top 6 shown, ${extra} more left out)` : ''}`,
      labels: base.labels, datasets: datasets.map((d) => ({ label: d.label, data: d.data })), keys: base.keys, members: base.members, grain: base.grain,
      format: mea ? mea.format : { type: 'number' }, dim: dimIdx, measure: meaIdx, agg,
      types: stackable ? SPLIT.concat(isTime ? ['line'] : []) : ['grouped', 'grouped-h', 'line'],
      defaultType: !stackable ? (base.labels.length > 8 ? 'grouped-h' : 'grouped') : base.labels.length > 8 && !isTime ? 'stacked-h' : 'stacked'
    };
    // Which split value is largest overall?
    const totals = datasets.map((d) => d.data.reduce((s, v) => s + (v || 0), 0));
    const iTop = totals.indexOf(Math.max(...totals));
    spec.note = datasets.length ? `Across all of ${esc(dim.header)}, <b>${esc(datasets[iTop].label)}</b> is the biggest ${esc(sp.header)} group${stackable ? ` (${F().value(totals[iTop], spec.format)})` : ''}.` : '';
    spec.pick = (i, di) => {
      let rows = A().rowsForGroup(a, dimIdx, base.keys[i], base.members[i], base.grain);
      let label = `${dim.header}: ${base.labels[i]}`;
      if (di != null && datasets[di]) { rows = rows.filter((r) => datasets[di].rowSet.has(r)); label += ` · ${sp.header}: ${datasets[di].label}`; }
      return { rows, label };
    };
    return spec;
  }

  /** Several number columns side by side for each group. */
  function multi(a, dimIdx, meaIdxs, o = {}) {
    const dim = a.columns[dimIdx];
    const isTime = dim.type === 'date';
    const first = A().aggregate(a, dimIdx, meaIdxs[0], { agg: o.agg || a.columns[meaIdxs[0]].agg, topN: isTime ? 0 : o.top == null ? 12 : o.top, sort: o.sort || 'auto' });
    const datasets = meaIdxs.map((mi) => {
      const m = a.columns[mi];
      const agg = o.agg || m.agg || 'sum';
      const g = A().aggregate(a, dimIdx, mi, { agg, grain: first.grain });
      const map = new Map(g.keys.map((k, i) => [k, g.values[i]]));
      return { label: `${aggWord(agg)} ${m.header}`, data: first.keys.map((k, i) => (first.members[i] ? (agg === 'sum' ? first.members[i].reduce((s, mk) => s + (map.get(mk) || 0), 0) : null) : map.get(k) || 0)) };
    });
    const ms = meaIdxs.map((i) => a.columns[i]);
    const spec = {
      id: `m-${dimIdx}-${meaIdxs.join('.')}`, kind: 'multi', title: `${ms.map((m) => m.header).join(' vs ')} by ${dim.header}`,
      subtitle: 'Side by side for each group', labels: first.labels, datasets, keys: first.keys, members: first.members, grain: first.grain,
      format: ms[0].format, dim: dimIdx, measure: null, agg: o.agg || ms[0].agg, types: MULTI, defaultType: first.labels.length > 8 && !isTime ? 'grouped-h' : isTime ? 'line' : 'grouped'
    };
    if (ms.some((m) => m.format.type !== ms[0].format.type)) spec.subtitle += ' · note: these columns use different units';
    spec.note = '';
    spec.pick = (i) => ({ rows: A().rowsForGroup(a, dimIdx, first.keys[i], first.members[i], first.grain), label: `${dim.header}: ${first.labels[i]}` });
    return spec;
  }

  /** How a number column's values are spread out. */
  function spread(a, colIdx) {
    const col = a.columns[colIdx];
    const h = A().histogram(col.values);
    if (!h) return null;
    const fmt = (v) => F().value(v, col.format, true);
    const labels = h.bins.map((b) => `${fmt(b.from)} – ${fmt(b.to)}`);
    const counts = h.bins.map((b) => b.count);
    const iMax = counts.indexOf(Math.max(...counts));
    const spec = {
      id: `h-${colIdx}`, kind: 'hist', title: `How ${col.header} is spread out`, subtitle: 'Number of rows in each range',
      labels, datasets: [{ label: 'Rows', data: counts }], format: { type: 'number' }, agg: 'count', dim: null, measure: colIdx,
      types: ['bar', 'hbar', 'line'], defaultType: 'bar'
    };
    spec.note = `Most rows (${F().number(counts[iMax])}) have a ${esc(col.header)} between <b>${esc(labels[iMax])}</b>.`;
    spec.pick = (i) => {
      const b = h.bins[i];
      const last = i === h.bins.length - 1;
      const rows = [];
      col.values.forEach((v, r) => { if (typeof v === 'number' && v >= b.from && (v < b.to || (last && v <= b.to))) rows.push(r); });
      return { rows, label: `${col.header}: ${labels[i]}` };
    };
    return spec;
  }

  /** Two number columns against each other. */
  function scatter(a, xIdx, yIdx) {
    const x = a.columns[xIdx], y = a.columns[yIdx];
    const pts = [];
    const rowOf = [];
    for (let r = 0; r < a.rowCount && pts.length < 3000; r++) {
      if (typeof x.values[r] === 'number' && typeof y.values[r] === 'number') { pts.push({ x: x.values[r], y: y.values[r] }); rowOf.push(r); }
    }
    if (pts.length < 2) return null;
    const rho = A().pearson(x.values, y.values);
    const spec = {
      id: `x-${xIdx}-${yIdx}`, kind: 'scatter', title: `${y.header} against ${x.header}`, subtitle: 'Each dot is one row',
      labels: [], datasets: [{ label: 'Rows', data: pts }], format: y.format, xFormat: x.format, xLabel: x.header, yLabel: y.header,
      dim: null, measure: null, types: ['scatter'], defaultType: 'scatter'
    };
    if (rho !== null && rho !== undefined && !isNaN(rho)) {
      const r = Math.abs(rho);
      const word = r > 0.7 ? 'strongly' : r > 0.4 ? 'somewhat' : null;
      spec.note = word ? `When ${esc(x.header)} goes up, ${esc(y.header)} ${word} tends to go ${rho > 0 ? 'up' : 'down'} too.` : `There is no clear link between ${esc(x.header)} and ${esc(y.header)}.`;
    }
    spec.pick = (i) => ({ rows: [rowOf[i]], label: `Row with ${x.header} ${F().value(pts[i].x, x.format)}` });
    return spec;
  }

  /* ------------------------------------------------------------------ */
  /* Public: one column (click)                                          */
  /* ------------------------------------------------------------------ */
  /**
   * opts: { by: column index or null, agg, top, sort }
   * returns { family, spec|null, facts, byLabel, byChoices:[{value,label}], by, message }
   */
  function forColumn(a, ci, o = {}) {
    const col = a.columns[ci];
    const fam = family(a, col);
    const out = { family: fam, facts: facts(a, col), spec: null, byChoices: [], by: null, byLabel: '', message: '' };
    const nums = a.columns.filter((c) => c.index !== ci && family(a, c) === 'num');
    const groups = a.columns.filter((c) => c.index !== ci && (family(a, c) === 'cat' || family(a, c) === 'date'));

    if (fam === 'cat' || fam === 'date') {
      out.byLabel = 'Count';
      out.byChoices = [{ value: '', label: 'Number of rows' }].concat(nums.map((m) => ({ value: String(m.index), label: `${aggWord(o.agg || m.agg)} ${m.header}` })));
      const by = o.by != null && nums.some((m) => m.index === o.by) ? o.by : null;
      out.by = by;
      out.spec = grouped(a, ci, by, o);
      if (!out.spec.labels.length) { out.spec = null; out.message = 'Nothing to count in this column.'; }
    } else if (fam === 'num') {
      out.byLabel = 'Show';
      out.byChoices = [{ value: '', label: 'How the values are spread' }].concat(groups.map((g) => ({ value: String(g.index), label: `${col.agg === 'avg' ? 'Average' : 'Total'} for each ${g.header}` })));
      let by = o.by === undefined ? (a.dimensions[0] && a.dimensions[0].index !== ci ? a.dimensions[0].index : null) : o.by;
      if (by != null && !groups.some((g) => g.index === by)) by = null;
      out.by = by;
      out.spec = by != null ? grouped(a, by, ci, o) : spread(a, ci);
      if (!out.spec) out.message = 'All the numbers in this column are the same, so there is nothing to spread out.';
    } else {
      out.message = col.role === 'empty' || !col.filled
        ? 'This column is empty.'
        : `Almost every ${esc(col.header)} value is different (like names, IDs or notes), so there is nothing to add up or count. Try a column with repeating values instead.`;
    }
    return out;
  }

  /* ------------------------------------------------------------------ */
  /* Public: several columns (graph box)                                 */
  /* ------------------------------------------------------------------ */
  /**
   * idxs: column indexes in the order they were dropped.
   * returns { spec|null, message, skipped:[headers], roles:{group, split, measures} }
   */
  function forCombo(a, idxs, o = {}) {
    const cols = idxs.map((i) => a.columns[i]).filter(Boolean);
    const fams = cols.map((c) => family(a, c));
    const skipped = cols.filter((c, i) => fams[i] === 'list').map((c) => c.header);
    const dates = cols.filter((c, i) => fams[i] === 'date');
    const cats = cols.filter((c, i) => fams[i] === 'cat');
    const nums = cols.filter((c, i) => fams[i] === 'num');
    const res = { spec: null, message: '', skipped, roles: {} };
    if (!cols.length) return res;

    const group = dates[0] || cats[0] || null;
    const splitBy = group ? (dates[0] ? cats[0] : cats[1]) || null : null;
    if (group) {
      res.roles.group = group.index;
      if (splitBy) {
        res.roles.split = splitBy.index;
        if (nums[0]) res.roles.measures = [nums[0].index];
        res.spec = split(a, group.index, splitBy.index, nums[0] ? nums[0].index : null, o);
      } else if (nums.length >= 2) {
        res.roles.measures = nums.map((n) => n.index);
        res.spec = multi(a, group.index, nums.map((n) => n.index), o);
      } else {
        if (nums[0]) res.roles.measures = [nums[0].index];
        res.spec = grouped(a, group.index, nums[0] ? nums[0].index : null, o);
      }
    } else if (nums.length >= 2) {
      res.roles.measures = [nums[0].index, nums[1].index];
      res.spec = scatter(a, nums[0].index, nums[1].index);
      if (!res.spec) res.message = 'These two columns do not have enough rows with numbers in both.';
    } else if (nums.length === 1) {
      res.roles.measures = [nums[0].index];
      res.spec = spread(a, nums[0].index);
      if (!res.spec) res.message = `Every ${esc(nums[0].header)} value is the same.`;
    } else {
      res.message = `${skipped.map((h) => `“${esc(h)}”`).join(' and ')} ${skipped.length === 1 ? 'has' : 'have'} almost all different values, so ${skipped.length === 1 ? 'it' : 'they'} can't be counted up. Add a column with repeating values (like a category, place or date) or numbers.`;
    }
    if (res.spec && !res.spec.labels.length && res.spec.kind !== 'scatter') { res.spec = null; res.message = 'No values to show for this mix of columns.'; }
    return res;
  }

  /** A few good starting combinations for an empty graph box. */
  function suggestions(a) {
    const out = [];
    const D = a.dimensions, M = a.measures, T = a.times;
    const add = (idxs) => { if (idxs.every((i) => i != null) && !out.some((s) => s.join() === idxs.join())) out.push(idxs); };
    if (D[0] && M[0]) add([D[0].index, M[0].index]);
    if (T[0] && M[0]) add([T[0].index, M[0].index]);
    if (D[0] && D[1]) add([D[0].index, D[1].index]);
    if (D[0] && !M[0]) add([D[0].index]);
    if (T[0] && !M[0]) add([T[0].index]);
    if (!out.length && M[0]) add([M[0].index]);
    return out.slice(0, 3);
  }

  /** Columns worth a "good for graphs" dot in the table header. */
  function suggestedColumns(a) {
    const s = new Set();
    a.dimensions.slice(0, 3).forEach((c) => s.add(c.index));
    a.measures.slice(0, 2).forEach((c) => s.add(c.index));
    a.times.slice(0, 1).forEach((c) => s.add(c.index));
    return s;
  }

  DF.Graphs = { family, facts, forColumn, forCombo, suggestions, suggestedColumns, TYPE_WORD, TYPE_ICON, aggWord };
})(typeof window !== 'undefined' ? window : globalThis);
