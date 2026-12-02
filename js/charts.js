/* ==========================================================================
   DataFurnace — Casting moulds (Chart.js rendering)
   Turns a chart spec from the analyzer into a themed, interactive Chart.js
   chart: molten gradients, staggered "pour" animation, rich tooltips and
   click-to-inspect.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});

  // Warm forge tones interleaved with cool "quenched steel" tones so that
  // neighbouring slices stay distinguishable.
  const PALETTE = ['#ff7a1a', '#5ab4dc', '#ffc94d', '#e5484d', '#7fd1b9', '#c2410c', '#b48ef0', '#f59e0b', '#94a3b8', '#f472b6', '#a3e635', '#fb923c'];
  const TEXT = '#5b4334';
  const GRID = 'rgba(154, 52, 18, 0.10)';
  const BG = '#fffaf5';

  const TYPE_INFO = {
    bar: { label: 'Vertical bars', icon: 'bar' },
    hbar: { label: 'Horizontal bars', icon: 'hbar' },
    line: { label: 'Line', icon: 'line' },
    area: { label: 'Area', icon: 'area' },
    doughnut: { label: 'Doughnut', icon: 'doughnut' },
    pie: { label: 'Pie', icon: 'pie' },
    polarArea: { label: 'Polar area', icon: 'polar' },
    scatter: { label: 'Scatter', icon: 'scatter' },
    stacked: { label: 'Stacked bars', icon: 'stacked' },
    'stacked-h': { label: 'Stacked horizontal', icon: 'stackedh' },
    grouped: { label: 'Grouped bars', icon: 'grouped' },
    'grouped-h': { label: 'Grouped horizontal', icon: 'groupedh' }
  };

  let defaultsSet = false;
  function setDefaults() {
    if (defaultsSet || !root.Chart) return;
    const C = root.Chart;
    C.defaults.color = TEXT;
    C.defaults.font.family = "'IBM Plex Sans', 'Segoe UI', system-ui, sans-serif";
    C.defaults.font.size = 12;
    C.defaults.borderColor = GRID;
    C.defaults.plugins.legend.labels.usePointStyle = true;
    C.defaults.plugins.legend.labels.pointStyle = 'rectRounded';
    C.defaults.maintainAspectRatio = false;
    C.register(backgroundPlugin, centerTextPlugin);
    defaultsSet = true;
  }

  /* Paints the dark forge background (so exported PNGs are not transparent). */
  const backgroundPlugin = {
    id: 'dfBackground',
    beforeDraw(chart, args, opts) {
      if (!opts || !opts.enabled) return;
      const { ctx, width, height } = chart;
      ctx.save();
      ctx.fillStyle = BG;
      ctx.fillRect(0, 0, width, height);
      ctx.restore();
    }
  };

  /* Total in the hole of a doughnut. */
  const centerTextPlugin = {
    id: 'dfCenter',
    afterDraw(chart, args, opts) {
      if (!opts || !opts.text || chart.config.type !== 'doughnut') return;
      const meta = chart.getDatasetMeta(0);
      if (!meta || !meta.data || !meta.data[0]) return;
      const { x, y } = meta.data[0];
      const ctx = chart.ctx;
      ctx.save();
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillStyle = '#2b1a12';
      ctx.font = "800 22px 'Big Shoulders Display', 'Impact', sans-serif";
      ctx.fillText(opts.text, x, y - 7);
      ctx.fillStyle = '#9a7f6c';
      ctx.font = "500 11px 'IBM Plex Sans', sans-serif";
      ctx.fillText(opts.sub || 'total', x, y + 13);
      ctx.restore();
    }
  };

  function moltenGradient(ctx, area, horizontal) {
    if (!area) return '#ff7a1a';
    const g = horizontal ? ctx.createLinearGradient(area.left, 0, area.right, 0) : ctx.createLinearGradient(0, area.bottom, 0, area.top);
    g.addColorStop(0, '#b3260f');
    g.addColorStop(0.45, '#ff6a13');
    g.addColorStop(1, '#ffcf5a');
    return g;
  }
  function moltenGlow(ctx, area, horizontal) {
    if (!area) return '#ffd27a';
    const g = horizontal ? ctx.createLinearGradient(area.left, 0, area.right, 0) : ctx.createLinearGradient(0, area.bottom, 0, area.top);
    g.addColorStop(0, '#ff4d1f');
    g.addColorStop(1, '#fff0b3');
    return g;
  }
  function areaFill(ctx, area, color) {
    if (!area) return 'rgba(255,122,26,0.2)';
    const g = ctx.createLinearGradient(0, area.top, 0, area.bottom);
    g.addColorStop(0, color + '88');
    g.addColorStop(1, color + '05');
    return g;
  }

  const truncate = (s, n = 22) => { s = String(s); return s.length > n ? s.slice(0, n - 1) + '…' : s; };

  /**
   * Render a spec into a canvas.
   * opts: { type, onClick(index, datasetIndex), exportBg }
   */
  function render(canvas, spec, opts = {}) {
    if (!root.Chart) throw new Error('Chart library failed to load.');
    setDefaults();
    const type = opts.type || spec.defaultType;
    const Fmt = DF.Fmt;
    const fmt = spec.format || { type: 'number' };
    const isPie = ['doughnut', 'pie', 'polarArea'].includes(type);
    const horizontal = ['hbar', 'stacked-h', 'grouped-h'].includes(type);
    const stacked = type === 'stacked' || type === 'stacked-h';
    const multi = spec.datasets.length > 1;
    const reduce = root.matchMedia && root.matchMedia('(prefers-reduced-motion: reduce)').matches;

    let chartType = 'bar';
    if (type === 'line' || type === 'area') chartType = 'line';
    else if (isPie) chartType = type;
    else if (type === 'scatter') chartType = 'scatter';

    const total = !multi && spec.datasets[0] ? spec.datasets[0].data.reduce((a, b) => a + (typeof b === 'number' ? b : 0), 0) : 0;
    const shareOK = !multi && ['sum', 'count'].includes(spec.agg || (spec.kind === 'count' || spec.kind === 'bracket' ? 'count' : '')) && total > 0;

    const datasets = spec.datasets.map((ds, di) => {
      const base = { label: ds.label, data: ds.data };
      if (chartType === 'scatter') {
        return { ...base, backgroundColor: 'rgba(255,122,26,0.55)', borderColor: '#ffb347', borderWidth: 1, pointRadius: 4, pointHoverRadius: 7 };
      }
      if (isPie) {
        const colors = ds.data.map((_, i) => PALETTE[i % PALETTE.length]);
        return { ...base, backgroundColor: type === 'polarArea' ? colors.map((c) => c + 'cc') : colors, borderColor: BG, borderWidth: 2, hoverOffset: 12, hoverBorderColor: '#ffffff' };
      }
      if (chartType === 'line') {
        const color = multi ? PALETTE[di % PALETTE.length] : '#ff7a1a';
        return {
          ...base, borderColor: color, borderWidth: 2.5, tension: 0.35, pointRadius: ds.data.length > 40 ? 0 : 3, pointHoverRadius: 6,
          pointBackgroundColor: '#ffd27a', pointBorderColor: color, fill: type === 'area',
          backgroundColor: (c) => areaFill(c.chart.ctx, c.chart.chartArea, color)
        };
      }
      // bars
      if (multi) {
        const color = PALETTE[di % PALETTE.length];
        return { ...base, backgroundColor: color + 'dd', hoverBackgroundColor: color, borderRadius: stacked ? 2 : 5, borderSkipped: stacked ? false : 'start', maxBarThickness: 46 };
      }
      return {
        ...base,
        backgroundColor: (c) => moltenGradient(c.chart.ctx, c.chart.chartArea, horizontal),
        hoverBackgroundColor: (c) => moltenGlow(c.chart.ctx, c.chart.chartArea, horizontal),
        borderRadius: 6, borderSkipped: 'start', maxBarThickness: 52
      };
    });

    const valueAxis = {
      beginAtZero: true,
      stacked,
      grid: { color: GRID },
      border: { display: false },
      ticks: { callback: (v) => Fmt.value(v, fmt, true), maxTicksLimit: 7 }
    };
    if (spec.fixedMax) valueAxis.max = spec.fixedMax;
    const catAxis = {
      stacked,
      grid: { display: false },
      border: { color: 'rgba(154,52,18,0.25)' },
      ticks: { autoSkip: !horizontal, maxRotation: 40, callback: function (v) { return truncate(this.getLabelForValue(v), horizontal ? 24 : 16); } }
    };

    let scales;
    if (isPie) scales = {};
    else if (chartType === 'scatter') {
      scales = {
        x: { ...valueAxis, beginAtZero: false, title: { display: true, text: spec.xLabel, color: '#9a7f6c' }, ticks: { callback: (v) => Fmt.value(v, spec.xFormat, true), maxTicksLimit: 7 } },
        y: { ...valueAxis, beginAtZero: false, title: { display: true, text: spec.yLabel, color: '#9a7f6c' } }
      };
    } else scales = horizontal ? { x: valueAxis, y: catAxis } : { x: catAxis, y: valueAxis };

    const config = {
      type: chartType,
      data: { labels: chartType === 'scatter' ? undefined : spec.labels, datasets },
      options: {
        indexAxis: horizontal ? 'y' : 'x',
        responsive: true,
        maintainAspectRatio: false,
        interaction: chartType === 'line' ? { mode: 'index', intersect: false } : { mode: 'nearest', intersect: true },
        animation: reduce ? false : {
          duration: 900,
          easing: 'easeOutQuart',
          delay: (c) => (c.type === 'data' && c.mode === 'default' ? Math.min(c.dataIndex * 45 + c.datasetIndex * 90, 900) : 0)
        },
        layout: { padding: { top: 6, right: 12, bottom: 4, left: 4 } },
        scales,
        plugins: {
          dfBackground: { enabled: !!opts.exportBg },
          dfCenter: type === 'doughnut' ? { text: Fmt.value(total, fmt, true), sub: spec.agg === 'count' || spec.kind === 'count' ? 'records' : 'total' } : {},
          legend: {
            display: isPie || multi,
            position: isPie ? 'right' : 'top',
            labels: { color: TEXT, boxWidth: 12, padding: 12, generateLabels: isPie ? pieLegend(fmt, total) : undefined }
          },
          tooltip: {
            backgroundColor: 'rgba(22, 13, 9, 0.96)',
            borderColor: 'rgba(255, 122, 26, 0.55)',
            borderWidth: 1,
            titleColor: '#ffd9a8',
            bodyColor: '#f3e6d8',
            titleFont: { weight: '700', size: 13 },
            padding: 12,
            cornerRadius: 10,
            displayColors: multi || isPie,
            callbacks: {
              title: (items) => (chartType === 'scatter' ? '' : items[0] ? items[0].label : ''),
              label: (item) => {
                if (chartType === 'scatter') return `${spec.xLabel}: ${Fmt.value(item.raw.x, spec.xFormat)}  ·  ${spec.yLabel}: ${Fmt.value(item.raw.y, fmt)}`;
                const v = item.raw;
                let s = `${multi || isPie ? item.dataset.label + ': ' : ''}${Fmt.value(v, fmt)}`;
                if (isPie) s = `${Fmt.value(v, fmt)}`;
                if (shareOK && typeof v === 'number') s += `  (${Fmt.pct(v / total)})`;
                return s;
              },
              afterBody: () => (opts.onClick && chartType !== 'scatter' ? ['', 'Click to show these rows in the table'] : [])
            }
          }
        },
        onHover: (evt, els) => {
          const t = evt.native && evt.native.target;
          if (t) t.style.cursor = els.length && opts.onClick ? 'pointer' : 'default';
        },
        onClick: (evt, els) => {
          if (!opts.onClick || !els.length) return;
          opts.onClick(els[0].index, els[0].datasetIndex);
        }
      }
    };
    if (type === 'doughnut') config.options.cutout = '62%';
    if (type === 'polarArea') config.options.scales = { r: { grid: { color: GRID }, angleLines: { color: GRID }, ticks: { display: false, backdropColor: 'transparent' } } };

    return new root.Chart(canvas, config);
  }

  function pieLegend(fmt, total) {
    return function (chart) {
      const ds = chart.data.datasets[0];
      return chart.data.labels.map((l, i) => {
        const meta = chart.getDatasetMeta(0);
        const hidden = meta.data[i] && meta.data[i].hidden;
        const v = ds.data[i];
        return {
          text: `${truncate(l, 20)}  ${total ? DF.Fmt.pct(v / total) : ''}`,
          fillStyle: Array.isArray(ds.backgroundColor) ? ds.backgroundColor[i] : PALETTE[i % PALETTE.length],
          strokeStyle: 'transparent', fontColor: hidden ? '#c9b3a2' : TEXT, hidden: !!hidden, index: i, pointStyle: 'rectRounded'
        };
      });
    };
  }

  /** Height (px) a chart wants, so long horizontal bar charts stay readable. */
  function idealHeight(spec, type) {
    const horizontal = ['hbar', 'stacked-h', 'grouped-h'].includes(type || spec.defaultType);
    if (horizontal) return Math.max(280, Math.min(900, spec.labels.length * (spec.datasets.length > 1 ? 18 * Math.min(3, spec.datasets.length) : 30) + 70));
    return 300;
  }

  /** Export the chart as PNG with the forge background painted in. */
  function toPNG(chart) {
    chart.options.plugins.dfBackground.enabled = true;
    chart.update('none');
    const url = chart.toBase64Image('image/png', 1);
    chart.options.plugins.dfBackground.enabled = false;
    chart.update('none');
    return url;
  }

  DF.Charts = { render, idealHeight, toPNG, PALETTE, TYPE_INFO };
})(typeof window !== 'undefined' ? window : globalThis);
