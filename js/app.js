/* ==========================================================================
   DataFurnace — App controller
   File intake, the melting sequence, and the table-first results view:
     • the table (hover glows a column, click opens its graph panel)
     • the graph box (drag column names in to combine them)
     • the clean-up dialog (typo fixes you can undo, rows left out)
   Each part renders inside its own safety net so one failure never takes
   the whole page down.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = root.DF || {};
  const { Effects } = DF;
  const $ = (sel, el = document) => el.querySelector(sel);
  const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const icon = (name, cls = '') => `<svg class="ic ${cls}"><use href="#i-${name}"/></svg>`;
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  // Storage can be blocked (privacy modes, some file:// setups); never let that break the page.
  const store = {
    get(k) { try { return root.localStorage.getItem(k); } catch (e) { return null; } },
    set(k, v) { try { root.localStorage.setItem(k, v); } catch (e) { /* ignore */ } }
  };

  const SPREADSHEET_EXT = ['xlsx', 'xlsm', 'xlsb', 'xls', 'ods', 'fods', 'csv', 'tsv', 'txt'];
  const DOCUMENT_EXT = ['docx', 'pdf'];   // read by documents.js
  const FUTURE_EXT = { rtf: 'Rich text', odt: 'OpenDocument text', ppt: 'PowerPoint', pptx: 'PowerPoint' };
  const MAX_BYTES = 60 * 1024 * 1024;
  const BOX_MAX = 3;

  const S = {
    book: null, fileName: '', tableIdx: 0, analysis: null, busy: false,
    rejected: new Map(),
    table: null,                       // { search, sortCol, sortDir, page, pageSize, filter }
    box: [], boxOpts: {}, boxChart: null, boxSpec: null,
    boxHidden: new Set(),              // columns kept in the graph box but switched off (eye toggle)
    panel: null, panelChart: null, panelSpec: null,   // panel: { col, by, agg, top, type }
    panelMin: false,                   // panel tucked away into the tab on the right
    panelWide: false,                  // wider panel (PC screens)
    modalChart: null, hoverIdx: -1, suppressClick: false
  };
  const freshTable = () => ({ search: '', sortCol: null, sortDir: 1, page: 0, pageSize: S.table ? S.table.pageSize : 100, filter: null });
  S.table = freshTable();

  /* ======================================================================
     Safety nets
     ====================================================================== */
  function safe(label, fn, fallbackEl) {
    try { return fn(); }
    catch (err) {
      console.error(`[DataFurnace] ${label} failed:`, err);
      if (fallbackEl) fallbackEl.innerHTML = `<div class="cast-error">${icon('warn')}<div><b>This part couldn't load.</b><br><span class="muted">${esc(err && err.message || err)}</span></div></div>`;
      Effects.toast(`${label} had a problem`, 'Everything else still works. ' + (err && err.message ? err.message : ''), 'error');
      return null;
    }
  }

  root.addEventListener('error', (e) => {
    if (!e || !e.message || /ResizeObserver/.test(e.message)) return;
    hideOverlay();
    S.busy = false;
    Effects.toast('Something went wrong', e.message, 'error');
  });
  root.addEventListener('unhandledrejection', (e) => {
    hideOverlay();
    S.busy = false;
    Effects.toast('Something went wrong', String(e.reason && e.reason.message || e.reason || 'Unknown error'), 'error');
  });

  /* ======================================================================
     Init
     ====================================================================== */
  function init() {
    showVersion();
    Effects.Embers.init($('#embers'));
    setMotion(store.get('df-calm') !== '1');
    Effects.scrollHeat($('#scrollHeat'));
    Effects.reveal();

    if (!root.XLSX || !root.Chart) {
      Effects.toast('A file is missing', `Could not load ${!root.XLSX ? 'the spreadsheet reader' : 'the chart library'}. Make sure the js/vendor folder is present.`, 'error', 0);
    }

    // Upload area
    const dz = $('#dropzone');
    const furnace = $('#furnaceBody');
    const input = $('#fileInput');
    dz.addEventListener('click', () => input.click());
    dz.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
    input.addEventListener('change', () => { if (input.files && input.files[0]) handleFile(input.files[0]); input.value = ''; });

    let dragDepth = 0;
    const isFileDrag = (e) => e.dataTransfer && [...(e.dataTransfer.types || [])].includes('Files');
    document.addEventListener('dragenter', (e) => { if (!isFileDrag(e)) return; e.preventDefault(); dragDepth++; furnace.classList.add('hot'); });
    document.addEventListener('dragover', (e) => { if (!isFileDrag(e)) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; });
    document.addEventListener('dragleave', (e) => { if (!isFileDrag(e)) return; dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) furnace.classList.remove('hot'); });
    document.addEventListener('drop', (e) => {
      if (!isFileDrag(e)) return;
      e.preventDefault();
      dragDepth = 0;
      furnace.classList.remove('hot');
      const files = e.dataTransfer.files;
      if (files && files.length) {
        if (files.length > 1) Effects.toast('One file at a time', `Opening “${files[0].name}”. Drop the others after this one.`, 'info');
        handleFile(files[0]);
      }
    });

    $('#sampleBtn').addEventListener('click', () => {
      if (!root.XLSX) return Effects.toast('Spreadsheet reader missing', 'js/vendor/xlsx.full.min.js did not load.', 'error');
      const buf = safe('Building the sample', () => DF.Sample.build(root.XLSX));
      if (buf) smelt(buf, DF.Sample.fileName);
    });

    $('#motionToggle').addEventListener('click', () => {
      const on = $('#motionToggle').getAttribute('aria-pressed') !== 'true';
      setMotion(on);
      store.set('df-calm', on ? '0' : '1');
    });

    $('#newBatchBtn').addEventListener('click', () => {
      $('#furnace').scrollIntoView({ behavior: 'smooth', block: 'center' });
      setTimeout(() => input.click(), 500);
    });

    // Download menu
    const exportBtn = $('#exportBtn');
    const list = $('#exportMenu .menu-list');
    exportBtn.addEventListener('click', (e) => { e.stopPropagation(); const open = list.hidden; list.hidden = !open; exportBtn.setAttribute('aria-expanded', String(open)); });
    document.addEventListener('click', () => { list.hidden = true; exportBtn.setAttribute('aria-expanded', 'false'); });
    $$('[data-export]', list).forEach((b) => b.addEventListener('click', () => safe('Download', () => exportData(b.dataset.export))));

    // Clean-up dialog
    $('#fixAll').addEventListener('click', () => { if (!S.analysis) return; S.rejected.set(currentTable().id, new Set()); remelt('All typo fixes are on'); });
    $('#fixNone').addEventListener('click', () => { if (!S.analysis) return; S.rejected.set(currentTable().id, new Set(S.analysis.corrections.map((c) => c.id))); remelt('All typo fixes undone'); });
    $$('#cleanup [data-close]').forEach((b) => b.addEventListener('click', closeCleanup));
    // Any "See what changed" link (clean-up note, column panel, graph box) opens the dialog
    document.addEventListener('click', (e) => { if (e.target.closest('[data-open-cleanup]')) openCleanup(); });

    // Table
    setupTable();
    setupDrag();

    // Graph box
    $('#gbAdd').addEventListener('change', (e) => { const v = e.target.value; e.target.value = ''; if (v !== '') addToBox(+v); });
    $('#gbSuggest').addEventListener('click', (e) => {
      const b = e.target.closest('[data-suggest]');
      if (!b) return;
      S.box = b.dataset.suggest.split(',').map(Number);
      S.boxOpts = {};
      S.boxHidden.clear();
      safe('Graph box', renderBox, $('#gbBody'));
      refreshHeaderMarks();
    });
    $('#gbChips').addEventListener('click', (e) => {
      const t = e.target.closest('[data-toggle]');
      if (t) {
        const ci = +t.dataset.toggle;
        if (S.boxHidden.has(ci)) S.boxHidden.delete(ci); else S.boxHidden.add(ci);
        S.boxOpts.type = null;
        safe('Graph box', renderBox, $('#gbBody'));
        refreshHeaderMarks();
        return;
      }
      const b = e.target.closest('[data-remove]');
      if (!b) return;
      S.boxHidden.delete(S.box[+b.dataset.remove]);
      S.box.splice(+b.dataset.remove, 1);
      S.boxOpts.type = null;
      safe('Graph box', renderBox, $('#gbBody'));
      refreshHeaderMarks();
    });
    $('#gbTools').addEventListener('click', onBoxTool);
    $('#gbTools').addEventListener('change', onBoxTool);

    // Column panel
    $('#cpClose').addEventListener('click', closePanel);
    $('#cpMin').addEventListener('click', (e) => { e.stopPropagation(); minimizePanel(); });
    $('#cpTab').addEventListener('click', (e) => { e.stopPropagation(); restorePanel(); });
    $('#cpWide').addEventListener('click', () => setPanelWide(!S.panelWide));
    setPanelWide(store.get('df-panel-wide') === '1', true);
    // Clicking anywhere outside the panel (except the table, where a click picks another column) closes it.
    // A minimized panel stays tucked away until it is reopened or closed.
    document.addEventListener('click', (e) => {
      if (!S.panel || S.panelMin || !document.contains(e.target)) return;
      if (e.target.closest('#colPanel, #cpTab, #sheet, #modal, #cleanup, #toasts, #introLayer')) return;
      closePanel();
    });
    $('#introReplay').addEventListener('click', (e) => { e.stopPropagation(); runIntro(true); });
    $('#cpActions').addEventListener('click', onPanelAction);
    $('#cpControls').addEventListener('click', onPanelControl);
    $('#cpControls').addEventListener('change', onPanelControl);

    // Modal
    $$('#modal [data-close]').forEach((b) => b.addEventListener('click', closeModal));
    document.addEventListener('keydown', (e) => {
      if (e.key !== 'Escape') return;
      if (!$('#modal').hidden) closeModal();
      else if (!$('#cleanup').hidden) closeCleanup();
      else if (S.panel && !S.panelMin) closePanel();
    });

    // index.html?sample loads the sample file straight away (handy for demos)
    if (/[?&]sample\b/.test(root.location.search)) setTimeout(() => $('#sampleBtn').click(), 300);
  }

  /* The version lives in <meta name="version">; the furnace crown and footer show it. */
  function showVersion() {
    const meta = document.querySelector('meta[name="version"]');
    const v = (meta && meta.content) || DF.version || '';
    if (!v) return;
    DF.version = v;
    $$('[data-version]').forEach((el) => { el.textContent = 'v' + v; });
  }

  function setMotion(on) {
    $('#motionToggle').setAttribute('aria-pressed', String(on));
    document.body.classList.toggle('calm', !on);
    Effects.Embers.enabled = on;
    if (on) Effects.Embers.start(); else Effects.Embers.stop();
  }

  /* ======================================================================
     File intake
     ====================================================================== */
  async function handleFile(file) {
    if (S.busy) return Effects.toast('Still working', 'Wait for the current file to finish.', 'info');
    const name = file.name || 'upload';
    const ext = (name.split('.').pop() || '').toLowerCase();
    if (ext === 'doc') return Effects.toast('Old Word format (.doc)', 'Open it in Word, choose File › Save As › Word Document (.docx), and drop in the new file.', 'info', 10000);
    if (FUTURE_EXT[ext]) return Effects.toast(`${FUTURE_EXT[ext]} files aren't supported yet`, 'DataFurnace reads spreadsheets (Excel, CSV, ODS), Word (.docx) and PDF files. Try copying the table into Excel or Word.', 'info', 9000);
    if (!SPREADSHEET_EXT.includes(ext) && !DOCUMENT_EXT.includes(ext)) return Effects.toast("Can't open that file", `DataFurnace can't read “.${ext}” files. Try Excel (.xlsx, .xls), .csv, Word (.docx) or PDF.`, 'error');
    if (!file.size) return Effects.toast('Empty file', 'That file has nothing in it (0 bytes).', 'error');
    if (file.size > MAX_BYTES) return Effects.toast('File too big', `The file is ${(file.size / 1048576).toFixed(1)} MB. The limit is 60 MB.`, 'error');
    if (file.size > 15 * 1048576) Effects.toast('Big file', 'This may take a little longer.', 'info');
    let buf;
    try {
      buf = file.arrayBuffer ? await file.arrayBuffer() : await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(r.error); r.readAsArrayBuffer(file); });
    } catch (e) {
      return Effects.toast('Could not read the file', String(e && e.message || e), 'error');
    }
    smelt(buf, name);
  }

  /* ======================================================================
     Melting sequence (the loading screen)
     ====================================================================== */
  function showOverlay(name) {
    $('#ovFile').textContent = name;
    $$('#stages li').forEach((li) => li.classList.remove('active', 'done'));
    $('#melt').style.height = '6%';
    $('#ovLog').textContent = '';
    $('#overlay').hidden = false;
    document.body.classList.add('no-scroll');
  }
  function hideOverlay() {
    const ov = $('#overlay');
    if (ov) ov.hidden = true;
    document.body.classList.remove('no-scroll');
  }
  const STAGES = ['charge', 'smelt', 'slag', 'purify', 'cast'];
  async function stage(name, log, quick) {
    const i = STAGES.indexOf(name);
    $$('#stages li').forEach((li, j) => { li.classList.toggle('done', j < i); li.classList.toggle('active', j === i); });
    $('#melt').style.height = `${12 + (i / (STAGES.length - 1)) * 76}%`;
    if (log) $('#ovLog').textContent = log;
    await sleep(quick ? 60 : 380);
  }

  async function smelt(buffer, name) {
    if (S.busy) return;
    S.busy = true;
    const quick = Effects.reduceMotion();
    Effects.Embers.burst(70, $('#dropzone'));
    $('#furnaceBody').classList.add('gulp');
    setTimeout(() => $('#furnaceBody').classList.remove('gulp'), 800);
    showOverlay(name);
    try {
      await stage('charge', `Reading ${formatBytes(buffer.byteLength)}…`, quick);
      let book;
      const docKind = DF.Documents && DF.Documents.kindOf(name);
      if (docKind) {
        try {
          book = await DF.Documents.read(new Uint8Array(buffer), name, root.XLSX, (p, n) => { if (n > 1) $('#ovLog').textContent = `Reading page ${p} of ${n}…`; });
        } catch (e) { throw friendly(e, docKind); }
      } else {
        try { book = DF.Parser.parseWorkbook(new Uint8Array(buffer), name, root.XLSX); }
        catch (e) { throw friendly(e); }
      }
      const tablesFound = `${book.tables.length} table${book.tables.length === 1 ? '' : 's'} found`;
      await stage('smelt', docKind === 'pdf' ? `${book.stats.pages} page${book.stats.pages === 1 ? '' : 's'}, ${tablesFound}` : docKind === 'word' ? tablesFound : `${book.sheets.length} sheet${book.sheets.length === 1 ? '' : 's'}, ${tablesFound}`, quick);
      if (!book.tables.length) {
        if (docKind === 'word' && !book.formLike) throw new Error(book.stats.tables ? "No table found. The Word tables in this file don't have a row of column names with data under them." : 'No table found. DataFurnace reads tables made with Insert › Table in Word, and lines laid out with tabs. This file has neither.');
        if (docKind === 'pdf' && !book.formLike) throw new Error("No table found. We couldn't find rows and columns that line up in this PDF. If you have the original Word or Excel file, drop that in instead.");
        if (book.formLike) throw new Error('This looks like a filled-in form (labels with their values), not a table, so there is nothing to count or graph. Feed a sheet with a row of column names and records under it.');
        const why = book.sheets.every((s) => s.empty) ? 'Every sheet is empty.' : "We couldn't find a block of rows and columns to read as a table.";
        throw new Error(`No table found. ${why} Make sure the data has a row of column names with at least one row under it.`);
      }
      const leftOut = book.tables.reduce((a, t) => a + (t.slag || []).length, 0);
      await stage('slag', leftOut ? `${leftOut} extra row${leftOut === 1 ? '' : 's'} left out` : 'Nothing extra to remove', quick);

      // Show the biggest table first
      let best = 0;
      book.tables.forEach((t, i) => { if (t.rows.length * t.headers.length > book.tables[best].rows.length * book.tables[best].headers.length) best = i; });
      S.book = book;
      S.fileName = name;
      S.tableIdx = best;
      S.rejected = new Map();
      resetView();

      const analysis = DF.Analyzer.analyze(book.tables[best], { rejected: new Set() });
      const fixes = analysis.corrections.length;
      await stage('purify', fixes ? `${fixes} typo${fixes === 1 ? '' : 's'} fixed` : 'No typos found', quick);
      S.analysis = analysis;
      await stage('cast', `${analysis.rowCount.toLocaleString()} rows × ${analysis.columns.length} columns`, quick);

      $$('#stages li').forEach((li) => { li.classList.remove('active'); li.classList.add('done'); });
      $('#melt').style.height = '92%';
      await sleep(quick ? 0 : 300);
      hideOverlay();
      document.body.classList.add('has-data');
      const res = $('#results');
      res.hidden = false;
      res.classList.remove('rise');
      void res.offsetWidth; // restart the rise animation
      if (!quick) res.classList.add('rise');
      clearTimeout(S.riseTimer);
      S.riseTimer = setTimeout(() => res.classList.remove('rise'), 2600);
      renderAll();
      const more = (book.tables.length > 1 ? ` This file has ${book.tables.length} tables; switch between them at the top.` : '')
        + (docKind === 'pdf' ? ' PDFs don\'t store tables, so this one was rebuilt from where the words sit. Give it a quick check.' : '');
      if (introWanted()) {
        runIntro();
      } else {
        requestAnimationFrame(() => res.scrollIntoView({ behavior: quick ? 'auto' : 'smooth' }));
        Effects.toast('Your table is ready', `Click any column to see it as a graph.${more}`, 'ok');
      }
    } catch (err) {
      console.error(err);
      hideOverlay();
      Effects.toast("Couldn't open this file", err && err.message ? err.message : String(err), 'error', 12000);
    } finally {
      S.busy = false;
    }
  }

  function friendly(e, docKind) {
    const m = String(e && e.message || e);
    if (docKind) return e instanceof Error ? e : new Error(m); // documents.js already explains its errors
    if (/password|encrypt/i.test(m)) return new Error('This file is password-protected. Open it in Excel, remove the password, save, and try again.');
    if (/zip|central directory|corrupt|end of data|invalid/i.test(m)) return new Error('This file looks damaged or is not really a spreadsheet. Try opening it in Excel and saving it again.');
    return e instanceof Error ? e : new Error(m);
  }
  const formatBytes = (n) => (n > 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);
  const currentTable = () => S.book.tables[S.tableIdx];

  function resetView() {
    S.table = freshTable();
    S.box = [];
    S.boxOpts = {};
    S.boxHidden.clear();
    closePanel();
    const ts = $('#tableSearch');
    if (ts) ts.value = '';
  }

  /* Re-run the analysis after typo fixes are switched on/off. */
  function remelt(message) {
    const t = currentTable();
    S.analysis = safe('Updating', () => DF.Analyzer.analyze(t, { rejected: S.rejected.get(t.id) || new Set() })) || S.analysis;
    renderAll(true);
    if (message) Effects.toast('Updated', message, 'ok', 2500);
  }

  function selectTable(i) {
    if (i === S.tableIdx || !S.book.tables[i]) return;
    S.tableIdx = i;
    resetView();
    const t = currentTable();
    S.analysis = safe('Reading table', () => DF.Analyzer.analyze(t, { rejected: S.rejected.get(t.id) || new Set() }));
    if (S.analysis) renderAll();
  }

  /* ======================================================================
     Rendering
     ====================================================================== */
  function renderAll(keep) {
    safe('Header', renderHeader);
    safe('Table list', renderPicker);
    safe('Clean-up note', renderCleanupNote);
    safe('Clean-up', renderCleanup);
    safe('Table', renderTable);
    safe('Graph box', renderBox, $('#gbBody'));
    if (keep && S.panel) safe('Column', renderPanel, $('#cpBody'));
  }

  function renderHeader() {
    const a = S.analysis, t = a.table;
    $('#resultsFile').textContent = S.fileName;
    const bits = [
      `${icon('layers')} ${esc(t.sheet)}${t.tableNo > 1 ? ` (table ${t.tableNo})` : ''}`,
      `${a.rowCount.toLocaleString()} rows`,
      `${a.columns.filter((c) => c.role !== 'empty').length} columns`
    ];
    if (a.ore && a.ore.confidence >= 0.5) bits.push(`<span class="tag" title="Our best guess from the column names">${icon(a.ore.icon || 'table')} Looks like: ${esc(a.ore.name)}</span>`);
    $('#resultsMeta').innerHTML = bits.join(' · ');
  }

  function renderPicker() {
    const box = $('#orePicker');
    const book = S.book;
    const items = [];
    if (book.tables.length > 1) {
      book.tables.forEach((t, i) => {
        items.push(`<button class="ore-tab ${i === S.tableIdx ? 'active' : ''}" role="tab" aria-selected="${i === S.tableIdx}" data-i="${i}" type="button">${icon('table')} ${esc(t.name)} <small>${t.rows.length.toLocaleString()} rows</small></button>`);
      });
    }
    box.innerHTML = items.join('');
    $$('.ore-tab[data-i]', box).forEach((b) => b.addEventListener('click', () => selectTable(+b.dataset.i)));
  }

  function renderCleanupNote() {
    const a = S.analysis;
    const fixes = a.corrections.filter((c) => c.applied).length;
    const left = (a.table.slag || []).length;
    const bits = [];
    if (fixes) bits.push(`${fixes} typo${fixes === 1 ? '' : 's'} fixed`);
    if (left) bits.push(`${left} extra row${left === 1 ? '' : 's'} left out (titles, notes, totals)`);
    if (a.table.headerRow > 1) bits.push(`column names found on row ${a.table.headerRow}`);
    const undone = a.corrections.length - fixes;
    if (undone) bits.push(`${undone} fix${undone === 1 ? '' : 'es'} switched off`);
    $('#cleanupNote').innerHTML = bits.length
      ? `${icon('check')} <span>Cleaned up: ${bits.join(' · ')}</span> <button class="link-btn" type="button" data-open-cleanup>See what changed</button>`
      : `${icon('check')} <span>Your table was already clean.</span>`;
  }

  /* ---------- Clean-up dialog -------------------------------------------- */
  function renderCleanup() {
    const a = S.analysis;
    const t = a.table;
    const fixes = a.corrections;
    $('#fixCount').textContent = fixes.length;
    const slag = t.slag || [];
    $('#slagCount').textContent = slag.length + (t.notes ? t.notes.length : 0);
    $('#fixList').innerHTML = fixes.length ? fixes.map((c, i) => `
      <li class="${c.applied ? '' : 'off'}">
        <label class="switch" title="${c.applied ? 'On: switch off to undo' : 'Off: switch on to apply'}"><input type="checkbox" data-fix="${i}" ${c.applied ? 'checked' : ''} aria-label="Fix ${esc(c.from)} to ${esc(c.to)}"><span></span></label>
        <div class="fix-main">
          <div class="fix-change"><span class="fix-from">${esc(c.from)}</span>${icon('chevron')}<span class="fix-to">${esc(c.to)}</span></div>
          <div class="fix-meta">${c.kind === 'header' ? 'Column name' : `In “${esc(c.column)}”, ${c.count} cell${c.count === 1 ? '' : 's'}`} · ${esc(c.reason)}</div>
        </div>
      </li>`).join('') : '<li class="ref-empty">No typos found. Spellings were already consistent.</li>';
    $$('#fixList input[data-fix]').forEach((inp) => inp.addEventListener('change', () => {
      const c = fixes[+inp.dataset.fix];
      const set = S.rejected.get(t.id) || new Set();
      if (inp.checked) set.delete(c.id); else set.add(c.id);
      S.rejected.set(t.id, set);
      remelt(`${inp.checked ? 'Fixed' : 'Undid'} “${c.from}” → “${c.to}”`);
    }));
    $('#slagList').innerHTML = slag.length ? slag.map((s) => `
      <li><span class="slag-row">${typeof s.row === 'number' ? `row ${s.row}` : esc(s.row)}</span><div><div class="slag-text">${esc(s.text) || '<i>empty</i>'}</div><div class="slag-meta">${esc(s.reason)}</div></div></li>`).join('')
      : '<li class="ref-empty">Nothing was left out. The table started right at the top.</li>';
    if (t.droppedEmpty && t.droppedEmpty.length) {
      $('#slagList').insertAdjacentHTML('beforeend', `<li><span class="slag-row">cols</span><div><div class="slag-text">${t.droppedEmpty.map(esc).join(', ')}</div><div class="slag-meta">Empty columns removed</div></div></li>`);
    }
    if (t.notes && t.notes.length) {
      if (!slag.length) $('#slagList').innerHTML = '';
      $('#slagList').insertAdjacentHTML('beforeend', t.notes.map((n) => `<li><span class="slag-row">note</span><div><div class="slag-text">${esc(n.text)}</div><div class="slag-meta">${esc(n.reason)}</div></div></li>`).join(''));
    }
  }
  function openCleanup() { $('#cleanup').hidden = false; document.body.classList.add('no-scroll'); $('#cleanup [data-close].icon-btn').focus(); }
  function closeCleanup() { if ($('#cleanup').hidden) return; $('#cleanup').hidden = true; if ($('#modal').hidden) document.body.classList.remove('no-scroll'); }

  /* ======================================================================
     The table
     ====================================================================== */
  const visibleCols = () => S.analysis.columns.filter((c) => c.role !== 'empty');

  function cellHTML(col, r, query) {
    const v = col.values[r];
    if (v === null || v === undefined) return '<td class="blank">—</td>';
    let text, cls = '';
    if (v instanceof Date) text = DF.Fmt.date(v);
    else if (typeof v === 'number') { text = col.role === 'id' || col.role === 'year' || col.role === 'contact' ? String(v) : DF.Fmt.value(v, col.format); cls = 'num'; }
    else text = String(v);
    let title = text;
    if (col.correctedRows && col.correctedRows.has(r)) { cls += ' purified'; title = `Typo fixed: was “${col.rawTextValues[r]}”`; }
    let html = esc(text);
    if (query) {
      const re = new RegExp(esc(query).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'ig');
      html = html.replace(re, (m) => `<mark>${m}</mark>`);
    }
    return `<td class="${cls}" title="${esc(title)}">${html}</td>`;
  }

  function tableRows() {
    const a = S.analysis;
    const T = S.table;
    let rows = T.filter ? [...T.filter.rows] : Array.from({ length: a.rowCount }, (_, i) => i);
    if (T.search) {
      const q = T.search.toLowerCase();
      rows = rows.filter((r) => a.columns.some((c) => {
        const v = c.values[r];
        if (v === null) return false;
        const s = v instanceof Date ? DF.Fmt.date(v) : typeof v === 'number' ? `${v} ${DF.Fmt.value(v, c.format)}` : String(v);
        return s.toLowerCase().includes(q);
      }));
    }
    if (T.sortCol !== null && a.columns[T.sortCol]) {
      const c = a.columns[T.sortCol];
      rows.sort((x, y) => {
        const vx = c.values[x], vy = c.values[y];
        if (vx === null && vy === null) return 0;
        if (vx === null) return 1;
        if (vy === null) return -1;
        if (vx instanceof Date || typeof vx === 'number') return (vx - vy) * T.sortDir;
        return String(vx).localeCompare(String(vy), undefined, { numeric: true }) * T.sortDir;
      });
    }
    return rows;
  }

  function renderTable() {
    const a = S.analysis;
    const T = S.table;
    const G = DF.Graphs;
    const cols = visibleCols();
    const rows = tableRows();
    const pages = Math.max(1, Math.ceil(rows.length / T.pageSize));
    T.page = Math.min(T.page, pages - 1);
    const slice = rows.slice(T.page * T.pageSize, (T.page + 1) * T.pageSize);
    const good = G.suggestedColumns(a);
    const head = cols.map((c) => {
      const sort = T.sortCol === c.index ? `<span class="th-sort" title="Sorted">${T.sortDir > 0 ? '▲' : '▼'}</span>` : '';
      const dot = good.has(c.index) ? '<span class="th-dot" title="Good for graphs"></span>' : '';
      return `<th data-col="${c.index}" tabindex="0" title="Click to see a graph, or drag into the graph box">
        <div class="th-in">${icon('grip', 'grip')}<div><span class="th-name">${esc(c.header)}${dot}${sort}</span><span class="th-type">${icon(G.TYPE_ICON[c.role] || 'tag')} ${esc(G.TYPE_WORD[c.role] || c.roleLabel)}<span class="th-inbox"></span></span></div></div></th>`;
    }).join('');
    const body = slice.length
      ? slice.map((r, i) => `<tr style="--r:${Math.min(i, 30)}"><td class="rownum" title="${esc((a.table.rowTitles && a.table.rowTitles[r]) || `Row ${a.table.rowNumbers[r] || r + 1} in your file`)}">${esc(a.table.rowNumbers[r] || r + 1)}</td>${cols.map((c) => cellHTML(c, r, T.search)).join('')}</tr>`).join('')
      : `<tr class="empty-row"><td colspan="${cols.length + 1}">No rows match${T.search ? ` “${esc(T.search)}”` : ''}.</td></tr>`;
    $('#sheet').innerHTML = `<thead><tr><th class="rownum" title="Row number in your file">#</th>${head}</tr></thead><tbody>${body}</tbody>`;
    S.hoverIdx = -1;
    refreshHeaderMarks();

    // Filter chip
    const filter = $('#tableFilter');
    if (T.filter) {
      filter.hidden = false;
      filter.innerHTML = `${icon('filter')} <span>${esc(T.filter.label)}</span> <button type="button" title="Show all rows" aria-label="Show all rows">${icon('close')}</button>`;
      $('button', filter).addEventListener('click', () => { T.filter = null; T.page = 0; renderTable(); });
    } else filter.hidden = true;

    // Pager
    const from = rows.length ? T.page * T.pageSize + 1 : 0;
    const to = Math.min(rows.length, (T.page + 1) * T.pageSize);
    $('#pager').innerHTML = `<span>Rows ${from.toLocaleString()}–${to.toLocaleString()} of ${rows.length.toLocaleString()}${rows.length !== a.rowCount ? ` (out of ${a.rowCount.toLocaleString()})` : ''}</span>
      <div class="pager-btns">
        <label class="page-size">Show <select id="pageSize">${[50, 100, 250, 500].map((n) => `<option ${n === T.pageSize ? 'selected' : ''}>${n}</option>`).join('')}</select></label>
        ${pages > 1 ? `<button type="button" data-p="prev" ${T.page === 0 ? 'disabled' : ''} aria-label="Previous page">‹</button>
        <button type="button" disabled>${T.page + 1} / ${pages}</button>
        <button type="button" data-p="next" ${T.page >= pages - 1 ? 'disabled' : ''} aria-label="Next page">›</button>` : ''}
      </div>`;
    $$('#pager button[data-p]').forEach((b) => b.addEventListener('click', () => {
      T.page += b.dataset.p === 'next' ? 1 : -1;
      renderTable();
      $('#sheetWrap').scrollTop = 0;
    }));
    $('#pageSize').addEventListener('change', (e) => { T.pageSize = +e.target.value; T.page = 0; renderTable(); });
    requestAnimationFrame(syncRail);
  }

  /* Header marks: which column is open in the panel, which are in the graph box. */
  function refreshHeaderMarks() {
    const table = $('#sheet');
    if (!table || !table.tHead) return;
    const ths = [...table.tHead.rows[0].cells];
    const picked = S.panel ? S.panel.col : null;
    ths.forEach((th, idx) => {
      if (!th.dataset.col) return;
      const ci = +th.dataset.col;
      const inBox = S.box.indexOf(ci);
      const tag = $('.th-inbox', th);
      if (tag) tag.textContent = inBox >= 0 ? (S.boxHidden.has(ci) ? ' · in graph box (hidden)' : ' · in graph box') : '';
      setColClass(idx, 'picked-col', ci === picked);
    });
  }

  function colCells(idx) {
    const table = $('#sheet');
    const out = [];
    for (const row of table.rows) { const c = row.cells[idx]; if (c && row.cells.length > 1) out.push(c); }
    return out;
  }
  function setColClass(idx, cls, on) {
    if (idx < 1) return;
    colCells(idx).forEach((c) => c.classList.toggle(cls, on));
  }

  function setupTable() {
    const table = $('#sheet');
    // Hover: glow the whole column
    table.addEventListener('mouseover', (e) => {
      if (document.body.classList.contains('dragging-col')) return;
      const cell = e.target.closest('td, th');
      const idx = cell && !cell.classList.contains('rownum') && cell.parentElement.cells.length > 1 ? cell.cellIndex : -1;
      if (idx === S.hoverIdx) return;
      if (S.hoverIdx > 0) setColClass(S.hoverIdx, 'hot-col', false);
      S.hoverIdx = idx;
      if (idx > 0) setColClass(idx, 'hot-col', true);
    });
    table.addEventListener('mouseleave', () => { if (S.hoverIdx > 0) setColClass(S.hoverIdx, 'hot-col', false); S.hoverIdx = -1; });
    // Click: open the column panel
    table.addEventListener('click', (e) => {
      if (S.suppressClick) { S.suppressClick = false; return; }
      const cell = e.target.closest('td, th');
      if (!cell || cell.classList.contains('rownum') || cell.parentElement.cells.length < 2) return;
      const th = table.tHead.rows[0].cells[cell.cellIndex];
      if (th && th.dataset.col) openPanel(+th.dataset.col);
    });
    table.addEventListener('keydown', (e) => {
      const th = e.target.closest('th[data-col]');
      if (th && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); openPanel(+th.dataset.col); }
    });

    // Search
    let timer;
    $('#tableSearch').addEventListener('input', (e) => { clearTimeout(timer); timer = setTimeout(() => { S.table.search = e.target.value.trim(); S.table.page = 0; safe('Table', renderTable); }, 180); });

    // Sideways scrolling: our own always-visible scrollbars above and below the table
    // (Windows 11 auto-hides the browser's own ones), arrow buttons, edge shadows.
    const wrap = $('#sheetWrap');
    $$('.hbar').forEach((bar) => {
      const thumb = bar.firstElementChild;
      let grab = null;
      thumb.addEventListener('pointerdown', (e) => {
        e.preventDefault();
        e.stopPropagation();
        grab = { x: e.clientX, left: wrap.scrollLeft };
        if (thumb.setPointerCapture) thumb.setPointerCapture(e.pointerId);
        bar.classList.add('grabbing');
      });
      thumb.addEventListener('pointermove', (e) => {
        if (!grab) return;
        const track = bar.clientWidth - thumb.offsetWidth;
        const max = wrap.scrollWidth - wrap.clientWidth;
        wrap.scrollLeft = grab.left + (e.clientX - grab.x) * (track > 0 ? max / track : 0);
      });
      const letGo = () => { grab = null; bar.classList.toggle('grabbing', false); };
      thumb.addEventListener('pointerup', letGo);
      thumb.addEventListener('pointercancel', letGo);
      // Clicking the track jumps most of a screen-width towards the click
      bar.addEventListener('pointerdown', (e) => {
        if (e.target === thumb) return;
        const r = thumb.getBoundingClientRect();
        wrap.scrollBy({ left: (e.clientX < r.left ? -1 : 1) * wrap.clientWidth * 0.8, behavior: 'smooth' });
      });
    });
    wrap.addEventListener('scroll', updateHbars, { passive: true });
    $('#scrollLeft').addEventListener('click', () => wrap.scrollBy({ left: -wrap.clientWidth * 0.7, behavior: 'smooth' }));
    $('#scrollRight').addEventListener('click', () => wrap.scrollBy({ left: wrap.clientWidth * 0.7, behavior: 'smooth' }));
    root.addEventListener('resize', () => requestAnimationFrame(syncRail));
    // Re-measure whenever the table itself changes width (new page, header marks, fonts loading...)
    if ('ResizeObserver' in root) new ResizeObserver(() => syncRail()).observe($('#sheet'));
  }

  function syncRail() {
    const wrap = $('#sheetWrap');
    if (!wrap) return;
    const over = wrap.scrollWidth > wrap.clientWidth + 1;
    $('#scrollLeft').hidden = !over;
    $('#scrollRight').hidden = !over;
    updateHbars();
  }
  function updateHbars() {
    const wrap = $('#sheetWrap');
    const max = wrap.scrollWidth - wrap.clientWidth;
    const over = max > 1;
    $$('.hbar').forEach((bar) => {
      bar.classList.toggle('no-overflow', !over);
      if (!over) return;
      const thumb = bar.firstElementChild;
      const w = Math.max(56, (bar.clientWidth * wrap.clientWidth) / wrap.scrollWidth);
      thumb.style.width = w + 'px';
      thumb.style.transform = `translateX(${(bar.clientWidth - w) * Math.min(1, wrap.scrollLeft / max)}px)`;
    });
    edgeShadows();
  }
  function edgeShadows() {
    const wrap = $('#sheetWrap');
    const max = wrap.scrollWidth - wrap.clientWidth;
    $('#sheetFrame').classList.toggle('more-left', wrap.scrollLeft > 2);
    $('#sheetFrame').classList.toggle('more-right', wrap.scrollLeft < max - 2);
    $('#scrollLeft').disabled = wrap.scrollLeft <= 2;
    $('#scrollRight').disabled = wrap.scrollLeft >= max - 2;
  }

  /** Show only some rows in the table (from clicking a bar). */
  function filterTable(pick) {
    if (!pick || !pick.rows) return;
    S.table.filter = { rows: new Set(pick.rows), label: `${pick.label} (${pick.rows.length.toLocaleString()} row${pick.rows.length === 1 ? '' : 's'})` };
    S.table.page = 0;
    renderTable();
    if (root.innerWidth < 760 && S.panel) minimizePanel();
    const panel = $('.sheet-panel');
    const r = panel.getBoundingClientRect();
    if (r.top > root.innerHeight * 0.6 || r.bottom < 120) panel.scrollIntoView({ behavior: 'smooth', block: 'start' });
    panel.animate && panel.animate([{ boxShadow: '0 0 0 2px rgba(255,122,26,.8)' }, { boxShadow: '0 0 0 0 rgba(255,122,26,0)' }], { duration: 900 });
  }

  /* ======================================================================
     Dragging column names into the graph box (mouse, pen and touch)
     ====================================================================== */
  function setupDrag() {
    let drag = null;
    const box = $('#graphBox');
    const dock = $('#dropDock');
    const overBox = (x, y) => {
      const el = document.elementFromPoint(x, y);
      return !!(el && el.closest('#graphBox, #dropDock'));
    };
    $('#sheet').addEventListener('pointerdown', (e) => {
      const th = e.target.closest('th[data-col]');
      if (!th || (e.pointerType === 'mouse' && e.button !== 0)) return;
      if (e.pointerType === 'mouse') e.preventDefault(); // no text selection while dragging (focus is set by hand)
      th.focus({ preventScroll: true });
      drag = { ci: +th.dataset.col, x: e.clientX, y: e.clientY, active: false, id: e.pointerId };
    });
    document.addEventListener('pointermove', (e) => {
      if (!drag || e.pointerId !== drag.id) return;
      if (!drag.active) {
        if (Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < 6) return;
        drag.active = true;
        const col = S.analysis.columns[drag.ci];
        drag.ghost = document.createElement('div');
        drag.ghost.className = 'drag-ghost';
        drag.ghost.innerHTML = `${icon('grip')} ${esc(col.header)}`;
        document.body.appendChild(drag.ghost);
        document.body.classList.add('dragging-col');
        if (S.hoverIdx > 0) setColClass(S.hoverIdx, 'hot-col', false);
        // If the graph box is mostly off-screen, offer a small drop target at the top instead.
        const r = box.getBoundingClientRect();
        dock.hidden = Math.min(r.bottom, root.innerHeight) - Math.max(r.top, 70) >= 120;
      }
      e.preventDefault();
      drag.ghost.style.left = e.clientX + 'px';
      drag.ghost.style.top = e.clientY + 'px';
      const over = overBox(e.clientX, e.clientY);
      box.classList.toggle('over', over);
      dock.classList.toggle('over', over);
    });
    const end = (e, cancelled) => {
      if (!drag || (e && e.pointerId !== drag.id)) return;
      if (drag.active) {
        const hit = !cancelled && overBox(e.clientX, e.clientY);
        drag.ghost.remove();
        document.body.classList.remove('dragging-col');
        box.classList.remove('over');
        dock.classList.remove('over');
        dock.hidden = true;
        S.suppressClick = true;
        setTimeout(() => { S.suppressClick = false; }, 50);
        if (hit) addToBox(drag.ci);
      }
      drag = null;
    };
    document.addEventListener('pointerup', (e) => end(e, false));
    document.addEventListener('pointercancel', (e) => end(e, true));
  }

  /* ======================================================================
     Graph box
     ====================================================================== */
  function addToBox(ci) {
    const col = S.analysis.columns[ci];
    if (S.box.includes(ci)) {
      if (S.boxHidden.has(ci)) { S.boxHidden.delete(ci); S.boxOpts.type = null; safe('Graph box', renderBox, $('#gbBody')); refreshHeaderMarks(); return Effects.toast('Shown again', `“${col.header}” was hidden in the graph box; it's back in the graph.`, 'ok', 2500); }
      return Effects.toast('Already in the graph box', `“${col.header}” is already there.`, 'info', 2500);
    }
    if (S.box.length >= BOX_MAX) return Effects.toast('The graph box is full', `It holds up to ${BOX_MAX} columns. Remove one with its × first.`, 'info', 3500);
    S.box.push(ci);
    S.boxOpts.type = null;
    safe('Graph box', renderBox, $('#gbBody'));
    refreshHeaderMarks();
    const box = $('#graphBox');
    box.animate && box.animate([{ boxShadow: '0 0 0 3px rgba(255,170,60,.9), 0 0 40px rgba(255,106,19,.6)' }, { boxShadow: '0 0 0 0 rgba(255,170,60,0)' }], { duration: 900 });
    const r = box.getBoundingClientRect();
    if (r.top < 60 || r.top > root.innerHeight - 120) box.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function typeButtons(spec, current, act) {
    if (!spec.types || spec.types.length < 2) return '';
    return `<span class="types">${spec.types.map((t) => {
      const info = DF.Charts.TYPE_INFO[t] || { label: t, icon: 'bar' };
      return `<button class="tool ${t === current ? 'active' : ''}" type="button" data-${act}="${t}" title="${esc(info.label)}" aria-label="${esc(info.label)}" aria-pressed="${t === current}">${icon(info.icon)}</button>`;
    }).join('')}</span>`;
  }
  const aggSelect = (id, current, spec) => (spec.kind === 'scatter' || spec.kind === 'hist' || spec.agg === 'count' && spec.measure == null && spec.kind !== 'multi')
    ? '' : `<select id="${id}" aria-label="How to add up">${[['sum', 'Total'], ['avg', 'Average'], ['max', 'Highest'], ['min', 'Lowest']].map(([v, l]) => `<option value="${v}" ${v === current ? 'selected' : ''}>${l}</option>`).join('')}</select>`;
  const topSelect = (id, current, spec) => (spec.kind === 'group' || spec.kind === 'stack' || spec.kind === 'multi') && spec.grain == null
    ? `<select id="${id}" aria-label="How many groups">${[[10, 'Top 10'], [15, 'Top 15'], [25, 'Top 25'], [0, 'Show all']].map(([v, l]) => `<option value="${v}" ${v === current ? 'selected' : ''}>${l}</option>`).join('')}</select>` : '';

  function renderBox() {
    const a = S.analysis;
    const G = DF.Graphs;
    const boxEl = $('#graphBox');
    if (S.boxChart) { try { S.boxChart.destroy(); } catch (e) { /* ignore */ } S.boxChart = null; }
    S.box = S.box.filter((ci) => a.columns[ci]);
    for (const ci of [...S.boxHidden]) if (!S.box.includes(ci)) S.boxHidden.delete(ci);
    boxEl.classList.toggle('has-cols', S.box.length > 0);
    $('#gbFix').innerHTML = '';

    // "Add a column" fallback (keyboard / touch)
    const free = visibleCols().filter((c) => !S.box.includes(c.index));
    $('#gbAdd').innerHTML = `<option value="">${S.box.length ? '+ Add another column' : '+ Or pick a column'}</option>` + free.map((c) => `<option value="${c.index}">${esc(c.header)}</option>`).join('');
    $('#gbAdd').disabled = S.box.length >= BOX_MAX;

    if (!S.box.length) {
      $('#gbChips').innerHTML = '';
      $('#gbTools').innerHTML = '';
      $('#gbEmpty').hidden = false;
      $('#gbResult').hidden = true;
      const sugg = G.suggestions(a);
      $('#gbSuggest').innerHTML = sugg.length ? 'Or try: ' + sugg.map((s) => `<button class="chip" type="button" data-suggest="${s.join(',')}">${s.map((i) => esc(a.columns[i].header)).join(' + ')}</button>`).join('') : '';
      return;
    }
    $('#gbEmpty').hidden = true;
    $('#gbResult').hidden = false;

    const shown = S.box.filter((ci) => !S.boxHidden.has(ci));
    const chip = (ci, i, role) => {
      const name = esc(a.columns[ci].header);
      const off = S.boxHidden.has(ci);
      return `<span class="gb-chip ${off ? 'off' : ''}"><button type="button" class="gb-eye" data-toggle="${ci}" aria-pressed="${!off}" aria-label="${off ? 'Show' : 'Hide'} ${name} in the graph" title="${off ? 'Hidden: click to show it in the graph again' : 'Click to hide it from the graph (it stays in the box)'}">${icon(off ? 'eye-off' : 'eye')}</button><small>${off ? 'hidden' : role}</small><span title="${name}">${name}</span><button type="button" data-remove="${i}" aria-label="Remove ${name}" title="Remove">${icon('close')}</button></span>`;
    };
    if (!shown.length) {
      $('#gbChips').innerHTML = S.box.map((ci, i) => chip(ci, i, '')).join('');
      S.boxSpec = null;
      $('#gbTools').innerHTML = toolsTail();
      $('#gbChartTitle').textContent = '';
      const body = $('#gbBody');
      body.style.height = 'auto';
      body.innerHTML = `<div class="gb-message">${icon('eye-off')} Every column here is hidden. Click the eye on a column above to show it in the graph again.</div>`;
      $('#gbNote').innerHTML = '';
      return;
    }
    const res = G.forCombo(a, shown, { agg: S.boxOpts.agg, top: S.boxOpts.top });
    $('#gbFix').innerHTML = changeNotes(shown);
    const roleOf = (ci) => {
      if (res.roles.group === ci) return 'by';
      if (res.roles.split === ci) return 'split';
      if (res.roles.measures && res.roles.measures.includes(ci)) return res.spec && res.spec.kind === 'scatter' ? 'axis' : res.spec && res.spec.kind === 'hist' ? 'spread' : 'add up';
      return 'not used';
    };
    $('#gbChips').innerHTML = S.box.map((ci, i) => chip(ci, i, roleOf(ci))).join('');

    const spec = res.spec;
    S.boxSpec = spec;
    const body = $('#gbBody');
    if (!spec) {
      $('#gbTools').innerHTML = toolsTail();
      $('#gbChartTitle').textContent = '';
      body.style.height = 'auto';
      body.innerHTML = `<div class="gb-message">${icon('warn')} ${res.message}</div>`;
      $('#gbNote').innerHTML = '';
      return;
    }
    const type = spec.types.includes(S.boxOpts.type) ? S.boxOpts.type : spec.defaultType;
    $('#gbTools').innerHTML = typeButtons(spec, type, 'gbtype') + aggSelect('gbAgg', spec.agg, spec) + topSelect('gbTop', S.boxOpts.top == null ? 15 : S.boxOpts.top, spec) + toolsTail(spec);
    $('#gbChartTitle').innerHTML = `${esc(spec.title)}<small>${esc(spec.subtitle || '')}</small>`;
    const skipped = res.skipped.length ? ` <span class="muted">(“${res.skipped.map(esc).join('”, “')}” has all-different values, so it isn't used.)</span>` : '';
    $('#gbNote').innerHTML = (spec.note || '') + skipped;
    if (!$('#gbCanvas', body)) body.innerHTML = '<canvas id="gbCanvas"></canvas>';
    body.style.height = Math.max(340, DF.Charts.idealHeight(spec, type)) + 'px';
    S.boxChart = DF.Charts.render($('#gbCanvas'), spec, { type, onClick: spec.pick ? (i, di) => filterTable(spec.pick(i, di)) : null });
    S.boxChart.$dfType = type;
  }
  function toolsTail(spec) {
    return (groupSlots().length >= 2 ? `<button class="tool" type="button" data-gbact="swap" title="Swap which column makes the bars and which makes the colours" aria-label="Swap columns">${icon('swap')}</button>` : '')
      + (spec ? `<button class="tool" type="button" data-gbact="expand" title="Bigger view" aria-label="Bigger view">${icon('expand')}</button><button class="tool" type="button" data-gbact="png" title="Download picture" aria-label="Download picture">${icon('download')}</button>` : '')
      + `<button class="tool" type="button" data-gbact="clear" title="Empty the graph box" aria-label="Empty the graph box">${icon('refresh')}</button>`;
  }
  /* Positions in the box of columns that make bars or colours (categories, dates). */
  const groupSlots = () => S.box.map((ci, i) => [ci, i]).filter(([ci]) => !S.boxHidden.has(ci) && ['cat', 'date'].includes(DF.Graphs.family(S.analysis, S.analysis.columns[ci]))).map(([, i]) => i);

  function onBoxTool(e) {
    const t = e.target;
    if (e.type === 'change') {
      if (t.id === 'gbAgg') S.boxOpts.agg = t.value;
      else if (t.id === 'gbTop') S.boxOpts.top = +t.value;
      else return;
      return safe('Graph box', renderBox, $('#gbBody'));
    }
    const b = t.closest('button');
    if (!b) return;
    if (b.dataset.gbtype) { S.boxOpts.type = b.dataset.gbtype; return safe('Graph box', renderBox, $('#gbBody')); }
    const act = b.dataset.gbact;
    if (act === 'swap') { const [i, j] = groupSlots(); if (j !== undefined) { [S.box[i], S.box[j]] = [S.box[j], S.box[i]]; S.boxOpts.type = null; safe('Graph box', renderBox, $('#gbBody')); } }
    else if (act === 'clear') { S.box = []; S.boxOpts = {}; S.boxHidden.clear(); safe('Graph box', renderBox, $('#gbBody')); refreshHeaderMarks(); }
    else if (act === 'expand' && S.boxSpec) openModal(S.boxSpec, S.boxChart && S.boxChart.$dfType);
    else if (act === 'png' && S.boxChart) downloadPNG(S.boxChart, S.boxSpec.title);
  }

  /* ======================================================================
     "Wording was corrected" insight for one or more columns
     ====================================================================== */
  const plural = (n, one, many) => `${n.toLocaleString()} ${n === 1 ? one : many}`;
  function columnChanges(ci) {
    const a = S.analysis;
    return {
      header: a.corrections.find((c) => c.id === `h|${ci}`) || null,
      values: a.corrections.filter((c) => c.id.startsWith(`v|${ci}|`))
    };
  }
  function changeSentence(ci) {
    const { header, values } = columnChanges(ci);
    if (!header && !values.length) return '';
    const parts = [];
    if (header) parts.push(header.applied
      ? `its name was corrected from <b>“${esc(header.from)}”</b> to <b>“${esc(header.to)}”</b>`
      : `its name could be corrected to “${esc(header.to)}”, but that fix is switched off`);
    const on = values.filter((c) => c.applied), off = values.filter((c) => !c.applied);
    if (on.length) {
      const cells = on.reduce((n, c) => n + c.count, 0);
      const eg = on.slice(0, 3).map((c) => `“${esc(c.from)}” → “${esc(c.to)}”`).join(', ') + (on.length > 3 ? `, and ${on.length - 3} more` : '');
      parts.push(`${plural(cells, 'cell had its', 'cells had their')} wording corrected (${eg}), so matching values are counted together`);
    }
    if (off.length) parts.push(`${plural(off.length, 'suggested fix is', 'suggested fixes are')} switched off, so those spellings are counted separately`);
    return parts.join('; ');
  }
  /** One note covering every listed column that had its wording changed. */
  function changeNotes(cis) {
    const a = S.analysis;
    const lines = cis.map((ci) => [ci, changeSentence(ci)]).filter(([, t]) => t);
    if (!lines.length) return '';
    const body = lines.length === 1 && cis.length === 1
      ? `<b>Wording changed in this column:</b> ${lines[0][1]}.`
      : `<b>Wording changed:</b> ${lines.map(([ci, t]) => `in <b>${esc(a.columns[ci].header)}</b>, ${t}.`).join(' ')}`;
    return `${body} <button class="link-btn" type="button" data-open-cleanup>See what changed</button>`;
  }

  /* ======================================================================
     Column panel (click a column)
     ====================================================================== */
  function openPanel(ci) {
    if (S.panel && S.panel.col === ci) return S.panelMin ? restorePanel() : closePanel(); // clicking the same column again closes it
    S.panel = { col: ci, by: undefined, agg: undefined, top: 15, type: null };
    S.panelMin = false;
    $('#cpTab').hidden = true;
    $('#colPanel').hidden = false;
    safe('Column', renderPanel, $('#cpBody'));
    refreshHeaderMarks();
  }
  function closePanel() {
    if (S.panelChart) { try { S.panelChart.destroy(); } catch (e) { /* ignore */ } S.panelChart = null; }
    S.panel = null;
    S.panelMin = false;
    const p = $('#colPanel');
    if (p) p.hidden = true;
    const tab = $('#cpTab');
    if (tab) tab.hidden = true;
    refreshHeaderMarks();
  }
  /* Minimize: tuck the panel into a tab on the right edge, keeping the column and its settings. */
  function minimizePanel() {
    if (!S.panel || S.panelMin) return;
    if (S.panelChart) { try { S.panelChart.destroy(); } catch (e) { /* ignore */ } S.panelChart = null; }
    S.panelMin = true;
    $('#colPanel').hidden = true;
    const col = S.analysis && S.analysis.columns[S.panel.col];
    $('#cpTabName').textContent = col ? col.header : 'Column';
    $('#cpTab').hidden = false;
  }
  function restorePanel() {
    if (!S.panel) return;
    S.panelMin = false;
    $('#cpTab').hidden = true;
    $('#colPanel').hidden = false;
    safe('Column', renderPanel, $('#cpBody'));
    refreshHeaderMarks();
  }
  /* Wider panel (only offered on big screens; the choice is remembered). */
  function setPanelWide(on, quiet) {
    S.panelWide = !!on;
    $('#colPanel').classList.toggle('wide', S.panelWide);
    const b = $('#cpWide');
    b.setAttribute('aria-pressed', String(S.panelWide));
    b.title = S.panelWide ? 'Make the panel narrower' : 'Make the panel wider';
    b.setAttribute('aria-label', b.title);
    $('use', b).setAttribute('href', S.panelWide ? '#i-shrink' : '#i-expand');
    if (!quiet) store.set('df-panel-wide', S.panelWide ? '1' : '0');
    if (!quiet && S.panel && !S.panelMin) safe('Column', renderPanel, $('#cpBody'));
  }

  function renderPanel() {
    const a = S.analysis;
    const G = DF.Graphs;
    const P = S.panel;
    if (!P || !a.columns[P.col]) return closePanel();
    if (S.panelChart) { try { S.panelChart.destroy(); } catch (e) { /* ignore */ } S.panelChart = null; }
    const col = a.columns[P.col];
    const res = G.forColumn(a, P.col, { by: P.by, agg: P.agg, top: P.top });
    const was = col.header !== col.originalHeader ? ` <span class="was">· spelling fixed from “${esc(col.originalHeader)}”</span>` : '';
    $('#cpType').innerHTML = `${icon(G.TYPE_ICON[col.role] || 'tag')} ${esc(G.TYPE_WORD[col.role] || col.roleLabel)}${was}`;
    $('#cpTitle').textContent = col.header;
    $('#cpFacts').innerHTML = res.facts.map((f) => `<div class="${f.dim ? 'faded' : ''}"><small>${esc(f.label)}</small><strong title="${esc(f.title || f.value)}">${esc(f.value)}</strong>${f.sub ? `<em>${esc(f.sub)}</em>` : ''}</div>`).join('');

    const spec = res.spec;
    S.panelSpec = spec;
    const type = spec ? (spec.types.includes(P.type) ? P.type : spec.defaultType) : null;
    let controls = '';
    if (res.byChoices.length > 1) controls += `<select id="cpBy" aria-label="${esc(res.byLabel)}">${res.byChoices.map((o) => `<option value="${o.value}" ${String(res.by == null ? '' : res.by) === o.value ? 'selected' : ''}>${esc(o.label)}</option>`).join('')}</select>`;
    if (spec) controls += topSelect('cpTop', P.top, spec) + typeButtons(spec, type, 'cptype');
    $('#cpControls').innerHTML = controls;

    const body = $('#cpBody');
    if (!spec) {
      $('#cpChartTitle').textContent = '';
      body.style.height = 'auto';
      body.innerHTML = `<div class="cp-msg">${res.message}</div>`;
      $('#cpNote').innerHTML = '';
    } else {
      $('#cpChartTitle').innerHTML = `${esc(spec.title)}<small>${esc(spec.subtitle || '')}</small>`;
      $('#cpNote').innerHTML = spec.note ? `${spec.note} <span class="muted">Click a bar to see those rows.</span>` : '';
      if (!$('#cpCanvas', body)) body.innerHTML = '<canvas id="cpCanvas"></canvas>';
      body.style.height = Math.max(S.panelWide ? 360 : 280, Math.min(S.panelWide ? 680 : 560, DF.Charts.idealHeight(spec, type))) + 'px';
      S.panelChart = DF.Charts.render($('#cpCanvas'), spec, { type, onClick: spec.pick ? (i, di) => filterTable(spec.pick(i, di)) : null });
      S.panelChart.$dfType = type;
    }
    $('#cpFix').innerHTML = changeNotes([P.col]);
    const T = S.table;
    $('[data-cp="sort"]').innerHTML = `${icon('sort')} ${T.sortCol === P.col ? (T.sortDir > 0 ? 'Sorted ▲' : 'Sorted ▼') : 'Sort table'}`;
    $('[data-cp="box"]').disabled = S.box.includes(P.col) || S.box.length >= BOX_MAX;
    $('[data-cp="box"]').innerHTML = S.box.includes(P.col) ? `${icon('check')} In graph box` : `${icon('plus')} Add to graph box`;
    $('[data-cp="expand"]').hidden = !spec;
    $('[data-cp="png"]').hidden = !spec;
  }

  function onPanelControl(e) {
    const P = S.panel;
    if (!P) return;
    const t = e.target;
    if (e.type === 'change') {
      if (t.id === 'cpBy') { P.by = t.value === '' ? null : +t.value; P.type = null; }
      else if (t.id === 'cpTop') P.top = +t.value;
      else return;
      return safe('Column', renderPanel, $('#cpBody'));
    }
    const b = t.closest('button[data-cptype]');
    if (b) { P.type = b.dataset.cptype; safe('Column', renderPanel, $('#cpBody')); }
  }

  function onPanelAction(e) {
    const b = e.target.closest('button[data-cp]');
    if (!b || !S.panel) return;
    const P = S.panel;
    const act = b.dataset.cp;
    if (act === 'box') { addToBox(P.col); safe('Column', renderPanel, $('#cpBody')); }
    else if (act === 'sort') {
      const T = S.table;
      if (T.sortCol === P.col) { if (T.sortDir === 1) T.sortDir = -1; else { T.sortCol = null; T.sortDir = 1; } }
      else { T.sortCol = P.col; T.sortDir = 1; }
      T.page = 0;
      safe('Table', renderTable);
      safe('Column', renderPanel, $('#cpBody'));
    } else if (act === 'expand' && S.panelSpec) openModal(S.panelSpec, S.panelChart && S.panelChart.$dfType);
    else if (act === 'png' && S.panelChart) downloadPNG(S.panelChart, S.panelSpec.title);
  }

  /* ======================================================================
     First-visit walkthrough: the page locks, scrolls down to the table, and a
     pretend mouse glides over to a column, lights it up and clicks it open.
     Runs once (remembered), can be skipped with the button or Esc, and can be
     replayed from "Show me how" above the table.
     ====================================================================== */
  const introWanted = () => store.get('df-intro-seen') !== '1' && !Effects.reduceMotion();
  const CURSOR_SVG = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 2v19l5.3-5.1 3.6 7.6 3.3-1.5-3.6-7.5H19Z" fill="#fff" stroke="#2b1a12" stroke-width="1.6" stroke-linejoin="round"/></svg>';

  async function runIntro(force) {
    if (S.introRunning || !S.analysis) return;
    if (!force && !introWanted()) return;
    store.set('df-intro-seen', '1');
    const a = S.analysis;
    const target = visibleCols().find((c) => DF.Graphs.family(a, c) !== 'list');
    if (!target) return;
    S.introRunning = true;
    closePanel();

    const layer = document.createElement('div');
    layer.className = 'intro-layer';
    layer.id = 'introLayer';
    layer.innerHTML = `<div class="drag-ghost intro-ghost">${icon('grip')} ${esc(target.header)}</div>
      <div class="intro-cursor">${CURSOR_SVG}</div>
      <div class="intro-tip" role="status" aria-live="polite"><span class="intro-step"></span><span class="intro-text"></span></div>
      <button class="btn btn-small btn-ghost intro-skip" type="button">Skip ${icon('chevron')}</button>`;
    document.body.appendChild(layer);
    const cursor = $('.intro-cursor', layer);
    let skipped = false;
    const pending = new Set();
    // Skipping cancels whatever step is waiting right now, so it stops instantly.
    const skip = () => {
      skipped = true;
      for (const p of pending) { clearTimeout(p.t); p.reject(new Error('skip')); }
      pending.clear();
    };
    $('.intro-skip', layer).addEventListener('click', skip);
    // Lock the page: no wheel / touch / keyboard scrolling until the walkthrough ends (Esc skips)
    const stopScroll = (e) => e.preventDefault();
    const onKey = (e) => {
      if (e.key === 'Escape') { skip(); e.preventDefault(); return; }
      if (e.key === 'Tab' || e.key === 'Enter') return;
      e.preventDefault();
    };
    // Blocked on the full-screen layer itself (reliable every run) and on the window as a backup.
    layer.addEventListener('wheel', stopScroll, { passive: false });
    layer.addEventListener('touchmove', stopScroll, { passive: false });
    root.addEventListener('wheel', stopScroll, { passive: false });
    root.addEventListener('touchmove', stopScroll, { passive: false });
    root.addEventListener('keydown', onKey, true);
    $('.intro-skip', layer).focus({ preventScroll: true });

    const wait = (ms) => new Promise((resolve, reject) => {
      if (skipped) return reject(new Error('skip'));
      const p = { reject };
      p.t = setTimeout(() => { pending.delete(p); resolve(); }, ms);
      pending.add(p);
    });
    const tip = (n, text) => { $('.intro-step', layer).textContent = n; $('.intro-text', layer).innerHTML = text; layer.classList.add('has-tip'); };
    const moveCursor = (x, y, ms) => { cursor.style.transitionDuration = ms + 'ms'; cursor.style.transform = `translate(${x - 3}px, ${y - 2}px)`; };
    let ghost = null; // the column name being "dragged" in step 4
    const moveGhost = (x, y, ms) => { if (!ghost) return; ghost.style.transitionDuration = ms + 'ms'; ghost.style.left = x + 'px'; ghost.style.top = y + 'px'; };
    const scrollToY = (y, ms) => new Promise((resolve) => {
      const html = document.documentElement;
      const prev = html.style.scrollBehavior;
      html.style.scrollBehavior = 'auto';
      const y0 = root.scrollY, t0 = performance.now();
      const frame = (t) => {
        const k = Math.min(1, (t - t0) / ms);
        root.scrollTo(0, y0 + (y - y0) * (1 - Math.pow(1 - k, 3)));
        if (k < 1 && !skipped) requestAnimationFrame(frame);
        else { html.style.scrollBehavior = prev; resolve(); }
      };
      requestAnimationFrame(frame);
    });
    let glowIdx = -1;
    try {
      tip('1/4', 'Your table is ready. Here is how to explore it…');
      moveCursor(root.innerWidth * 0.5, root.innerHeight + 40, 0);
      await wait(350);
      // Glide the page down so the table (and the graph box above it) are in view
      const th = () => $(`#sheet th[data-col="${target.index}"]`);
      const resTop = $('#results').getBoundingClientRect().top + root.scrollY;
      const thTop = th().getBoundingClientRect().top + root.scrollY;
      await scrollToY(Math.max(resTop - 70, thTop - root.innerHeight * 0.55), 1400);
      if (skipped) throw new Error('skip');
      th().scrollIntoView({ block: 'nearest', inline: 'nearest' });
      await wait(250);

      // The mouse appears and moves to the column name
      layer.classList.add('show-cursor');
      const r = th().getBoundingClientRect();
      const x = r.left + Math.min(r.width / 2, 60), y = r.top + r.height / 2;
      moveCursor(x, y, 1300);
      await wait(1000);
      glowIdx = th().cellIndex;
      setColClass(glowIdx, 'hot-col', true);
      tip('2/4', `Hover over a column, like <b>${esc(target.header)}</b>, and it lights up.`);
      await wait(1100);
      // a little glide down the column, so the glow reads as "the whole column"
      moveCursor(x, Math.min(root.innerHeight - 120, y + 160), 900);
      await wait(1000);
      moveCursor(x, y, 600);
      await wait(700);

      // Click!
      tip('3/4', 'Click it to open its graph.');
      await wait(700);
      cursor.classList.add('press');
      await wait(260);
      setColClass(glowIdx, 'hot-col', false);
      glowIdx = -1;
      openPanel(target.index);
      await wait(400);
      cursor.classList.remove('press');
      await wait(2200);

      // Grab the same column name and drag it up into the graph box
      tip('4/4', `You can also drag <b>${esc(target.header)}</b> into the <b>graph box</b>…`);
      closePanel();
      await wait(500);
      if (skipped) throw new Error('skip');
      let hr = th().getBoundingClientRect();
      if (hr.top < 80 || hr.bottom > root.innerHeight - 140) {
        await scrollToY(root.scrollY + hr.top - root.innerHeight * 0.55, 600);
        hr = th().getBoundingClientRect();
      }
      const hx = hr.left + Math.min(hr.width / 2, 60), hy = hr.top + hr.height / 2;
      moveCursor(hx, hy, 600);
      await wait(700);
      cursor.classList.add('press');
      ghost = $('.intro-ghost', layer);
      moveGhost(hx, hy, 0);
      document.body.classList.add('dragging-col');
      await wait(250);
      ghost.classList.add('on');
      moveCursor(hx + 14, hy - 18, 300);
      moveGhost(hx + 14, hy - 18, 300);
      await wait(400);
      // The page rolls up to the graph box while the column is held (like dragging past the top edge)
      const box = $('#graphBox');
      const boxTop = box.getBoundingClientRect().top + root.scrollY;
      await scrollToY(Math.max(0, boxTop - 90), 1100);
      if (skipped) throw new Error('skip');
      const br = box.getBoundingClientRect();
      const dx = br.left + br.width / 2;
      const dy = Math.max(110, Math.min(root.innerHeight - 160, br.top + Math.min(br.height / 2, 140)));
      moveCursor(dx, dy, 1200);
      moveGhost(dx, dy, 1200);
      await wait(850);
      box.classList.add('over');
      await wait(450);
      // Drop
      cursor.classList.remove('press');
      ghost.style.transitionDuration = '200ms';
      ghost.classList.remove('on');
      box.classList.remove('over');
      document.body.classList.remove('dragging-col');
      if (!S.box.includes(target.index) && S.box.length < BOX_MAX) addToBox(target.index);
      else if (box.animate) box.animate([{ boxShadow: '0 0 0 3px rgba(234,88,12,.8)' }, { boxShadow: '0 0 0 0 rgba(234,88,12,0)' }], { duration: 1200 });
      await wait(700);
      await scrollToY(Math.max(0, box.getBoundingClientRect().top + root.scrollY - 80), 700);
      moveCursor(dx, root.innerHeight + 40, 900);
      tip('✓', `That's it! The graph box drew <b>${esc(target.header)}</b>. Drag in up to ${BOX_MAX} columns to combine them, or remove one with its <b>×</b>.`);
      await wait(4200);
    } catch (e) {
      if (!e || e.message !== 'skip') console.error('[DataFurnace] intro', e);
    } finally {
      if (glowIdx > 0) setColClass(glowIdx, 'hot-col', false);
      document.body.classList.remove('dragging-col');
      const gb = $('#graphBox');
      if (gb) gb.classList.remove('over');
      root.removeEventListener('wheel', stopScroll);
      root.removeEventListener('touchmove', stopScroll);
      root.removeEventListener('keydown', onKey, true);
      layer.classList.add('out');
      setTimeout(() => layer.remove(), 400);
      S.introRunning = false;
    }
  }

  /* ======================================================================
     Bigger view (modal)
     ====================================================================== */
  function openModal(spec, type) {
    safe('Bigger view', () => {
      $('#modalTitle').textContent = spec.title;
      $('#modalSub').textContent = spec.subtitle || '';
      $('#modalInsight').innerHTML = spec.note || '';
      const draw = (t) => {
        if (S.modalChart) { S.modalChart.destroy(); S.modalChart = null; }
        $('#modalTools').innerHTML = typeButtons(spec, t, 'mtype') + `<button class="tool" type="button" data-act="mpng" title="Download picture">${icon('download')}</button><button class="tool" type="button" data-close title="Close">${icon('close')}</button>`;
        S.modalChart = DF.Charts.render($('#modalCanvas'), spec, { type: t, onClick: spec.pick ? (i, di) => { closeModal(); filterTable(spec.pick(i, di)); } : null });
      };
      $('#modalTools').onclick = (e) => {
        const b = e.target.closest('button');
        if (!b) return;
        if (b.dataset.mtype) draw(b.dataset.mtype);
        else if (b.dataset.act === 'mpng' && S.modalChart) downloadPNG(S.modalChart, spec.title);
        else if (b.hasAttribute('data-close')) closeModal();
      };
      $('#modal').hidden = false;
      document.body.classList.add('no-scroll');
      draw(type || spec.defaultType);
    });
  }
  function closeModal() {
    if ($('#modal').hidden) return;
    $('#modal').hidden = true;
    if (S.modalChart) { S.modalChart.destroy(); S.modalChart = null; }
    if ($('#cleanup').hidden) document.body.classList.remove('no-scroll');
  }

  function downloadPNG(chart, title) {
    safe('Picture download', () => {
      const url = DF.Charts.toPNG(chart);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${slug(title)}.png`;
      document.body.appendChild(a); a.click(); a.remove();
    });
  }
  const slug = (s) => String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 60) || 'graph';

  /* ======================================================================
     Download the cleaned table
     ====================================================================== */
  function cleanAOA() {
    const a = S.analysis;
    const cols = visibleCols();
    const out = [cols.map((c) => c.header)];
    for (let r = 0; r < a.rowCount; r++) out.push(cols.map((c) => { const v = c.values[r]; return v === null ? '' : v; }));
    return out;
  }

  function exportData(kind) {
    const a = S.analysis;
    if (!a) return;
    const base = slug(S.fileName.replace(/\.[^.]+$/, '')) + '-cleaned';
    if (kind === 'xlsx') {
      const wb = root.XLSX.utils.book_new();
      root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.aoa_to_sheet(cleanAOA(), { cellDates: true }), 'Cleaned');
      const info = [['Cleaned with DataFurnace'], ['Original file', S.fileName], ['Table', a.table.name], ['Rows', a.rowCount], ['Columns', visibleCols().length]];
      if (a.corrections.length) info.push([], ['Typo fixes'], ['Column', 'From', 'To', 'Cells', 'Applied'], ...a.corrections.map((c) => [c.column, c.from, c.to, c.count, c.applied ? 'yes' : 'no']));
      if ((a.table.slag || []).length) info.push([], ['Rows left out'], ['Row', 'Text', 'Why'], ...a.table.slag.map((s) => [s.row, s.text, s.reason]));
      root.XLSX.utils.book_append_sheet(wb, root.XLSX.utils.aoa_to_sheet(info), 'What changed');
      root.XLSX.writeFile(wb, base + '.xlsx');
    } else if (kind === 'csv') {
      const csv = cleanAOA().map((row) => row.map((v) => {
        let s = v instanceof Date ? v.toISOString().slice(0, 10) : String(v);
        if (/[",\n\r]/.test(s)) s = `"${s.replace(/"/g, '""')}"`;
        return s;
      }).join(',')).join('\r\n');
      download(new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' }), base + '.csv');
    }
    Effects.toast('Downloading', 'Your cleaned table is on its way.', 'ok', 2500);
  }

  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  /* ====================================================================== */
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
  DF.version = DF.version || '1.2';
  DF.App = { state: S, smelt, openPanel, closePanel, addToBox, filterTable, runIntro };
})(window);
