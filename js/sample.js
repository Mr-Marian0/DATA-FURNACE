/* ==========================================================================
   DataFurnace — Sample ore
   Builds a deliberately messy workbook in memory (titles, logo text, merged
   cells, typos, a totals row, signatures, a second sheet) so visitors can
   watch the furnace work without having a file at hand.
   All names and places are fictional.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});

  // Small deterministic random generator so the sample is the same every time.
  function rng(seed) {
    return function () {
      seed |= 0; seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  function build(XLSXlib) {
    const XLSX = XLSXlib || root.XLSX;
    const rand = rng(42);
    const pick = (arr) => arr[Math.floor(rand() * arr.length)];

    const first = ['Ana', 'Ben', 'Carla', 'Dario', 'Elena', 'Felix', 'Gina', 'Hugo', 'Iris', 'Jonas', 'Kira', 'Leo', 'Mara', 'Nico', 'Olga', 'Paolo', 'Rina', 'Sam', 'Tess', 'Ugo', 'Vera', 'Wren', 'Yara', 'Zed'];
    const last = ['Amber', 'Bellows', 'Cinder', 'Dross', 'Ember', 'Forge', 'Gallo', 'Hearth', 'Ingot', 'Kiln', 'Lumen', 'Mantle', 'Nickel', 'Ore', 'Pyre', 'Quartz', 'Rivet', 'Smelt', 'Tinder', 'Vulcan'];
    // Correct spellings plus the messy variants that real encoders produce
    const villages = ['Ashgrove', 'Ashgrove', 'Brightwater', 'Brightwater', 'Cobalt Hill', 'Dunmore', 'Emberfield', 'Emberfield', 'Foxden'];
    const villageTypos = { Ashgrove: 'Ashgrov', Brightwater: 'Brigthwater', Emberfield: 'emberfield ', 'Cobalt Hill': 'Cobalt  Hill' };
    const programs = ['Educational Assistance', 'Medical Assistance', 'Livelihood', 'Burial Assistance', 'Food Packs'];
    const programTypos = { 'Educational Assistance': 'Educational Asistance', 'Medical Assistance': 'medical assistance', Livelihood: 'Livelihod' };
    const amounts = { 'Educational Assistance': [3000, 5000], 'Medical Assistance': [2000, 10000], Livelihood: [5000, 15000], 'Burial Assistance': [10000, 10000], 'Food Packs': [500, 1500] };
    const genders = ['Male', 'Female'];
    const genderVariants = ['M', 'F', 'male', 'Femal', 'FEMALE'];
    const statuses = ['Released', 'Released', 'Released', 'Pending', 'For Validation'];

    const aoa = [];
    aoa.push(['[LOGO]', null, 'MUNICIPALITY OF SAMPLETOWN']);
    aoa.push([null, null, 'Social Welfare and Development Office']);
    aoa.push(['MASTERLIST OF BENEFICIARIES — CY 2025']);
    aoa.push(['Instructions: Encode one beneficiary per row. Do not merge cells.']);
    aoa.push([]);
    aoa.push(['No.', 'Benificiary Name', 'Barangay', 'Sex', 'Age', 'Program', 'Ammount Recieved', 'Date Released', 'Status']);

    const start = new Date(2025, 0, 6);
    for (let i = 1; i <= 140; i++) {
      const program = pick(programs);
      const [lo, hi] = amounts[program];
      let amount = Math.round((lo + rand() * (hi - lo)) / 500) * 500;
      let village = pick(villages);
      if (rand() < 0.08 && villageTypos[village]) village = villageTypos[village];
      let prog = program;
      if (rand() < 0.07 && programTypos[program]) prog = programTypos[program];
      let gender = pick(genders);
      if (rand() < 0.12) gender = pick(genderVariants);
      const age = program === 'Educational Assistance' ? 6 + Math.floor(rand() * 18) : 18 + Math.floor(rand() * 70);
      const date = new Date(start.getTime() + Math.floor(rand() * 330) * 864e5);
      const status = pick(statuses);
      const amountCell = rand() < 0.1 ? `₱${amount.toLocaleString('en-US')}` : amount; // some typed as text
      aoa.push([i, `${pick(last).toUpperCase()}, ${pick(first)}`, village, gender, age, prog, amountCell, status === 'Released' ? date : null, status]);
    }
    const grand = aoa.slice(6).reduce((s, r) => s + (typeof r[6] === 'number' ? r[6] : parseFloat(String(r[6]).replace(/[^\d.]/g, '')) || 0), 0);
    aoa.push([null, 'TOTAL', null, null, null, null, { t: 'n', v: grand, f: 'SUM(G7:G146)' }, null, null]);
    aoa.push([]);
    aoa.push(['Prepared by:', null, null, null, null, 'Noted by:']);
    aoa.push(['REX AMBER', null, null, null, null, 'MAYA HEARTH']);
    aoa.push(['Social Welfare Officer', null, null, null, null, 'Municipal Mayor']);

    const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
    ws['!merges'] = [
      { s: { r: 0, c: 2 }, e: { r: 0, c: 8 } },
      { s: { r: 1, c: 2 }, e: { r: 1, c: 8 } },
      { s: { r: 2, c: 0 }, e: { r: 2, c: 8 } },
      { s: { r: 3, c: 0 }, e: { r: 3, c: 8 } }
    ];
    ws['!cols'] = [{ wch: 5 }, { wch: 24 }, { wch: 14 }, { wch: 7 }, { wch: 6 }, { wch: 24 }, { wch: 16 }, { wch: 14 }, { wch: 14 }];
    // number format for dates
    for (let r = 6; r < 6 + 140; r++) {
      const addr = XLSX.utils.encode_cell({ r, c: 7 });
      if (ws[addr]) ws[addr].z = 'yyyy-mm-dd';
    }

    // Second sheet: a budget plan with group headers and quarters.
    const b = [];
    b.push(['ANNUAL BUDGET UTILIZATION REPORT']);
    b.push(['Fiscal Year 2025']);
    b.push([]);
    b.push(['Particulars', 'Fund Source', 'Allocation', 'Q1 Obligation', 'Q2 Obligation', 'Q3 Obligation', 'Q4 Obligation', 'Utilization Rate']);
    const items = [
      ['Personnel Services', 'General Fund', 4200000], ['Office Supplies', 'General Fund', 650000], ['Equipment', 'Special Fund', 1800000],
      ['Training', 'Special Fund', 480000], ['Travel', 'General Fund', 320000], ['Utilities', 'General Fund', 560000],
      ['Financial Assistance', 'Trust Fund', 5200000], ['Livelihood', 'Trust Fund', 2100000], ['Maintenance', 'General Fund', 900000],
      ['Communication', 'Special Fund', 210000]
    ];
    for (const [name, src, alloc] of items) {
      const qs = [0, 1, 2, 3].map(() => Math.round(alloc * (0.12 + rand() * 0.14)));
      const used = qs.reduce((x, y) => x + y, 0);
      b.push([name, src, alloc, ...qs, used / alloc]);
    }
    b.push(['Grand Total', null, { t: 'n', v: items.reduce((s, it) => s + it[2], 0), f: 'SUM(C5:C14)' }]);
    const ws2 = XLSX.utils.aoa_to_sheet(b);
    ws2['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 7 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: 7 } }];
    for (let r = 4; r < 4 + items.length; r++) {
      const addr = XLSX.utils.encode_cell({ r, c: 7 });
      if (ws2[addr]) ws2[addr].z = '0.0%';
    }

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Beneficiaries');
    XLSX.utils.book_append_sheet(wb, ws2, 'Budget 2025');
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  }

  DF.Sample = { build, fileName: 'sample-ore-masterlist.xlsx' };
})(typeof window !== 'undefined' ? window : globalThis);
