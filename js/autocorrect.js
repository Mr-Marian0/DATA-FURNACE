/* ==========================================================================
   DataFurnace — Purifier (auto-correct)
   Melts away impurities: typos in headers and inconsistent spellings of the
   same category value ("Femal", "female ", "FEMALE" → "Female").
   Every correction is logged so the user can review and revert it.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});

  /** Optimal-string-alignment distance (Levenshtein + adjacent swaps). */
  function distance(a, b, max = Infinity) {
    if (a === b) return 0;
    const la = a.length, lb = b.length;
    if (Math.abs(la - lb) > max) return max + 1;
    if (!la) return lb;
    if (!lb) return la;
    let prev2 = null;
    let prev = new Array(lb + 1);
    for (let j = 0; j <= lb; j++) prev[j] = j;
    for (let i = 1; i <= la; i++) {
      const cur = new Array(lb + 1);
      cur[0] = i;
      let rowMin = cur[0];
      for (let j = 1; j <= lb; j++) {
        const cost = a[i - 1] === b[j - 1] ? 0 : 1;
        let v = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
        if (prev2 && i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) v = Math.min(v, prev2[j - 2] + 1);
        cur[j] = v;
        if (v < rowMin) rowMin = v;
      }
      if (rowMin > max) return max + 1;
      prev2 = prev;
      prev = cur;
    }
    return prev[lb];
  }

  /** How many edits we tolerate for a word of this length. */
  function tolerance(len) {
    if (len <= 3) return 0;
    if (len <= 5) return 1;
    if (len <= 10) return 2;
    return 3;
  }

  const norm = (s) => String(s).toLowerCase().replace(/\s+/g, ' ').trim();
  const digitsOf = (s) => (String(s).match(/\d+/g) || []).join(',');

  function matchCase(template, word) {
    if (template === template.toUpperCase() && /[A-Z]/.test(template)) return word.toUpperCase();
    if (template[0] === template[0].toUpperCase()) return word[0].toUpperCase() + word.slice(1);
    return word;
  }

  /* ---------- Header correction ----------------------------------------- */
  const headerVocab = () => (DF.Library ? DF.Library.HEADER_VOCAB : []);

  /* Real words that are close to a vocabulary word but are not typos of it
     ("Duration" is not "Education", "Station" is not "Status"). Never corrected. */
  const COMMON_WORDS = new Set(('duration station nation relation ration notes note details detail summary title label color colour ' +
    'size length width depth owner author email phone mobile website company organization organisation agency service services ' +
    'facility reason results method stage phase step task tasks milestone comment question answer sample batch index rank ranking ' +
    'share margin ratio speed distance volume capacity energy power water rainfall latitude longitude elevation family families ' +
    'child spouse mother father guardian relationship nationality language dialect birthplace condition symptom symptoms treatment ' +
    'medicine session training topic module lesson exam quiz midterm final average count period season term semester created ' +
    'updated modified version link file page grades scores remark reasons ratings regions provinces cities towns units sections ' +
    'subjects courses levels types sources teams offices positions statuses dates names ages months years weeks payments budgets ' +
    'graduates graduate enrolled enrolment dropouts teachers learners classes class group groups area areas zone zones origin ' +
    'destination route routes vehicle driver plate brand model models series serial notes timestamp duration hours minutes seconds ' +
    'start finish begin stop ended started started total totals amount amounts gross nett net tax taxes').split(/\s+/));

  function closestWord(word, vocab) {
    const w = word.toLowerCase();
    const tol = tolerance(w.length);
    if (!tol) return null;
    let best = null, bestD = tol + 1;
    for (const v of vocab) {
      if (v === w) return null; // already a known word
      if (Math.abs(v.length - w.length) > tol) continue;
      // A different first letter is only a typo when the first two letters are swapped ("Nmae").
      const swapped = w.length > 1 && v.length > 1 && w[0] === v[1] && w[1] === v[0];
      if (v[0] !== w[0] && !swapped) continue;
      // Short words (4–5 letters) are only fixed when the same letters are swapped around:
      // "Nmae" → "Name", but "Band" is a real word, not a typo of "Brand".
      if (w.length <= 5 && [...w].sort().join('') !== [...v].sort().join('')) continue;
      const d = distance(w, v, tol);
      if (d < bestD || (d === bestD && best && v.length > best.length)) { bestD = d; best = v; }
    }
    return bestD <= tol ? best : null;
  }

  /**
   * Fix typos word-by-word in a header. Returns { text, changed, changes }.
   * Only alphabetic words of 4+ letters are touched, and only when a known
   * vocabulary word is within the edit tolerance.
   */
  function fixHeader(header) {
    const text = String(header == null ? '' : header);
    const vocab = headerVocab();
    const changes = [];
    const fixed = text.replace(/[A-Za-z]{4,}/g, (word) => {
      const lower = word.toLowerCase();
      if (vocab.includes(lower) || COMMON_WORDS.has(lower)) return word;
      // plurals / simple inflections of known words are not typos
      if (/(s|es|ed|ing|ly)$/.test(lower) && vocab.some((v) => lower.startsWith(v) && lower.length - v.length <= 3)) return word;
      const hit = closestWord(word, vocab);
      if (!hit) return word;
      changes.push({ from: word, to: hit });
      return matchCase(word, hit);
    });
    return { text: fixed, changed: changes.length > 0, changes };
  }

  /* ---------- Value clustering ------------------------------------------ */

  /**
   * Build a map of variant → canonical spelling for one category column.
   * values: array of raw strings (may contain duplicates).
   * role: column role (gender / boolean get vocabulary mapping).
   * Returns [{ from, to, count, reason }]
   */
  function clusterValues(values, role) {
    const counts = new Map(); // exact string → count
    for (const v of values) {
      if (v == null || v === '') continue;
      const s = String(v);
      counts.set(s, (counts.get(s) || 0) + 1);
    }
    if (counts.size < 2 && role !== 'gender' && role !== 'boolean') {
      // A single spelling can still be a vocabulary typo, handled below.
    }

    const corrections = [];
    const canonicalOf = new Map(); // exact string → canonical

    // 1) Vocabulary mapping for gender / boolean columns ("m", "F", "lalaki").
    const L = DF.Library;
    if (L && (role === 'gender' || role === 'boolean')) {
      const map = role === 'gender' ? L.GENDER_MAP : L.BOOLEAN_MAP;
      for (const s of counts.keys()) {
        const key = norm(s).replace(/[.\s]+$/, '');
        let target = map[key];
        if (!target) {
          // typo of a vocabulary word ("femal", "mael")
          const keys = Object.keys(map).filter((k) => k.length >= 4);
          let best = null, bestD = 99;
          for (const k of keys) {
            const d = distance(key, k, 2);
            if (d < bestD) { bestD = d; best = k; }
          }
          if (best && bestD <= tolerance(key.length)) target = map[best];
        }
        if (target && target !== s) {
          canonicalOf.set(s, target);
          corrections.push({ from: s, to: target, count: counts.get(s), reason: role === 'gender' ? 'Standardised gender label' : 'Standardised yes/no answer' });
        }
      }
    }

    // 2) Group by case/whitespace-insensitive key; most frequent form wins.
    const groups = new Map(); // norm key → [{s, n}]
    for (const [s, n] of counts) {
      if (canonicalOf.has(s)) continue;
      const k = norm(s);
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push({ s, n });
    }
    const reps = []; // { key, s, n } representative per group
    for (const [k, list] of groups) {
      list.sort((a, b) => b.n - a.n || prettiness(b.s) - prettiness(a.s));
      const rep = list[0];
      let total = 0;
      for (const item of list) {
        total += item.n;
        if (item.s !== rep.s) {
          canonicalOf.set(item.s, rep.s);
          corrections.push({ from: item.s, to: rep.s, count: item.n, reason: 'Inconsistent capitalisation / spacing' });
        }
      }
      reps.push({ key: k, s: rep.s, n: total });
    }

    // 3) Fuzzy merge rare spellings into a much more common close neighbour,
    //    or into a known vocabulary word.
    reps.sort((a, b) => b.n - a.n);
    const vocab = L ? L.VALUE_VOCAB : [];
    const vocabNorm = vocab.map((v) => ({ v, k: norm(v) }));
    const absorbed = new Set();
    for (let i = reps.length - 1; i >= 0; i--) {
      const rare = reps[i];
      if (absorbed.has(rare.key) || rare.key.length < 4) continue;
      if (/^\d[\d\s.,/-]*$/.test(rare.key)) continue; // numeric-ish codes
      const tol = tolerance(rare.key.length);
      let target = null, bestD = tol + 1;
      for (let j = 0; j < reps.length; j++) {
        if (j === i) continue;
        const cand = reps[j];
        if (absorbed.has(cand.key)) continue;
        if (cand.n < Math.max(2, rare.n * 2)) continue; // canonical must clearly dominate
        if (digitsOf(cand.key) !== digitsOf(rare.key)) continue; // "Zone 1" ≠ "Zone 2"
        const d = distance(rare.key, cand.key, tol);
        if (d <= tol && d / Math.max(rare.key.length, cand.key.length) <= 0.25 && d < bestD) { bestD = d; target = cand; }
      }
      if (target) {
        absorbed.add(rare.key);
        target.n += rare.n;
        for (const [s, n] of counts) {
          if (norm(s) === rare.key || norm(canonicalOf.get(s) || '') === rare.key) {
            canonicalOf.set(s, target.s);
            const existing = corrections.find((c) => c.from === s);
            if (existing) { existing.to = target.s; existing.reason = 'Probable typo of a more common value'; }
            else corrections.push({ from: s, to: target.s, count: n, reason: 'Probable typo of a more common value' });
          }
        }
        continue;
      }
      // Vocabulary check: a value that is one typo away from a known word.
      if (vocabNorm.some((x) => x.k === rare.key)) continue;
      // Plurals and other real words are not typos ("Graduates" is not "Graduate").
      if (COMMON_WORDS.has(rare.key) || vocabNorm.some((x) => rare.key === x.k + 's' || rare.key === x.k + 'es' || x.k === rare.key + 's')) continue;
      let vBest = null, vD = tol + 1;
      for (const x of vocabNorm) {
        if (Math.abs(x.k.length - rare.key.length) > tol) continue;
        if (digitsOf(x.k) !== digitsOf(rare.key)) continue;
        const d = distance(rare.key, x.k, tol);
        if (d < vD) { vD = d; vBest = x; }
      }
      if (vBest && vD <= Math.min(tol, 2) && vD / rare.key.length <= 0.25) {
        // don't merge into vocab if another existing value already equals that word with different meaning
        for (const [s, n] of counts) {
          const cur = canonicalOf.get(s) || s;
          if (norm(cur) === rare.key) {
            canonicalOf.set(s, vBest.v);
            const existing = corrections.find((c) => c.from === s);
            if (existing) { existing.to = vBest.v; existing.reason = 'Matched to a known spelling'; }
            else corrections.push({ from: s, to: vBest.v, count: n, reason: 'Matched to a known spelling' });
          }
        }
        // if another group already uses the vocab spelling (different case), keep consistent
        rare.s = vBest.v;
      }
    }

    // Drop no-op corrections that can arise from chained merges.
    return corrections.filter((c) => c.from !== c.to);
  }

  /** Higher = nicer looking spelling (Title Case > lower > UPPER). */
  function prettiness(s) {
    let score = 0;
    if (s === s.trim()) score += 2;
    if (!/\s{2,}/.test(s)) score += 1;
    if (/^[A-Z][a-z]/.test(s)) score += 1;
    if (s !== s.toUpperCase()) score += 0.5;
    return score;
  }

  DF.Autocorrect = { distance, tolerance, fixHeader, clusterValues, closestWord };
})(typeof window !== 'undefined' ? window : globalThis);
