/* Pure filtering logic (no DOM) so it can be unit-tested in Node. */
const Filtering = (() => {
  const norm = v => String(v ?? '').trim().replace(/\s+/g, ' ').toUpperCase();
  const isBlank = r => r.every(c => String(c ?? '').trim() === '');

  // Guess the City ID column from header names, falling back to null.
  function detectColumn(headers) {
    const h = headers.map(x => String(x ?? '').toLowerCase());
    const tests = [/city.*id|id.*city/, /city|branch.*(id|code)/, /^(id|code)$|branch/];
    for (const t of tests) { const i = h.findIndex(x => t.test(x)); if (i > -1) return i; }
    return null;
  }

  // Unique IDs (case-insensitive) with counts; display label = first spelling seen.
  function detectIds(rows, col) {
    const ids = new Map();
    for (const r of rows) {
      const k = norm(r[col]); if (!k) continue;
      const e = ids.get(k) || { id: k, count: 0 }; e.count++; ids.set(k, e);
    }
    return [...ids.values()].sort((a, b) => a.id.localeCompare(b.id));
  }

  // Split rows by ID. Blank-ID rows go to `unassigned`; nothing is dropped.
  function split(rows, col) {
    const groups = new Map(), unassigned = [];
    for (const r of rows) {
      const k = norm(r[col]);
      if (!k) { unassigned.push(r); continue; }
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(r);
    }
    return { groups, unassigned };
  }

  const validEmail = e => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]{2,}$/.test(String(e).trim());
  const safeName = (s, used) => {
    let b = String(s).replace(/\s*branch\s*$/i, '').replace(/[\\/:*?"<>|]+/g, '').trim().replace(/\s+/g, '_') || 'Branch';
    let n = b, i = 2; while (used.has(n.toLowerCase())) n = `${b}_${i++}`;
    used.add(n.toLowerCase()); return n + '.xlsx';
  };
  return { norm, isBlank, detectColumn, detectIds, split, validEmail, safeName };
})();
if (typeof module !== 'undefined') module.exports = Filtering;
