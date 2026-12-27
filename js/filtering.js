/* Pure logic (no DOM) so it can be unit-tested in Node. */
const Filtering = (() => {
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const isBlank = r => r.every(c => String(c ?? '').trim() === '');
  const norm = s => String(s ?? '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  // Prefix = everything BEFORE THE LAST hyphen when n=0 (l-ali -> L, l-lhs-lahore -> L-LHS, l-lhs-lhr-lahore -> L-LHS-LHR);
  // n>=1 keeps the first n hyphen parts instead. Uppercased; '' when empty/invalid.
  const prefixOf = (v, n = 1) => {
    const parts = String(v ?? '').split('-').map(x => x.trim().toUpperCase());
    if (parts.length < Math.max(n, 2)) return '';
    const p = n === 0 ? parts.slice(0, -1) : parts.slice(0, n); return p.every(x => /^[A-Z0-9]{1,12}$/.test(x)) ? p.join('-') : '';
  };
  // Prefer the column whose values most often look like a branch code; fall back to header names.
  function detectColumn(headers, rows, n = 1) {
    if (rows && rows.length) { let best = -1, bi = null; headers.forEach((_, i) => { const c = rows.reduce((a, r) => a + (/^[A-Z]/.test(prefixOf(r[i], n)) ? 1 : 0), 0); if (c > best) { best = c; bi = i; } }); if (best > 0) return bi; }
    const h = headers.map(x => String(x ?? '').toLowerCase());
    for (const t of [/prefix/, /city.*id|id.*city/, /city|branch/, /^(id|code)$/]) { const i = h.findIndex(x => t.test(x)); if (i > -1) return i; }
    return null;
  }
  // extra(row) gives a manually typed prefix for rows whose code yields none
  function detectIds(rows, col, n = 1, extra) {
    const m = new Map();
    for (const r of rows) { const k = prefixOf(r[col], n) || (extra ? extra(r) : ''); if (!k) continue; const e = m.get(k) || { id: k, count: 0 }; e.count++; m.set(k, e); }
    return [...m.values()].sort((a, b) => a.id.localeCompare(b.id));
  }
  function split(rows, col, n = 1, extra) {
    const groups = new Map(), unassigned = [];
    for (const r of rows) { const k = prefixOf(r[col], n) || (extra ? extra(r) : ''); if (!k) { unassigned.push(r); continue; } if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); }
    return { groups, unassigned };
  }
  // Rows with the same name/code value are placed together (order of first appearance); used when building each prefix's email.
  const nameKey = v => String(v ?? '').replace(/\s*-\s*/g, '-').replace(/\s+/g, ' ').trim().toUpperCase();
  function groupSame(rows, col) { const m = new Map(); for (const r of rows) { const k = nameKey(r[col]); if (!m.has(k)) m.set(k, []); m.get(k).push(r); } return [...m.values()].flat(); }
  const validEmail = e => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]{2,}$/.test(String(e).trim());
  const parseEmails = s => { const l = String(s || '').split(/[,;]/).map(x => x.trim()).filter(Boolean); return l.length && l.every(validEmail) ? l : null; };

  /* ---- numbers and margin ---- */
  // "(1,250.50)" -> -1250.5; strips commas, spaces, currency; blank/invalid -> null
  function parseNum(v) {
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    let s = String(v ?? '').replace(/(rs\.?|pkr|usd|[$£€₨])/gi, '').replace(/[\s,]/g, ''); if (!s) return null;
    let neg = false; const b = /^\((.*)\)$/.exec(s); if (b) { neg = true; s = b[1]; }
    if (/^[-−]/.test(s)) { neg = true; s = s.slice(1); }
    if (!/^(\d+\.?\d*|\.\d+)$/.test(s)) return null;
    const n = parseFloat(s); return n === 0 ? 0 : neg ? -n : n;
  }
  function margin(net, top) {
    const n = parseNum(net), t = parseNum(top);
    if (n === null) return { pct: null, flag: 'Net Equity is missing or invalid' };
    if (t === null) return { pct: null, flag: 'Total Open Position is missing or invalid' };
    if (t === 0) return { pct: null, flag: 'Total Open Position is zero' };
    return { pct: (n * 100) / t, flag: '' }; // unrounded; only the display is rounded
  }
  // Qualifies when unrounded margin != 0 AND <= threshold (30 by default): negatives in, exactly 0 out, above threshold out.
  // Rounding is never used here.
  const qualifies = (pct, thr = 30) => pct !== null && pct !== 0 && pct <= thr;
  const roundPct = p => { const r = Math.round(Math.abs(p)); return p < 0 && r !== 0 ? -r : r; };
  const fmtPct = p => roundPct(p) + '%';

  /* ---- column matching ---- */
  // Whole-phrase match, so "Net Equity H.A" matches "Net Equity". idx is set only when exactly one column matches
  // (or, with exactWins, exactly one is an exact match); otherwise the caller must ask the employee.
  function findCol(headers, name, exactWins) {
    const key = norm(name), h = headers.map(norm), c = h.map((x, i) => (' ' + x + ' ').includes(' ' + key + ' ') ? i : -1).filter(i => i > -1), ex = c.filter(i => h[i] === key);
    return { idx: exactWins && ex.length === 1 ? ex[0] : c.length === 1 ? c[0] : null, cands: c };
  }
  // The raw file's own margin column ("Margin Utilized (%)" first, then "Margin Percentage", then "Margin") is overwritten with the calculated value.
  const findMarginCol = headers => { const h = headers.map(norm); for (const re of [/^margin utili[sz]ed/, /^margin (percentage|percent|pct)/, /^margin$/]) { const i = h.findIndex(x => re.test(x)); if (i > -1) return i; } return -1; };
  const MARGIN_RE = /^margin( (utili[sz]ed|percentage|percent|pct))?$/;
  const isSr = h => /^(sr|s)\.?\s*(no|#)/i.test(h);
  function mapColumns(tpl, headers, saved = {}, mp = -1) {
    return tpl.map(h => {
      if (isSr(h)) return { h, idx: -1, ok: true };
      if (saved[h] === '__empty__') return { h, idx: -2, ok: true }; // employee chose: not in the raw file, leave blank
      const sv = saved[h] ? headers.indexOf(saved[h]) : -1; if (sv > -1) return { h, idx: sv, ok: true };
      if (mp > -1 && MARGIN_RE.test(norm(h))) return { h, idx: mp, ok: true }; // any margin-style heading -> the margin column
      const r = findCol(headers, h, true); return { h, idx: r.idx, ok: r.idx !== null, cands: r.cands };
    });
  }
  const defaultCols = headers => (headers.some(isSr) ? [] : [{ h: 'Sr. No.', idx: -1, ok: true }]).concat(headers.map((h, i) => ({ h, idx: i, ok: true })));

  /* ---- email HTML (plain table: only the column names, order and values matter) ---- */
  const fmt = v => { if (v instanceof Date) { const d = new Date(v.getTime() + 43200000); return `${String(d.getUTCDate()).padStart(2, '0')}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${d.getUTCFullYear()}`; } return String(v ?? ''); };
  const TH = 'border:1px solid #000;padding:8px;color:#fff;background:#2e75b6;font-weight:bold;text-align:center;', TD = 'border:1px solid #000;padding:8px;';
  const align = (h, v) => /^(sr|code)/i.test(h) ? 'center' : /%\s*$/.test(v) ? 'center' : /^-?[\d,.]+$/.test(v.trim()) ? 'right' : 'left';
  function tableHtml(tcols, rows) {
    return `<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:12px"><thead><tr>${tcols.map(c => `<th bgcolor="#2e75b6" style="${TH}">${esc(c.h)}</th>`).join('')}</tr></thead><tbody>` +
      rows.map((r, k) => `<tr>${tcols.map(c => { const v = c.idx === -1 ? String(k + 1) : c.idx < 0 ? '' : fmt(r[c.idx]); return `<td style="${TD}text-align:${c.idx === -1 ? 'center' : align(c.h, v)}">${esc(v)}</td>`; }).join('')}</tr>`).join('') + '</tbody></table>';
  }
  function bodyHtml(message, tcols, rows, o = {}) {
    const t = tableHtml(tcols, rows), m = esc(message).replace(/\r?\n/g, '<br>');
    return `<div style="font-family:Arial,sans-serif;font-size:14px">${/\{table\}/i.test(m) ? m.replace(/\{table\}/gi, () => t) : m + '<br><br>' + t}${o.sig ? '<br><br>' + o.sig : ''}</div>`;
  }
  const b64 = u8 => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
  const u64 = s => b64(new TextEncoder().encode(s));
  function mime(to, cc, subject, html) {
    const m = [`To: ${to}`, ...(cc ? [`Cc: ${cc}`] : []), `Subject: =?UTF-8?B?${u64(subject)}?=`, 'MIME-Version: 1.0', 'Content-Type: text/html; charset="UTF-8"', 'Content-Transfer-Encoding: base64', '', u64(html).replace(/.{1,76}/g, '$&\r\n')].join('\r\n');
    return u64(m).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  return { version: '11', esc, isBlank, norm, prefixOf, detectColumn, detectIds, split, groupSame, validEmail, parseEmails, parseNum, margin, findMarginCol, qualifies, roundPct, fmtPct, findCol, mapColumns, defaultCols, tableHtml, bodyHtml, mime };
})();
if (typeof module !== 'undefined') module.exports = Filtering;
