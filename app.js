/* Branch Records Mailer. Records go in the email BODY (no attachments) and stay in memory only.
   localStorage: settings, prefix mappings (recipients + CC), email templates, column choices, sign-in marker (email + expiry).
   IndexedDB: the sample Excel template file. OAuth access tokens are never stored. */
['groupSame', 'mapColumns', 'prefixOf', 'qualifies', 'findMarginCol', 'detectIds'].forEach(k => { if (typeof Filtering[k] !== 'function') throw new Error('js/filtering.js is out of date (missing ' + k + ')'); });
const $ = id => document.getElementById(id), F = Filtering, esc = F.esc;
const S = { h0: [], r0: [], n0: [], src: [], headers: [], rows: [], pct: [], qual: [], qualSrc: [], noPfx: [], noPfxRows: [], manual: new Map(), unOpen: false, mp: -1, flagged: [], excl: 0, pick: {}, col: null, ids: [], groups: new Map(), sel: [new Set(), new Set()], tpl: null, tcols: [], token: null, tokenExp: 0, tc: null, jobs: [], sent: new Set() };
const show = (id, on = true) => $(id).classList.toggle('hidden', !on);
const msg = (id, t, kind = 'err') => { const e = $(id); e.textContent = t || ''; e.className = 'msg ' + (t ? kind : 'hidden'); };
/* ---------- notifications (toasts) ---------- */
const TICON = { ok: '<path d="M5 12.5l4.5 4.5L19 7.5"/>', err: '<path d="M7 7l10 10M17 7L7 17"/>', warn: '<path d="M12 7v6.5M12 17.2v.01"/>', info: '<path d="M12 11v6M12 7.2v.01"/>' };
function toast(type, title, text = '') {
  const box = $('toasts'); if (!box) return; const key = type + '|' + title + '|' + text;
  if ([...box.children].some(t => t.dataset.key === key && !t.classList.contains('out'))) return; // no duplicates
  const t = document.createElement('div'); t.className = 'toast ' + type; t.dataset.key = key; t.setAttribute('role', type === 'err' ? 'alert' : 'status');
  t.innerHTML = `<span class="t-ic"><svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${TICON[type] || TICON.info}</svg></span><div class="t-tx"><b></b><span></span></div><button class="t-x" type="button" aria-label="Dismiss">&#10005;</button><i class="t-bar"></i>`;
  t.querySelector('b').textContent = title; const sp = t.querySelector('.t-tx span'); if (text) sp.textContent = text; else sp.remove(); // textContent: file names and emails are never parsed as HTML
  const ms = type === 'err' ? 7500 : 4500; t.style.setProperty('--tt', ms + 'ms');
  const close = () => { if (t.classList.contains('out')) return; t.classList.add('out'); setTimeout(() => t.remove(), 260); };
  t.querySelector('.t-x').addEventListener('click', close); t.querySelector('.t-bar').addEventListener('animationend', close); // the progress bar pauses on hover, so does the timer
  if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) setTimeout(close, ms);
  box.appendChild(t); while (box.children.length > 4) box.firstElementChild.remove();
}
const flash = t => { try { sessionStorage.setItem('bm_flash', t); } catch {} }; // shown after a page reload
const ls = { get: (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch { return d; } }, set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} } };
const getSet = () => { const s = ls.get('bm_set', {}); return { threshold: s.threshold ?? 30, parts: 0 }; }; // prefix rule is fixed: everything before the last hyphen (0); any older saved rule is ignored
S.selSaved = [0, 1].map(n => new Set((ls.get('bm_sel', [[], []])[n]) || [])); // prefixes ticked for Email 1/2, remembered
S.savedPfx = ls.get('bm_manual', {}); // manually typed prefixes, remembered by code value
const NAMES = ['Main Email', 'Alternative Email'], N = n => Number(n).toLocaleString('en-US');
const idb = {
  db: () => new Promise((res, rej) => { const r = indexedDB.open('bm_db', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }),
  run: async (mode, f) => { const db = await idb.db(); return new Promise((res, rej) => { const q = f(db.transaction('kv', mode).objectStore('kv')); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); },
  get: k => idb.run('readonly', s => s.get(k)), set: (k, v) => idb.run('readwrite', s => s.put(v, k)), del: k => idb.run('readwrite', s => s.delete(k))
};

/* ---------- Settings: threshold, prefix rule, sample template ---------- */
function saveSettings() {
  const v = parseFloat($('setThr').value); ls.set('bm_set', { threshold: isFinite(v) ? v : getSet().threshold }); $('setThr').value = getSet().threshold;
}
const onSetting = () => { saveSettings(); toast('ok', 'Threshold updated', 'Margin threshold is now ' + getSet().threshold + '%.'); if (S.pct.length) refilter(); };
$('setThr').addEventListener('change', onSetting);
function tplFrom(name, buf) {
  const wb = XLSX.read(buf, { type: 'array' }), aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '', blankrows: false });
  const headings = (aoa[0] || []).map(x => String(x).trim()).filter(Boolean); if (!headings.length) throw new Error('empty'); return { name, headings };
}
function renderTpl() { $('tplInfo').innerHTML = S.tpl ? `<b>${esc(S.tpl.name)}</b>, columns in order: ${S.tpl.headings.map(esc).join(' | ')}` : 'No sample template saved: emails will use all columns of the raw file.'; show('tplDel', !!S.tpl); }
$('tplFile').addEventListener('change', async e => {
  const f = e.target.files[0]; if (!f) return; msg('setMsg', '');
  try { const buf = await f.arrayBuffer(); S.tpl = tplFrom(f.name, buf); renderTpl(); buildCols(); await idb.set('sample', { name: f.name, buf }); msg('setMsg', 'Sample template saved in this browser.', 'okmsg'); toast('ok', 'Sample template saved', f.name); }
  catch { msg('setMsg', 'The sample file could not be read or saved. Use a valid .xlsx/.xls whose first row has the column headings.'); toast('err', 'Sample template not saved', 'Use a valid .xlsx/.xls whose first row has the column headings.'); }
});
$('tplDel').addEventListener('click', async () => { try { await idb.del('sample'); } catch {} S.tpl = null; $('tplFile').value = ''; renderTpl(); buildCols(); toast('info', 'Sample template removed', 'Emails will use all columns of the raw file.'); });
async function loadTpl() { try { const r = await idb.get('sample'); if (r) { S.tpl = tplFrom(r.name, r.buf); buildCols(); } } catch {} renderTpl(); }

/* ---------- Raw upload: auto-detect Net Equity / Total Open Position, margin %, filter ---------- */
/* ---------- Raw upload: parsed off the page thread (Web Worker) so the page stays responsive ---------- */
const XLSX_URL = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', EXCEL_RE = /\.(xlsx|xlsm|xlsb|xls|csv)$/i;
const nextPaint = () => new Promise(r => { if (typeof requestAnimationFrame !== 'function') return r(); let d = false; const go = () => { if (!d) { d = true; r(); } }; requestAnimationFrame(() => setTimeout(go, 0)); setTimeout(go, 60); });
const sheetRows = (wb, XL) => { const sh = wb.Sheets[wb.SheetNames[0]], o = { header: 1, defval: '', blankrows: false }; return { fm: XL.utils.sheet_to_json(sh, { ...o, raw: false }), nm: XL.utils.sheet_to_json(sh, { ...o, raw: true }) }; };
function parseInWorker(buf) {
  return new Promise((resolve, reject) => {
    let w; try { w = new Worker(URL.createObjectURL(new Blob([`importScripts(${JSON.stringify(XLSX_URL)});onmessage=e=>{try{const wb=XLSX.read(e.data,{type:'array',cellDates:true,dense:true,cellHTML:false,cellFormula:false}),sh=wb.Sheets[wb.SheetNames[0]],o={header:1,defval:'',blankrows:false};postMessage({fm:XLSX.utils.sheet_to_json(sh,Object.assign({raw:false},o)),nm:XLSX.utils.sheet_to_json(sh,Object.assign({raw:true},o))});}catch(err){postMessage({error:String(err&&err.message||err)});}};`], { type: 'text/javascript' }))); } catch (e) { return reject(e); }
    const end = (fn, v) => { w.terminate(); fn(v); };
    w.onmessage = m => { if (m.data.error) { const e = new Error(m.data.error); e.isParse = true; end(reject, e); } else end(resolve, m.data); };
    w.onerror = e => end(reject, new Error(e.message || 'worker failed')); // e.g. the reader could not load inside the worker: the caller falls back to the page thread
    w.postMessage(buf);
  });
}
async function readExcel(buf) {
  try { return await parseInWorker(buf); } catch (e) { if (e.isParse) throw e; }
  return sheetRows(XLSX.read(buf, { type: 'array', cellDates: true, dense: true, cellHTML: false, cellFormula: false }), XLSX); // fallback: same work on the page thread
}
async function loadFile(f) {
  if (!f) return; msg('uploadMsg', '');
  if (!EXCEL_RE.test(f.name)) { toast('warn', 'Wrong file type', 'Please choose an Excel file (.xlsx, .xls, .xlsm, .xlsb) or a .csv file.'); return msg('uploadMsg', 'Please choose an Excel file (.xlsx, .xls, .xlsm, .xlsb) or a .csv file.'); }
  let stage = 'read'; const t0 = Date.now(), tick = setInterval(() => { $('upTime').textContent = Math.round((Date.now() - t0) / 1000) + ' s'; }, 500);
  $('upMsg').textContent = 'Reading ' + f.name + ' …'; $('upTime').textContent = '0 s'; show('upBusy'); $('file').disabled = true;
  try {
    await nextPaint();
    const { fm, nm } = await readExcel(await f.arrayBuffer());
    if (fm.length < 2) return msg('uploadMsg', 'The first sheet has no data rows.');
    stage = 'process'; $('upMsg').textContent = 'Calculating margins …'; await nextPaint();
    S.h0 = fm[0].map((h, i) => String(h).trim() || `Column ${i + 1}`); const w = S.h0.length, pad = r => Array.from({ length: w }, (_, i) => r?.[i] ?? '');
    S.r0 = []; S.n0 = []; S.src = [];
    fm.slice(1).forEach((r, i) => { if (!F.isBlank(r)) { S.r0.push(pad(r)); S.n0.push(pad(nm[i + 1])); S.src.push(i + 2); } });
    const saved = ls.get('bm_pick', {}); S.pick = {}; for (const k of ['ne', 'top']) { const x = S.h0.indexOf(saved[k]); if (x > -1) S.pick[k] = x; }
    S.col = null; S.jobs = []; S.sent = new Set(); renderJobs(); await nextPaint(); // let the progress panel repaint before the last heavy step
    $('fileInfo').innerHTML = `<b>${esc(f.name)}</b>: ${N(S.r0.length)} rows, ${w} columns`; show('flow'); show('sideFlow'); prep(); toast('ok', 'File loaded', N(S.r0.length) + ' rows read from ' + f.name);
  } catch (err) {
    console.error('Upload failed (' + stage + '):', err); const why = String(err && err.message || err); toast('err', 'Upload failed', typeof XLSX === 'undefined' ? 'The Excel reader did not load. Check your connection and refresh.' : stage === 'read' ? 'The file could not be read.' : 'The file could not be processed. See the message under the upload box.');
    msg('uploadMsg', typeof XLSX === 'undefined' ? 'The Excel reader (SheetJS) did not load from the internet. Check your connection or firewall, then press Ctrl+F5 and upload again.'
      : stage === 'read' ? 'This file could not be read (' + why + '). Make sure it is a valid, unprotected Excel file.'
      : 'The file was read but could not be processed: ' + why + '. If this says "is not a function" or "is null", one of the files on your site is an older version: upload ALL files from the latest zip together, then press Ctrl+F5.');
  } finally { clearInterval(tick); show('upBusy', false); $('file').disabled = false; }
}
$('file').addEventListener('change', e => loadFile(e.target.files[0]));
{ const dz = $('dropZone'); // drag and drop: no file dialog needed
  ['dragenter', 'dragover'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('over'); }));
  dz.addEventListener('drop', e => { const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]; if (f) loadFile(f); });
  window.addEventListener('dragover', e => e.preventDefault()); window.addEventListener('drop', e => e.preventDefault()); } // a file dropped beside the box must not replace the page
function clearOut() { $('sideNotes').innerHTML = ''; $('sideFlags').innerHTML = ''; show('noteCount', false); show('noteEmpty'); S.pct = []; S.qual = []; S.ids = []; S.groups = new Map(); $('sumLine').textContent = ''; $('colSel').innerHTML = ''; renderMap(); renderPf(0); renderPf(1); buildCols(); }
function prep() {
  const cols = {}, need = [];
  for (const [role, name, label] of [['ne', 'Net Equity', 'Net Equity column'], ['top', 'Total Open Position', 'Total Open Position column']]) {
    const r = F.findCol(S.h0, name); if (S.pick[role] !== undefined) cols[role] = S.pick[role]; else if (r.idx !== null) cols[role] = r.idx; else need.push({ role, label, cands: r.cands });
  }
  if (need.length) {
    $('colAsk').innerHTML = '<p class="warn"><b>Please confirm the column(s).</b> The file has several possible matches, or none.</p>' + need.map(n => `<label>${n.label}<select class="ca" data-r="${n.role}"><option value="">— choose —</option>${(n.cands.length ? n.cands : S.h0.map((_, i) => i)).map(i => `<option value="${i}">${esc(S.h0[i])}</option>`).join('')}</select></label>`).join('');
    show('colAsk'); return clearOut();
  }
  show('colAsk', false);
  S.headers = [...S.h0]; S.rows = S.r0.map(r => [...r]); S.manual = new Map();
  let mp = F.findMarginCol(S.headers); // overwrite the existing margin column (heading unchanged)
  if (mp < 0) { S.headers.push('Margin Percentage'); S.rows.forEach(r => r.push('')); mp = S.headers.length - 1; } // created only when missing
  S.pct = S.n0.map(r => F.margin(r[cols.ne], r[cols.top]));
  S.pct.forEach((m, i) => { S.rows[i][mp] = m.pct === null ? '' : F.fmtPct(m.pct); }); // rounded for display only
  S.mp = mp; refilter();
}
$('colAsk').addEventListener('change', e => {
  if (!e.target.matches('.ca') || e.target.value === '') return; S.pick[e.target.dataset.r] = +e.target.value; toast('ok', 'Column saved', '"' + S.h0[+e.target.value] + '" will be used and remembered.');
  const p = ls.get('bm_pick', {}); p[e.target.dataset.r] = S.h0[+e.target.value]; ls.set('bm_pick', p); prep();
});
function refilter() { // filters on the UNROUNDED percentage (!= 0 and <= threshold); recalculated when the threshold changes
  const st = getSet(); S.qual = []; S.qualSrc = []; S.flagged = []; S.excl = 0;
  S.rows.forEach((r, i) => { const m = S.pct[i]; if (m.pct === null) S.flagged.push({ row: S.src[i], why: m.flag }); else if (F.qualifies(m.pct, st.threshold)) { S.qual.push(r); S.qualSrc.push(S.src[i]); } else S.excl++; });
  const why = {}; S.flagged.forEach(f => { why[f.why] = (why[f.why] || 0) + 1; }), nf = S.flagged.length;
  $('sumLine').innerHTML = `<ul class="facts"><li data-k="rows"><span>Total rows in file</span><b>${N(S.rows.length)}</b></li><li class="good" data-k="qual"><span>Qualifying (margin not 0% and up to ${esc(st.threshold)}%)</span><b>${N(S.qual.length)}</b></li><li data-k="excl"><span>Excluded (exactly 0%, or above ${esc(st.threshold)}%)</span><b>${N(S.excl)}</b></li><li class="${nf ? 'flagc' : ''}" data-k="flag"><span>Flagged (margin cannot be calculated)</span><b>${N(nf)}</b></li></ul>`
    + `<p class="note">Calculated margin is written into the column <b>"${esc(S.headers[S.mp])}"</b>${S.mpNew ? ' (added: no margin column found)' : ''}.</p>`;
  $('sideFlags').innerHTML = nf ? `<div class="sn warn"><h4>Flagged rows <b>${N(nf)}</b></h4><p>Margin cannot be calculated for these rows, so they are not emailed.</p><ul class="reasons">${Object.entries(why).sort((a, b) => b[1] - a[1]).map(([w, c]) => `<li><b>${N(c)}</b> ${esc(w)}</li>`).join('')}</ul><details><summary>Show flagged rows</summary>${S.flagged.slice(0, 50).map(f => `Row ${f.row}: ${esc(f.why)}`).join('<br>')}${nf > 50 ? `<br><i>Showing the first 50 of ${N(nf)}.</i>` : ''}</details></div>` : '';
  if (S.col === null) { const sc = S.headers.indexOf(ls.get('bm_codecol', '')); S.col = sc > -1 ? sc : F.detectColumn(S.headers, S.qual.length ? S.qual : S.rows, st.parts); }
  $('colSel').innerHTML = '<option value="">— choose column —</option>' + S.headers.map((h, i) => `<option value="${i}">${esc(h)}</option>`).join(''); $('colSel').value = S.col ?? '';
  $('colNote').textContent = S.col === null ? 'Could not detect the branch code column automatically. Please choose it.' : 'Branch code column detected automatically. Change it if wrong.';
  onColumn();
}
$('colSel').addEventListener('change', () => { const v = $('colSel').value; if (v !== '') { ls.set('bm_codecol', S.headers[+v]); toast('info', 'Branch code column', 'Using "' + S.headers[+v] + '" (remembered for next time).'); } onColumn(); });
const extraPfx = r => S.manual.get(r) || S.savedPfx[rowKey(r)] || '';
function onColumn(fromManual) { // prefixes come ONLY from qualifying records (detected, or typed manually for rows whose code gives none)
  const v = $('colSel').value, n = getSet().parts; S.col = v === '' ? null : +v;
  if (S.col === null) { S.ids = []; S.groups = new Map(); } else { S.ids = F.detectIds(S.qual, S.col, n, extraPfx); S.groups = F.split(S.qual, S.col, n, extraPfx).groups; S.groups.forEach((rows, k) => S.groups.set(k, F.groupSame(rows, S.col))); }
  S.sel = S.selSaved.map(s => new Set([...s].filter(p => S.groups.has(p))));
  S.noPfx = []; S.noPfxRows = []; if (S.col !== null) S.qual.forEach((r, i) => { if (!F.prefixOf(r[S.col], n)) { S.noPfx.push({ row: S.qualSrc[i], code: r[S.col], margin: r[S.mp] }); S.noPfxRows.push(r); } });
  const ign = S.noPfxRows.filter(r => !extraPfx(r)).length, man = S.noPfx.length - ign;
  const chips = S.ids.map(i => `<span class="chip">${esc(i.id)}<b>${N(i.count)}</b></span>`).join('');
  $('idList').innerHTML = S.ids.length ? `<div class="detected"><span class="lbl">Detected ${S.ids.length} prefix${S.ids.length > 1 ? 'es' : ''} (qualifying records)</span><div class="chips">${chips}</div></div>` : (S.col === null ? '' : '<div class="notice warn">No valid prefixes found among qualifying records. Check the branch code column; codes must contain a hyphen, e.g. l-lhs-lahore.</div>');
  $('sideNotes').innerHTML = S.noPfx.length ? `<div class="sn ${ign ? 'warn' : 'info'}"><h4>Records without a valid prefix</h4>${ign ? `<p>${N(ign)} qualifying row(s) have no valid code and are ignored.</p>` : ''}${man ? `<p>${N(man)} row(s) given a prefix manually (remembered).</p>` : ''}<button type="button" class="alt sm" id="viewNoPfx">View records</button></div>` : '';
  { const c = (S.noPfx.length ? 1 : 0) + (S.flagged.length ? 1 : 0); $('noteCount').textContent = c; show('noteCount', c > 0); show('noteEmpty', c === 0); }
  if (!fromManual) renderNoPfx();
  renderMap(); renderPf(0); renderPf(1); buildCols(); renderAltSummary();
}
/* ---- qualified records whose code gives no valid prefix: view them (selected code column) and type the prefix by hand ---- */
const words = v => String(v ?? '').split(/[^A-Za-z0-9]+/).filter(Boolean), normCode = v => String(v ?? '').trim().toLowerCase();
const idColIdx = () => S.headers.findIndex(h => /^(client )?code$/i.test(String(h).trim()));
const rowKey = r => { const c = normCode(r[S.col]); if (c) return 'c:' + c; const i = idColIdx(), id = i > -1 && i !== S.col ? normCode(r[i]) : ''; return id ? 'i:' + id : ''; }; // how a manual prefix is remembered
function renderNoPfx() {
  const rows = S.noPfx; show('noPfxList', S.unOpen && rows.length > 0);
  if (!S.unOpen || !rows.length) { $('noPfxList').innerHTML = ''; return; }
  $('noPfxList').innerHTML = `<p><b>Qualified records with no valid prefix</b></p><small>Type the prefix for each row (e.g. L-LHS) and press Enter, or click a word of the code to use the code up to that word. Rows with the same code are filled together. Rows left empty are not emailed.</small><div class="tw"><table><thead><tr><th>Excel row</th><th>${esc(S.headers[S.col])}</th><th>${esc(S.headers[S.mp])}</th><th>Prefix</th></tr></thead><tbody>` +
    rows.slice(0, 300).map((x, k) => `<tr><td>${x.row}</td><td>${esc(x.code) || '<i>(blank)</i>'}</td><td>${esc(x.margin)}</td><td><div class="er"><input class="un" data-k="${k}" value="${esc(extraPfx(S.noPfxRows[k]))}" placeholder="e.g. L-LHS">${words(x.code).map((w, j) => `<button type="button" class="alt wd" data-k="${k}" data-j="${j}">${esc(w)}</button>`).join('')}</div></td></tr>`).join('') +
    `</tbody></table></div>` + (rows.length > 300 ? `<small>Showing the first 300 of ${rows.length} rows.</small>` : '');
}
document.addEventListener('click', e => { if (e.target.id !== 'viewNoPfx') return; S.unOpen = !S.unOpen; renderNoPfx(); });
function setManual(k, v, spread) {
  const r = S.noPfxRows[k], t = v.trim(), p = t ? F.prefixOf(t + '-x', 0) : '', box = $('noPfxList').querySelector(`.un[data-k="${k}"]`);
  const put = (row, val) => { const key = rowKey(row); if (val) { S.manual.set(row, val); if (key) S.savedPfx[key] = val; } else { S.manual.delete(row); if (key) delete S.savedPfx[key]; } };
  let cnt = 1; put(r, p); box.classList.toggle('bad-in', !!t && !p);
  if (p && spread) S.noPfxRows.forEach((o, j) => { if (o !== r && !extraPfx(o) && normCode(o[S.col]) === normCode(r[S.col])) { put(o, p); cnt++; const e = $('noPfxList').querySelector(`.un[data-k="${j}"]`); if (e) e.value = p; } });
  ls.set('bm_manual', S.savedPfx); onColumn(true);
  if (spread) { if (p) toast('ok', 'Prefix saved', p + ' set for ' + cnt + ' row' + (cnt > 1 ? 's' : '') + ' and remembered.'); else if (t) toast('warn', 'Invalid prefix', 'Use letters, numbers and hyphens only, e.g. L-LHS.'); else toast('info', 'Prefix cleared', 'This row will not be emailed.'); }
}
$('noPfxList').addEventListener('input', e => { if (e.target.matches('.un')) setManual(+e.target.dataset.k, e.target.value, false); });
$('noPfxList').addEventListener('change', e => { if (e.target.matches('.un')) setManual(+e.target.dataset.k, e.target.value, true); });
$('noPfxList').addEventListener('click', e => { const b = e.target.closest('.wd'); if (!b) return; const k = +b.dataset.k, v = words(S.noPfx[k].code).slice(0, +b.dataset.j + 1).join('-').toUpperCase(); $('noPfxList').querySelector(`.un[data-k="${k}"]`).value = v; setManual(k, v, true); });

/* ---------- Sample template -> email table columns (heading matching) ---------- */
function buildCols() {
  if (!S.headers.length || !S.pct.length) { S.tcols = []; show('mapAsk', false); return; }
  S.tcols = S.tpl ? F.mapColumns(S.tpl.headings, S.headers, ls.get('bm_colmap', {}), S.mp) : F.defaultCols(S.headers);
  const un = S.tcols.filter(c => !c.ok);
  $('mapAsk').innerHTML = un.length ? '<p class="warn"><b>Please match these sample-template columns to the raw file.</b></p>' + un.map(c => `<label>${esc(c.h)}<select class="ma" data-h="${esc(c.h)}"><option value="">— choose —</option><option value="-">Leave empty (not in the raw file)</option>${(c.cands?.length ? c.cands : S.headers.map((_, i) => i)).map(i => `<option value="${i}">${esc(S.headers[i])}</option>`).join('')}</select></label>`).join('') : '';
  show('mapAsk', un.length > 0);
}
$('mapAsk').addEventListener('change', e => { if (!e.target.matches('.ma') || e.target.value === '') return; const sv = ls.get('bm_colmap', {}); sv[e.target.dataset.h] = e.target.value === '-' ? '__empty__' : S.headers[+e.target.value]; toast('ok', 'Column match saved', '"' + e.target.dataset.h + '" → ' + (e.target.value === '-' ? 'left empty' : '"' + S.headers[+e.target.value] + '"')); ls.set('bm_colmap', sv); buildCols(); });

/* ---------- Prefix-wise recipients and CC (localStorage) ---------- */
const toList = v => (Array.isArray(v) ? v : String(v || '').split(/[,;]/)).map(x => String(x).trim()).filter(Boolean);
const uniq = a => { const seen = new Set(); return a.filter(x => { const k = x.toLowerCase(); if (seen.has(k)) return false; seen.add(k); return true; }); };
const getMap = () => Object.fromEntries(Object.entries(ls.get('bm_map', {})).map(([k, v]) => [k, v && !Array.isArray(v) && typeof v === 'object' ? { to: toList(v.to), cc: toList(v.cc) } : { to: toList(v), cc: [] }]));
const mapEmail = p => { const l = getMap()[p]?.to || []; return l.length && l.every(F.validEmail) ? l : null; };
const ccOf = p => getMap()[p]?.cc || [];
const mapStat = (to, cc) => !to.length ? '<span class="pill warn">Email needed</span>' : [...to, ...cc].every(F.validEmail) ? `<span class="pill ok">${to.length} to${cc.length ? ' · ' + cc.length + ' CC' : ''}</span>` : '<span class="pill bad">Invalid email</span>';
const rowHtml = v => `<div class="er"><input class="ei" value="${esc(v)}" placeholder="name@example.com"><button type="button" class="alt rm" title="Remove">✕</button></div>`;
const listHtml = (kind, k, arr) => `<div class="el" data-kind="${kind}" data-k="${esc(k)}">${(arr.length ? arr : ['']).map(v => rowHtml(v)).join('')}<button type="button" class="alt add">+ Add</button></div>`;
const readList = el => [...el.querySelectorAll('.ei')].map(i => i.value.trim());
function markList(el) {
  el.querySelectorAll('.ei').forEach(i => i.classList.toggle('bad-in', !!i.value.trim() && !F.validEmail(i.value.trim())));
  const tr = el.closest('tr'); if (tr) tr.querySelector('.ms').innerHTML = mapStat(...['to', 'cc'].map(k => readList(tr.querySelector(`.el[data-kind="${k}"]`)).filter(Boolean)));
}
function persistList(el) { const { kind, k } = el.dataset, m = getMap(); m[k] = m[k] || { to: [], cc: [] }; m[k][kind] = readList(el).filter(Boolean); ls.set('bm_map', m); markList(el); }
function renderMap() {
  const m = getMap();
  $('mapBody').innerHTML = S.ids.map(i => { const e = m[i.id] || { to: [], cc: [] }; return `<tr><td><b>${esc(i.id)}</b></td><td>${i.count}</td><td>${listHtml('to', i.id, e.to)}</td><td>${listHtml('cc', i.id, e.cc)}</td><td class="ms">${mapStat(e.to, e.cc)}</td></tr>`; }).join('');
}
document.addEventListener('input', e => { if (e.target.matches('.ei')) persistList(e.target.closest('.el')); });
document.addEventListener('click', e => {
  const b = e.target.closest('.add, .rm'); if (!b) return; const el = b.closest('.el');
  if (b.matches('.add')) { b.insertAdjacentHTML('beforebegin', rowHtml('')); [...el.querySelectorAll('.ei')].pop().focus(); return; }
  const had = b.closest('.er').querySelector('.ei').value.trim(); b.closest('.er').remove(); if (!el.querySelector('.er')) el.querySelector('.add').insertAdjacentHTML('beforebegin', rowHtml('')); persistList(el);
  if (had) toast('info', 'Address removed', had + ' removed from ' + (el.dataset.kind === 'cc' ? 'CC' : 'recipients') + (el.dataset.k ? ' of ' + el.dataset.k : '') + '.');
});

/* ---------- Two independent email templates ---------- */
const buildTpl = n => { const t = ls.get('bm_tpl' + n, {}); return `<section class="card tpl">${n ? '' : `<h2>${NAMES[0]}</h2><p class="sub">Subject, message and prefixes for your regular send.</p>`}
  <label>Subject<input class="tf" id="sub${n}" value="${esc(t.subject || '')}"></label>
  <label>Message (shown above the table)<textarea class="tf" id="msg${n}" rows="${n ? 5 : 8}">${esc(t.message || '')}</textarea></label>
  <small>The records table follows the message. To place it elsewhere in the message, type {table}.</small>
  <label>Signature and disclaimer (shown below the table)</label>
  <div class="tb"><button type="button" class="alt fx" data-c="bold"><b>B</b></button><button type="button" class="alt fx" data-c="italic"><i>I</i></button><button type="button" class="alt fx" data-c="underline"><u>U</u></button></div>
  <div class="sig tf" contenteditable="true" id="sig${n}">${Sanitize.clean(t.sig || '')}</div><small>Tip: paste your Gmail signature here to keep its formatting.</small>
  <p class="lbl">Send the ${NAMES[n]} to:</p><div class="pf" id="pf${n}"></div></section>`; };
$('tpls').innerHTML = buildTpl(0); $('altMail').innerHTML = buildTpl(1);
function renderPf(n) {
  $('pf' + n).innerHTML = S.ids.length ? S.ids.map(i => `<label class="chk"><input type="checkbox" class="pc" data-n="${n}" data-p="${esc(i.id)}" ${S.sel[n].has(i.id) ? 'checked' : ''}> ${esc(i.id)} (${i.count} record${i.count === 1 ? '' : 's'})</label>`).join('') : '<small>Upload a file first.</small>';
}
function renderAltSummary() { const c = (S.col === null ? S.selSaved[1] : S.sel[1]).size, sub = $('sub1').value.trim(); $('altSummary').innerHTML = (c || sub) ? (c ? `<b>${c}</b> prefix${c > 1 ? 'es' : ''} selected` : 'No prefixes selected') + (sub ? ` · Subject: “${esc(sub)}”` : '') : 'Not used. Open it only if a branch needs a second, different email.'; }
const saveTpl = n => ls.set('bm_tpl' + n, { subject: $('sub' + n).value, message: $('msg' + n).value, sig: Sanitize.clean($('sig' + n).innerHTML) });
document.addEventListener('input', e => { if (e.target.matches('.tf')) { saveTpl(e.target.id.slice(-1)); renderAltSummary(); } });
document.addEventListener('mousedown', e => { const b = e.target.closest('.fx'); if (!b) return; e.preventDefault(); document.execCommand(b.dataset.c); b.closest('section').querySelector('.sig').dispatchEvent(new Event('input', { bubbles: true })); });
document.addEventListener('change', e => { const t = e.target, { n, p } = t.dataset; if (t.matches('.pc')) { const f = t.checked ? 'add' : 'delete'; S.sel[n][f](p); S.selSaved[n][f](p); ls.set('bm_sel', S.selSaved.map(x => [...x])); renderAltSummary(); } });
function saveAll() {
  saveSettings(); const m = getMap(), bad = [];
  document.querySelectorAll('#mapBody .el').forEach(el => { const v = readList(el).filter(Boolean), { k, kind } = el.dataset; m[k] = m[k] || { to: [], cc: [] }; m[k][kind] = v; bad.push(...v.filter(x => !F.validEmail(x))); });
  ls.set('bm_map', m); [0, 1].forEach(saveTpl);
  const t = new Date().toLocaleTimeString(), txt = bad.length ? `Saved at ${t}, but these addresses are invalid and will block sending: ${bad.join(', ')}` : `Settings saved at ${t}.`;
  document.querySelectorAll('.saveNote').forEach(e => { e.textContent = txt; e.className = 'saveNote msg ' + (bad.length ? 'err' : 'okmsg'); });
  toast(bad.length ? 'warn' : 'ok', bad.length ? 'Saved with warnings' : 'Settings saved', bad.length ? 'These addresses are invalid and will block sending: ' + bad.slice(0, 3).join(', ') + (bad.length > 3 ? '…' : '') : 'Recipients, templates and settings are saved in this browser.');
}
document.querySelectorAll('.saveBtn').forEach(b => b.addEventListener('click', saveAll));
$('wipeBtn').addEventListener('click', async () => { if (confirm('Delete ALL saved settings, mappings, templates and the sample file from this browser?')) { ['bm_map', 'bm_tpl0', 'bm_tpl1', 'bm_set', 'bm_colmap', 'bm_pick', 'bm_sel', 'bm_manual', 'bm_codecol'].forEach(k => localStorage.removeItem(k)); try { await idb.del('sample'); } catch {} flash('All saved data deleted'); location.reload(); } });

/* ---------- Gmail sign-in (unchanged: 7-day remembered account, tokens in memory only) ---------- */
const clientId = () => { const c = String(window.APP_CONFIG?.GOOGLE_CLIENT_ID || '').trim(); return /^[\w-]+\.apps\.googleusercontent\.com$/.test(c) ? c : ''; };
const CFG_MSG = 'Email sending is not set up yet. Ask your administrator to add the Google Client ID in js/config.js (see GOOGLE_SETUP.md).';
if (!clientId()) { msg('cfgWarn', CFG_MSG); $('signBtn').disabled = true; $('switchBtn').disabled = true; $('sendBtn').disabled = true; }
/* Remembered sign-in: localStorage holds ONLY the account email and a 7-day expiry (no tokens).
   Access tokens stay in memory and are re-requested silently when needed. */
const SKEY = 'bm_signin', DAYS = 7, SCOPES = 'https://www.googleapis.com/auth/gmail.send https://www.googleapis.com/auth/userinfo.email';
const getSess = () => { try { const x = JSON.parse(localStorage.getItem(SKEY)); if (x && x.email && x.exp > Date.now()) return x; localStorage.removeItem(SKEY); } catch {} return null; };
const setSess = x => { try { x ? localStorage.setItem(SKEY, JSON.stringify(x)) : localStorage.removeItem(SKEY); } catch {} };
function renderAcct() {
  const x = getSess();
  $('acct').innerHTML = x ? `Signed in as <b>${esc(x.email)}</b> <small>(remembered until ${new Date(x.exp).toLocaleDateString()})</small>` : 'Not signed in.';
  show('signBtn', !x); show('switchBtn', !!x); show('outBtn', !!x);
}
const forget = () => { if (S.token && window.google?.accounts?.oauth2) google.accounts.oauth2.revoke(S.token, () => {}); S.token = null; S.tokenExp = 0; setSess(null); };
$('signBtn').addEventListener('click', () => auth(true).then(() => { msg('authMsg', 'Signed in. You can now send.', 'okmsg'); toast('ok', 'Signed in', (getSess() || {}).email || 'Gmail account connected.'); }).catch(e => { msg('authMsg', e.message); toast('err', 'Sign-in failed', e.message); }));
$('switchBtn').addEventListener('click', () => { forget(); renderAcct(); msg('authMsg', ''); auth(true).then(() => { msg('authMsg', 'Account changed.', 'okmsg'); toast('ok', 'Account changed', (getSess() || {}).email || ''); }).catch(e => { msg('authMsg', e.message); toast('err', 'Sign-in failed', e.message); }); });
$('outBtn').addEventListener('click', () => { forget(); renderAcct(); msg('authMsg', 'Signed out.', 'okmsg'); toast('info', 'Signed out', 'Sign in again before sending.'); });
/* auth(true): choose an account (new sign-in). auth(false): reuse memory token, or silently renew for the remembered account. */
function auth(fresh) {
  return new Promise((res, rej) => {
    const cid = clientId(); if (!cid) return rej(new Error(CFG_MSG));
    if (!window.google?.accounts?.oauth2) return rej(new Error('Google sign-in could not load. Check your internet connection.'));
    if (!fresh && S.token && Date.now() < S.tokenExp - 30000) return res(S.token);
    const sess = fresh ? null : getSess();
    S.tc = google.accounts.oauth2.initTokenClient({ client_id: cid, scope: SCOPES,
      callback: async r => {
        if (r.error) return rej(new Error(r.error === 'access_denied' ? 'Permission was declined. Gmail sending needs your approval.' : sess ? 'Could not reconnect automatically. Click "Sign out" and sign in again.' : 'Google sign-in failed: ' + r.error));
        S.token = r.access_token; S.tokenExp = Date.now() + r.expires_in * 1000;
        try { const u = await (await fetch('https://www.googleapis.com/oauth2/v3/userinfo', { headers: { Authorization: 'Bearer ' + S.token } })).json();
          if (u.email && (!sess || sess.email !== u.email)) setSess({ email: u.email, exp: Date.now() + DAYS * 864e5 }); } catch {}
        renderAcct(); res(S.token);
      },
      error_callback: e => rej(new Error(e.type === 'popup_closed' ? 'The sign-in window was closed.' : 'Google sign-in failed. If your organisation blocks it, ask your Workspace admin (see GOOGLE_SETUP.md).')) });
    S.tc.requestAccessToken(sess ? { prompt: '', login_hint: sess.email } : { prompt: 'select_account' });
  });
}
if (localStorage.getItem(SKEY) && !getSess()) msg('authMsg', 'Your 7-day sign-in has expired. Please sign in again.');
renderAcct();


/* ---------- Jobs, preview, sending ---------- */
function buildJobs() {
  const jobs = [];
  for (const n of [0, 1]) { const subject = $('sub' + n).value.trim(), message = $('msg' + n).value, sig = Sanitize.clean($('sig' + n).innerHTML);
    for (const i of S.ids) if (S.sel[n].has(i.id)) jobs.push({ key: n + ':' + i.id, n, prefix: i.id, count: i.count, subject, message, sig, s: 'queued', err: '' }); }
  return jobs;
}
function check(j) {
  if (!j.subject) return 'Subject is empty'; if (!j.message.trim()) return 'Message is empty';
  if (!S.tcols.length || S.tcols.some(c => !c.ok)) return 'Sample-template columns are not all matched yet';
  if (ccOf(j.prefix).some(x => !F.validEmail(x))) return 'CC address is invalid';
  return mapEmail(j.prefix) ? '' : `No valid recipient email for ${j.prefix}`;
}
const bodyOf = j => F.bodyHtml(j.message, S.tcols, S.groups.get(j.prefix) || [], { sig: j.sig });
const setPreview = h => { const el = $('dFrame'); (el.shadowRoot || el.attachShadow({ mode: 'open' })).innerHTML = '<style>:host{display:block;font:14px Arial,sans-serif;color:#000}</style><div>' + h + '</div>'; }; // shadow DOM: styled like the real email, isolated from page CSS
const PREVIEW_ROWS = 100;
const pdoc = j => `<div style="font:13px Arial,sans-serif;background:#f3f6fb;padding:8px;margin-bottom:10px"><b>To:</b> ${esc((mapEmail(j.prefix) || []).join(', ') || '-')}<br><b>CC:</b> ${esc(ccOf(j.prefix).join(', ') || '-')}<br><b>Subject:</b> ${esc(j.subject)}</div>` + F.bodyHtml(j.message, S.tcols, (S.groups.get(j.prefix) || []).slice(0, PREVIEW_ROWS), { sig: j.sig });
async function sendOne(j) {
  const er = check(j); if (er) throw new Error(er);
  const raw = F.mime(uniq(mapEmail(j.prefix)).join(', '), uniq(ccOf(j.prefix)).join(', '), j.subject, bodyOf(j));
  for (let attempt = 0; attempt < 2; attempt++) {
    const r = await fetch('https://gmail.googleapis.com/gmail/v1/users/me/messages/send', { method: 'POST', headers: { Authorization: 'Bearer ' + S.token, 'Content-Type': 'application/json' }, body: JSON.stringify({ raw }) });
    if (r.status === 401 && attempt === 0) { S.token = null; await auth(false); continue; }
    if (r.ok) { const x = await r.json(); if (!x.id) throw new Error('Gmail did not confirm the message.'); return; }
    const e = await r.json().catch(() => ({})), m = e.error?.message || '';
    throw new Error(r.status === 403 ? 'Gmail refused (permission or sending limit): ' + m : r.status === 429 ? 'Gmail sending limit reached. Try again later.' : r.status === 401 ? 'Authorization expired. Sign in again.' : 'Gmail error ' + r.status + (m ? ': ' + m : ''));
  }
}
function renderJobs() {
  const sent = S.jobs.filter(j => j.s === 'sent').length, failed = S.jobs.filter(j => j.s === 'failed').length;
  $('prog').innerHTML = S.jobs.length ? `<div class="bar"><i style="width:${(sent + failed) / S.jobs.length * 100}%"></i></div>Total ${S.jobs.length} · Sent ${sent} · Failed ${failed}` : '';
  const lab = { queued: 'Pending', sending: 'Sending…', sent: 'Sent (confirmed by Gmail)' };
  $('hist').innerHTML = S.jobs.map(j => `<tr><td>${NAMES[j.n]}</td><td>${esc(j.prefix)}</td><td>${esc((mapEmail(j.prefix) || []).join(', '))}</td><td>${j.count}</td><td class="${j.s === 'sent' ? 'ok' : j.s === 'failed' ? 'bad' : ''}">${j.s === 'failed' ? 'Failed: ' + esc(j.err) : lab[j.s]}</td></tr>`).join('');
  show('retryBtn', failed > 0);
}
function openDlg(confirmMode) {
  msg('sendMsg', ''); const jobs = buildJobs();
  if (!jobs.length) { toast('warn', 'Nothing selected', 'Tick at least one prefix in the Main or Alternative email.'); return msg('sendMsg', 'Select at least one prefix in the Main or Alternative email.'); }
  $('dlg').jobs = jobs; setPreview(''); $('dNote').textContent = '';
  $('dTitle').textContent = confirmMode ? `Send ${jobs.length} separate email${jobs.length > 1 ? 's' : ''}?` : `Preview (${jobs.length} email${jobs.length > 1 ? 's' : ''})`;
  const dup = jobs.filter(j => S.sent.has(j.key)).length, bad = jobs.filter(check).length;
  $('dWarn').innerHTML = (dup ? `<span class="warn">${dup} of these were already sent in this session and will be sent again.</span> ` : '') + (bad ? `<span class="bad">${bad} email(s) have a problem and will be skipped (marked Failed).</span>` : '');
  $('dRows').innerHTML = jobs.map((j, k) => { const er = check(j); return `<tr><td>${NAMES[j.n]}</td><td>${esc(j.prefix)}</td><td>${er ? `<span class="bad">${esc(er)}</span>` : esc(mapEmail(j.prefix).join(', '))}</td><td>${esc(ccOf(j.prefix).join(', '))}</td><td>${esc(j.subject)}</td><td>${j.count}</td><td><button class="alt vw" data-k="${k}">View</button></td></tr>`; }).join('');
  show('okSend', confirmMode); $('dlg').showModal(); $('dRows').querySelector('.vw')?.click();
}
$('dRows').addEventListener('click', e => { if (!e.target.matches('.vw')) return; const j = $('dlg').jobs[+e.target.dataset.k], h = bodyOf(j); setPreview(pdoc(j)); const nr = (S.groups.get(j.prefix) || []).length; $('dNote').textContent = (nr > PREVIEW_ROWS ? `Preview shows the first ${PREVIEW_ROWS} of ${N(nr)} rows; the email itself contains all ${N(nr)}. ` : '') + (h.length > 100000 ? `This email is about ${Math.round(h.length / 1000)} KB. Gmail may clip messages over ~102 KB.` : ''); });
$('previewBtn').addEventListener('click', () => openDlg(false));
$('sendBtn').addEventListener('click', async () => { try { await auth(false); } catch (e) { toast('err', 'Cannot send yet', e.message); return msg('sendMsg', e.message); } openDlg(true); });
$('cancelSend').addEventListener('click', () => $('dlg').close());
$('okSend').addEventListener('click', async () => { $('dlg').close(); S.jobs = $('dlg').jobs; await run(S.jobs); });
$('retryBtn').addEventListener('click', async () => { try { await auth(false); } catch (e) { toast('err', 'Cannot send yet', e.message); return msg('sendMsg', e.message); } await run(S.jobs.filter(j => j.s === 'failed')); });
async function run(list) {
  $('sendBtn').disabled = true; $('retryBtn').disabled = true;
  for (const j of list) {
    j.s = 'sending'; renderJobs();
    try { await sendOne(j); j.s = 'sent'; S.sent.add(j.key); } catch (e) { j.s = 'failed'; j.err = navigator.onLine ? (e.message || 'Unknown error') : 'No internet connection.'; }
    renderJobs();
  }
  const ok = list.filter(j => j.s === 'sent').length, nb = list.length - ok;
  if (!nb) toast('ok', ok === 1 ? 'Email sent' : 'Emails sent', ok + ' of ' + list.length + ' confirmed by Gmail.'); else toast(ok ? 'warn' : 'err', ok ? 'Some emails failed' : 'Sending failed', ok + ' sent, ' + nb + ' failed. Use "Retry failed only" after fixing the problem.');
  $('sendBtn').disabled = !clientId(); $('retryBtn').disabled = false;
}
$('resetBtn').addEventListener('click', () => { flash('Uploaded data cleared'); location.reload(); });
const drawer = (on, id = 'drawer') => { for (const d of ['drawer', 'altDrawer']) { const open = on && d === id; $(d).classList.toggle('open', open); $(d).setAttribute('aria-hidden', String(!open)); } document.body.classList.toggle('drawer-open', on); $('scrim').classList.toggle('on', on); };
$('openSettings').addEventListener('click', () => drawer(true)); $('closeSettings').addEventListener('click', () => drawer(false)); $('openAlt').addEventListener('click', () => drawer(true, 'altDrawer')); $('closeAlt').addEventListener('click', () => drawer(false)); $('scrim').addEventListener('click', () => drawer(false));
document.addEventListener('keydown', e => { if (e.key === 'Escape') drawer(false); });
$('setThr').value = getSet().threshold; loadTpl();
{ // build check: each file must be from the release this page expects (unchanged files keep their old number)
  const cssV = getComputedStyle(document.documentElement).getPropertyValue('--bm-ver').replace(/['"\s]/g, ''), idxV = document.querySelector('meta[name="bm-build"]')?.content;
  const parts = [['index.html', idxV, '13'], ['app.js', '13', '13'], ['filtering.js', Filtering.version, '11'], ['sanitize.js', Sanitize.version, '11'], ['style.css', cssV, '13']], stale = parts.filter(([, v, want]) => v !== want);
  $('buildInfo').textContent = 'Build 13 · ' + parts.map(([n, v, want]) => n + (v === want ? ' ✓' : ' ✗ (' + (v || 'missing') + ')')).join(' · ');
  if (stale.length) { $('bmBanner').innerHTML = '<b>Some files on your site are out of date:</b> ' + stale.map(x => x[0]).join(', ') + '. Upload them from the latest zip, then press Ctrl+F5.'; show('bmBanner'); }
}
try { const f = sessionStorage.getItem('bm_flash'); if (f) { sessionStorage.removeItem('bm_flash'); toast('info', f); } } catch {}
renderAltSummary();
window.__bmReady = '13'; // tells index.html that this script started and matches the page
