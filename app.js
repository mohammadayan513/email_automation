/* UI, Excel, ZIP and Gmail. All data lives in memory only; refresh clears it. */
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const S = { fileName: '', headers: [], rows: [], col: null, ids: [], res: null, files: new Map(), token: null, tokenExp: 0, tc: null, jobs: [] };
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const show = (id, on = true) => $(id).classList.toggle('hidden', !on);
const msg = (id, t, kind = 'err') => { const e = $(id); e.textContent = t || ''; e.className = 'msg ' + (t ? kind : 'hidden'); };

/* ---------- 1. Upload ---------- */
$('file').addEventListener('change', async e => {
  const f = e.target.files[0]; if (!f) return;
  msg('uploadMsg', '');
  if (!/\.(xlsx|xls)$/i.test(f.name)) return msg('uploadMsg', 'Please choose an .xlsx or .xls file.');
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: 'array', cellDates: true, dense: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: false });
    if (aoa.length < 2) return msg('uploadMsg', 'The first sheet has no data rows.');
    S.fileName = f.name; S.headers = aoa[0].map((h, i) => String(h).trim() || `Column ${i + 1}`);
    const w = S.headers.length;
    S.rows = aoa.slice(1).map(r => Array.from({ length: w }, (_, i) => r[i] ?? '')).filter(r => !Filtering.isBlank(r));
    S.res = null; S.files.clear(); S.jobs = [];
    $('fileInfo').innerHTML = `<b>${esc(f.name)}</b> — ${S.rows.length} rows, ${w} columns: ${S.headers.map(esc).join(', ')}`;
    $('colSel').innerHTML = '<option value="">— choose column —</option>' + S.headers.map((h, i) => `<option value="${i}">${esc(h)}</option>`).join('');
    const g = Filtering.detectColumn(S.headers);
    $('colSel').value = g ?? '';
    $('colNote').textContent = g === null ? 'Could not detect the City ID column automatically. Please choose it.' : 'City ID column detected automatically. Change it if wrong.';
    show('step2'); show('step3', false); show('step4', false);
    onColumn();
  } catch (err) { msg('uploadMsg', 'This file could not be read. Make sure it is a valid, unprotected Excel file.'); }
});
$('colSel').addEventListener('change', onColumn);

/* ---------- 2. Detection + branch cards ---------- */
function onColumn() {
  const v = $('colSel').value; S.col = v === '' ? null : +v;
  if (S.col === null) { $('cards').innerHTML = ''; $('idList').textContent = ''; return; }
  const old = new Map([...document.querySelectorAll('.card')].map(c => [c.dataset.id, [c.querySelector('.bn').value, c.querySelector('.be').value]]));
  S.ids = Filtering.detectIds(S.rows, S.col);
  const blanks = S.rows.filter(r => !Filtering.norm(r[S.col])).length;
  $('idList').innerHTML = S.ids.length ? `Detected ${S.ids.length} City ID${S.ids.length > 1 ? 's' : ''}: <b>${S.ids.map(i => esc(i.id)).join(', ')}</b>` +
    (blanks ? ` <span class="warn">· ${blanks} row(s) have a blank City ID and will be listed as unassigned.</span>` : '') : 'No City IDs found in this column.';
  $('cards').innerHTML = S.ids.map(i => `<div class="card" data-id="${esc(i.id)}">
    <div class="ch"><span class="idtag">${esc(i.id)}</span><span class="cnt">${i.count} records</span><span class="st"></span></div>
    <label>Branch name<input class="bn" value="${esc(old.get(i.id)?.[0] ?? i.id + ' Branch')}"></label>
    <label>Branch email<input class="be" type="email" placeholder="branch@example.com" value="${esc(old.get(i.id)?.[1] ?? '')}"></label></div>`).join('');
  $('cards').querySelectorAll('input').forEach(i => i.addEventListener('input', validateCards));
  validateCards();
}
function branchCfg() {
  return [...document.querySelectorAll('.card')].map(c => ({ id: c.dataset.id, name: c.querySelector('.bn').value.trim(), email: c.querySelector('.be').value.trim(), el: c }));
}
function validateCards() {
  let ok = S.ids.length > 0;
  for (const b of branchCfg()) {
    const good = b.name && Filtering.validEmail(b.email);
    b.el.querySelector('.st').textContent = good ? 'Ready' : (!b.name ? 'Name missing' : !b.email ? 'Email missing' : 'Invalid email');
    b.el.querySelector('.st').className = 'st ' + (good ? 'ok' : 'bad'); ok = ok && good;
  }
  $('processBtn').disabled = !ok; return ok;
}

/* ---------- 3. Process ---------- */
const toXlsx = (headers, rows) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([headers, ...rows], { cellDates: true }), 'Records'); return XLSX.write(wb, { type: 'array', bookType: 'xlsx', cellDates: true }); };
$('processBtn').addEventListener('click', () => {
  if (!validateCards()) return;
  msg('procMsg', '');
  try {
    const cfg = branchCfg(), { groups, unassigned } = Filtering.split(S.rows, S.col), used = new Set();
    S.files.clear(); S.jobs = [];
    const results = cfg.map(b => {
      const rows = groups.get(b.id) || [], file = Filtering.safeName(b.name, used);
      S.files.set(b.id, { name: file, data: toXlsx(S.headers, rows) });
      return { ...b, file, count: rows.length, status: 'Ready to send' };
    });
    if (unassigned.length) S.files.set('__un', { name: 'Unassigned.xlsx', data: toXlsx(S.headers, unassigned) });
    const processed = results.reduce((a, r) => a + r.count, 0);
    if (processed + unassigned.length !== S.rows.length) throw new Error('count mismatch');
    S.res = { results, unassigned: unassigned.length, processed };
    $('summary').innerHTML = [['Total records', S.rows.length], ['Total branches', results.length], ['Processed records', processed], ['Unassigned records', unassigned.length]]
      .map(([k, v]) => `<div class="stat"><b>${v}</b><span>${k}</span></div>`).join('');
    $('resBody').innerHTML = results.map(r => `<tr><td>${esc(r.id)}</td><td>${esc(r.name)}</td><td>${r.count}</td><td>${esc(r.email)}</td><td>${esc(r.file)}</td><td class="ok">Ready</td></tr>`).join('');
    $('unNote').innerHTML = unassigned.length ? `<span class="warn">${unassigned.length} record(s) have no City ID. They are <b>not</b> emailed; review them in Unassigned.xlsx inside the ZIP.</span>` : '';
    show('step3'); show('step4'); renderJobs(); $('step3').scrollIntoView({ behavior: 'smooth' });
  } catch (err) { msg('procMsg', 'Processing failed. Please re-upload the file and try again.'); }
});
$('zipBtn').addEventListener('click', async () => {
  try {
    const zip = new JSZip(); S.files.forEach(f => zip.file(f.name, f.data));
    const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob);
    a.download = `Branch_Records_${new Date().toISOString().slice(0, 10)}.zip`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  } catch { msg('procMsg', 'The ZIP file could not be created.'); }
});

/* ---------- 4. Gmail ---------- */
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
$('signBtn').addEventListener('click', () => auth(true).then(() => msg('authMsg', 'Signed in. You can now send.', 'okmsg')).catch(e => msg('authMsg', e.message)));
$('switchBtn').addEventListener('click', () => { forget(); renderAcct(); msg('authMsg', ''); auth(true).then(() => msg('authMsg', 'Account changed.', 'okmsg')).catch(e => msg('authMsg', e.message)); });
$('outBtn').addEventListener('click', () => { forget(); renderAcct(); msg('authMsg', 'Signed out.', 'okmsg'); });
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
const b64 = u8 => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
const b64url = s => s.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const utf8b64 = s => b64(new TextEncoder().encode(s));
function buildMime(to, subject, body, fname, data) {
  const bd = 'b_' + Math.random().toString(36).slice(2), wrap = s => s.replace(/.{1,76}/g, '$&\r\n');
  const m = [`To: ${to}`, `Subject: =?UTF-8?B?${utf8b64(subject)}?=`, 'MIME-Version: 1.0', `Content-Type: multipart/mixed; boundary="${bd}"`, '',
    `--${bd}`, 'Content-Type: text/plain; charset="UTF-8"', 'Content-Transfer-Encoding: base64', '', wrap(utf8b64(body)),
    `--${bd}`, `Content-Type: ${XLSX_MIME}; name="${fname}"`, 'Content-Transfer-Encoding: base64', `Content-Disposition: attachment; filename="${fname}"`, '', wrap(b64(new Uint8Array(data))),
    `--${bd}--`, ''].join('\r\n');
  return b64url(utf8b64(m));
}
async function sendOne(job, subject, body) {
  const f = S.files.get(job.id), raw = buildMime(job.email, subject, body, f.name, f.data);
  for (let attempt = 0; attempt < 2; attempt++) {
    const r = await fetch('https://gmail.googleapis.com/gmail/v1/users/me/messages/send', { method: 'POST', headers: { Authorization: 'Bearer ' + S.token, 'Content-Type': 'application/json' }, body: JSON.stringify({ raw }) });
    if (r.status === 401 && attempt === 0) { S.token = null; await auth(false); continue; }
    if (r.ok) { const j = await r.json(); if (!j.id) throw new Error('Gmail did not confirm the message.'); return; }
    const e = await r.json().catch(() => ({})), m = e.error?.message || '';
    throw new Error(r.status === 403 ? 'Gmail refused (permission or sending limit): ' + m : r.status === 429 ? 'Gmail sending limit reached. Try again later.' : r.status === 401 ? 'Authorization expired. Sign in again.' : 'Gmail error ' + r.status + (m ? ': ' + m : ''));
  }
}
function renderJobs() {
  const sent = S.jobs.filter(j => j.s === 'sent').length, failed = S.jobs.filter(j => j.s === 'failed').length;
  $('prog').innerHTML = S.jobs.length ? `<div class="bar"><i style="width:${(sent + failed) / S.jobs.length * 100}%"></i></div>Total ${S.jobs.length} · Sent ${sent} · Failed ${failed}` : '';
  $('hist').innerHTML = S.jobs.map(j => `<tr><td>${esc(j.name)}</td><td>${esc(j.email)}</td><td>${esc(j.file)}</td><td class="${j.s === 'sent' ? 'ok' : j.s === 'failed' ? 'bad' : ''}">${{ queued: 'Waiting', sending: 'Sending…', sent: 'Sent (confirmed by Gmail)', failed: 'Failed: ' + esc(j.err) }[j.s]}</td></tr>`).join('');
  show('retryBtn', failed > 0);
}
$('sendBtn').addEventListener('click', async () => {
  msg('sendMsg', '');
  const subj = $('subject').value.trim(), body = $('body').value.trim();
  if (!subj || !body) return msg('sendMsg', 'Enter an email subject and message.');
  if (!validateCards()) return msg('sendMsg', 'Fix the branch settings first.');
  try { await auth(false); } catch (e) { return msg('sendMsg', e.message); }
  const jobs = S.res.results.map(r => ({ id: r.id, name: r.name, email: r.email, file: r.file, s: 'queued', err: '' }));
  $('confirmList').innerHTML = jobs.map(j => `<tr><td>${esc(j.email)}</td><td>${esc(j.file)}</td></tr>`).join('');
  $('confirmTitle').textContent = `Send ${jobs.length} separate email${jobs.length > 1 ? 's' : ''}?`;
  $('dlg').showModal(); $('dlg').jobs = jobs;
});
$('cancelSend').addEventListener('click', () => $('dlg').close());
$('okSend').addEventListener('click', async () => { $('dlg').close(); S.jobs = $('dlg').jobs; await run(S.jobs); });
$('retryBtn').addEventListener('click', async () => { try { await auth(false); } catch (e) { return msg('sendMsg', e.message); } await run(S.jobs.filter(j => j.s === 'failed')); });
async function run(list) {
  $('sendBtn').disabled = true; $('retryBtn').disabled = true;
  for (const j of list) {
    j.s = 'sending'; renderJobs();
    try { await sendOne(j, $('subject').value.trim(), $('body').value.trim()); j.s = 'sent'; } catch (e) { j.s = 'failed'; j.err = e.message || 'Network error'; if (!navigator.onLine) j.err = 'No internet connection.'; }
    renderJobs();
  }
  $('sendBtn').disabled = !clientId(); $('retryBtn').disabled = false;
}
$('resetBtn').addEventListener('click', () => location.reload());
