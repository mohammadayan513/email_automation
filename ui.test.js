// Runs the real index.html + js files in jsdom with fake IndexedDB (npm i jsdom fake-indexeddb). Gmail/Google are stubbed.
const { JSDOM } = require('jsdom'), vm = require('vm'), fs = require('fs'), assert = require('assert'), { IDBFactory } = require('fake-indexeddb'), root = __dirname + '/../';
const sleep = ms => new Promise(r => setTimeout(r, ms)), eq = assert.deepStrictEqual;
const hdr = ['Trader', 'Client Name', 'Total Open Position H.A', 'Net Equity H.A', 'Code'];
const data = [['l-lhs-lahore', 'LCLI1', 1000, 31.9, 'P1'], ['l-lhs-lahore', 'LCLI2', 1000, 157.5, 'P2'], ['k-abc-karachi', 'KCLI1', 1000, 300, 'P3'], ['k-abc-karachi', 'KCLI2', 1000, 300.1, 'P4'], ['k-abc-karachi', 'KCLI3', 1000, '(500)', 'P5'],
  ['l-lhs-lahore', 'LCLI3', 0, 100, 'P6'], ['k-abc-karachi', 'KCLI4', 1000, '', 'P7'], ['ck-xyz-peshawar', 'CCLI1', 1000, 307.5, 'P8']];
const tplHdr = ['Sr. No.', 'Code', 'Client Name', 'Net Equity', 'Total Open Position', 'Margin Percentage'];
const mk = (h, d) => ({ h, d }); // plain data so IndexedDB can clone it
function boot(seed, idb, rawFile) {
  const html = fs.readFileSync(root + 'index.html', 'utf8').replace(/<script[^>]*><\/script>/g, '').replace(/<link[^>]*>/g, '');
  const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'http://localhost/' }), w = dom.window, ctx = dom.getInternalVMContext();
  for (const k in seed) w.localStorage.setItem(k, seed[k]);
  w.indexedDB = idb; w.TextEncoder = TextEncoder;
  w.XLSX = { read: b => ({ SheetNames: ['S'], Sheets: { S: b } }), utils: { sheet_to_json: (sh, o) => [sh.h, ...sh.d.map(r => r.map(v => o.raw === false ? String(v) : v))] } };
  for (const f of ['config', 'filtering', 'sanitize', 'app']) new vm.Script(fs.readFileSync(`${root}js/${f}.js`, 'utf8')).runInContext(ctx);
  const put = (id, name, obj) => { const i = w.document.getElementById(id); Object.defineProperty(i, 'files', { value: [{ name, arrayBuffer: async () => obj }], configurable: true }); i.dispatchEvent(new w.Event('change')); return sleep(60); };
  return { w, d: w.document, run: c => JSON.parse(JSON.stringify(vm.runInContext(c, ctx) ?? null)), runAsync: c => vm.runInContext(c, ctx), tpl: (h = tplHdr) => put('tplFile', 't.xlsx', mk(h, [])), raw: (h = hdr, dd = data) => put('file', 'raw.xlsx', mk(h, dd)) };
}
const type = (A, el, v) => { el.value = v; el.dispatchEvent(new A.w.Event('input', { bubbles: true })); };
(async () => {
  const idb = new IDBFactory(), seed = { bm_map: JSON.stringify({ 'K-ABC': { to: ['k@x.com'], cc: ['c@x.com'] }, 'L-LHS': { to: ['l@x.com', 'l2@x.com'], cc: [] } }) };
  const A = boot(seed, idb), d = A.d; await sleep(30); await A.tpl(); await A.raw();
  assert(d.getElementById('tplInfo').textContent.includes('Margin Percentage'));
  const ids = () => [...d.querySelectorAll('#pf0 .pc')].map(c => c.dataset.p + ':' + c.parentElement.textContent.trim());
  eq(ids(), ['K-ABC:K-ABC (2 records)', 'L-LHS:L-LHS (2 records)']); // CK-XYZ (30.75%) excluded; zero/blank denominators flagged
  const fact = k => d.querySelector(`#sumLine [data-k="${k}"] b`).textContent; assert(fact('qual') === '4' && fact('excl') === '2' && fact('flag') === '2' && fact('rows') === '8'); assert(/Total rows|Qualifying/.test(d.getElementById('sumLine').textContent) && d.querySelectorAll('#sideFlags .reasons li').length === 2); // flagged rows come with a reason breakdown
  d.getElementById('openSettings').click(); assert(d.getElementById('drawer').classList.contains('open')); d.dispatchEvent(new A.w.KeyboardEvent('keydown', { key: 'Escape' })); assert(!d.getElementById('drawer').classList.contains('open')); assert(/Main Email/.test(d.getElementById('tpls').textContent) && d.querySelector('details.altmail #pf1'));
  eq(A.run('S.headers'), [...hdr, 'Margin Percentage']); eq(A.run('S.tcols.map(c => c.idx)'), [-1, 4, 1, 3, 2, 5]); // template order over different source order
  // K-ABC email: only its qualifying rows, rounded %, template columns
  d.querySelector('.pc[data-n="0"][data-p="K-ABC"]').checked = true; d.querySelector('.pc[data-n="0"][data-p="K-ABC"]').dispatchEvent(new A.w.Event('change', { bubbles: true }));
  for (const n of [0, 1]) { d.getElementById('sub' + n).value = 'Subj' + n; d.getElementById('msg' + n).value = 'Msg' + n; }
  const body = A.run('bodyOf(buildJobs()[0])'); eq([...body.matchAll(/<th\s[^>]*>(.*?)<\/th>/g)].map(m => m[1]), tplHdr);
  assert(body.includes('KCLI1') && body.includes('KCLI3') && !/LCLI|CCLI|KCLI2|KCLI4/.test(body) && body.includes('>30%<') && body.includes('>-50%<'));
  eq(A.run('check(buildJobs()[0])'), '');
  // threshold is editable and applied to unrounded values; prefixes recalculated
  const thr = d.getElementById('setThr'); thr.value = '50'; thr.dispatchEvent(new A.w.Event('change')); eq(ids().length, 3); assert(ids().includes('K-ABC:K-ABC (3 records)'));
  thr.value = '30'; thr.dispatchEvent(new A.w.Event('change')); eq(ids().length, 2);
  // add / remove recipients + CC per prefix, same prefix in both templates
  const lhs = k => d.querySelector(`#mapBody .el[data-k="L-LHS"][data-kind="${k}"]`); lhs('cc').querySelector('.add').click(); type(A, lhs('cc').querySelector('.ei'), 'lcc@x.com');
  lhs('to').querySelector('.rm').click(); eq(JSON.parse(A.w.localStorage.bm_map)['L-LHS'], { to: ['l2@x.com'], cc: ['lcc@x.com'] }); eq(JSON.parse(A.w.localStorage.bm_map)['K-ABC'].cc, ['c@x.com']);
  for (const n of [0, 1]) for (const p of ['K-ABC', 'L-LHS']) { const c = d.querySelector(`.pc[data-n="${n}"][data-p="${p}"]`); c.checked = true; c.dispatchEvent(new A.w.Event('change', { bubbles: true })); }
  eq(A.run('buildJobs().map(j => j.key)'), ['0:K-ABC', '0:L-LHS', '1:K-ABC', '1:L-LHS']);
  // sending: failure then retry sends only the failed one
  A.run('S.token = "t"; S.tokenExp = Date.now() + 1e7; 1'); let calls = 0; A.w.fetch = async () => (++calls === 1 ? { ok: false, status: 500, json: async () => ({ error: { message: 'boom' } }) } : { ok: true, status: 200, json: async () => ({ id: 'm' + calls }) });
  await A.runAsync('run(S.jobs = buildJobs().slice(0, 2))'); eq(A.run('S.jobs.map(j => j.s)'), ['failed', 'sent']); eq(calls, 2);
  await A.runAsync("run(S.jobs.filter(j => j.s === 'failed'))"); eq(A.run('S.jobs.map(j => j.s)'), ['sent', 'sent']); eq(calls, 3);
  // Save Settings, then storage hygiene
  d.querySelector('.saveBtn').click(); assert(/Settings saved/.test(d.querySelector('.saveNote').textContent));
  const keys = [...Array(A.w.localStorage.length).keys()].map(i => A.w.localStorage.key(i)); assert(keys.every(k => ['bm_map', 'bm_tpl0', 'bm_tpl1', 'bm_set', 'bm_colmap', 'bm_pick', 'bm_sel', 'bm_manual', 'bm_codecol', 'bm_signin'].includes(k)), keys.join());
  assert(!/KCLI|LCLI|"t"|access/i.test(JSON.stringify(Object.assign({}, A.w.localStorage))));
  // persistence after refresh: settings, mapping, sample template (IndexedDB)
  const s2 = {}; keys.forEach(k => s2[k] = A.w.localStorage.getItem(k)); const B = boot(s2, idb); await sleep(60); await B.raw();
  assert(B.d.getElementById('tplInfo').textContent.includes('Client Name')); eq(B.d.getElementById('setThr').value, '30');
  eq([...B.d.querySelectorAll('#mapBody .el[data-k="L-LHS"][data-kind="to"] .ei')].map(i => i.value), ['l2@x.com']);
  // ambiguity: two "Net Equity" columns -> employee is asked, nothing silently chosen
  const C = boot({}, new IDBFactory()); await sleep(30); await C.raw(['Trader', 'Net Equity', 'Net Equity H.A', 'Total Open Position'], [['k-abc-x', 100, 5, 1000], ['k-abc-y', 900, 5, 1000]]);
  assert(!C.d.getElementById('colAsk').classList.contains('hidden')); eq(C.run('S.qual.length'), 0);
  const sel = C.d.querySelector('.ca[data-r="ne"]'); sel.value = '2'; sel.dispatchEvent(new C.w.Event('change', { bubbles: true })); eq(C.run('S.qual.length'), 2); // 0.5% and 0.5%
  assert(C.d.getElementById('colAsk').classList.contains('hidden'));
  // the prefix rule is fixed (before the last hyphen); an old saved "parts: 2" is ignored
  const D = boot({ bm_set: JSON.stringify({ threshold: 25, parts: 2 }) }, new IDBFactory()); await sleep(30); eq(D.d.getElementById('setThr').value, '25'); assert(!D.d.getElementById('setParts'));
  await D.raw(hdr, [['l-ali', 'a', 1000, 10, 'P1'], ['l-lhs-lahore', 'b', 1000, 10, 'P2'], ['l-lhs-lhr-lahore', 'c', 1000, 10, 'P3']]); eq([...D.d.querySelectorAll('#pf0 .pc')].map(c => c.dataset.p), ['L', 'L-LHS', 'L-LHS-LHR']);
  // the filtering examples end to end (negatives in, exactly 0 out): -5, 0, 0.5, 3.19, 15.75, 29.99, 30, 30.01, 45, 0.4, 30.75, zero/blank open position
  const net = [-50, 0, 5, 31.9, 157.5, 299.9, 300, 300.1, 450, 4, 307.5], rows = net.map((n, i) => ['k-abc-x', 'R' + i, n, 1000]).concat([['k-abc-x', 'Z0', 10, 0], ['k-abc-x', 'Zb', 10, '']]);
  const E = boot({}, new IDBFactory()); await sleep(30); await E.raw(['Trader', 'Client Name', 'Net Equity', 'Total Open Position'], rows);
  eq(E.run('S.qual.map(r => r[0] + "|" + r[1] + "|" + r[4])'), ['k-abc-x|R0|-5%', 'k-abc-x|R2|1%', 'k-abc-x|R3|3%', 'k-abc-x|R4|16%', 'k-abc-x|R5|30%', 'k-abc-x|R6|30%', 'k-abc-x|R9|0%']); // 0.4% included though it displays 0%
  eq(E.run('S.flagged.map(f => f.row)'), [13, 14]); eq(E.run('S.excl'), 4); eq([...E.d.querySelectorAll('#pf0 .pc')].map(c => c.parentElement.textContent.trim()), ['K-ABC (7 records)']);
  const eb = E.run("S.sel[0].add('K-ABC'), bodyOf({ message: 'm', sig: '', prefix: 'K-ABC' })"); assert(!/>R(1|7|8|10)<|>Z0<|>Zb<|>45%</.test(eb) && />R9</.test(eb) && />R0</.test(eb) && eb.includes('>-5%<'));
  // raw file already has "Margin Utilized (%)": its values are overwritten, heading unchanged, no extra column; no-prefix rows can be viewed
  const hd2 = ['Trader', 'Net Equity', 'Total Open Position', 'Margin Utilized (%)', 'Client Name'];
  const G = boot({}, new IDBFactory()); await sleep(30); await G.tpl(['Sr. No.', 'Client Name', 'Margin Percentage']);
  await G.raw(hd2, [['k-abc-x', 250, 1000, 0, 'C1'], ['k-abc-x', 200, 1000, 0, 'C2'], ['zzz', 100, 1000, 0, 'C3'], ['', 100, 1000, 0, 'C4'], ['k-abc-x', 500, 1000, 0, 'C5']]);
  eq(G.run('S.headers'), hd2); eq(G.run('S.qual.map(r => r[3])'), ['25%', '20%', '10%', '10%']); eq(G.run('S.tcols.map(c => c.idx)'), [-1, 4, 3]);
  eq(G.run('S.noPfx'), [{ row: 4, code: 'zzz', margin: '10%' }, { row: 5, code: '', margin: '10%' }]); assert(/2 qualifying row/.test(G.d.getElementById('sideNotes').textContent));
  G.d.getElementById('viewNoPfx').click(); const nb = G.d.getElementById('noPfxList'); assert(!nb.classList.contains('hidden') && nb.textContent.includes('zzz') && nb.textContent.includes('(blank)') && nb.textContent.includes('Trader') && !nb.textContent.includes('C1'));
  G.d.getElementById('viewNoPfx').click(); assert(nb.classList.contains('hidden'));
  const gb = G.run("S.sel[0].add('K-ABC'), bodyOf({ message: 'm', sig: '', prefix: 'K-ABC' })"); assert(gb.includes('>25%<') && gb.includes('>20%<') && !/C3|C4|C5/.test(gb));
  // manual prefixes for the qualified rows with no valid code
  const gids = () => [...G.d.querySelectorAll('#pf0 .pc')].map(c => c.dataset.p + ':' + /\((\d+)/.exec(c.parentElement.textContent)[1]).sort(), gev = n => new G.w.Event(n, { bubbles: true });
  G.d.getElementById('viewNoPfx').click(); const gu = k => G.d.querySelector(`#noPfxList .un[data-k="${k}"]`);
  G.d.querySelector('#noPfxList .wd[data-k="0"][data-j="0"]').click(); eq(gu(0).value, 'ZZZ'); assert(gids().includes('ZZZ:1'));
  gu(0).value = 'k-abc'; gu(0).dispatchEvent(gev('input')); gu(0).dispatchEvent(gev('change')); assert(gids().includes('K-ABC:3') && !gids().some(x => x.startsWith('ZZZ')));
  gu(1).value = 'bad prefix!'; gu(1).dispatchEvent(gev('input')); assert(gu(1).classList.contains('bad-in') && /1 qualifying row/.test(G.d.getElementById('sideNotes').textContent));
  gu(1).value = 'p-q'; gu(1).dispatchEvent(gev('input')); gu(1).dispatchEvent(gev('change')); assert(gids().includes('P-Q:1') && !/ignored/.test(G.d.getElementById('sideNotes').textContent) && /2 row\(s\) given a prefix manually/.test(G.d.getElementById('sideNotes').textContent));
  const mb = G.run("S.sel[0].add('K-ABC'), bodyOf({ message: 'm', sig: '', prefix: 'K-ABC' })"), pb = G.run("bodyOf({ message: 'm', sig: '', prefix: 'P-Q' })"); assert(/>C1</.test(mb) && />C2</.test(mb) && />C3</.test(mb) && !/>C4<|>C5</.test(mb) && />C4</.test(pb) && !/>C3<|>C1</.test(pb));
  // remembered choices, same-name grouping, "leave empty" template column, manual prefixes remembered across files
  const hh = ['Code', 'Trader', 'Client Name', 'Net Equity', 'Total Open Position', 'Margin Utilized (%)'], hd = [['P1', 'i - ghulam basit', 'A', 100, 1000, 0], ['P2', 'i - sara qazi', 'B', 100, 1000, 0], ['P3', 'i - ghulam basit', 'C', 100, 1000, 0], ['P4', 'I-GHULAM  BASIT', 'D', 100, 1000, 0], ['P5', 'zz', 'E', 100, 1000, 0], ['P6', '', 'F', 100, 1000, 0]];
  const hidb = new IDBFactory(), H = boot({}, hidb), hev = n => new H.w.Event(n, { bubbles: true }); await sleep(30); await H.tpl(['Sr. No.', 'Client Name', 'Exception has been provided by CEO']); await H.raw(hh, hd);
  assert(!H.d.getElementById('mapAsk').classList.contains('hidden')); const ms = H.d.querySelector('.ma'); ms.value = '-'; ms.dispatchEvent(hev('change')); assert(H.d.getElementById('mapAsk').classList.contains('hidden')); eq(H.run('S.tcols.map(c => c.idx)'), [-1, 2, -2]);
  const hb = H.run("bodyOf({ message: 'm', sig: '', prefix: 'I' })"); assert(hb.indexOf('>A<') < hb.indexOf('>C<') && hb.indexOf('>C<') < hb.indexOf('>D<') && hb.indexOf('>D<') < hb.indexOf('>B<') && /text-align:left"><\/td><\/tr>/.test(hb)); // same names together: A, C, D, then B
  H.d.getElementById('viewNoPfx').click(); const hu = k => H.d.querySelector(`#noPfxList .un[data-k="${k}"]`); hu(0).value = 'p-q'; hu(0).dispatchEvent(hev('change')); hu(1).value = 'k-abc'; hu(1).dispatchEvent(hev('change'));
  for (const [n, p] of [[0, 'I'], [1, 'P-Q']]) { const c = H.d.querySelector(`.pc[data-n="${n}"][data-p="${p}"]`); c.checked = true; c.dispatchEvent(hev('change')); }
  const cs = H.d.getElementById('colSel'); cs.value = '1'; cs.dispatchEvent(hev('change'));
  const s4 = {}; for (let i = 0; i < H.w.localStorage.length; i++) { const k = H.w.localStorage.key(i); s4[k] = H.w.localStorage.getItem(k); }
  const H2 = boot(s4, hidb); await sleep(40); await H2.raw(hh, hd); // a new file later: nothing to verify again
  assert(H2.d.getElementById('mapAsk').classList.contains('hidden')); const il = H2.d.getElementById('sideNotes').textContent; assert(!/ignored/.test(il) && /2 row\(s\) given a prefix manually \(remembered\)/.test(il), il);
  eq([...H2.d.querySelectorAll('#pf0 .pc, #pf1 .pc')].filter(c => c.checked).map(c => c.dataset.n + c.dataset.p).sort(), ['0I', '1P-Q']); eq(H2.run("ls.get('bm_codecol', '')"), 'Trader');
  eq([...H2.d.querySelectorAll('#pf0 .pc')].map(c => c.dataset.p + ':' + /\((\d+)/.exec(c.parentElement.textContent)[1]).sort(), ['I:4', 'K-ABC:1', 'P-Q:1']);
  console.log('UI tests passed');
})().catch(e => { console.error(e); process.exit(1); });
