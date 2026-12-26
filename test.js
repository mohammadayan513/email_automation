const F = require('../js/filtering.js'), assert = require('assert'), eq = assert.strictEqual;
// prefix rule
assert.deepStrictEqual(['k-ayan', 'CK-ayan', ' l-ali', 'K-a-b', '-x', 'abc', '', 'x y-1', 'ab_c-1', null].map(v => F.prefixOf(v)), ['K', 'CK', 'L', 'K', '', '', '', '', '', '']);
eq(F.prefixOf('l-lhs-lahore', 2), 'L-LHS'); eq(F.prefixOf('k-abc-karachi', 2), 'K-ABC'); eq(F.prefixOf('P - ALI IMRAN'), 'P'); eq(F.prefixOf('abc', 2), ''); eq(F.prefixOf('l-lhs-lahore', 3), 'L-LHS-LAHORE');
// default rule: everything before the last hyphen
for (const [v, o] of [['l-ali', 'L'], ['l-lhs-lahore', 'L-LHS'], ['l-lhs-lhr-lahore', 'L-LHS-LHR'], ['K-ABC-karachi', 'K-ABC'], ['P - ALI IMRAN', 'P'], ['lahore', ''], ['-lahore', ''], ['', '']]) eq(F.prefixOf(v, 0), o, v);
eq(F.detectIds([['l-ali'], ['l-lhs-lahore'], ['l-lhs-lhr-lahore'], ['l-lhs-lahore'], ['x']], 0, 0).map(i => i.id + i.count).join(), 'L1,L-LHS2,L-LHS-LHR1');
// numbers
[['(500)', -500], ['(1,250.50)', -1250.5], ['500', 500], ['Rs. 1,000', 1000], ['$(2,000)', -2000], ['-7', -7], [' ', null], ['abc', null], [null, null], [12, 12], [NaN, null], ['(Rs 5)', -5], ['1.2.3', null], ['(0)', 0]].forEach(([i, o]) => eq(F.parseNum(i), o, String(i)));
// margin: unrounded value drives filtering, rounding only for display
eq(F.margin(30, 100).pct, 30); assert(F.margin(300.1, 1000).pct > 30); eq(F.margin('(50)', 100).pct, -50); eq(F.margin('(1,250.50)', '2,501').pct, -50);
for (const [a, b] of [[1, 0], ['', 5], [5, 'x'], [5, null]]) { const m = F.margin(a, b); eq(m.pct, null); assert(m.flag); }
[[3.19, '3%'], [3.5, '4%'], [15.75, '16%'], [29.6, '30%'], [30.75, '31%'], [-3.5, '-4%'], [-0.2, '0%']].forEach(([p, o]) => eq(F.fmtPct(p), o));
eq(F.fmtPct(F.margin(3019, 10000).pct), '30%'); assert(F.margin(3019, 10000).pct > 30); // displays 30% but is excluded
// filtering rule: margin != 0 AND <= 30 on the unrounded value (negatives included)
const Q = (n, t = 1000) => F.qualifies(F.margin(n, t).pct, 30);
[[-50, true], [0, false], [5, true], [31.9, true], [157.5, true], [299.9, true], [300, true], [300.1, false], [450, false], [307.5, false], [4, true]].forEach(([n, o]) => eq(Q(n), o, 'net ' + n));
eq(F.fmtPct(F.margin(307.5, 1000).pct), '31%'); eq(F.fmtPct(F.margin(4, 1000).pct), '0%'); // 30.75% shown as 31% but excluded; 0.4% shown as 0% but included
eq(F.qualifies(null, 30), false); eq(F.qualifies(F.margin(5, 0).pct, 30), false); eq(F.qualifies(F.margin(5, '').pct, 30), false); eq(F.qualifies(F.margin('(5)', 100).pct, 30), true); eq(F.qualifies(F.margin(5, '(100)').pct, 30), true); eq(F.qualifies(F.margin(0, -1000).pct, 30), false); eq(F.qualifies(F.margin('(0.4)', 1000).pct, 30), true);
// margin column: overwrite the existing one; template margin headings map to it
eq(F.findMarginCol(['A', 'Margin Utilized (%)', 'Margin Percentage']), 1); eq(F.findMarginCol(['A', 'Margin Percentage']), 1); eq(F.findMarginCol(['Margin (%)']), 0); eq(F.findMarginCol(['Margin Call', 'x']), -1);
assert.deepStrictEqual(F.mapColumns(['Margin Percentage', 'Margin (%)', 'Margin Utilized (%)', 'Margin Call'], ['Code', 'Margin Utilized (%)', 'Margin Call'], {}, 1).map(c => c.idx), [1, 1, 1, 2]);
// column finding
eq(F.findCol(['Trader', 'Net Equity H.A', 'Total Open Position'], 'Net Equity').idx, 1);
eq(F.findCol(['Net Equity', 'Net Equity H.A'], 'Net Equity').idx, null); eq(F.findCol(['Net Equity', 'Net Equity H.A'], 'Net Equity').cands.length, 2);
eq(F.findCol(['A', 'B'], 'Net Equity').cands.length, 0); eq(F.findCol(['Net Equity', 'Net Equity H.A'], 'Net Equity', true).idx, 0);
const mc = F.mapColumns(['Sr. No.', 'Code', 'Net Equity', 'Margin Percentage', 'Foo'], ['Margin Percentage', 'Code', 'Net Equity H.A']);
assert.deepStrictEqual(mc.map(c => c.idx), [-1, 1, 2, 0, null]); assert.deepStrictEqual(mc.map(c => c.ok), [true, true, true, true, false]);
// prefix detection / split (no leakage)
const rows = [['P1', 'k-ayan'], ['P2', 'CK-ayan'], ['P3', 'K-ali'], ['P4', ''], ['P5', 'bad'], ['P6', 'l-sara']];
assert.deepStrictEqual(F.detectIds(rows, 1).map(i => i.id + i.count), ['CK1', 'K2', 'L1']); eq(F.split(rows, 1).unassigned.length, 2);
eq(F.detectColumn(['Code', 'Client', 'Trader'], [['P1055', 'HAMZA', 'P - ALI IMRAN'], ['P610', 'TANVEER', 'P - MAJID']]), 2); eq(F.detectColumn(['City ID', 'x']), 0);
// emails
assert.deepStrictEqual(F.parseEmails('a@b.com, c@d.pk'), ['a@b.com', 'c@d.pk']); eq(F.parseEmails('a@b.com, bad'), null);
// HTML table follows the template columns/order, escapes content, adds serial
const tc = F.mapColumns(['Sr. No.', 'Trader', 'Code'], ['Code', 'Trader']);
const html = F.bodyHtml('Hello <b>x</b>\nBye', tc, [['P1', '<script>alert(1)</script>'], ['P2', 'B']], { sig: '<b>Regards</b>' });
assert.deepStrictEqual([...html.matchAll(/<th\s[^>]*>(.*?)<\/th>/g)].map(m => m[1]), ['Sr. No.', 'Trader', 'Code']);
assert(!html.includes('<script>') && !html.includes('<b>x') && html.includes('&lt;script&gt;') && html.indexOf('Hello') < html.indexOf('<table') && html.indexOf('<table') < html.indexOf('Regards'));
const h2 = F.bodyHtml('Top\n{table}\nRegards', F.defaultCols(['A']), [['x']]); assert(h2.indexOf('Top') < h2.indexOf('<table') && h2.indexOf('<table') < h2.indexOf('Regards'));
const dec = s => Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString(), raw = dec(F.mime('a@b.com, b@b.com', 'cc@d.com', 'Margin Ü', html));
assert(raw.includes('To: a@b.com, b@b.com') && raw.includes('Cc: cc@d.com') && raw.includes('text/html') && !/attachment|spreadsheetml/i.test(raw) && Buffer.from(raw.split('\r\n\r\n')[1].replace(/\r\n/g, ''), 'base64').toString() === html);
try { const { JSDOM } = require('jsdom'), c = require('../js/sanitize.js').clean('<p style="color:#c00;background:url(x)" onclick="x()">Hi<script>1</script><img src=x onerror=y><a href="javascript:bad()">l</a></p>', new JSDOM('').window.DOMParser);
  assert(!/script|onclick|onerror|javascript|img|url\(/i.test(c) && c.includes('color:#c00')); } catch (e) { if (e.code !== 'MODULE_NOT_FOUND') throw e; }
eq(F.detectIds([['bad'], ['k-a-b']], 0, 0, r => r[0] === 'bad' ? 'P' : '').map(i => i.id).join(), 'K-A,P'); eq(F.split([['bad'], ['k-a-b']], 0, 0).unassigned.length, 1); eq(F.split([['bad'], ['k-a-b']], 0, 0, () => 'Q').groups.get('Q').length, 1);
const gs = F.groupSame([['I - GHULAM BASIT', 'a'], ['I - SARA', 'b'], ['I-GHULAM  basit', 'c'], ['I - SARA', 'd']], 0); eq(gs.map(r => r[1]).join(''), 'acbd');
const me = F.mapColumns(['Foo', 'Code'], ['Code'], { Foo: '__empty__' }); eq(me[0].idx, -2); eq(me[0].ok, true);
assert(/<td style="[^"]*text-align:left"><\/td><\/tr>/.test(F.tableHtml([{ h: 'Code', idx: 0 }, { h: 'Foo', idx: -2 }], [['P1']])));
console.log('All unit tests passed');
