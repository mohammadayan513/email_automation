const F = require('../js/filtering.js'), XLSX = require('xlsx'), assert = require('assert');
const headers = ['Member Name', 'City ID'];
const rows = [['Ali','ISL'],['Ahmed','KHI'],['Sara','lhr'],['Usman',' isl '],['Hamza','MUX'],['Zain','KHI'],['Blank',''],['Sara2','LHR']];
const col = F.detectColumn(headers); assert.strictEqual(col, 1);
assert.deepStrictEqual(F.detectIds(rows, col).map(i => i.id + i.count), ['ISL2','KHI2','LHR2','MUX1']);
const { groups, unassigned } = F.split(rows, col);
assert.strictEqual(unassigned.length, 1);
let total = unassigned.length;
for (const [id, rs] of groups) { total += rs.length; assert(rs.every(r => F.norm(r[col]) === id)); 
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([headers, ...rs]), 'R');
  const back = XLSX.utils.sheet_to_json(XLSX.read(XLSX.write(wb, {type:'buffer', bookType:'xlsx'})).Sheets.R, {header:1});
  assert.deepStrictEqual(back[0], headers); assert.strictEqual(back.length - 1, rs.length); }
assert.strictEqual(total, rows.length);
assert(F.validEmail('a@b.com') && !F.validEmail('a@b') && !F.validEmail('a@b.com, c@d.com'));
const used = new Set(); assert.deepStrictEqual([F.safeName('Karachi Branch', used), F.safeName('Karachi', used)], ['Karachi.xlsx','Karachi_2.xlsx']);
// MIME check
console.log('All filtering tests passed');
