import test from 'node:test';
import assert from 'node:assert/strict';
import { toTable, findHeader, letter } from '../js/sheet.js';
import { buildIndex, parse } from '../js/parse.js';
import { answer, chips } from '../js/engine.js';
import { sampleRows } from '../js/sample.js';

const T = toTable(sampleRows(), 'Sales Data'), IX = buildIndex(T);
const ask = q => { const i = parse(q, IX); if (i.error) return i; return { i, a: answer(i, T) }; };
const col = n => T.cols.findIndex(c => c.name === n);
const sumIf = (keepRow, c = 'Revenue') => T.rows.filter(keepRow).reduce((a, r) => a + r[col(c)], 0);
const inMonth = (r, m) => r[0].getUTCMonth() === m;

test('reads the table: header, types, letters, row numbers', () => {
  assert.equal(letter(0), 'A'); assert.equal(letter(25), 'Z'); assert.equal(letter(26), 'AA'); assert.equal(letter(701), 'ZZ');
  assert.deepEqual(T.cols.map(c => c.type), ['date', 'text', 'text', 'text', 'text', 'text', 'text', 'number', 'number', 'number', 'number', 'number', 'text']);
  assert.equal(T.first, 2); assert.equal(T.last, 1201); assert.equal(T.rows.length, 1200);
  const odd = [['Monthly report'], [], [null, 'Name', 'Amount'], [null, 'A', 5], [null, 'B', 7], [null, null, null]];
  assert.equal(findHeader(odd), 2); const t = toTable(odd, 'S'); assert.deepEqual(t.cols.map(c => c.letter), ['B', 'C']); assert.equal(t.first, 4); assert.equal(t.last, 5);
});
test('totals with a value filter and a month', () => {
  const { i, a } = ask('Total revenue in Dubai in March');
  assert.equal(i.op, 'sum'); assert.equal(T.cols[i.measure].name, 'Revenue');
  assert.equal(a.value, sumIf(r => r[3] === 'Dubai' && inMonth(r, 2)));
  assert.equal(a.formula, `=SUMIFS('Sales Data'!$J$2:$J$1201,'Sales Data'!$D$2:$D$1201,"Dubai",'Sales Data'!$A$2:$A$1201,">="&DATE(2025,3,1),'Sales Data'!$A$2:$A$1201,"<"&DATE(2025,4,1))`);
  assert.deepEqual(chips(i, T.cols), ['Total', 'Revenue', 'Region is Dubai', 'Order Date is in Mar 2025']);
});
test('several values for one column use an array constant', () => {
  const { a } = ask('revenue for Dubai and Sharjah');
  assert.equal(a.value, sumIf(r => r[3] === 'Dubai' || r[3] === 'Sharjah'));
  assert.match(a.formula, /^=SUM\(SUMIFS\(.+\{"Dubai","Sharjah"\}\)\)$/);
});
test('counts rows, counts different values, and sums when the word is a number column', () => {
  let { i, a } = ask('How many orders were unpaid?'); assert.equal(i.op, 'count'); assert.equal(a.value, T.rows.filter(r => r[12] === 'Unpaid').length);
  ({ i, a } = ask('how many customers bought furniture')); assert.equal(i.op, 'distinct'); assert.equal(a.value, new Set(T.rows.filter(r => r[4] === 'Furniture').map(r => r[2])).size); assert.match(a.formula, /UNIQUE\(FILTER/);
  ({ i, a } = ask('how many units of laptops did we sell')); assert.equal(i.op, 'sum'); assert.equal(T.cols[i.measure].name, 'Units'); assert.equal(a.value, sumIf(r => r[5] === 'Laptop', 'Units'));
});
test('ranks groups and breaks down by month', () => {
  let { i, a } = ask('Which salesperson sold the most units in Q2?');
  assert.equal(i.op, 'rank'); assert.equal(T.cols[i.group.col].name, 'Salesperson'); assert.equal(a.table.length, 1);
  const by = {}; T.rows.filter(r => r[0].getUTCMonth() >= 3 && r[0].getUTCMonth() <= 5).forEach(r => { by[r[6]] = (by[r[6]] || 0) + r[7]; });
  const top = Object.entries(by).sort((x, y) => y[1] - x[1])[0]; assert.equal(a.table[0].label, top[0]); assert.equal(a.table[0].value, top[1]);
  ({ i, a } = ask('top 5 products by profit')); assert.equal(i.n, 5); assert.equal(a.table.length, 5); assert.ok(a.table[0].value >= a.table[4].value);
  ({ i, a } = ask('monthly revenue')); assert.equal(i.group.by, 'month'); assert.equal(a.table.length, 12); assert.equal(a.table[0].label, 'Jan 2025');
  assert.equal(a.table.reduce((s, r) => s + r.value, 0), sumIf(() => true));
  ({ i, a } = ask('revenue by region excluding Dubai')); assert.equal(i.op, 'breakdown'); assert.ok(!a.table.some(r => r.label === 'Dubai')); assert.match(a.table[0].formula, /"<>Dubai"/);
});
test('shares, averages, highest, number conditions and lists', () => {
  let { i, a } = ask('What % of revenue came from Dubai?'); assert.equal(i.op, 'share');
  assert.ok(Math.abs(a.value - sumIf(r => r[3] === 'Dubai') / sumIf(() => true)) < 1e-12); assert.match(a.formula, /^=SUMIFS\(.+\)\/SUM\(.+\)$/);
  ({ i, a } = ask('average order value in Sharjah')); assert.equal(i.op, 'avg'); assert.equal(T.cols[i.measure].name, 'Revenue');
  ({ i, a } = ask('largest single order')); assert.equal(i.op, 'max'); assert.equal(a.value, Math.max(...T.rows.map(r => r[9]))); assert.ok(a.best);
  ({ i, a } = ask('show unpaid orders over 5000')); assert.equal(i.op, 'list'); assert.ok(a.rows.every(r => r[12] === 'Unpaid' && r[9] > 5000)); assert.match(a.formula, /^=FILTER\(/);
  ({ i, a } = ask('total revenue for orders with units at least 20')); assert.equal(a.value, sumIf(r => r[7] >= 20));
  ({ i, a } = ask('revenue last month')); assert.equal(i.op, 'sum'); assert.equal(a.value, sumIf(r => inMonth(r, 10)), 'last month is the month before the latest date in the file');
});
test('says what it cannot do instead of guessing', () => {
  assert.ok(ask('what share').error);
  assert.ok(ask('revenue for Dubai and Sharjah in Electronics and Furniture').error);
});
import { fromExcel, isDateFormat, colIndex } from '../js/sheet.js';
test('reads what the Excel add-in gets from a used range', () => {
  assert.equal(colIndex('A'), 0); assert.equal(colIndex('AA'), 26); assert.equal(colIndex('ZZ'), 701);
  assert.ok(isDateFormat('dd/mm/yyyy') && isDateFormat('d-mmm-yy') && isDateFormat('[$-409]mmmm d, yyyy') && isDateFormat('yyyy-mm-dd hh:mm'));
  assert.ok(!isDateFormat('General') && !isDateFormat('#,##0.00') && !isDateFormat('0%') && !isDateFormat('"Day "0') && !isDateFormat(''));
  const aoa = fromExcel("'Q3 report'!B3:D5", [['Name', 'Amount', 'Joined'], ['Ali', 9000, 45047], ['Bea', '', 45323]], [['General', 'General', 'General'], ['General', '#,##0', 'dd/mm/yyyy'], ['General', '#,##0', 'dd/mm/yyyy']]);
  const t = toTable(aoa, 'Q3 report');
  assert.deepEqual(t.cols.map(c => [c.name, c.letter, c.type]), [['Name', 'B', 'text'], ['Amount', 'C', 'number'], ['Joined', 'D', 'date']]);
  assert.equal(t.first, 4); assert.equal(t.last, 5); assert.equal(t.rows[1][1], null);
  assert.equal(t.rows[0][2].toISOString().slice(0, 10), '2023-05-01');
});
