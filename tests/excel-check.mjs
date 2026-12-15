// Checks that every formula the tool writes gives the same number in a real spreadsheet program.
// Needs LibreOffice: node tests/excel-check.mjs path/to/xlsx.full.min.js
// LibreOffice 24.2 has no UNIQUE or FILTER, so answers using them are checked by the unit tests only.
import { createRequire } from 'node:module';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { toTable } from '../js/sheet.js';
import { buildIndex, parse } from '../js/parse.js';
import { answer } from '../js/engine.js';
import { sampleRows } from '../js/sample.js';
import { sheetFromRows, answersSheet } from '../js/book.js';

const XLSX = createRequire(import.meta.url)(process.argv[2]);
const aoa = sampleRows(), T = toTable(aoa, 'Sales Data'), IX = buildIndex(T);
const QUESTIONS = ['What is the total revenue?', 'profit in Abu Dhabi', 'revenue from laptops in Q4', 'revenue for Dubai and Sharjah', 'how many orders in July', 'How many orders were unpaid?', 'average order value in Sharjah', 'average revenue for Dubai and Ajman', 'largest single order', 'smallest order in Ajman', 'highest unit price for desks or chairs', 'what percentage of orders are unpaid', 'What % of revenue came from Dubai?', 'revenue between march and june', 'revenue since september', 'revenue not paid', 'total revenue for orders with units at least 20', 'revenue between 1000 and 5000 in Dubai', 'revenue by category', 'which customer brought the most revenue', 'top 3 customers by revenue in Sharjah', 'monthly revenue', 'revenue per quarter', 'average profit by salesperson', 'how many orders by region', 'revenue by region excluding Dubai and Sharjah', 'lowest revenue region', 'which month had the highest revenue', 'how many customers bought furniture', 'show unpaid orders over 5000'];
const items = [], skipped = [];
for (const question of QUESTIONS) { const i = parse(question, IX); if (i.error) throw new Error(`${question}: ${i.error}`); const a = answer(i, T); if (/UNIQUE|FILTER/.test(a.formula) || a.kind === 'rows') skipped.push(question); else items.push({ question, a }); }

const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, answersSheet(XLSX, items, T, false), 'Answers');
XLSX.utils.book_append_sheet(wb, sheetFromRows(XLSX, aoa), 'Sales Data');
const dir = mkdtempSync(join(tmpdir(), 'fd-')), file = join(dir, 'check.xlsx');
XLSX.writeFile(wb, file);
execFileSync('soffice', ['--headless', '--calc', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,1', '--outdir', dir, file], { stdio: 'ignore' });
const lines = readFileSync(join(dir, 'check-Answers.csv'), 'utf8').split(/\r?\n/).map(l => l.match(/("([^"]|"")*"|[^,]*)(,|$)/g).map(x => x.replace(/,$/, '').replace(/^"|"$/g, '').replace(/""/g, '"')));
// walk the sheet in the same order it was written and compare each formula result with the tool's number
let row = 2, bad = 0, checked = 0;
// percentages come back rounded to the cell format (0.0%), so they are compared to 0.05 of a point
const near = (x, y, pct) => Math.abs(x - y) <= (pct ? 0.0005 : 1e-6 * Math.max(1, Math.abs(y)));
const num = s => { const t = String(s).replace(/,/g, ''); return t.endsWith('%') ? Number(t.slice(0, -1)) / 100 : Number(t); };
for (const { question, a } of items) {
  row += 1;
  if (a.kind === 'number' || a.kind === 'percent') { const got = num(lines[row][1]); checked++; if (!near(got, a.value, a.kind === 'percent')) { bad++; console.log('MISMATCH', question, got, a.value); } row += 1; }
  if (a.kind === 'table') { row += 1; for (const r of a.table) { const got = num(lines[row][1]); checked++; if (!near(got, r.value)) { bad++; console.log('MISMATCH', question, r.label, got, r.value); } row += 1; } }
  row += 1;
}
console.log(`${checked} formula results checked in LibreOffice, ${bad} wrong. Not checked here (UNIQUE or FILTER): ${skipped.length}.`);
process.exit(bad ? 1 : 0);
