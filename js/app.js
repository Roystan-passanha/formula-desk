import { toTable, findHeader, isDate, words } from './sheet.js';
import { buildIndex, parse, SHORT } from './parse.js';
import { answer, chips } from './engine.js';
import { sampleRows } from './sample.js';
import { sheetFromRows, answersSheet } from './book.js';

const XLSX = window.XLSX;
const $ = id => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const n = Object.assign(document.createElement(tag), props); for (const k of kids.flat(Infinity)) if (k !== null && k !== undefined && k !== false) n.append(k); return n; };
const S = { wb: null, name: '', sheet: '', aoa: null, table: null, ix: null, answers: [], history: [], back: 0 };

// ---------- numbers ----------
const fmt = v => (v === null || v === undefined || Number.isNaN(v) ? 'n/a' : typeof v !== 'number' ? String(v) : Math.abs(v) >= 1000 || Number.isInteger(v) ? v.toLocaleString('en-US', { maximumFractionDigits: v % 1 ? 2 : 0 }) : v.toLocaleString('en-US', { maximumFractionDigits: 2 }));
const pct = v => (v === null || v === undefined ? '' : `${(v * 100).toFixed(1)}%`);
const show = v => (isDate(v) ? `${v.getUTCDate()} ${SHORT[v.getUTCMonth()]} ${v.getUTCFullYear()}` : v === null ? '' : typeof v === 'number' ? fmt(v) : v);
let toastTimer;
const toast = t => { $('toast').textContent = t; $('toast').hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => { $('toast').hidden = true; }, 2600); };

// ---------- reading a file ----------
/** Rows of plain values from a sheet. Cells formatted as dates become Date objects at UTC midnight. */
function rowsOf(ws) {
  if (!ws || !ws['!ref']) return [];
  const r = XLSX.utils.decode_range(ws['!ref']), out = [];
  const lastRow = Math.min(r.e.r, 50000);
  for (let R = 0; R <= lastRow; R++) {
    const row = [];
    for (let C = 0; C <= Math.min(r.e.c, 80); C++) {
      const c = ws[XLSX.utils.encode_cell({ r: R, c: C })];
      if (!c || c.t === 'e' || c.t === 'z') { row.push(null); continue; }
      if (c.t === 'd') { row.push(new Date(Date.UTC(c.v.getFullYear(), c.v.getMonth(), c.v.getDate()))); continue; }
      if (c.t === 'n' && c.z && XLSX.SSF.is_date(c.z)) { const d = XLSX.SSF.parse_date_code(c.v); row.push(new Date(Date.UTC(d.y, d.m - 1, d.d))); continue; }
      row.push(c.t === 'b' ? (c.v ? 'TRUE' : 'FALSE') : c.v);
    }
    out.push(row);
  }
  return out;
}
function openBook(wb, name) {
  S.wb = wb; S.name = name; S.answers = [];
  const sheets = wb.SheetNames.filter(n => n !== 'Answers' && rowsOf(wb.Sheets[n]).length > 1);
  $('sheet').replaceChildren(...sheets.map(n => el('option', { value: n, textContent: n })));
  $('sheet-field').hidden = sheets.length < 2;
  if (!sheets.length) return toast('That file has no sheet with data in it.');
  useSheet(sheets[0]);
  $('start').hidden = true; $('desk').hidden = false; $('btn-new').hidden = false; $('btn-book').hidden = false; document.body.classList.add('is-desk');
  $('thread').replaceChildren(welcome()); updateBook(); $('q').focus();
}
function useSheet(name, headerRow) {
  S.sheet = name; S.aoa = rowsOf(S.wb.Sheets[name]);
  const h = headerRow === undefined ? findHeader(S.aoa) : headerRow;
  S.table = toTable(S.aoa, name, h); S.ix = buildIndex(S.table);
  $('header').value = h + 1; $('sheet').value = name;
  $('file-name').textContent = S.name;
  $('file-meta').textContent = `${S.table.rows.length.toLocaleString('en-US')} rows · ${S.table.cols.length} columns · data in rows ${S.table.first} to ${S.table.last}`;
  $('cols').replaceChildren(...S.table.cols.map(c => { const b = el('button', { type: 'button', title: `Add "${c.name}" to the question` }, el('span', { className: `t t--${c.type}`, textContent: c.type === 'number' ? '123' : c.type === 'date' ? 'date' : 'abc' }), el('span', { textContent: c.name }), el('span', { className: 'l', textContent: c.letter })); b.addEventListener('click', () => { const q = $('q'); q.value = `${q.value.trim()} ${c.name}`.trim() + ' '; q.focus(); }); return el('li', {}, b); }));
  $('ideas').replaceChildren(...ideas().map(t => { const b = el('button', { type: 'button', textContent: t }); b.addEventListener('click', () => ask(t)); return el('li', {}, b); }));
}
async function readFile(file) {
  if (!file) return;
  if (file.size > 25 * 1024 * 1024) return toast('That file is over 25 MB. Try a smaller export.');
  try { const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: false, cellNF: true }); openBook(wb, file.name); }
  catch (e) { toast('That file could not be read. Save it as .xlsx or .csv and try again.'); }
}
function sampleBook() {
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, sheetFromRows(XLSX, sampleRows()), 'Sales Data');
  wb.Sheets['Sales Data']['!cols'] = [12, 10, 22, 15, 12, 16, 12, 7, 10, 10, 10, 10, 14].map(w => ({ wch: w })); return wb;
}

// ---------- suggestions from the data ----------
function ideas() {
  const t = S.table, ix = S.ix, cols = ix.cols, out = [];
  const M = ix.defaultMeasure >= 0 ? cols[ix.defaultMeasure].name.toLowerCase() : null;
  const groups = cols.filter(c => c.type === 'text' && !c.unique).map(c => ({ c, n: new Set(t.rows.map(r => r[c.i]).filter(Boolean)).size })).filter(g => g.n >= 2 && g.n <= 60).sort((a, b) => a.n - b.n);
  const small = groups[0], big = groups.find(g => g.n >= 6) || groups[groups.length - 1];
  const val = g => { const v = t.rows.map(r => r[g.c.i]).find(Boolean); return v; };
  const nm = c => c.name.toLowerCase();
  if (M) out.push(`What is the total ${M}?`);
  if (M && small) out.push(`${M[0].toUpperCase() + M.slice(1)} by ${nm(small.c)}`);
  if (M && big) out.push(`Top 5 ${nm(big.c)} by ${M}`);
  if (ix.dateCol >= 0 && M) out.push(`Monthly ${M}`);
  if (ix.dateCol >= 0) { const d = new Date(ix.maxDate); out.push(`How many rows in ${SHORT[d.getUTCMonth()]} ${d.getUTCFullYear()}?`); }
  if (M && small) out.push(`What % of ${M} came from ${val(small)}?`);
  if (M && groups[1]) out.push(`Average ${M} for ${val(groups[1])}`);
  if (big) { const other = groups.find(g => g !== big); if (other) out.push(`How many different ${nm(big.c)} per ${nm(other.c)}?`); }
  if (M) out.push(`Show rows where ${M} is over ${fmt(Math.round(S.ix && percentile(t, ix.defaultMeasure, 0.97)))}`);
  return out.slice(0, 8);
}
const percentile = (t, i, p) => { const v = t.rows.map(r => r[i]).filter(x => typeof x === 'number').sort((a, b) => a - b); return v.length ? v[Math.floor((v.length - 1) * p)] : 0; };

// ---------- the chat ----------
function welcome() {
  const b = el('div', { className: 'bot welcome' }, el('h2', { textContent: 'Ask anything about this sheet.' }),
    el('p', { textContent: 'Each answer comes with the Excel formula that works it out, written for this sheet. Every answer is also added to a workbook you can download, where the formulas are live.' }),
    el('div', { className: 'examples' }, ideas().slice(0, 4).map(t => { const x = el('button', { type: 'button', textContent: t }); x.addEventListener('click', () => ask(t)); return x; })));
  return b;
}
/** Colours function names, ranges, text and numbers in a formula. */
function paint(f) {
  const code = el('code'), re = /('(?:[^']|'')+'![$A-Z0-9:]+|[A-Za-z_][A-Za-z0-9_.]*![$A-Z0-9:]+|\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)|("(?:[^"]|"")*")|([A-Z][A-Z0-9.]*(?=\())|(\b\d+(?:\.\d+)?\b)/g;
  let last = 0, m;
  while ((m = re.exec(f))) { if (m.index > last) code.append(f.slice(last, m.index)); code.append(el('span', { className: m[1] ? 'tk-ref' : m[2] ? 'tk-str' : m[3] ? 'tk-fn' : 'tk-num', textContent: m[0] })); last = m.index + m[0].length; }
  code.append(f.slice(last)); return code;
}
function formulaBox(a) {
  const copy = el('button', { type: 'button', className: 'btn btn--tiny', textContent: 'Copy formula' });
  copy.addEventListener('click', async () => { try { await navigator.clipboard.writeText(a.formula); toast('Formula copied. Paste it into any empty cell.'); } catch (e) { toast('Select the formula and copy it.'); } });
  return el('div', { className: 'formula' }, el('div', { className: 'formula__bar' }, el('span', { className: 'fx', textContent: 'fx' }), el('span', { textContent: a.kind === 'table' ? `Formula for the first row (${a.table[0] ? a.table[0].label : ''})` : 'Excel formula' }), el('span', { className: 'spacer' }), el('span', { className: 'badge', textContent: `Works in ${a.version}` }), copy), paint(a.formula));
}
function rowsTable(rows, limit = 25) {
  const cols = S.table.cols;
  return el('div', { className: 'tablewrap' }, el('table', {}, el('thead', {}, el('tr', {}, cols.map(c => el('th', { className: c.type === 'number' ? 'num' : '', textContent: c.name })))),
    el('tbody', {}, rows.slice(0, limit).map(r => el('tr', {}, r.map((v, k) => el('td', { className: cols[k].type === 'number' ? 'num' : '', textContent: show(v) })))))));
}
function groupTable(a) {
  const max = Math.max(...a.table.map(r => Math.abs(r.value || 0)), 1), money = a.how !== 'count' && a.how !== 'distinct';
  return el('div', { className: 'tablewrap' }, el('table', {}, el('thead', {}, el('tr', {}, el('th', { textContent: a.groupName }), el('th', { className: 'num', textContent: a.how === 'count' ? 'Rows' : a.how === 'distinct' ? 'Different' : a.how === 'avg' ? 'Average' : 'Total' }), a.table.some(r => r.share !== null) ? el('th', { className: 'num', textContent: 'Share' }) : null, el('th', { textContent: '' }))),
    el('tbody', {}, a.table.map(r => { const i = el('i'); i.style.width = `${Math.max(2, (Math.abs(r.value || 0) / max) * 100)}px`; return el('tr', {}, el('td', { textContent: r.label }), el('td', { className: 'num', textContent: money ? fmt(r.value) : fmt(r.value) }), r.share !== null ? el('td', { className: 'num', textContent: pct(r.share) }) : null, el('td', { className: 'bar' }, i)); }))));
}
function answerCard(question, intent, a) {
  const kids = [el('div', { className: 'read' }, 'Read as', chips(intent, S.table.cols).map(t => el('span', { textContent: t })))];
  if (a.kind === 'number') { kids.push(el('div', { className: 'value', textContent: fmt(a.value) }), el('p', { className: 'sentence', textContent: `${a.text} Worked out from ${a.matched.toLocaleString('en-US')} row${a.matched === 1 ? '' : 's'}.` })); if (a.best) kids.push(el('p', { className: 'best', textContent: `That is ${S.table.cols.map((c, k) => (c.type !== 'number' && a.best[k] !== null ? `${c.name}: ${show(a.best[k])}` : null)).filter(Boolean).slice(0, 5).join(' · ')}` })); }
  if (a.kind === 'percent') kids.push(el('div', { className: 'value', textContent: pct(a.value) }), el('p', { className: 'sentence', textContent: `${a.text} ${fmt(a.part)} out of ${fmt(a.whole)}.` }));
  if (a.kind === 'table') { if (a.table.length === 1) kids.push(el('div', { className: 'value', textContent: a.table[0].label }), el('p', { className: 'sentence', textContent: `${a.text} ${fmt(a.table[0].value)}${a.table[0].share !== null ? `, ${pct(a.table[0].share)} of the total` : ''}.` })); else kids.push(el('p', { className: 'sentence', textContent: a.text }), groupTable(a)); if (!a.table.length) kids.push(el('p', { className: 'note', textContent: 'No rows match, so there is nothing to split.' })); }
  if (a.kind === 'rows') { kids.push(el('div', { className: 'value', textContent: `${fmt(a.value)} row${a.value === 1 ? '' : 's'}` }), el('p', { className: 'sentence', textContent: a.text })); if (a.rows.length) kids.push(rowsTable(a.rows, 50), a.rows.length > 50 ? el('p', { className: 'muted small', textContent: `Showing the first 50. The formula below lists all ${a.rows.length}.` }) : null); }
  if (a.kind === 'number' && a.value === null) kids.push(el('p', { className: 'note', textContent: 'No rows match, so there is no average. Excel would show #DIV/0! for this.' }));
  for (const n of a.notes) kids.push(el('p', { className: 'note', textContent: n }));
  kids.push(formulaBox(a));
  const how = el('details', {}, el('summary', { textContent: 'How this formula works' }), el('ol', { className: 'steps' }, a.explain.map(t => el('li', { textContent: t[0].toUpperCase() + t.slice(1) + '.' }))));
  if (S.answers.length === 1) how.open = true;
  kids.push(how);
  if (a.kind !== 'rows' && a.matched) kids.push(el('details', {}, el('summary', { textContent: `See the ${a.matched.toLocaleString('en-US')} row${a.matched === 1 ? '' : 's'} it used` }), a.matched > 25 ? el('p', { className: 'muted small', textContent: 'First 25 shown.' }) : null, rowsTable(a.rows)));
  return el('div', { className: 'bot' }, kids);
}
function errorCard(r) {
  return el('div', { className: 'bot' }, el('p', { className: 'note note--bad', textContent: r.error }), r.hint ? el('p', { className: 'sentence', textContent: r.hint }) : null,
    el('p', { className: 'muted small', textContent: 'Questions it understands look like these:' }), el('div', { className: 'examples' }, ideas().slice(0, 5).map(t => { const x = el('button', { type: 'button', textContent: t }); x.addEventListener('click', () => ask(t)); return x; })));
}
function ask(question) {
  question = question.trim(); if (!question || !S.table) return;
  S.history.push(question); S.back = 0;
  const thread = $('thread'), you = el('div', { className: 'you', textContent: question });
  thread.append(you);
  const intent = parse(question, S.ix);
  let card;
  if (intent.error) card = errorCard(intent);
  else {
    if (!words(question).length) return;
    const a = answer(intent, S.table);
    S.answers.push({ question, a }); updateBook();
    card = answerCard(question, intent, a);
  }
  thread.append(card); $('q').value = '';
  requestAnimationFrame(() => you.scrollIntoView({ behavior: 'smooth', block: 'start' }));
}
function updateBook() { const n = S.answers.length; $('btn-book').disabled = !n; const small = matchMedia('(max-width: 860px)').matches; $('btn-book').textContent = n ? (small ? `Download (${n})` : `Download workbook (${n} answer${n === 1 ? '' : 's'})`) : (small ? 'Download' : 'Download workbook'); }
function download() {
  if (!S.answers.length) return;
  const wb = XLSX.utils.book_new();
  for (const n of S.wb.SheetNames) XLSX.utils.book_append_sheet(wb, S.wb.Sheets[n], n);
  let name = 'Answers', k = 2; while (wb.SheetNames.includes(name)) name = `Answers ${k++}`;
  XLSX.utils.book_append_sheet(wb, answersSheet(XLSX, S.answers.filter(x => x.a.table === undefined || x.a.table.length || x.a.kind !== 'table'), S.table), name);
  wb.SheetNames = [name, ...wb.SheetNames.filter(n => n !== name)];
  XLSX.writeFile(wb, `${S.name.replace(/\.(xlsx|xlsm|xls|csv)$/i, '')} - answers.xlsx`);
  toast('Downloaded. Open the Answers sheet: every number there is a live formula.');
}

// ---------- wiring ----------
$('file').addEventListener('change', e => readFile(e.target.files[0]));
const drop = $('drop');
['dragenter', 'dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('is-over'); }));
['dragleave', 'drop'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove('is-over'); }));
drop.addEventListener('drop', e => readFile(e.dataTransfer.files[0]));
$('btn-sample').addEventListener('click', () => openBook(sampleBook(), 'Sample: Dubai office supplies 2025.xlsx'));
$('btn-sample-file').addEventListener('click', () => { XLSX.writeFile(sampleBook(), 'formula-desk-sample.xlsx'); toast('Sample saved. Drop it back here to try the upload.'); });
$('btn-new').addEventListener('click', () => { S.wb = null; S.table = null; $('desk').hidden = true; $('start').hidden = false; $('btn-new').hidden = true; $('btn-book').hidden = true; document.body.classList.remove('is-desk'); $('file').value = ''; });
$('btn-book').addEventListener('click', download);
$('sheet').addEventListener('change', e => { useSheet(e.target.value); S.answers = []; updateBook(); $('thread').replaceChildren(welcome()); });
$('header').addEventListener('change', e => { const h = Math.max(1, Number(e.target.value) || 1) - 1; useSheet(S.sheet, h); S.answers = []; updateBook(); $('thread').replaceChildren(welcome()); toast(`Headings read from row ${h + 1}.`); });
$('ask').addEventListener('submit', e => { e.preventDefault(); ask($('q').value); });
$('q').addEventListener('keydown', e => { if (e.key === 'ArrowUp' && S.history.length) { S.back = Math.min(S.history.length, S.back + 1); $('q').value = S.history[S.history.length - S.back]; e.preventDefault(); } });
