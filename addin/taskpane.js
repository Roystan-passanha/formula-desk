// Formula Desk inside Excel. Reads the active sheet through Excel's own API, answers questions about it,
// and writes the formulas into the workbook, where Excel itself works them out.
import { toTable, fromExcel, letter } from '../js/sheet.js';
import { buildIndex, parse } from '../js/parse.js';
import { answer, chips, makeRefs, rowFormula } from '../js/engine.js';
import { suggest } from '../js/ideas.js';

const $ = id => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const n = Object.assign(document.createElement(tag), props); for (const k of kids.flat(Infinity)) if (k !== null && k !== undefined && k !== false) n.append(k); return n; };
const S = { table: null, ix: null, lastCol: 0, ready: false };
const MAX_CELLS = 400000;

const fmt = v => (v === null || v === undefined || Number.isNaN(v) ? 'n/a' : typeof v !== 'number' ? String(v) : v.toLocaleString('en-US', { maximumFractionDigits: Number.isInteger(v) ? 0 : 2 }));
const pct = v => (v === null || v === undefined ? '' : `${(v * 100).toFixed(1)}%`);
const numFmt = v => (typeof v === 'number' && !Number.isInteger(v) ? '#,##0.00' : '#,##0');
let toastTimer;
const toast = t => { $('toast').textContent = t; $('toast').hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => { $('toast').hidden = true; }, 3200); };
const status = (t, bad = false) => { $('status').textContent = t; $('status').classList.toggle('is-bad', bad); };

// ---------- reading the sheet ----------
async function readSheet() {
  status('Reading the active sheet…');
  try {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet(); ws.load('name');
      let used = ws.getUsedRangeOrNullObject(true);
      used.load(['address', 'rowCount', 'columnCount', 'rowIndex', 'columnIndex']);
      await ctx.sync();
      if (used.isNullObject) { S.table = null; status('This sheet is empty. Open the sheet with your data, then press Read sheet.', true); return; }
      let note = '';
      if (used.rowCount * used.columnCount > MAX_CELLS) { const rows = Math.floor(MAX_CELLS / used.columnCount); used = ws.getRangeByIndexes(used.rowIndex, used.columnIndex, rows, used.columnCount); used.load(['address']); note = ` Only the first ${rows.toLocaleString('en-US')} rows were read.`; }
      used.load(['values', 'numberFormat']);
      await ctx.sync();
      const table = toTable(fromExcel(used.address, used.values, used.numberFormat), ws.name);
      if (!table.cols.length || !table.rows.length) { S.table = null; status('No heading row with data under it was found on this sheet.', true); return; }
      S.table = table; S.ix = buildIndex(table); S.lastCol = used.columnIndex + used.columnCount - 1;
      status(`${ws.name} · ${table.rows.length.toLocaleString('en-US')} rows · ${table.cols.length} columns · data in rows ${table.first} to ${table.last}.${note}`);
    });
  } catch (e) { status(`Could not read the sheet: ${e.message || e}`, true); return; }
  drawSheetInfo();
}
function drawSheetInfo() {
  const t = S.table; if (!t) return;
  $('cols').replaceChildren(...t.cols.map(c => el('li', {}, el('b', { textContent: c.letter }), el('span', { textContent: c.name }), el('i', { textContent: c.type }))));
  $('ideas').replaceChildren(...suggest(t, S.ix, 5).map(q => { const b = el('button', { type: 'button', textContent: q }); b.addEventListener('click', () => { $('q').value = q; ask(q); }); return b; }));
  const nums = t.cols.map((c, i) => [c, i]).filter(([c]) => c.type === 'number');
  $('c-src').replaceChildren(...nums.map(([c, i]) => el('option', { value: i, textContent: `${c.name} (column ${c.letter})` })));
  if (S.ix.defaultMeasure >= 0 && t.cols[S.ix.defaultMeasure].type === 'number') $('c-src').value = S.ix.defaultMeasure;
  $('c-go').disabled = !nums.length; colPreview(true);
}

// ---------- writing to the workbook ----------
/** The selected cell, and whether a block of rows x cols from there would land on the data or on cells that are not empty. */
async function target(ctx, rows, cols) {
  const sel = ctx.workbook.getSelectedRange(); sel.load(['rowIndex', 'columnIndex', 'address']); sel.worksheet.load('name');
  await ctx.sync();
  const t = S.table, onData = sel.worksheet.name === t.sheet && sel.rowIndex + rows - 1 >= t.headerRow && sel.rowIndex <= t.last - 1 && sel.columnIndex + cols - 1 >= t.cols[0].idx && sel.columnIndex <= t.cols[t.cols.length - 1].idx;
  const range = sel.worksheet.getRangeByIndexes(sel.rowIndex, sel.columnIndex, rows, cols); range.load(['values', 'address']);
  await ctx.sync();
  const busy = range.values.some(r => r.some(v => v !== '' && v !== null));
  return { sel, range, onData, busy, row: sel.rowIndex, col: sel.columnIndex, sheet: sel.worksheet.name };
}
/** Writes formulas at the selected cell, then reads back what Excel worked out. */
async function place(a, force = false) {
  const t = S.table, { range: R } = makeRefs(t);
  let grid, formats, check;
  try {
    await Excel.run(async ctx => {
      if (a.kind === 'table') {
        const withShare = a.table.some(r => r.share !== null), w = withShare ? 3 : 2, h = a.table.length + 1;
        const tg = await target(ctx, h, w);
        if (tg.onData) throw new Error('ON_DATA'); if (tg.busy && !force) throw new Error('BUSY');
        const top = tg.row + 2, L = letter(tg.col), V = letter(tg.col + 1);
        grid = [[a.groupName, a.how === 'count' ? 'Rows' : a.how === 'distinct' ? 'Different' : a.how === 'avg' ? 'Average' : 'Total', ...(withShare ? ['Share'] : [])],
          ...a.table.map((r, k) => [r.label, rowFormula(r, R, `${L}${top + k}`), ...(withShare ? [`=${V}${top + k}/SUM($${V}$${top}:$${V}$${top + a.table.length - 1})`] : [])])];
        formats = [grid[0].map(() => 'General'), ...a.table.map(r => ['General', numFmt(r.value), ...(withShare ? ['0.0%'] : [])])];
        tg.range.formulas = grid; tg.range.numberFormat = formats; tg.range.format.autofitColumns();
        const first = tg.range.getCell(1, 1); first.load('values'); await ctx.sync();
        check = { got: first.values[0][0], want: a.table[0] ? a.table[0].value : null, at: tg.range.address };
      } else {
        const tg = await target(ctx, 1, 1);
        if (tg.onData) throw new Error('ON_DATA'); if (tg.busy && !force) throw new Error('BUSY');
        tg.range.formulas = [[a.formula]];
        tg.range.numberFormat = [[a.kind === 'percent' ? '0.0%' : a.kind === 'rows' ? 'General' : numFmt(a.value)]];
        tg.range.load('values'); await ctx.sync();
        check = { got: tg.range.values[0][0], want: a.kind === 'rows' ? null : a.value, at: tg.range.address };
      }
    });
  } catch (e) {
    if (e.message === 'ON_DATA') return { bad: 'The selected cell is inside your data. Click an empty cell to the right of the table or on another sheet, then try again.' };
    if (e.message === 'BUSY') return { busy: true };
    return { bad: `Excel would not take the formula: ${e.message || e}` };
  }
  const where = String(check.at).split('!').pop();
  if (check.want === null || check.want === undefined) return { ok: `Put in ${where}.` };
  const near = typeof check.got === 'number' && Math.abs(check.got - check.want) <= 1e-6 * Math.max(1, Math.abs(check.want));
  return near ? { ok: `Put in ${where}. Excel worked it out as ${a.kind === 'percent' ? pct(check.got) : fmt(check.got)}, the same as above.` } : { warn: `Put in ${where}. Excel shows ${check.got}, which differs from ${fmt(check.want)}. Check that the data has not changed since the sheet was read (press Read sheet).` };
}

// ---------- asking ----------
function paint(f) {
  const code = el('div', { className: 'formula' }), re = /('(?:[^']|'')+'![$A-Z0-9:]+|[A-Za-z_][A-Za-z0-9_.]*![$A-Z0-9:]+)|("(?:[^"]|"")*")|([A-Z][A-Z0-9.]*(?=\())/g;
  let last = 0, m;
  while ((m = re.exec(f))) { if (m.index > last) code.append(f.slice(last, m.index)); code.append(el('span', { className: m[1] ? 'tk-ref' : m[2] ? 'tk-str' : 'tk-fn', textContent: m[0] })); last = m.index + m[0].length; }
  code.append(f.slice(last)); return code;
}
function ask(question) {
  question = question.trim(); if (!question) return;
  if (!S.table) { toast('Read a sheet with data first.'); return; }
  const intent = parse(question, S.ix), box = $('answer');
  if (intent.error) { box.replaceChildren(el('div', { className: 'card' }, el('p', { className: 'note note--bad', textContent: intent.error }), intent.hint ? el('p', { className: 'sentence', textContent: intent.hint }) : null)); return; }
  const a = answer(intent, S.table), kids = [el('div', { className: 'read' }, 'Read as', chips(intent, S.table.cols).map(t => el('span', { textContent: t })))];
  if (a.kind === 'number') kids.push(el('div', { className: 'value', textContent: fmt(a.value) }));
  if (a.kind === 'percent') kids.push(el('div', { className: 'value', textContent: pct(a.value) }));
  if (a.kind === 'rows') kids.push(el('div', { className: 'value', textContent: `${fmt(a.value)} rows` }));
  if (a.kind === 'table' && a.table.length === 1) kids.push(el('div', { className: 'value', textContent: a.table[0].label }));
  kids.push(el('p', { className: 'sentence', textContent: a.kind === 'table' && a.table.length === 1 ? `${a.text} ${fmt(a.table[0].value)}.` : a.text }));
  if (a.kind === 'table' && a.table.length > 1) kids.push(el('table', {}, el('thead', {}, el('tr', {}, el('th', { textContent: a.groupName }), el('th', { className: 'num', textContent: 'Value' }), a.table.some(r => r.share !== null) ? el('th', { className: 'num', textContent: 'Share' }) : null)), el('tbody', {}, a.table.slice(0, 12).map(r => el('tr', {}, el('td', { textContent: r.label }), el('td', { className: 'num', textContent: fmt(r.value) }), r.share !== null ? el('td', { className: 'num', textContent: pct(r.share) }) : null)))));
  if (a.kind === 'table' && a.table.length > 12) kids.push(el('p', { className: 'muted', textContent: `First 12 of ${a.table.length} shown. "Put table" writes them all.` }));
  for (const n of a.notes) kids.push(el('p', { className: 'note', textContent: n }));
  kids.push(paint(a.formula), el('div', { className: 'meta' }, el('span', { className: 'badge', textContent: `Works in ${a.version}` }), a.kind === 'table' ? el('span', { className: 'badge', textContent: 'Formula shown for the first row' }) : null));
  const result = el('div');
  const put = el('button', { type: 'button', className: 'btn btn--primary', textContent: a.kind === 'table' ? 'Put table at selected cell' : 'Put formula in selected cell' });
  const go = async force => { put.disabled = true; const r = await place(a, force); put.disabled = false;
    if (r.busy) { const over = el('button', { type: 'button', className: 'btn btn--tiny', textContent: 'Write over them' }); over.addEventListener('click', () => go(true)); result.replaceChildren(el('p', { className: 'note' }, 'The cells there are not empty. Pick another cell, or ', over)); return; }
    result.replaceChildren(el('p', { className: `note ${r.ok ? 'note--ok' : r.bad ? 'note--bad' : ''}`, textContent: r.ok || r.bad || r.warn })); };
  put.addEventListener('click', () => go(false));
  const copy = el('button', { type: 'button', className: 'btn', textContent: 'Copy' });
  copy.addEventListener('click', async () => { try { await navigator.clipboard.writeText(a.formula); toast('Formula copied.'); } catch (e) { const r = document.createRange(); r.selectNodeContents(box.querySelector('.formula')); getSelection().removeAllRanges(); getSelection().addRange(r); toast('Formula selected. Press Ctrl+C to copy.'); } });
  kids.push(el('div', { className: 'actions' }, put, copy), result, el('details', {}, el('summary', { textContent: 'How this formula works' }), el('ol', { className: 'steps' }, a.explain.map(t => el('li', { textContent: t[0].toUpperCase() + t.slice(1) + '.' })))));
  box.replaceChildren(el('div', { className: 'card' }, kids));
}

// ---------- adding a column ----------
const KINDS = { vat: ['VAT', (c, r) => `${c}*${r}%`], inc: ['incl. VAT', (c, r) => `${c}*(1+${r}%)`], exc: ['before VAT', (c, r) => `${c}/(1+${r}%)`], vatin: ['VAT inside', (c, r) => `${c}-${c}/(1+${r}%)`], up: ['+{r}%', (c, r) => `${c}*(1+${r}%)`], down: ['-{r}%', (c, r) => `${c}*(1-${r}%)`], pct: ['% of total', null] };
function columnPlan() {
  const t = S.table; if (!t || $('c-src').value === '') return null;
  const src = t.cols[Number($('c-src').value)], kind = $('c-kind').value, rate = Math.max(0, Number($('c-rate').value) || 0), r = String(rate);
  const col = t.cols[t.cols.length - 1].idx + 1, L = src.letter;
  const formula = row => (kind === 'pct' ? `=IF(${L}${row}="","",${L}${row}/SUM($${L}$${t.first}:$${L}$${t.last}))` : `=IF(${L}${row}="","",${KINDS[kind][1](`${L}${row}`, r)})`);
  const dflt = `${src.name} ${KINDS[kind][0].replace('{r}', r)}${kind === 'vat' || kind === 'inc' || kind === 'exc' || kind === 'vatin' ? ` ${r}%` : ''}`;
  return { src, kind, col, letter: letter(col), formula, dflt, fmt: kind === 'pct' ? '0.0%' : '#,##0.00' };
}
function colPreview(resetName = false) {
  const p = columnPlan(); $('rate-field').hidden = $('c-kind').value === 'pct';
  if (!p) { $('c-preview').textContent = 'No number columns on this sheet.'; return; }
  if (resetName || !$('c-name').dataset.edited) $('c-name').value = p.dflt;
  $('c-preview').textContent = `Goes in the first empty column after your data (column ${p.letter} if it is free), rows ${S.table.first} to ${S.table.last}. Row ${S.table.first}: ${p.formula(S.table.first)}`;
}
async function addColumn() {
  const p = columnPlan(), t = S.table; if (!p) return;
  const heading = $('c-name').value.trim() || p.dflt;
  let at = p.col;
  try {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(t.sheet), n = t.last - t.headerRow;
      // the first column to the right of the data that is empty from the heading row to the last row
      let range;
      for (let k = 0; k < 40; k++, at++) { range = ws.getRangeByIndexes(t.headerRow, at, n, 1); range.load('values'); await ctx.sync(); if (range.values.every(r => r[0] === '' || r[0] === null)) break; if (k === 39) throw new Error('no empty column found near the data'); }
      range.formulas = [[heading], ...Array.from({ length: n - 1 }, (_, k) => [p.formula(t.first + k)])];
      ws.getRangeByIndexes(t.headerRow + 1, at, n - 1, 1).numberFormat = Array.from({ length: n - 1 }, () => [p.fmt]);
      const head = ws.getRangeByIndexes(t.headerRow, at, 1, 1), src = ws.getRangeByIndexes(t.headerRow, p.src.idx, 1, 1);
      head.copyFrom(src, 'Formats'); range.format.autofitColumns(); await ctx.sync();
    });
  } catch (e) { toast(`Could not add the column: ${e.message || e}`); return; }
  toast(`Added "${heading}" in column ${letter(at)}.`);
  $('c-name').dataset.edited = ''; await readSheet();
}

// ---------- start ----------
function wire() {
  $('ask').addEventListener('submit', e => { e.preventDefault(); ask($('q').value); });
  $('btn-read').addEventListener('click', readSheet);
  for (const [tab, pane] of [['tab-ask', 'pane-ask'], ['tab-col', 'pane-col']]) $(tab).addEventListener('click', () => { for (const [t2, p2] of [['tab-ask', 'pane-ask'], ['tab-col', 'pane-col']]) { $(t2).classList.toggle('is-on', t2 === tab); $(t2).setAttribute('aria-selected', t2 === tab); $(p2).hidden = p2 !== pane; } });
  for (const id of ['c-src', 'c-kind', 'c-rate']) $(id).addEventListener('input', () => colPreview());
  $('c-name').addEventListener('input', () => { $('c-name').dataset.edited = '1'; });
  $('c-go').addEventListener('click', addColumn);
}
Office.onReady(async info => {
  wire();
  if (info.host !== Office.HostType.Excel) { status('Open this panel from Excel. The install page explains how to add it.', true); document.querySelector('.tabs').after(el('p', { className: 'pane' }, el('a', { href: 'install.html', target: '_top', textContent: 'How to add Formula Desk to Excel' }))); return; }
  await readSheet();
  try { await Excel.run(async ctx => { ctx.workbook.worksheets.onActivated.add(() => readSheet()); await ctx.sync(); }); } catch (e) { /* older Excel: use the Read sheet button */ }
});
