// Works out the answer from the rows, and writes the Excel formula that gives the same number.
import { isDate } from './sheet.js';
import { SHORT } from './parse.js';

const lc = v => String(v).toLowerCase();
const fmtDay = t => { const d = new Date(t); return `${d.getUTCDate()} ${SHORT[d.getUTCMonth()]} ${d.getUTCFullYear()}`; };

// ---------- rows ----------
export function keep(row, f) {
  const v = row[f.col];
  if (f.kind === 'eq') return typeof v === 'string' && f.vals.some(x => lc(x) === lc(v));
  if (f.kind === 'ne') return !(typeof v === 'string' && f.vals.some(x => lc(x) === lc(v)));
  if (f.kind === 'cmp') return typeof v === 'number' && ({ '>': v > f.v, '>=': v >= f.v, '<': v < f.v, '<=': v <= f.v })[f.op];
  if (f.kind === 'between') return typeof v === 'number' && v >= f.lo && v <= f.hi;
  if (f.kind === 'date') return isDate(v) && v.getTime() >= f.from && v.getTime() < f.to;
  return true;
}
const agg = (rows, how, col) => {
  if (how === 'count') return rows.length;
  if (how === 'distinct') return new Set(rows.map(r => r[col]).filter(v => v !== null && v !== '').map(lc)).size;
  const nums = rows.map(r => r[col]).filter(v => typeof v === 'number');
  if (how === 'sum') return nums.reduce((a, b) => a + b, 0);
  if (how === 'avg') return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
  if (how === 'max') return nums.length ? Math.max(...nums) : 0;
  if (how === 'min') return nums.length ? Math.min(...nums) : 0;
  return null;
};
function buckets(rows, g) {
  const map = new Map();
  for (const r of rows) {
    const v = r[g.col]; if (v === null || v === undefined) continue;
    let key, label, crit;
    if (g.by === 'value') { key = lc(v); label = String(v); crit = { col: g.col, kind: 'eq', vals: [String(v)] }; }
    else {
      if (!isDate(v)) continue;
      const y = v.getUTCFullYear(), m = v.getUTCMonth(), d = v.getUTCDate();
      const [a, b, l] = g.by === 'year' ? [Date.UTC(y, 0, 1), Date.UTC(y + 1, 0, 1), String(y)] : g.by === 'quarter' ? [Date.UTC(y, Math.floor(m / 3) * 3, 1), Date.UTC(y, Math.floor(m / 3) * 3 + 3, 1), `Q${Math.floor(m / 3) + 1} ${y}`] : g.by === 'day' ? [Date.UTC(y, m, d), Date.UTC(y, m, d + 1), fmtDay(Date.UTC(y, m, d))] : [Date.UTC(y, m, 1), Date.UTC(y, m + 1, 1), `${SHORT[m]} ${y}`];
      key = a; label = l; crit = { col: g.col, kind: 'date', from: a, to: b, label: l };
    }
    if (!map.has(key)) map.set(key, { key, label, crit, rows: [] });
    map.get(key).rows.push(r);
  }
  return [...map.values()];
}

// ---------- formulas ----------
export const sheetRef = s => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) ? s : `'${s.replace(/'/g, "''")}'`);
export const quote = v => `"${String(v).replace(/"/g, '""')}"`;
export const crit = v => String(v).replace(/[~*?]/g, '~$&');
const dateFn = t => { const d = new Date(t); return `DATE(${d.getUTCFullYear()},${d.getUTCMonth() + 1},${d.getUTCDate()})`; };
const numTxt = v => String(Math.round(v * 1e6) / 1e6);

export function makeRefs(table) {
  const s = sheetRef(table.sheet);
  const range = i => `${s}!$${table.cols[i].letter}$${table.first}:$${table.cols[i].letter}$${table.last}`;
  const all = `${s}!$${table.cols[0].letter}$${table.first}:$${table.cols[table.cols.length - 1].letter}$${table.last}`;
  return { range, all };
}
/** Criteria pairs for SUMIFS and friends. A filter with several values becomes an array constant. */
function pairs(filters, R) {
  const out = []; let array = false;
  for (const f of filters) {
    const r = R(f.col);
    if (f.kind === 'eq') { if (f.vals.length > 1) { array = true; out.push([r, `{${f.vals.map(v => quote(crit(v))).join(',')}}`, f]); } else out.push([r, quote(crit(f.vals[0])), f]); }
    if (f.kind === 'ne') f.vals.forEach(v => out.push([r, quote(`<>${crit(v)}`), f]));
    if (f.kind === 'cmp') out.push([r, quote(`${f.op}${numTxt(f.v)}`), f]);
    if (f.kind === 'between') { out.push([r, quote(`>=${numTxt(f.lo)}`), f]); out.push([r, quote(`<=${numTxt(f.hi)}`), f]); }
    if (f.kind === 'date') { if (f.from > -Infinity) out.push([r, `">="&${dateFn(f.from)}`, f]); if (f.to < Infinity) out.push([r, `"<"&${dateFn(f.to)}`, f]); }
  }
  return { list: out, array, text: out.map(([a, b]) => `${a},${b}`).join(',') };
}
/** The same conditions written as TRUE/FALSE tests, for FILTER and UNIQUE. */
function tests(filters, R) {
  const t = [];
  for (const f of filters) {
    const r = R(f.col);
    if (f.kind === 'eq') t.push(f.vals.length > 1 ? `ISNUMBER(MATCH(${r},{${f.vals.map(quote).join(',')}},0))` : `(${r}=${quote(f.vals[0])})`);
    if (f.kind === 'ne') f.vals.forEach(v => t.push(`(${r}<>${quote(v)})`));
    if (f.kind === 'cmp') t.push(`(${r}${f.op}${numTxt(f.v)})`);
    if (f.kind === 'between') t.push(`(${r}>=${numTxt(f.lo)})*(${r}<=${numTxt(f.hi)})`);
    if (f.kind === 'date') { if (f.from > -Infinity) t.push(`(${r}>=${dateFn(f.from)})`); if (f.to < Infinity) t.push(`(${r}<${dateFn(f.to)})`); }
  }
  return t;
}
/** One aggregate as a formula body (no "="). */
function aggFormula(how, col, filters, R) {
  const p = pairs(filters, R), M = col >= 0 ? R(col) : '';
  if (how === 'distinct') { const t = [`(${M}<>"")`, ...tests(filters, R)]; return { f: `IFERROR(ROWS(UNIQUE(FILTER(${M},${t.join('*')}))),0)`, v: 'Excel 365 and 2021' }; }
  if (how === 'count') { if (!p.list.length) return { f: `ROWS(${R(0)})`, v: 'any version' }; return { f: p.array ? `SUM(COUNTIFS(${p.text}))` : `COUNTIFS(${p.text})`, v: 'Excel 2010 and later' }; }
  if (!p.list.length) return { f: `${{ sum: 'SUM', avg: 'AVERAGE', max: 'MAX', min: 'MIN' }[how]}(${M})`, v: 'any version' };
  if (how === 'sum') return { f: p.array ? `SUM(SUMIFS(${M},${p.text}))` : `SUMIFS(${M},${p.text})`, v: 'Excel 2010 and later' };
  if (how === 'avg') return { f: p.array ? `SUM(SUMIFS(${M},${p.text}))/SUM(COUNTIFS(${p.text}))` : `AVERAGEIFS(${M},${p.text})`, v: 'Excel 2010 and later' };
  const fn = how === 'max' ? 'MAXIFS' : 'MINIFS';
  return { f: p.array ? `${how.toUpperCase()}(${fn}(${M},${p.text}))` : `${fn}(${M},${p.text})`, v: 'Excel 2019, 2021 and 365' };
}

// ---------- words ----------
const VERB = { sum: 'Total', avg: 'Average', max: 'Highest', min: 'Lowest', count: 'Number of rows', distinct: 'Number of different' };
export function describe(f, cols) {
  const c = cols[f.col].name;
  if (f.kind === 'eq') return `${c} is ${f.vals.join(' or ')}`;
  if (f.kind === 'ne') return `${c} is not ${f.vals.join(' or ')}`;
  if (f.kind === 'cmp') return `${c} is ${({ '>': 'more than', '>=': 'at least', '<': 'less than', '<=': 'at most' })[f.op]} ${f.v.toLocaleString('en-US')}`;
  if (f.kind === 'between') return `${c} is between ${f.lo.toLocaleString('en-US')} and ${f.hi.toLocaleString('en-US')}`;
  if (f.kind === 'date') return f.from === -Infinity ? `${c} is before ${fmtDay(f.to)}` : f.to === Infinity ? `${c} is on or after ${fmtDay(f.from)}` : `${c} is in ${f.label}`;
  return '';
}
/** Plain-English notes on each part of the formula. */
function explain(how, col, filters, cols, extra = []) {
  const at = i => `${cols[i].name} (column ${cols[i].letter})`, out = [];
  const head = { sum: `adds up ${col >= 0 ? at(col) : ''}`, avg: `averages ${col >= 0 ? at(col) : ''}`, max: `finds the largest ${col >= 0 ? at(col) : ''}`, min: `finds the smallest ${col >= 0 ? at(col) : ''}`, count: 'counts the rows', distinct: `counts each different ${col >= 0 ? at(col) : ''} once` }[how];
  out.push(head);
  for (const f of filters) out.push(`keeps only rows where ${describe(f, cols)}`);
  if (filters.some(f => f.kind === 'eq' && f.vals.length > 1)) out.push('the values in { } are worked out one at a time and the results added together');
  if (filters.some(f => f.kind === 'date')) out.push('DATE(year, month, day) builds the date, so the formula does not depend on how dates are shown');
  return [...out, ...extra];
}

// ---------- the answer ----------
/**
 * Returns { value, kind ('number'|'percent'|'table'|'rows'), text, formula, version, explain, rows, table, matched }
 * table rows: { label, value, share, formula (with the label typed in), crit }
 */
export function answer(intent, table) {
  const { cols } = table, { range: R, all } = makeRefs(table);
  const rows = table.rows.filter(r => intent.filters.every(f => keep(r, f)));
  const where = intent.filters.length ? ` where ${intent.filters.map(f => describe(f, cols)).join(' and ')}` : '';
  const mName = intent.measure >= 0 ? cols[intent.measure].name : '';
  const base = { matched: rows.length, rows, notes: intent.notes || [] };

  if (intent.op === 'list') {
    const t = tests(intent.filters, R);
    return { ...base, kind: 'rows', value: rows.length, text: `${rows.length.toLocaleString('en-US')} row${rows.length === 1 ? '' : 's'}${where}.`, formula: t.length ? `=FILTER(${all},${t.join('*')},"None")` : `=${all}`, version: 'Excel 365 and 2021', explain: ['FILTER returns every row of the table that passes all the tests', ...intent.filters.map(f => `keeps only rows where ${describe(f, cols)}`), 'the result spills down the sheet, one row per match'] };
  }
  if (intent.op === 'share') {
    const part = intent.countShare ? rows.length : agg(rows, 'sum', intent.measure), whole = intent.countShare ? table.rows.length : agg(table.rows, 'sum', intent.measure);
    const top = aggFormula(intent.countShare ? 'count' : 'sum', intent.measure, intent.filters, R), bottom = aggFormula(intent.countShare ? 'count' : 'sum', intent.measure, [], R);
    return { ...base, kind: 'percent', value: whole ? part / whole : null, part, whole, text: `${intent.countShare ? 'Rows' : mName}${where}, as a share of all ${intent.countShare ? 'rows' : mName}.`, formula: `=${top.f}/${bottom.f}`, version: top.v, explain: [...explain(intent.countShare ? 'count' : 'sum', intent.measure, intent.filters, cols), 'divides that by the total for every row, then format the cell as a percentage'] };
  }
  if (intent.op === 'breakdown' || intent.op === 'rank') {
    const how = intent.agg, col = how === 'distinct' ? intent.distinct : intent.measure;
    let list = buckets(rows, intent.group).map(b => ({ label: b.label, crit: b.crit, key: b.key, value: agg(b.rows, how, col), count: b.rows.length }));
    const total = agg(rows, how === 'avg' ? 'avg' : how, col);
    if (intent.group.by === 'value') list.sort((a, b) => (intent.op === 'rank' && intent.dir === 'asc' ? a.value - b.value : b.value - a.value) || a.label.localeCompare(b.label));
    else list.sort((a, b) => a.key - b.key);
    if (intent.op === 'rank') { if (intent.group.by !== 'value') list.sort((a, b) => (intent.dir === 'asc' ? a.value - b.value : b.value - a.value)); list = list.slice(0, intent.n || 1); }
    const sumAll = how === 'sum' || how === 'count' ? list.reduce((a, b) => a + (b.value || 0), 0) : null;
    for (const r of list) { r.formula = `=${aggFormula(how, col, [...intent.filters, r.crit], R).f}`; r.share = how === 'sum' || how === 'count' ? (intent.op === 'rank' ? (total ? r.value / total : null) : (sumAll ? r.value / sumAll : null)) : null; }
    const g = cols[intent.group.col].name, gl = intent.group.by === 'value' ? g : intent.group.by;
    const what = how === 'count' ? 'Number of rows' : how === 'distinct' ? `Number of different ${cols[col].name}` : `${VERB[how]} ${mName}`;
    const first = list[0], sample = aggFormula(how, col, [...intent.filters, first ? first.crit : { col: intent.group.col, kind: 'eq', vals: ['…'] }], R);
    const text = intent.op === 'rank' ? (list.length === 1 && first ? `${first.label} has the ${intent.dir === 'asc' ? 'lowest' : 'highest'} ${what.toLowerCase()}${where}.` : `${gl[0].toUpperCase() + gl.slice(1)}: ${intent.dir === 'asc' ? 'bottom' : 'top'} ${list.length} by ${what.toLowerCase()}${where}.`) : `${what} by ${gl}${where}.`;
    return { ...base, kind: 'table', value: first ? first.value : null, label: first ? first.label : '', table: list, total, how, groupName: intent.group.by === 'value' ? g : intent.group.by[0].toUpperCase() + intent.group.by.slice(1), text,
      formula: `=${sample.f}`, version: sample.v, explain: [...explain(how, col, [...intent.filters], cols), `${intent.group.by === 'value' ? `for each ${g}` : `for each ${intent.group.by}`}, one more condition picks that group. The formula above is the one for ${first ? first.label : 'the first group'}; the download has one per row`] };
  }
  const how = intent.op === 'distinct' ? 'distinct' : intent.op, col = how === 'distinct' ? intent.distinct : intent.measure;
  const value = agg(rows, how, col), fm = aggFormula(how, col, intent.filters, R);
  const label = how === 'count' ? 'Number of rows' : how === 'distinct' ? `Number of different ${cols[col].name}` : `${VERB[how]} ${mName}`;
  let best = null;
  if ((how === 'max' || how === 'min') && rows.length) best = rows.find(r => r[col] === value) || null;
  return { ...base, kind: 'number', value, best, how, text: `${label}${where}.`, formula: `=${fm.f}`, version: fm.v, explain: explain(how, col, intent.filters, cols) };
}

/** The understood request as short labels, so people can see how their words were read. */
export function chips(intent, cols) {
  const out = [];
  const op = { sum: 'Total', avg: 'Average', max: 'Highest', min: 'Lowest', count: 'Count rows', distinct: 'Count different', share: 'Share of total', list: 'List rows', breakdown: 'Breakdown', rank: intent.dir === 'asc' ? `Bottom ${intent.n || 1}` : `Top ${intent.n || 1}` }[intent.op];
  out.push(op);
  if (intent.agg && intent.op !== 'list') out.push({ sum: 'sum', avg: 'average', count: 'count', distinct: 'count different' }[intent.agg]);
  if (intent.measure >= 0 && intent.op !== 'list') out.push(cols[intent.measure].name);
  if (intent.distinct >= 0) out.push(cols[intent.distinct].name);
  if (intent.group) out.push(`by ${intent.group.by === 'value' ? cols[intent.group.col].name : intent.group.by}`);
  for (const f of intent.filters) out.push(describe(f, cols));
  return out;
}

/** A table row's formula with its group label read from a cell (for example A5) instead of typed in. */
export function rowFormula(r, R, cellRef) {
  if (r.crit.kind !== 'eq') return r.formula;
  const g = R(r.crit.col);
  return r.formula.replace(`${g},${quote(crit(r.label))}`, `${g},${cellRef}`).replace(`(${g}=${quote(r.label)})`, `(${g}=${cellRef})`);
}
