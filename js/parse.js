// Reads a plain-English question about a table and turns it into a precise request:
// what to calculate, on which column, split by what, and which rows to keep.
// Rule based on purpose: the same question always gives the same answer, and nothing leaves the browser.
import { words, isDate } from './sheet.js';

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const MON_RE = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
const monthNo = s => MONTHS.findIndex(m => m.startsWith(s.slice(0, 3)));
export const SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAY = 86400000;

/** Other words people use for common column names. A column picks these up when its name contains the key. */
const SYNONYMS = {
  revenue: ['sales', 'sales value', 'turnover', 'income', 'order value', 'amount sold'], amount: ['value', 'total'], sales: ['revenue', 'turnover'],
  units: ['quantity', 'qty', 'pieces', 'items sold', 'volume'], quantity: ['units', 'qty', 'pieces'], profit: ['margin', 'earnings', 'gross profit'],
  cost: ['costs', 'spend', 'expense', 'expenses', 'cogs'], price: ['rate', 'selling price'], customer: ['client', 'buyer', 'account'],
  salesperson: ['sales person', 'salespeople', 'sales rep', 'rep', 'seller', 'staff member', 'agent'], region: ['emirate', 'area', 'city', 'location', 'branch'],
  product: ['item', 'sku'], category: ['type', 'product type', 'segment'], status: ['state'], department: ['dept', 'team'], employee: ['staff', 'worker', 'person'],
  salary: ['pay', 'wage', 'wages'], supplier: ['vendor']
};
const ROW_WORDS = '(?:orders?|rows?|records?|transactions?|entries|lines|sales|invoices?|deals?|jobs?|bookings?|tickets?)';

const plural = w => (w.endsWith('y') && !/[aeiou]y$/.test(w) ? `${w.slice(0, -1)}ies` : w.endsWith('s') ? w : `${w}s`);
const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const phrase = p => new RegExp(`(?<=^|\\s)(?:${esc(p)}|${esc(plural(p))})(?=\\s|$)`, 'g');

/** Everything the parser needs to know about the table, worked out once per file. */
export function buildIndex(table) {
  const cols = table.cols.map((c, i) => {
    const name = words(c.name).join(' ');
    const aliases = new Set([name, words(c.name).filter(w => !['no', 'number', 'of', 'the', 'aed', 'usd', 'id'].includes(w)).join(' ')]);
    for (const [key, list] of Object.entries(SYNONYMS)) if (words(c.name).includes(key)) list.forEach(a => aliases.add(a));
    const vals = table.rows.map(r => r[i]).filter(v => v !== null && v !== '');
    const unique = c.type === 'text' && vals.length > 20 && new Set(vals.map(v => String(v).toLowerCase())).size > vals.length * 0.9;
    return { ...c, i, unique, aliases: [...aliases].filter(a => a && a.length > 1) };
  });
  const values = [];
  cols.forEach((c, i) => {
    if (c.type !== 'text') return;
    const seen = new Map();
    for (const r of table.rows) { const v = r[i]; if (typeof v === 'string' && v.length <= 40) { const k = words(v).join(' '); if (k && !seen.has(k)) seen.set(k, v); } if (seen.size > 400) return; }
    for (const [k, v] of seen) if (k.length >= 2 && !/^\d+$/.test(k)) values.push({ col: i, key: k, value: v });
  });
  values.sort((a, b) => b.key.length - a.key.length);
  const dateCol = cols.findIndex(c => c.type === 'date');
  const dates = dateCol < 0 ? [] : table.rows.map(r => r[dateCol]).filter(isDate).map(d => d.getTime());
  const numeric = cols.filter(c => c.type === 'number');
  const measure = numeric.find(c => /revenue|sales|amount|total|value|net/i.test(c.name)) || numeric.find(c => !/id|no\b|number|code|year|qty|units|quantity/i.test(c.name)) || numeric[0] || null;
  return { cols, values, dateCol, maxDate: dates.length ? Math.max(...dates) : null, years: [...new Set(dates.map(t => new Date(t).getUTCFullYear()))].sort(), defaultMeasure: measure ? measure.i : -1 };
}

const monthRange = (y, m) => [Date.UTC(y, m, 1), Date.UTC(y, m + 1, 1)];
const fmtDay = t => { const d = new Date(t); return `${d.getUTCDate()} ${SHORT[d.getUTCMonth()]} ${d.getUTCFullYear()}`; };

/** Finds column names in text. Longest names first, no overlaps. */
function mentions(text, ix) {
  const out = [], taken = [];
  const all = ix.cols.flatMap(c => c.aliases.map(a => ({ col: c.i, a }))).sort((x, y) => y.a.length - x.a.length);
  for (const { col, a } of all) for (const m of text.matchAll(phrase(a))) {
    const s = m.index, e = s + m[0].length;
    if (taken.some(([ts, te]) => s < te && e > ts)) continue;
    taken.push([s, e]); out.push({ col, start: s, end: e, text: m[0] });
  }
  return out.sort((x, y) => x.start - y.start);
}

/**
 * Returns { op, agg, measure, distinct, group, n, dir, filters, notes } or { error, hint }.
 * op: sum | avg | count | distinct | max | min | share | list | breakdown | rank
 */
export function parse(question, ix) {
  let q = ` ${String(question).toLowerCase().replace(/[’']/g, '').replace(/(\d),(\d{3})/g, '$1$2').replace(/[^a-z0-9%.<>=\s-]/g, ' ').replace(/\s+/g, ' ').trim()} `;
  const raw = q, filters = [], notes = [];
  const cut = (m, s = m.index) => { q = q.slice(0, s) + ' '.repeat(m[0].length) + q.slice(s + m[0].length); };
  const has = re => re.test(raw);

  // dates
  const dc = ix.dateCol;
  if (dc >= 0) {
    const max = new Date(ix.maxDate), maxY = max.getUTCFullYear(), maxM = max.getUTCMonth();
    const yearFor = m => { for (let y = maxY; y >= maxY - 5; y--) if (Date.UTC(y, m, 1) <= ix.maxDate) return y; return maxY; };
    const addDate = (from, to, label) => filters.push({ col: dc, kind: 'date', from, to, label });
    let m;
    if ((m = /\b(this|last|previous)\s+(month|quarter|year)\b/.exec(q))) {
      const back = m[1] === 'this' ? 0 : 1;
      if (m[2] === 'month') { const d = new Date(Date.UTC(maxY, maxM - back, 1)); addDate(...monthRange(d.getUTCFullYear(), d.getUTCMonth()), `${SHORT[d.getUTCMonth()]} ${d.getUTCFullYear()}`); }
      if (m[2] === 'quarter') { const qs = Math.floor(maxM / 3) * 3 - back * 3, d = new Date(Date.UTC(maxY, qs, 1)); addDate(d.getTime(), Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 3, 1), `Q${Math.floor(d.getUTCMonth() / 3) + 1} ${d.getUTCFullYear()}`); }
      if (m[2] === 'year') addDate(Date.UTC(maxY - back, 0, 1), Date.UTC(maxY - back + 1, 0, 1), String(maxY - back));
      cut(m); notes.push(`"${m[0]}" is counted from the latest date in the file, ${fmtDay(ix.maxDate)}.`);
    } else if ((m = /\blast\s+(\d+)\s+days?\b/.exec(q))) {
      const n = Number(m[1]); addDate(ix.maxDate - (n - 1) * DAY, ix.maxDate + DAY, `last ${n} days to ${fmtDay(ix.maxDate)}`); cut(m);
    } else if ((m = /\bq([1-4])(?:\s+(\d{4}))?\b/.exec(q))) {
      const k = Number(m[1]) - 1, y = m[2] ? Number(m[2]) : yearFor(k * 3);
      addDate(Date.UTC(y, k * 3, 1), Date.UTC(y, k * 3 + 3, 1), `Q${k + 1} ${y}`); cut(m);
    } else if ((m = new RegExp(`\\b(?:between|from)\\s+${MON_RE}(?:\\s+(\\d{4}))?\\s+(?:and|to|until|-)\\s+${MON_RE}(?:\\s+(\\d{4}))?\\b`).exec(q))) {
      const a = monthNo(m[1]), b = monthNo(m[3]), yb = m[4] ? Number(m[4]) : yearFor(b), ya = m[2] ? Number(m[2]) : a <= b ? yb : yb - 1;
      addDate(Date.UTC(ya, a, 1), Date.UTC(yb, b + 1, 1), `${SHORT[a]} ${ya} to ${SHORT[b]} ${yb}`); cut(m);
    } else if ((m = new RegExp(`\\b(in|for|during|of|since|from|before|after)?\\s*${MON_RE}(?:\\s+(\\d{4}))?\\b`).exec(q)) && !(m[2] === 'may' && !m[1] && !m[3])) {
      const mo = monthNo(m[2]), y = m[3] ? Number(m[3]) : yearFor(mo), [a, b] = monthRange(y, mo);
      if (m[1] === 'since' || m[1] === 'from') addDate(a, Infinity, `from ${SHORT[mo]} ${y}`);
      else if (m[1] === 'before') addDate(-Infinity, a, `before ${SHORT[mo]} ${y}`);
      else if (m[1] === 'after') addDate(b, Infinity, `after ${SHORT[mo]} ${y}`);
      else addDate(a, b, `${SHORT[mo]} ${y}`);
      if (!m[3] && ix.years.length > 1) notes.push(`No year given, so ${y} was used, the latest year with ${SHORT[mo]} in the file.`);
      cut(m);
    } else if ((m = /\b(in|for|during|since|before|after)?\s*((?:19|20)\d{2})\b/.exec(q))) {
      const y = Number(m[2]);
      if (m[1] === 'since') addDate(Date.UTC(y, 0, 1), Infinity, `from ${y}`); else if (m[1] === 'before') addDate(-Infinity, Date.UTC(y, 0, 1), `before ${y}`); else if (m[1] === 'after') addDate(Date.UTC(y + 1, 0, 1), Infinity, `after ${y}`); else addDate(Date.UTC(y, 0, 1), Date.UTC(y + 1, 0, 1), String(y));
      cut(m);
    }
  }

  // top 5, bottom 3
  let n = 0, m;
  if ((m = /\b(top|best|bottom|worst|first|last)\s+(\d{1,3})\b/.exec(q))) { n = Number(m[2]); q = q.slice(0, m.index) + `${m[1]}${' '.repeat(m[0].length - m[1].length)}` + q.slice(m.index + m[0].length); }

  // number conditions: "over 5000", "between 100 and 500"
  const cmps = [];
  const num = s => { const k = /k$/.test(s); return Number(s.replace(/k$/, '')) * (k ? 1000 : 1); };
  const NUM = '(?:aed|usd|dhs|\\$)?\\s*(\\d+(?:\\.\\d+)?k?)';
  while ((m = new RegExp(`\\bbetween\\s+${NUM}\\s+(?:and|to)\\s+${NUM}`).exec(q))) { cmps.push({ at: m.index, kind: 'between', lo: num(m[1]), hi: num(m[2]), text: m[0] }); cut(m); }
  const OPS = [['more than|greater than|bigger than|over|above|exceeding|>', '>'], ['at least|minimum of|>=', '>='], ['less than|fewer than|smaller than|under|below|<', '<'], ['at most|maximum of|up to|<=', '<=']];
  for (const [words_, op] of OPS) { const re = new RegExp(`(?:^|\\s)(?:${words_})\\s*${NUM}`); while ((m = re.exec(q))) { cmps.push({ at: m.index, kind: 'cmp', op, v: num(m[1]), text: m[0].trim() }); cut(m); } }

  // values from the data: "Dubai", "Unpaid", "Furniture". A "not" in front turns it round.
  const taken = [];
  for (const v of ix.values) for (const mm of q.matchAll(phrase(v.key))) {
    const s = mm.index, e = s + mm[0].length;
    if (taken.some(([a, b]) => s < b && e > a)) continue;
    taken.push([s, e]);
    const neg = /(?:\bnot|\bexcluding|\bexcept|\bother than|\bwithout|\bexclude|\bbut not|\bno)\s+(?:the\s+)?$/.test(q.slice(Math.max(0, s - 16), s));
    const f = filters.find(x => x.col === v.col && x.kind === (neg ? 'ne' : 'eq'));
    if (f) { if (!f.vals.includes(v.value)) { f.vals.push(v.value); f.pos.push(s); f.at = Math.min(f.at, s); } } else filters.push({ col: v.col, kind: neg ? 'ne' : 'eq', vals: [v.value], pos: [s], at: s });
  }
  for (const [s, e] of taken) q = q.slice(0, s) + ' '.repeat(e - s) + q.slice(e);
  // values in the order they were written
  for (const f of filters) if (f.pos) { f.vals = f.vals.map((v, k) => [v, f.pos[k]]).sort((a, b) => a[1] - b[1]).map(x => x[0]); delete f.pos; }
  if (filters.filter(f => f.kind === 'eq' && f.vals.length > 1).length > 1) return { error: 'I can combine several values for one column, but not for two columns at once.', hint: 'Ask about one of them at a time, for example "revenue for Dubai and Sharjah".' };

  // columns named in what is left
  const ms = mentions(q, ix);
  const colOf = i => ix.cols[i];

  // the column each number condition is about: the nearest column named just before it
  const used = new Set();
  for (const c of cmps) {
    const before = ms.filter(x => x.end <= c.at + 1 && colOf(x.col).type === 'number' && c.at - x.end < 14).pop();
    c.col = before ? before.col : null; if (before) used.add(before);
  }

  // split by: "by region", "per month", "which customer", "top 5 products"
  let group = null;
  const DATE_GROUPS = { month: /\b(by|per|each|every|for each|across)\s+month\b|\bmonthly\b|\bmonth by month\b|\bwhich month\b|\bwhat month\b/, quarter: /\b(by|per|each|every|for each)\s+quarter\b|\bquarterly\b|\bwhich quarter\b/, year: /\b(by|per|each)\s+year\b|\byearly\b|\bannual(ly)?\b|\bwhich year\b/, day: /\b(by|per|each)\s+day\b|\bdaily\b|\bwhich day\b/ };
  if (dc >= 0) for (const [by, re] of Object.entries(DATE_GROUPS)) if (re.test(raw)) { group = { col: dc, by }; break; }
  // number column names are blanked here so "lowest revenue region" still reads as "lowest region"
  let q2 = q; for (const x of ms) if (colOf(x.col).type === 'number') q2 = q2.slice(0, x.start) + ' '.repeat(x.end - x.start) + q2.slice(x.end);
  if (!group) for (const x of ms) {
    const pre = q2.slice(Math.max(0, x.start - 40), x.start);
    if (/\b(by|per|each|every|for each|across|split by|broken down by|between|among|which|what|top|best|bottom|worst|first|last|most|least|highest|lowest)\s+(?:the\s+|our\s+|single\s+)?(?:(?:selling|performing|grossing|earning|popular|paying|valuable|profitable)\s+)?$/.test(pre) && colOf(x.col).type !== 'number') {
      group = colOf(x.col).type === 'date' ? { col: x.col, by: 'month' } : { col: x.col, by: 'value' }; used.add(x); break;
    }
  }
  if (!group && /\bwho\b/.test(raw)) { const p = ix.cols.find(c => c.type === 'text' && /sales ?person|rep|agent|employee|staff|owner|seller|technician|name/i.test(c.name)); if (p) { group = { col: p.i, by: 'value' }; notes.push(`"Who" was read as ${p.name}.`); } }
  if (group && group.by === 'value' && filters.some(f => f.col === group.col && f.kind === 'eq' && f.vals.length === 1)) group = null;
  // "average units per order": an ID column, one value per row, means each row, not a split
  if (group && group.by === 'value' && ix.cols[group.col].unique) { notes.push(`"${ix.cols[group.col].name}" has a different value on almost every row, so the answer is worked out over the rows.`); group = null; }

  // what to work out
  const share = has(/\b(percent|percentage|share|proportion|what part|what fraction)\b|%/);
  const avg = has(/\b(average|avg|mean|typical)\b/);
  const count = has(/\b(how many|count|number of|no of|no\. of)\b/);
  const hi = /\b(highest|max|maximum|largest|biggest|most expensive|top|best|most|greatest|peak)\b/.test(q), lo = /\b(lowest|min|minimum|smallest|least|cheapest|worst|bottom|fewest)\b/.test(q);
  const opWord = has(/\b(total|sum|how much|average|avg|mean|count|how many|number of|percent|percentage|share|highest|lowest|max|min|most|least|top|best|worst|largest|smallest|biggest)\b|%/);
  const rowWord = new RegExp(`\\b${ROW_WORDS}\\b`).test(raw);
  const list = has(/^\s*(show|list|give me|display|find|get|which (orders|rows|records|transactions|invoices))\b/) && !has(/\b(total|sum|how much|average|count|how many)\b/);

  // nothing from this sheet in the question: say so instead of guessing
  if (!ms.length && !filters.length && !group && !has(/\b(total|sum|how much|average|avg|mean|count|how many|number of|rows|records|highest|lowest|largest|smallest)\b/)) return { error: 'I could not find a column, a value or a date from this sheet in that question.', hint: 'Use the column names on the left, or values that appear in the data.' };
  const nums = ms.filter(x => !used.has(x) && colOf(x.col).type === 'number');
  const texts = ms.filter(x => !used.has(x) && colOf(x.col).type === 'text' && !(group && x.col === group.col));
  let measure = nums.length ? nums[0].col : -1;
  const dflt = () => { if (ix.defaultMeasure < 0) return -1; if (measure < 0) notes.push(`No number column was named, so ${colOf(ix.defaultMeasure).name} was used. Name a column to change it.`); return ix.defaultMeasure; };
  for (const c of cmps) if (c.col === null) { c.col = measure >= 0 ? measure : dflt(); if (c.col < 0) return { error: 'There is no number column to compare against.', hint: 'Check the column types on the left.' }; }
  for (const c of cmps) filters.push(c.kind === 'between' ? { col: c.col, kind: 'between', lo: c.lo, hi: c.hi, at: c.at } : { col: c.col, kind: 'cmp', op: c.op, v: c.v, at: c.at });
  // values first, then number conditions, then dates: reads the way people say it
  const rank = { eq: 0, ne: 0, cmp: 1, between: 1, date: 2 };
  filters.sort((a, b) => rank[a.kind] - rank[b.kind] || (a.at || 0) - (b.at || 0));
  filters.forEach(f => delete f.at);

  const distinctCol = count && measure < 0 && texts.length && !new RegExp(`\\b(how many|number of|count)\\s+(?:of\\s+)?(?:the\\s+)?${ROW_WORDS}\\b`).test(raw) ? texts[0].col : -1;
  const out = { group, n, filters, notes, measure: -1, distinct: distinctCol };

  if (group) {
    if (count && measure < 0) out.agg = distinctCol >= 0 ? 'distinct' : 'count'; else if (avg) out.agg = 'avg'; else out.agg = 'sum';
    if (out.agg === 'sum' || out.agg === 'avg') { out.measure = measure >= 0 ? measure : dflt(); if (out.measure < 0) out.agg = 'count'; }
    const ranked = n || ((hi || lo) && !share);
    out.op = ranked ? 'rank' : 'breakdown'; out.dir = lo && !hi ? 'asc' : 'desc';
    if (ranked && !n) out.n = 1; if (share) out.share = true;
    return out;
  }
  if ((list && !hi && !lo) || (!opWord && rowWord && !nums.length && filters.length)) return { ...out, op: 'list' };
  if (count && measure < 0) return { ...out, op: distinctCol >= 0 ? 'distinct' : 'count' };
  if (share && measure < 0 && rowWord) { if (!filters.length) return { error: 'A share needs a part to compare with the whole.', hint: 'Name a value, for example "what % of orders are unpaid".' }; return { ...out, op: 'share', countShare: true }; }
  if (share) { out.measure = measure >= 0 ? measure : dflt(); if (!filters.length) return { error: 'A share needs a part to compare with the whole.', hint: 'Name a value, for example "what % of revenue came from Dubai".' }; return { ...out, op: out.measure < 0 ? 'count' : 'share', countShare: out.measure < 0 }; }
  out.measure = measure >= 0 ? measure : dflt();
  if (out.measure < 0) return { ...out, op: 'count' };
  if (avg) return { ...out, op: 'avg' };
  if (hi && !lo) return { ...out, op: 'max' };
  if (lo && !hi) return { ...out, op: 'min' };
  return { ...out, op: 'sum' };
}
