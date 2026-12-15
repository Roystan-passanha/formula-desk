// Turns a sheet (rows of cells) into a table the question engine can read.
// Works on plain arrays so it can be tested without a browser. Dates are Date objects at UTC midnight.

export const letter = i => { let s = '', n = i + 1; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
export const isDate = v => v instanceof Date && !Number.isNaN(v.getTime());
const blank = v => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
export const words = s => String(s).toLowerCase().replace(/[^a-z0-9%]+/g, ' ').trim().split(' ').filter(Boolean);

/** The first row that looks like headings: two or more text cells, with data under it. */
export function findHeader(aoa) {
  for (let r = 0; r < Math.min(aoa.length - 1, 20); r++) {
    const row = aoa[r] || [], filled = row.filter(v => !blank(v));
    if (filled.length >= 2 && filled.every(v => typeof v === 'string') && (aoa[r + 1] || []).some(v => !blank(v))) return r;
  }
  return 0;
}

/**
 * aoa: rows of cell values as read from the sheet, starting at A1 (row 0 is Excel row 1).
 * Returns the columns with their Excel letters and types, and the data rows below the headings.
 */
export function toTable(aoa, sheet = 'Data', headerRow = findHeader(aoa)) {
  const head = aoa[headerRow] || [];
  const idx = []; head.forEach((v, i) => { if (!blank(v)) idx.push(i); });
  let last = aoa.length - 1;
  while (last > headerRow && idx.every(i => blank((aoa[last] || [])[i]))) last--;
  const body = aoa.slice(headerRow + 1, last + 1);
  const used = new Set();
  const cols = idx.map(i => {
    const vals = body.map(r => (r || [])[i]).filter(v => !blank(v));
    const nums = vals.filter(v => typeof v === 'number').length, dates = vals.filter(isDate).length;
    const type = vals.length && dates / vals.length >= 0.8 ? 'date' : vals.length && nums / vals.length >= 0.8 ? 'number' : 'text';
    let name = String(head[i]).trim(); const base = name; let k = 2; while (used.has(name.toLowerCase())) name = `${base} (${k++})`; used.add(name.toLowerCase());
    return { name, idx: i, letter: letter(i), type };
  });
  const rows = body.map(r => cols.map(c => { const v = (r || [])[c.idx]; return blank(v) ? null : typeof v === 'string' ? v.trim() : v; }));
  return { sheet, headerRow, first: headerRow + 2, last: last + 1, cols, rows };
}
