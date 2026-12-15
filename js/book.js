// Writes the workbook people download: their data, plus an Answers sheet where every answer is a live formula.
import { isDate } from './sheet.js';
import { makeRefs, quote, crit } from './engine.js';

/** Excel keeps newer functions under a prefix inside the file, or it shows #NAME? on opening. */
export const forFile = f => f.replace(/^=/, '').replace(/\b(MAXIFS|MINIFS|UNIQUE)\(/g, '_xlfn.$1(').replace(/\bFILTER\(/g, '_xlfn._xlws.FILTER(');
const serial = d => d.getTime() / 86400000 + 25569;

/** A sheet from rows of values, with dates stored as real Excel dates. */
export function sheetFromRows(XLSX, aoa) {
  const ws = XLSX.utils.aoa_to_sheet(aoa.map(r => r.map(v => (isDate(v) ? null : v))));
  aoa.forEach((r, ri) => r.forEach((v, ci) => { if (isDate(v)) ws[XLSX.utils.encode_cell({ r: ri, c: ci })] = { t: 'n', v: serial(v), z: 'yyyy-mm-dd' }; }));
  return ws;
}

const cell = (v, extra = {}) => (v === null || v === undefined ? { t: 's', v: '' } : typeof v === 'number' ? { t: 'n', v, ...extra } : { t: 's', v: String(v), ...extra });
const fcell = (formula, v, z) => ({ t: v === null || typeof v === 'number' ? 'n' : 's', f: forFile(formula), ...(v === null || v === undefined ? {} : { v }), ...(z ? { z } : {}) });

/**
 * items: [{ question, a }] where a is the result of answer().
 * withValues false leaves the results out, so a spreadsheet program has to work them out (used by the check script).
 */
export function answersSheet(XLSX, items, table, withValues = true) {
  const { range: R } = makeRefs(table), rows = [], width = [52, 18, 14, 40];
  const put = row => rows.push(row);
  const V = v => (withValues ? v : null);
  put([cell('Answers from Formula Desk'), cell(''), cell(''), cell(`Formulas read the sheet "${table.sheet}", rows ${table.first} to ${table.last}.`)]);
  put([]);
  for (const { question, a } of items) {
    put([cell(question)]);
    if (a.kind === 'number') put([cell(a.text), fcell(a.formula, V(a.value), a.value % 1 ? '#,##0.00' : '#,##0'), cell(''), cell(`Works in ${a.version}`)]);
    if (a.kind === 'percent') put([cell(a.text), fcell(a.formula, V(a.value), '0.0%'), cell(''), cell(`Works in ${a.version}`)]);
    if (a.kind === 'rows') { put([cell(`${a.text} Type this in an empty cell to list them: ${a.formula}`), cell(a.value), cell(''), cell(`Works in ${a.version}`)]); }
    if (a.kind === 'table') {
      put([cell(a.groupName), cell(a.how === 'count' ? 'Rows' : a.how === 'distinct' ? 'Different' : a.how === 'avg' ? 'Average' : 'Total'), cell(a.table.some(r => r.share !== null) ? 'Share' : ''), cell(`Works in ${a.version}`)]);
      const top = rows.length + 1;
      a.table.forEach((r, k) => {
        const at = top + k; let f = r.formula;
        if (r.crit.kind === 'eq') { const g = R(r.crit.col); f = f.replace(`${g},${quote(crit(r.label))}`, `${g},A${at}`).replace(`(${g}=${quote(r.label)})`, `(${g}=A${at})`); }
        put([cell(r.label), fcell(f, V(r.value), r.value % 1 ? '#,##0.00' : '#,##0'), r.share === null ? cell('') : fcell(`B${at}/SUM($B$${top}:$B$${top + a.table.length - 1})`, V(a.table.length && rowsShare(a, r)), '0.0%')]);
      });
    }
    put([]);
  }
  const ws = XLSX.utils.aoa_to_sheet([[]]);
  rows.forEach((r, ri) => r.forEach((c, ci) => { ws[XLSX.utils.encode_cell({ r: ri, c: ci })] = c; }));
  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, rows.length - 1), c: 3 } });
  ws['!cols'] = width.map(w => ({ wch: w }));
  return ws;
}
// the share column in the sheet is the row against the rows shown, so its cached value is worked out the same way
const rowsShare = (a, r) => { const s = a.table.reduce((x, y) => x + (y.value || 0), 0); return s ? r.value / s : 0; };
