// Example questions built from the columns and values of the open sheet.
import { SHORT } from './parse.js';

const fmt = v => Math.round(v).toLocaleString('en-US');
const percentile = (t, i, p) => { const v = t.rows.map(r => r[i]).filter(x => typeof x === 'number').sort((a, b) => a - b); return v.length ? v[Math.floor((v.length - 1) * p)] : 0; };

export function suggest(t, ix, max = 8) {
  const cols = ix.cols, out = [];
  const M = ix.defaultMeasure >= 0 ? cols[ix.defaultMeasure].name.toLowerCase() : null;
  const groups = cols.filter(c => c.type === 'text' && !c.unique).map(c => ({ c, n: new Set(t.rows.map(r => r[c.i]).filter(Boolean)).size })).filter(g => g.n >= 2 && g.n <= 60).sort((a, b) => a.n - b.n);
  const small = groups[0], big = groups.find(g => g.n >= 6) || groups[groups.length - 1];
  const val = g => t.rows.map(r => r[g.c.i]).find(Boolean);
  const nm = c => c.name.toLowerCase();
  if (M) out.push(`What is the total ${M}?`);
  if (M && small) out.push(`${M[0].toUpperCase() + M.slice(1)} by ${nm(small.c)}`);
  if (M && big) out.push(`Top 5 ${nm(big.c)} by ${M}`);
  if (ix.dateCol >= 0 && M) out.push(`Monthly ${M}`);
  if (ix.dateCol >= 0) { const d = new Date(ix.maxDate); out.push(`How many rows in ${SHORT[d.getUTCMonth()]} ${d.getUTCFullYear()}?`); }
  if (M && small) out.push(`What % of ${M} came from ${val(small)}?`);
  if (M && groups[1]) out.push(`Average ${M} for ${val(groups[1])}`);
  if (big) { const other = groups.find(g => g !== big); if (other) out.push(`How many different ${nm(big.c)} per ${nm(other.c)}?`); }
  if (M) out.push(`Show rows where ${M} is over ${fmt(percentile(t, ix.defaultMeasure, 0.97))}`);
  if (!out.length) out.push('How many rows are there?');
  return out.slice(0, max);
}
