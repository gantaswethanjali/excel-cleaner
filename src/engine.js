// Spreadsheet checking rules. No page code in here, so it can also run on a server.
// readBook(XLSX, bytes, name) -> [sheet]; checkSheet(sheet, {strict}) -> [finding]
const TYPES = [
  ['invalid', 'Values that can’t be right'],
  ['total', 'Totals that don’t add up'],
  ['dup', 'Duplicate entries'],
  ['formula', 'Formula problems'],
  ['odd', 'Odd numbers and dates'],
  ['missing', 'Missing values'],
  ['format', 'Text where a number or date belongs'],
  ['spelling', 'Same name, written differently'],
];

const NF = new Intl.NumberFormat('en-GB', { maximumFractionDigits: 2 }), fmt = n => NF.format(Number(n));
const colName = c => { let s = ''; for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + (c - 1) % 26) + s; return s; };
const dayText = d => new Date((d - 25569) * 864e5).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });
const words = h => String(h).replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-./]+/g, ' ').toLowerCase();

function toNumber(s) {
  const MON = '(?:US\\$|[£$€₹]|(?:aed|inr|gbp|usd|eur|sar|qar|rs)\\.?)';
  let t = s.trim().replace(/\s*\/-$/, '').replace(new RegExp('^([-+(]?)\\s*' + MON + '\\s*', 'i'), '$1').replace(new RegExp('\\s*' + MON + '(\\)?)$', 'i'), '$1');
  if (/^[-+(]?\d{1,3}(\.\d{3})+,\d{1,2}\)?$/.test(t)) t = t.replace(/\./g, '').replace(',', '.'); // 1.234,56
  const neg = /^\(.*\)$/.test(t); if (neg) t = t.slice(1, -1);
  const pct = /%$/.test(t); if (pct) t = t.slice(0, -1).trim();
  // both 1,234,567 and Indian 12,34,567 grouping
  if (!/^[+-]?(\d+|\d{1,3}(,\d{2,3})*,\d{3})?(\.\d+)?$/.test(t) || !/\d/.test(t)) return null;
  if (/^0\d/.test(t)) return null; // leading zero: a code, not a number
  const n = Number(t.replace(/,/g, '')) * (pct ? .01 : 1);
  return neg ? -n : n;
}
function serial(y, m, d) {
  if (y < 100) y += 2000;
  const t = Date.UTC(y, m - 1, d), x = new Date(t);
  return x.getUTCMonth() === m - 1 && x.getUTCDate() === d ? t / 864e5 + 25569 : null;
}
function toDate(s, monthFirst) {
  let m = s.trim().match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ].*)?$/);
  if (m) return serial(+m[1], +m[2], +m[3]);
  m = s.trim().match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4}|\d{2})$/);
  if (m) return monthFirst ? serial(+m[3], +m[1], +m[2]) : serial(+m[3], +m[2], +m[1]);
  // 28 Sep 2022, 28-Sep-22, 28th September, 2022, Sep 28 2022, 2022-Sep-28, Wed, 28 Sep 2022
  const t = s.trim().replace(/^(mon|tue|wed|thu|fri|sat|sun)[a-z]*[ ,.]+/i, '').replace(/(\d)(st|nd|rd|th)\b/i, '$1'), S = '[ \\-/.,]+', W = '([a-z]{3,9})';
  let a = t.match(new RegExp(`^(\\d{1,2})${S}${W}${S}(\\d{4}|\\d{2})$`, 'i')), p = a && [a[3], a[2], a[1]];
  if (!p && (a = t.match(new RegExp(`^${W}${S}(\\d{1,2})${S}(\\d{4})$`, 'i')))) p = [a[3], a[1], a[2]];
  if (!p && (a = t.match(new RegExp(`^(\\d{4})${S}${W}${S}(\\d{1,2})$`, 'i')))) p = [a[1], a[2], a[3]];
  if (p) { const k = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'].findIndex(n => n.startsWith(p[1].toLowerCase()) || (p[1].toLowerCase() === 'sept' && n === 'september')); if (k >= 0) return serial(+p[0], k + 1, +p[2]); }
  return null;
}

function readBook(XLSX, bytes, name) {
  const csv = /\.(csv|tsv|txt)$/i.test(name);
  let wb;
  if (csv) {
    let text = new TextDecoder('utf-8').decode(bytes);
    if (text.includes('\uFFFD')) text = new TextDecoder('windows-1252').decode(bytes);
    wb = XLSX.read(text, { type: 'string', raw: true });
  } else wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellFormula: true });
  return wb.SheetNames.map(n => readSheet(XLSX, wb.Sheets[n], csv ? name.replace(/\.\w+$/, '') : n, csv)).filter(Boolean);
}

function readSheet(XLSX, ws, name, csv) {
  if (!ws || !ws['!ref']) return null;
  const R = XLSX.utils.decode_range(ws['!ref']), grid = [];
  let width = 0;
  if (ws['!data']) { R.e.r = ws['!data'].length - 1; R.e.c = ws['!data'].reduce((m, r) => Math.max(m, r ? r.length - 1 : 0), 0); }
  else { const keys = Object.keys(ws).filter(k => k[0] !== '!'); // some files claim a million empty rows or thousands of empty columns
  if ((R.e.r + 1) * (R.e.c + 1) > keys.length * 4 + 1000) { R.e.r = R.e.c = 0; for (const k of keys) { const p = XLSX.utils.decode_cell(k); if (p.r > R.e.r) R.e.r = p.r; if (p.c > R.e.c) R.e.c = p.c; } } }
  const D = ws['!data'];
  for (let r = 0; r <= R.e.r; r++) {
    const row = [], dr = D && D[r]; if (D && !dr) { grid.push(row); continue; }
    for (let c = 0; c <= Math.min(R.e.c, 1999); c++) {
      const x = D ? dr[c] : ws[XLSX.utils.encode_cell({ r, c })];
      if (!x || x.t === 'z' || x.v == null || (x.t === 's' && !String(x.v).trim())) { if (x && x.f) row[c] = { k: 'blank', v: null, s: '', f: x.f }; continue; }
      let k, v = x.v, s = x.w != null ? x.w : String(x.v);
      if (x.t === 'e') { k = 'error'; s = x.w || '#ERROR'; }
      else if (x.t === 'n') k = x.z && XLSX.SSF.is_date(String(x.z)) ? 'date' : 'num';
      else if (x.t === 'd') { k = 'date'; v = +new Date(v) / 864e5 + 25569; }
      else if (x.t === 'b') k = 'bool';
      else {
        k = 'text'; v = String(v);
        if (/^#(REF!|N\/A|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!)$/.test(v.trim())) k = 'error';
      }
      row[c] = { k, v, s, f: x.f, z: x.z };
      width = Math.max(width, c + 1);
    }
    grid.push(row);
  }
  while (grid.length && !grid[grid.length - 1].some(x => x)) grid.pop();
  const count = r => (grid[r] || []).filter(x => x && x.v != null).length;
  let head = 0, most = 0;
  for (let r = 0; r < Math.min(grid.length, 20); r++) most = Math.max(most, count(r));
  for (let r = 0; r < Math.min(grid.length, 20); r++) {
    const t = grid[r].filter(x => x && x.k === 'text').length;
    if (count(r) >= Math.max(2, most * .6) && t >= count(r) * .7) { head = r; break; }
  }
  if (csv) for (let c = 0; c < width; c++) { // CSV holds only text: work out the types
    const cells = []; for (let r = head + 1; r < grid.length; r++) if (grid[r][c] && grid[r][c].k === 'text') cells.push(grid[r][c]);
    let second = 0, first = 0;
    for (const x of cells) { const m = x.v.trim().match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-]\d{2,4}$/); if (m) { if (+m[1] > 12) first++; if (+m[2] > 12) second++; } }
    for (const x of cells) {
      const n = toNumber(x.v); if (n != null) { x.k = 'num'; x.v = n; continue; }
      const d = toDate(x.v, second > first); if (d != null) { x.k = 'date'; x.v = d; }
    }
  }
  const heads = Array.from({ length: width }, (_, c) => grid[head] && grid[head][c] ? grid[head][c].s.trim() : 'Column ' + colName(c));
  return { name, grid, head, heads, width };
}

function checkSheet(sh, opt = {}) {
  const K = { relaxed: 4.5, normal: 3, strict: 2 }[opt.strict || 'normal'];
  const { grid, head, heads, width } = sh, out = [], T = opt.tag || (r => `row ${r + 1}`), cap = s => s[0].toUpperCase() + s.slice(1), Ts = opt.tags || (a => `Rows ${a.map(r => r + 1).join(', ')}`); // how a row is named to the reader
  const add = (type, r, cols, title, detail, more) => out.push({ type, row: r + 1, cols, title, detail, rows: more || [r + 1] });
  const at = (r, c) => grid[r][c];
  const filled = x => x && x.v != null && x.k !== 'blank';

  const data = [], totals = [];
  for (let r = head + 1; r < grid.length; r++) {
    if (!grid[r].some(filled)) continue;
    const lab = grid[r].find(x => x && x.k === 'text');
    if (lab && /^\s*(grand\s*|sub\s*-?\s*)?total(s)?\b(?!\s*\w{3,}\s+\w)/i.test(lab.v) && grid[r].some(x => x && x.k === 'num')) totals.push(r); else data.push(r);
  }
  if (!data.length) return out;

  // What does each column hold?
  const cols = heads.map((h, c) => {
    const w = words(h), cells = data.map(r => at(r, c)).filter(filled), n = cells.length;
    const share = k => n ? cells.filter(x => x.k === k).length / n : 0;
    const idName = /\b(id|key|no|num|number|ref|reference|code|sku|invoice|order|barcode|serial|voucher)\b|#/.test(w) && !/amount|total|value|date|price|qty|quantity|cost|net|tax|vat|gst|number of|no of|count/.test(w);
    const label = idName || /\b(phone|mobile|tel|year|zip|postcode|pin|account|acct|month|week|day)\b/.test(w);
    const uniq = new Set(cells.map(x => String(x.v).trim().toLowerCase())).size;
    return { c, h, w, n, label, id: idName && n >= 5 && uniq / n >= .85, num: share('num') >= .7 && n >= 3, date: share('date') >= .7 && n >= 3, text: share('text') >= .7, uniq };
  });
  const nums = cols.filter(k => k.num && !k.label);
  const val = (r, c) => { const x = at(r, c); return x && x.k === 'num' ? x.v : null; };
  const same = (a, b) => Math.abs(a - b) <= Math.max(.015, Math.abs(b) * 1e-6);

  // 1. Error cells, and typed values sitting in a formula column
  for (let r = head + 1; r < grid.length; r++) for (let c = 0; c < width; c++) { const x = at(r, c); if (x && x.k === 'error') add('formula', r, [c], `${heads[c]} shows ${x.s}`, 'The formula in this cell is broken, so anything that uses it will be wrong too.'); }
  for (const { c, h } of cols) {
    const have = data.filter(r => filled(at(r, c))), f = have.filter(r => at(r, c).f);
    if (have.length >= 5 && f.length >= have.length * .75) for (const r of have) if (!at(r, c).f && at(r, c).k !== 'error') add('formula', r, [c], `${h} was typed in, not calculated`, `Every other row uses a formula here. This one holds the fixed value ${at(r, c).s}, so it won’t update.`);
  }

  // 2. Duplicates
  const norm = x => filled(x) ? (x.k === 'text' ? x.v.trim().toLowerCase() : String(x.v)) : '';
  const seen = new Map(), exact = new Set();
  for (const r of data) {
    const key = JSON.stringify(cols.map(k => norm(at(r, k.c))));
    if (grid[r].filter(filled).length < 2) continue;
    if (seen.has(key)) { exact.add(r); add('dup', r, cols.map(k => k.c), `${cap(T(r))} is an exact copy of ${T(seen.get(key))}`, 'Every column matches.', [seen.get(key) + 1, r + 1]); }
    else seen.set(key, r);
  }
  const ids = cols.filter(k => k.id), idDup = new Set();
  for (const { c, h } of ids) {
    const m = new Map();
    for (const r of data) { const v = norm(at(r, c)); if (!v || exact.has(r)) continue; if (m.has(v)) { idDup.add(r); add('dup', r, [c], `${h} ${at(r, c).s.trim()} is used twice`, `Also on ${T(m.get(v))}, with different details.`, [m.get(v) + 1, r + 1]); } else m.set(v, r); }
  }
  const rest = cols.filter(k => !k.id && k.n >= data.length * .5);
  if (ids.length && rest.length >= 3 && rest.some(k => k.num && !k.label) && rest.some(k => k.date)) {
    const m = new Map();
    for (const r of data) {
      if (exact.has(r) || idDup.has(r) || rest.some(k => !filled(at(r, k.c)))) continue;
      const key = JSON.stringify(rest.map(k => norm(at(r, k.c))));
      if (m.has(key)) add('dup', r, rest.map(k => k.c), `${cap(T(r))} looks like ${T(m.get(key))} entered again`, `Only ${ids.map(k => k.h).join(' and ')} differs. Everything else is the same.`, [m.get(key) + 1, r + 1]); else m.set(key, r);
    }
  }

  // 3. Row arithmetic: learn which columns add up or multiply, then flag rows that break the pattern
  const N = nums.slice(0, 24), sample = data.length > 400 ? data.filter((_, i) => i % Math.ceil(data.length / 400) === 0) : data;
  for (const t of N) {
    let best = null;
    const attempt = (parts, op) => {
      let n = 0, ok = 0, live = parts.map(() => 0);
      for (const r of sample) {
        const target = val(r, t.c), v = parts.map(p => val(r, p.c)); if (target == null || v.some(x => x == null)) continue;
        n++; v.forEach((x, i) => { if (op === '+' ? x !== 0 : x !== 1 && x !== 0) live[i]++; });
        if (same(target, op === '+' ? v.reduce((a, b) => a + b, 0) : v[0] * v[1])) ok++;
      }
      if (n < 5 || live.some(l => l < n * .5)) return;
      const share = ok / n; if (share >= .75 && (!best || share > best.share + 1e-9)) best = { parts, op, share };
    };
    const O = N.filter(k => k !== t);
    for (let i = 0; i < O.length; i++) for (let j = i + 1; j < O.length; j++) { attempt([O[i], O[j]], '+'); attempt([O[i], O[j]], '×'); }
    for (let i = 0; i < O.length; i++) for (let j = i + 2; j < O.length; j++) attempt(O.slice(i, j + 1), '+');
    if (!best) continue;
    const names = best.parts.length > 3 ? `${best.parts[0].h} to ${best.parts[best.parts.length - 1].h}` : best.parts.map(p => p.h).join(` ${best.op} `);
    for (const r of data) {
      const target = val(r, t.c), v = best.parts.map(p => val(r, p.c)); if (target == null || v.some(x => x == null)) continue;
      const want = best.op === '+' ? v.reduce((a, b) => a + b, 0) : v[0] * v[1];
      if (!same(target, want)) add('total', r, [t.c, ...best.parts.map(p => p.c)], `${t.h} is ${fmt(target)}, but should be ${fmt(want)}`, `${names} gives ${fmt(want)}. The difference is ${fmt(target - want)}.`);
    }
  }
  // Total rows against the rows above them
  let from = head;
  for (const r of totals) {
    for (const k of nums) {
      if (/price|rate|%|percent|average|avg|margin/.test(k.w)) continue;
      const x = val(r, k.c); if (x == null) continue;
      const sum = a => a.reduce((s, q) => s + (val(q, k.c) || 0), 0);
      const all = sum(data.filter(q => q < r)), part = sum(data.filter(q => q < r && q > from));
      if (!same(x, all) && !same(x, part)) { const want = from > head && !/grand/i.test(grid[r].find(y => y && y.k === 'text').v) ? part : all; add('total', r, [k.c], `The ${k.h} total is ${fmt(x)}, but the rows add up to ${fmt(want)}`, `The difference is ${fmt(x - want)}. Cells stored as text are left out of the sum.`); }
    }
    from = r;
  }

  // 4. Odd numbers and dates, one finding a row
  const odd = new Map(), mark = (r, c, title, detail) => odd.has(r) ? odd.get(r).push({ c, title, detail }) : odd.set(r, [{ c, title, detail }]);
  const quart = a => { a = [...a].sort((x, y) => x - y); const q = p => { const i = (a.length - 1) * p, l = Math.floor(i); return a[l] + (a[Math.min(l + 1, a.length - 1)] - a[l]) * (i - l); }; return [q(.25), q(.5), q(.75)]; };
  for (const { c, h } of nums) {
    const rows = data.filter(r => val(r, c) != null), v = rows.map(r => val(r, c)); if (v.length < 12) continue;
    const pos = v.filter(x => x > 0), neg = v.filter(x => x < 0).length;
    if (neg && neg <= v.length * .05 && pos.length >= v.length * .8) rows.forEach((r, i) => { if (v[i] < 0) mark(r, c, `${h} is negative: ${fmt(v[i])}`, `Nearly every other ${h} is above zero. It may be a refund, or a typing slip.`); });
    const log = pos.length >= v.length * .8, base = log ? pos.map(Math.log) : v, [a, , b] = quart(base), iq = b - a; if (!(iq > 0)) continue;
    const mid = quart(log ? pos : v)[1];
    rows.forEach((r, i) => {
      const x = v[i]; if (log && x <= 0) return;
      const y = log ? Math.log(x) : x, hi = y > b + K * iq * (log ? .75 : 1), lo = y < a - K * iq * (log ? .75 : 1);
      if (!hi && !lo) return;
      const times = log ? (hi ? x / mid : mid / x) : 0; if (log && times < 3) return;
      mark(r, c, `${h} is unusually ${hi ? 'high' : 'low'}: ${fmt(x)}`, log ? `That is about ${fmt(Math.round(times))} times ${hi ? 'higher' : 'lower'} than the typical ${h} of ${fmt(mid)}.` : `The typical ${h} is ${fmt(mid)}.`);
    });
  }
  for (const { c, h } of cols.filter(k => k.date)) {
    const rows = data.filter(r => at(r, c) && at(r, c).k === 'date'), v = rows.map(r => at(r, c).v); if (v.length < 8) continue;
    // Odd only if cut off from the rest by over a year of nothing, and few in number
    const o = [...v].sort((x, y) => x - y), [a, m, b] = quart(v), few = Math.max(2, v.length * .01); let i0 = o.findIndex(x => x >= m), i1 = i0, lo = -Infinity, hi = Infinity;
    for (; i0 > 0; i0--) if (o[i0] - o[i0 - 1] > 365) { if (i0 <= few) lo = o[i0]; break; }
    for (; i1 < o.length - 1; i1++) if (o[i1 + 1] - o[i1] > 365) { if (o.length - 1 - i1 <= few) hi = o[i1]; break; }
    rows.forEach((r, i) => { if (v[i] > hi || v[i] < lo) mark(r, c, `${h} is far from the others: ${dayText(v[i])}`, `Most dates here fall between ${dayText(a)} and ${dayText(b)}. Check the year.`); });
  }
  for (const [r, m] of odd) add('odd', r, m.map(x => x.c), m[0].title, m[0].detail + (m.length > 1 ? ` Also unusual on this row: ${m.slice(1).map(x => heads[x.c]).join(', ')}.` : ''));

  // 5. Missing values
  for (const { c, h, n, w } of cols) {
    if (/note|comment|remark|description 2|optional/.test(w)) continue;
    const gaps = data.filter(r => !filled(at(r, c))); if (!gaps.length || !n) continue;
    if (n < data.length * .5) { add('missing', gaps[0], [c], `${h} is mostly blank: ${fmt(gaps.length)} of ${fmt(data.length)} rows`, 'It may be optional. If not, avoid using it in a dashboard, because totals and averages would cover only some rows.', gaps.map(r => r + 1)); continue; }
    if (gaps.length > 10) add('missing', gaps[0], [c], `${h} is blank on ${gaps.length} rows`, `${Ts(gaps.slice(0, 12))}${gaps.length > 12 ? ' and more' : ''}.`, gaps.map(r => r + 1));
    else for (const r of gaps) add('missing', r, [c], `${h} is blank`, `${n} of ${data.length} rows have it filled in.`);
  }

  // 6. Wrong kind of value
  for (const { c, h, num, date, label } of cols) if ((num && !label) || date) for (const r of data) {
    const x = at(r, c); if (!filled(x) || x.k === 'error' || x.k === (num ? 'num' : 'date')) continue;
    if (num && x.k === 'text' && toNumber(x.v) != null) add('format', r, [c], `${h} “${x.s.trim()}” is stored as text`, 'It looks like a number, but Excel leaves it out of sums.');
    else if (date && x.k === 'text' && toDate(x.v) != null) add('format', r, [c], `${h} “${x.s.trim()}” is stored as text`, 'It looks like a date, but Excel can’t sort or filter it as one.');
    else add('format', r, [c], `${h} holds “${x.s.trim().slice(0, 40)}”`, `The other rows hold ${num ? 'numbers' : 'dates'} here.`);
  }

  // 7. Same name written differently
  for (const { c, h, text, uniq, n } of cols) {
    if (!text || n < 5 || uniq > n * .8) continue;
    const g = new Map();
    for (const r of data) { const x = at(r, c); if (!x || x.k !== 'text') continue; const key = x.v.toLowerCase().normalize('NFKD').replace(/[^\p{L}\p{N}+#]/gu, ''); if (!key) continue; if (!g.has(key)) g.set(key, new Map()); const m = g.get(key); m.has(x.v) ? m.get(x.v).push(r) : m.set(x.v, [r]); }
    for (const m of g.values()) if (m.size > 1) {
      const [main, ...others] = [...m].sort((a, b) => b[1].length - a[1].length);
      for (const [v, rows] of others) add('spelling', rows[0], [c], v.trim() === main[0].trim() ? `${h} “${v.trim()}” has extra spaces` : `${h} “${v.trim()}” is usually “${main[0].trim()}”`, `Filters and pivot tables will count them as two different names.${rows.length > 1 ? ` On ${rows.length} rows.` : ''}`, rows.map(r => r + 1));
    }
  }
  const order = TYPES.map(t => t[0]);
  return out.sort((a, b) => order.indexOf(a.type) - order.indexOf(b.type) || a.row - b.row);
}
if (typeof module !== 'undefined') module.exports = { TYPES, readBook, checkSheet, toNumber, toDate, colName };
