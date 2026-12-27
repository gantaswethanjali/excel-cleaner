// Cleaning rules. No page code in here. Needs engine.js (toNumber, toDate, readSheet, checkSheet).
// openFile(XLSX, bytes, name) -> [sheet]; cleanSheet(sheet, options) -> result
const has = x => x && x.v != null && x.k !== 'blank' && x.k !== 'error';
const MON = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
const pad2 = n => String(n).padStart(2, '0');

function openFile(XLSX, bytes, name) {
  let wb;
  if (/\.(csv|tsv|txt)$/i.test(name)) {
    let text = new TextDecoder('utf-8').decode(bytes);
    if (text.includes('\uFFFD')) text = new TextDecoder('windows-1252').decode(bytes);
    wb = XLSX.read(text, { type: 'string', raw: true, dense: true });
  } else wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellFormula: true, cellHTML: false, dense: true });
  const out = wb.SheetNames.map(n => readSheet(XLSX, wb.Sheets[n], n, false)).filter(s => s && s.grid.length)
    .map(s => { const t = findTable(s.grid, s.width); return t && { name: s.name, grid: s.grid, width: s.width, auto: t }; }).filter(Boolean);
  out.noTable = wb.SheetNames.filter(n => !out.some(s => s.name === n)); return out;
}

// Text date, with or without a time -> Excel day number
function parseDate(text, monthFirst) {
  let s = text.trim(), day = 0;
  const m = s.match(/[T ,]+(\d{1,2}):(\d\d)(?::(\d\d)(?:\.\d+)?)?\s*(am|pm)?\s*Z?$/i);
  if (m) { let h = +m[1]; if (m[4]) h = h % 12 + (/pm/i.test(m[4]) ? 12 : 0); day = (h * 3600 + m[2] * 60 + +(m[3] || 0)) / 86400; s = s.slice(0, m.index); }
  const us = s.match(/^([a-z]{3})[a-z]*\.? (\d{1,2}),? (\d{4})$/i); if (us) s = `${us[2]} ${us[1]} ${us[3]}`;
  const d = toDate(s, monthFirst); return d == null ? null : d + day;
}
function niceDate(x) {
  const D = new Date(Math.round((x.v - 25569) * 864e5)), t = x.v % 1 > 1e-6, day = x.v < 1 ? '' : `${pad2(D.getUTCDate())}-${MON[D.getUTCMonth()]}-${D.getUTCFullYear()}`;
  const y = { k: 'date', v: x.v, f: x.f, z: x.v < 1 ? 'hh:mm' : t ? 'dd-mmm-yyyy hh:mm' : 'dd-mmm-yyyy', s: (day + (t ? ` ${pad2(D.getUTCHours())}:${pad2(D.getUTCMinutes())}` : '')).trim() }; y.nice = y; return y;
}
// ---- Unwanted characters. The rule: remove only what can never be part of a real value. ----
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', rsquo: "'", lsquo: "'", rdquo: '"', ldquo: '"', ndash: '-', mdash: '-', hellip: '...', eacute: 'é', copy: '©', reg: '®', pound: '£', euro: '€' };
const W1252 = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ';
// “CafÃ©” -> “Café”: text saved one way and opened another. Changed only if the bytes decode perfectly.
function mend(s) {
  if (!/[ÃÂâà][\u0080-\u00ff€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]/.test(s)) return s;
  const b = []; for (const ch of s) { const n = ch.codePointAt(0), i = W1252.indexOf(ch); if (i >= 0) b.push(128 + i); else if (n < 256) b.push(n); else return s; }
  try { return new TextDecoder('utf-8', { fatal: true }).decode(new Uint8Array(b)); } catch { return s; }
}
// Every kind of blank, seen or unseen, becomes one ordinary space, and none is left at the ends
const JOINED = /[\u0600-\u0dff\ud83c-\ud83e]/; // scripts and emoji that need the two joiner characters inside a word
function oneSpace(v) {
  let s = v.replace(/[\u180e\u2800\u3164\u115f\u1160\uffa0]/g, ' ').replace(/[\u200b\u200e\u200f\u2060\ufeff\u00ad]/g, '');
  if (!JOINED.test(s)) s = s.replace(/[\u200c\u200d]/g, '');
  return s.split(/\s+/).map(t => t.replace(/^[\u200c\u200d]+|[\u200c\u200d]+$/g, '')).filter(Boolean).join(' ');
}
function stripChars(v) {
  let s = mend(v);
  s = s.replace(/&(?:#(\d{1,6})|#x([\da-f]{1,5})|([a-z]{2,8}));/gi, (m, d, x, n) => { const c = d ? +d : x ? parseInt(x, 16) : 0; return n ? ENT[n.toLowerCase()] ?? m : c > 31 && c < 0x110000 ? String.fromCodePoint(c) : m; });
  s = s.replace(/<\/?(?:br|p|b|i|u|em|strong|span|div|font|a|li|ul|ol|td|tr|h[1-6])(?:\s[^<>]*)?\/?>/gi, ' ');
  s = s.replace(/_x000d_/gi, ' ').replace(/[\u0000-\u0008\u000e-\u001f\u007f-\u009f\u00ad\u200b\u200e\u200f\u2028\u2029\u202a-\u202e\u2060\u2066-\u2069\ufeff]/g, m => m === '\u2028' || m === '\u2029' ? ' ' : '');
  if (!/[\u0600-\u0dff\u200d\ud83c-\ud83e]/.test(s)) s = s.replace(/\u200c/g, ''); // needed inside Telugu, Hindi, Arabic and others
  s = s.replace(/[\uff01-\uff5e]/g, m => String.fromCharCode(m.charCodeAt(0) - 0xfee0)).replace(/[‘’‛]/g, "'").replace(/[“”‟]/g, '"');
  s = oneSpace(s);
  const q = s.match(/^(["'`])(.*)\1$/); if (q && q[2] && !q[2].includes(q[1])) s = q[2].trim(); else if (/^'(?=[\p{L}\d])[^']*$/u.test(s) && !/^'(\d0s|n|til|em|cause)\b/i.test(s)) s = s.slice(1);
  return s;
}
// Stray symbols round a word, such as **Pune** or Delhi;; . Not used on emails, phones, IDs or long notes.
function trimEdges(s, known) {
  const m = s.match(/^([^\p{L}\p{N}]*)(.*?)([^\p{L}\p{N}]*)$/su); if (!m || (m[2].match(/\p{L}/gu) || []).length < 3 || !(m[1] || m[3])) return s;
  const sure = /^(?:[*~^|`;\\\s]|([#@$!%&_?,=+<>:.\-])\1+)*$/, junk = /^[*~^|`;\\#@$!%&_?,=+<>:.\-\s]*$/, core = m[2].trim();
  if (known.has(core.toLowerCase()) && junk.test(m[1]) && junk.test(m[3])) return core;
  return (sure.test(m[1]) ? '' : m[1]) + core + (sure.test(m[3]) && !/\.{3}$/.test(m[3]) ? '' : m[3]);
}
const dateLike = s => /\d/.test(s) && s.length < 32 && (parseDate(s, false) != null || parseDate(s, true) != null);
const kindOf = x => !x ? '' : x.k === 'text' && x.kv === x.v ? x.kk : x.k === 'text' ? (x.kv = x.v, x.kk = kindRaw(x)) : kindRaw(x); // remembers the answer: this is the slow part
// Words people type to mean “nothing here”. NA and None can be real values, so they count only beside a clearer sign.
const NULLS = /^(null|\(null\)|n\/a|#n\/a|n\.a\.?|nan|undefined|unknown|unk|not known|not available|not applicable|not provided|not specified|not given|no data|tbc|tbd|to be confirmed|missing|blank|empty|\?+|-+|—|–)$/i, MAYBE = /^(na|none|nil)$/i;
const kindRaw = x => x && x.k === 'text' && NULLS.test(x.v.trim()) ? '' : !has(x) ? '' : x.k === 'num' ? 'n' : x.k === 'date' ? 'd' : x.k !== 'text' || !x.v.trim() ? (x.k === 'bool' ? 't' : '') : dateLike(x.v) ? 'd' : toNumber(x.v) != null ? 'n' : 't';

function usualKinds(kinds, rows, width) {
  const lower = rows.slice(rows.length >> 1), u = [];
  for (let c = 0; c < width; c++) { const n = {}; let t = 0; for (const r of lower) { const k = kinds[r][c]; if (k) { n[k] = (n[k] || 0) + 1; t++; } } const b = Object.keys(n).sort((a, b) => n[b] - n[a])[0]; if (t && n[b] >= t * .8) u[c] = b; }
  return u;
}
function findTable(grid, width) {
  const kinds = grid.map(r => Array.from({ length: width }, (_, c) => kindOf(r[c]))), filled = kinds.map(r => r.filter(Boolean).length);
  const most = filled.reduce((a, b) => Math.max(a, b), 0), need = Math.max(Math.min(2, most), most * .4);
  const dense = grid.map((_, r) => r).filter(r => filled[r] >= need); if (!most || dense.length < 2) return null;
  let head = dense[0];
  for (const r of dense.slice(0, 5)) if (kinds[r].filter(k => k === 't').length >= filled[r] * .7) { head = r; break; }
  const body = dense.filter(r => r > head); if (!body.length) return null;
  const usual = usualKinds(kinds, body, width), vals = [...usual.keys()].filter(c => usual[c] === 'n' || usual[c] === 'd');
  const info = r => {
    if ((usual[0] === 'n' || usual[0] === 'd') && kinds[r][0] === 't') return !/^\s*(grand|sub|total)/i.test(grid[r][0].v);
    const h = vals.filter(c => kinds[r][c]); return h.length >= 2 && h.filter(c => kinds[r][c] === 't').length > h.length * .5; // words where the data has numbers or dates
  };
  for (let r = body[0] - 1; r > head; r--) if (filled[r] >= 2 && !info(r)) body.unshift(r); // a mostly empty first row is still a row
  let i = 0; while (i < body.length - 1 && info(body[i])) i++;
  let first = body[i], last = body[body.length - 1]; while (last + 1 < grid.length && filled[last + 1] >= 2) last++;
  const h = vals.filter(c => kinds[head][c]), year = c => { const y = parseInt(grid[head][c].s, 10); return y >= 1900 && y <= 2100; };
  if (h.length && !h.every(year) && h.filter(c => kinds[head][c] === usual[c]).length >= vals.length * .6) { first = head; head = -1; }
  let score = 0; for (let r = first; r <= last; r++) for (const k of kinds[r]) score += k === 't' ? 1 : k ? 3 : 0;
  return { head, first, last, score };
}

const ORDER = TYPES.map(t => t[0]);
const ID = /\b(id|key|no|num|number|code|ref|reference|invoice|barcode|sku)\b|#/, NOT_ID = /date|amount|total|value|price|qty|quantity|number of|no of|cost|net|tax|vat|gst/;
const KEEP_TEXT = /\b(phone|mobile|tel|telephone|whatsapp|zip|postcode|pincode|postal|account|iban)\b/;
const COUNTER = /^((s|sr|sl|serial|row) ?(no|num|number|id)?|#|index|row)$/;
const TOTAL = /^\s*(grand\s*|sub\s*-?\s*)?totals?\s*([:\-–].*|(for|of|sales|amount|\d).*)?$/i;

const heads0 = (src, head, W) => Array.from({ length: W }, (_, c) => { const x = head >= 0 && src[head] && src[head][c]; return x && x.s ? x.s : 'Column ' + colName(c); });

function cleanSheet(sheet, o = {}) {
  const opt = { dates: 'auto', id: 'auto', skip: 'auto', blanks: 'Unknown', spelling: true, copies: true, chars: true, fill: false, mail: false, same: false, aside: false, gaps: '', back: new Set(), ...o };
  const { head, first, last } = o.range || sheet.auto, src = sheet.grid, log = [], changed = new Map(), W = sheet.width;
  const note = (n, text) => n && log.push({ n, text }), many = (n, w) => `${n.toLocaleString('en-GB')} ${w}${n === 1 ? '' : 's'}`;
  const was = (r, c, old) => { const k = r + ':' + c; if (!changed.has(k)) changed.set(k, old); };
  const rows = [], removed = []; let empty = 0;
  for (let r = first; r <= last; r++) (src[r] || []).some(has) ? rows.push(r) : empty++;
  const G = []; for (const r of rows) G[r] = Array.from({ length: W }, (_, c) => { const x = src[r][c]; return x && x.v != null ? x : undefined; }); // shared with the original, so never edit a cell in place
  const usual = usualKinds(Object.fromEntries(rows.map(r => [r, G[r].map(kindOf)])), rows, W), w = heads0(src, head, W).map(words);

  // Column names
  const heads = []; let renamed = 0;
  for (let c = 0; c < W; c++) {
    const x = head >= 0 && src[head] ? src[head][c] : null, raw = x && x.v != null ? x.s : '';
    let n = stripChars(String(raw)); if (!n) n = usual[c] === 'd' && !heads.includes('Date') ? 'Date' : 'Column ' + colName(c);
    const base = n; let k = 2; while (heads.includes(n)) n = `${base} (${k++})`;
    heads.push(n); if (n !== raw && rows.some(r => has(G[r][c]))) renamed++;
  }
  const cols = heads.map((_, c) => c).filter(c => rows.some(r => G[r][c]) && heads[c] !== 'Data issues'); // that column is this tool’s own, and is written afresh
  note(renamed, `${many(renamed, 'column name')} tidied or filled in`);
  note(empty, `${many(empty, 'empty row')} removed`);
  const lost = heads.map((_, c) => c).filter(c => !cols.includes(c)).length; note(lost, `${many(lost, 'empty column')} removed`);

  // Unwanted characters first, then spaces
  let sp = 0, nch = 0;
  if (opt.chars) for (const c of cols) {
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text'); if (!t.length) continue;
    const one = oneSpace, now = new Map(t.map(r => [r, stripChars(G[r][c].v)]));
    const edges = !/\b(e ?mail|url|link|website|web|handle|phone|mobile|tel|note|notes|comment|comments|remark|remarks|description|address|grade|password)\b/.test(w[c]) && !(ID.test(w[c]) && !NOT_ID.test(w[c])) && [...now.values()].reduce((a, s) => a + s.length, 0) / t.length < 40;
    const known = new Set(edges ? [...now.values()].map(s => s.toLowerCase()) : []);
    for (const r of t) { const v = G[r][c].v; let s = now.get(r); if (edges && s && !NULLS.test(s)) s = trimEdges(s, known); if (s === one(v)) continue; was(r, c, v); nch++; G[r][c] = s ? { k: 'text', v: s, s, f: G[r][c].f } : undefined; }
  }
  note(nch, `${many(nch, 'cell')} with unwanted characters cleaned`);
  for (const r of rows) for (const c of cols) { const x = G[r][c]; if (!x || x.k !== 'text') continue; const t = oneSpace(x.v); if (t !== x.v) { was(r, c, x.v); sp++; G[r][c] = t ? { k: 'text', v: t, s: t, f: x.f } : undefined; } }
  note(sp, `${many(sp, 'cell')} with extra spaces fixed`);

  // NULL, N/A and similar become real blanks, so every kind of “missing” is treated the same
  let nz = 0;
  for (const c of cols) {
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text'), sure = t.some(r => NULLS.test(G[r][c].v)) || usual[c] === 'n' || usual[c] === 'd';
    for (const r of t) if (NULLS.test(G[r][c].v) || (sure && MAYBE.test(G[r][c].v))) { was(r, c, G[r][c].v); G[r][c] = undefined; nz++; }
  }
  note(nz, `${many(nz, 'cell')} holding words like NULL or N/A treated as blank`);

  // Yes / Y / 1 / TRUE in one column are one answer. A column of only 1 and 0 is left alone.
  let nf1 = 0; const YES = /^(yes|y|true|t|1)$/i, NO = /^(no|n|false|f|0)$/i, flagCol = new Set();
  if (opt.spelling) for (const c of cols) {
    const v = rows.filter(r => has(G[r][c])), s = r => G[r][c].k === 'bool' ? (G[r][c].v ? 'true' : 'false') : String(G[r][c].v), forms = new Set(v.map(s));
    if (/\b(gender|sex)\b/.test(w[c]) && v.length && v.every(r => /^(m|male|f|female|other|o)$/i.test(s(r))) && forms.size > new Set(v.map(r => s(r)[0].toLowerCase())).size) { flagCol.add(c); for (const r of v) { const t = { m: 'Male', f: 'Female', o: 'Other' }[s(r)[0].toLowerCase()]; if (s(r) !== t) { was(r, c, s(r)); G[r][c] = { k: 'text', v: t, s: t }; nf1++; } } continue; }
    if (v.length < 2 || !v.every(r => YES.test(s(r)) || NO.test(s(r))) || ![...forms].some(f => /[a-z]/i.test(f)) || new Set(v.map(r => (YES.test(s(r)) ? 'y' : 'n'))).size === forms.size) { if (forms.size > 1 && v.every(r => YES.test(s(r)) || NO.test(s(r))) && [...forms].some(f => /[a-z]/i.test(f))) flagCol.add(c); continue; }
    flagCol.add(c); for (const r of v) { const t = YES.test(s(r)) ? 'Yes' : 'No'; if (G[r][c].k !== 'text' || G[r][c].v !== t) { was(r, c, s(r)); G[r][c] = { k: 'text', v: t, s: t }; nf1++; } }
  }
  note(nf1, `${many(nf1, 'answer')} like Y, 1 or TRUE written one way`);

  // Codes: same capitals, and the same punctuation when it is clearly the same code (SUP-02 and SUP02)
  let nCode = 0;
  if (opt.spelling) for (const c of cols) if (ID.test(w[c]) && !NOT_ID.test(w[c]) && !KEEP_TEXT.test(w[c])) {
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text' && /^[a-z]{1,6}[ \-_/.]?\d+[a-z]?$/i.test(G[r][c].v)); if (t.length < 3 || t.length < rows.filter(r => has(G[r][c])).length * .8) continue;
    const up = t.filter(r => G[r][c].v === G[r][c].v.toUpperCase()).length, low = t.filter(r => G[r][c].v === G[r][c].v.toLowerCase()).length, fix = up >= low ? v => v.toUpperCase() : v => v.toLowerCase();
    if (Math.max(up, low) < t.length * .6) continue;
    const sepOf = v => (v.match(/^[a-z]+([ \-_/.]?)\d/i) || [])[1] ?? '', n = {}; for (const r of t) { const k = sepOf(G[r][c].v); n[k] = (n[k] || 0) + 1; } const top = Object.keys(n).sort((a, b) => n[b] - n[a])[0], sure = n[top] >= t.length * .6;
    for (const r of t) { const v = G[r][c].v; let x = fix(v); if (sure && sepOf(v) !== top) x = x.replace(/^([a-z]+)[ \-_/.]?(?=\d)/i, (m, a) => a + top); if (x !== v) { was(r, c, v); G[r][c] = { k: 'text', v: x, s: x }; nCode++; } }
  }
  note(nCode, `${many(nCode, 'code')} written in the same style as the rest`);

  // What each column is for
  let serial = -1, id = -1, best = 0; const cat = [], ids = [];
  for (const c of cols) {
    const v = rows.map(r => G[r][c]).filter(has); if (!v.length) continue;
    const uniq = new Set(v.map(x => String(x.v).toLowerCase())).size, num = v.map(x => x.k === 'num' ? x.v : x.k === 'text' ? toNumber(x.v) : null);
    const counts = c === cols[0] && v.length > 2 && (num[0] === 0 || num[0] === 1) && num.slice(1).filter((x, i) => x != null && x - num[i] === 1).length > (num.length - 1) * .9;
    if (opt.skip === 'auto' && serial < 0 && (counts || COUNTER.test(w[c]))) serial = c;
    else if (ID.test(w[c]) && !NOT_ID.test(w[c])) { ids.push(c); if (uniq >= v.length * .9 && v.length >= rows.length * .8 && (id < 0 || uniq / v.length > best)) { id = c; best = uniq / v.length; } }
    else if (v.filter(x => kindOf(x) === 't').length > v.length * .8 && uniq <= Math.min(50, v.length * .5)) cat.push(c);
  }

  // No single column? Try two together, such as order number + line number
  let autoIds = serial >= 0 && ID.test(w[serial]) && !COUNTER.test(w[serial]) ? [serial] : id >= 0 ? [id] : serial >= 0 ? [serial] : [];
  const pair = (a, b, list) => { const s = new Set(); let n = 0; for (const r of list) { const x = G[r][a], y = G[r][b]; if (!has(x) || !has(y)) return 0; n++; s.add(x.v + '\u0001' + y.v); } return n ? s.size / n : 0; };
  if (!autoIds.length && ids.length > 1 && rows.length > 4) {
    const few = rows.slice(0, 3000), LINE = /\b(line|item|seq|sequence|position|pos)\b/; let top = 0;
    for (let i = 0; i < Math.min(ids.length, 12); i++) for (let j = i + 1; j < Math.min(ids.length, 12); j++) {
      const a = ids[i], b = ids[j]; if (pair(a, b, few) < .99) continue;
      const u = pair(a, b, rows); if (u < .995) continue;
      const score = u + (LINE.test(w[a]) || LINE.test(w[b]) ? .01 : 0); if (score > top) { top = score; autoIds = [a, b]; }
    }
  }
  // A first column named as an ID still counts when it has some repeats, so they can be shown
  if (!autoIds.length && ids[0] === cols[0] && ids.length) { const v = rows.map(r => G[r][ids[0]]).filter(has); if (v.length >= rows.length * .8 && new Set(v.map(x => String(x.v).toLowerCase())).size >= v.length * .7) { autoIds = [ids[0]]; id = ids[0]; } }
  if (opt.skip !== 'auto') serial = +opt.skip;
  const newId = opt.id === 'new', keys = opt.id === 'auto' ? autoIds : newId || opt.id === 'none' ? [] : [...new Set(String(opt.id).split('+').map(Number))], isKey = c => keys.includes(c);
  if (!keys.includes(id)) id = -1;
  for (const c of keys) if (cat.includes(c)) cat.splice(cat.indexOf(c), 1); // never write “Unknown” into an ID

  // “12 kg” in a column where every unit is kg
  let nu = 0; const unitOf = [];
  for (const c of cols) {
    if (isKey(c) || c === serial || KEEP_TEXT.test(w[c]) || (ID.test(w[c]) && !NOT_ID.test(w[c]))) continue;
    const RX = /^([-+]?\d[\d,]*(?:\.\d+)?)\s*(kgs?|g|gm|gms|lbs?|oz|km|kms|cm|mm|m|ft|mi|miles|pcs?|pieces?|units?|nos?|items?|boxes|packs?|hrs?|hours?|mins?|minutes?|days?|years?|yrs?|sqft|sq ft|litres?|liters?|ml|°c)\.?$/i;
    const v = rows.filter(r => has(G[r][c])), hit = v.filter(r => G[r][c].k === 'text' && RX.test(G[r][c].v)), u = new Set(hit.map(r => G[r][c].v.match(RX)[2].toLowerCase().replace(/(?<=..)s$/, '')));
    if (!hit.length || u.size > 1 || v.length - hit.length - v.filter(r => G[r][c].k === 'num' || (G[r][c].k === 'text' && toNumber(G[r][c].v) != null)).length > Math.max(1, v.length * .05)) continue;
    for (const r of hit) { const old = G[r][c].v, n = toNumber(old.match(RX)[1]); if (n == null) continue; was(r, c, old); G[r][c] = { k: 'num', v: n, s: fmt(n) }; nu++; }
    unitOf.push(`${heads[c]} is in ${[...u][0]}`);
  }
  note(nu, `${many(nu, 'number')} had the unit taken off so ${nu === 1 ? 'it' : 'they'} can be added up (${unitOf.join(', ')})`);

  // Phones: punctuation follows the most common style. Digits are never added or removed.
  let ntel = 0;
  if (opt.chars) for (const c of cols) if (/\b(phone|mobile|tel|telephone|whatsapp)\b/.test(w[c])) {
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text' && /^[+\d][\d\s().\-\/]*$|^\([\d\s().\-\/]*$/.test(G[r][c].v)), D = v => v.replace(/\D/g, ''), sh = {}; for (const r of t) { const k = G[r][c].v.replace(/\d/g, '9'); sh[k] = (sh[k] || 0) + 1; }
    const top = Object.keys(sh).sort((a, b) => sh[b] - sh[a])[0]; if (!top || sh[top] < t.length * .5) continue;
    for (const r of t) { const v = G[r][c].v, d = D(v); if (v.replace(/\d/g, '9') === top || d.length !== D(top).length || (v[0] === '+') !== (top[0] === '+')) continue; let i = 0; const s = top.replace(/9/g, () => d[i++]); was(r, c, v); G[r][c] = { k: 'text', v: s, s }; ntel++; }
  }
  note(ntel, `${many(ntel, 'phone number')} put in the same style as the rest`);

  // Numbers kept as text. Codes, phone numbers and very long numbers stay as they are.
  let nn = 0, np = 0; const pctCol = new Set();
  for (const c of cols) {
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text'), all = rows.filter(r => has(G[r][c])).length; if (!t.length || usual[c] === 'd') continue;
    if (KEEP_TEXT.test(w[c]) || (c !== serial && isKey(c)) || (c !== serial && ID.test(w[c]) && !NOT_ID.test(w[c])) || t.some(r => /^\+|^0\d|\d{16}/.test(G[r][c].v))) continue;
    const ok = t.filter(r => toNumber(G[r][c].v) != null); // A price, cost or quantity is a number even if several cells hold words. Sizes like 46, 48, M, L are not, and stay as text.
    const measure = /\b(price|cost|amount|total|qty|quantity|salary|wage|pay|revenue|sales|profit|balance|budget|fee|fees|tax|vat|gst|discount|rate|score|marks|weight|height|age|stock|units|value|percent|percentage|bill|income|expense|debit|credit|temperature|distance|duration|hours|days|count)\b/.test(w[c]) || ok.filter(r => /[.,₹$£€%]/.test(G[r][c].v)).length >= ok.length * .5;
    if (!ok.length || flagCol.has(c) || t.length - ok.length > (measure ? all * .4 : Math.max(1, all * .05))) continue;
    // 50% beside plain 50 means the column counts in whole percents, so 50% must become 50, not 0.5
    const signs = ok.filter(r => /%$/.test(G[r][c].v)).length, plain = rows.filter(r => G[r][c] && (G[r][c].k === 'num' ? !/%/.test(G[r][c].z || '') && Math.abs(G[r][c].v) > 1 : G[r][c].k === 'text' && !/%$/.test(G[r][c].v) && Math.abs(toNumber(G[r][c].v) || 0) > 1)).length;
    if (signs && plain >= signs * .5) {
      pctCol.add(c);
      for (const r of rows) { const x = G[r][c]; if (x && ((x.k === 'text' && /%$/.test(x.v) && toNumber(x.v) != null) || (x.k === 'num' && /%/.test(x.z || '')))) { const v = +((x.k === 'text' ? toNumber(x.v) : x.v) * 100).toPrecision(12); was(r, c, x.s); G[r][c] = { k: 'num', v, s: fmt(v) }; np++; } }
    }
    for (const r of ok) { const x = G[r][c]; if (x.k !== 'text') continue; const pct = /%$/.test(x.v), v = +toNumber(x.v).toPrecision(15); was(r, c, x.v); G[r][c] = { k: 'num', v, s: pct ? x.v : String(v), z: pct ? '0.##%' : undefined }; nn++; }
  }
  note(np, `${many(np, 'percentage')} put on one scale, so 50% and 50 are both 50`);
  note(nn, `${many(nn, 'number')} stored as text turned into real numbers`);

  // Dates kept as text
  const dc = cols.filter(c => { const v = rows.map(r => G[r][c]).filter(has); return v.length && v.filter(x => kindOf(x) === 'd').length >= v.length * .6; });
  // Each separator votes by itself: a file can hold 25/01/2024 from one system and 01-25-2024 from another
  const votes = {}, SHORT = /^(\d{1,2})([/.\-])(\d{1,2})[/.\-](?:\d{4}|\d{2})\b/;
  for (const c of dc) for (const r of rows) { const x = G[r][c], m = x && x.k === 'text' && x.v.match(SHORT); if (m) { const v = votes[m[2]] = votes[m[2]] || { day: 0, mon: 0, open: 0 }; +m[1] > 12 ? v.day++ : +m[3] > 12 ? v.mon++ : v.open++; } }
  const seps = Object.entries(votes), sumV = k => seps.reduce((a, e) => a + e[1][k], 0), overall = sumV('mon') > sumV('day'), forced = opt.dates !== 'auto';
  const firstIsMonth = p => forced ? opt.dates === 'month' : votes[p].day + votes[p].mon ? votes[p].mon > votes[p].day : overall;
  const monthFirst = forced ? opt.dates === 'month' : overall, dateNote = seps.some(e => e[1].day && e[1].mon && e[1].open) ? 'mixed' : seps.some(e => e[1].open) && !sumV('day') && !sumV('mon') ? 'unclear' : '';
  let nd = 0;
  for (const c of dc) for (const r of rows) {
    const x = G[r][c]; if (!x || x.k !== 'text') continue;
    const m = x.v.match(SHORT), mf = m ? (+m[1] > 12 ? false : +m[3] > 12 ? true : firstIsMonth(m[2])) : monthFirst, d = parseDate(x.v, mf);
    if (d != null) { was(r, c, x.v); G[r][c] = { k: 'date', v: d }; nd++; }
  }
  // A bare number among dates is Excel's own way of storing a date
  for (const c of dc) for (const r of rows) { const x = G[r][c]; if (!x) continue; const v = x.k === 'num' ? x.v : x.k === 'text' && /^\d{5}(\.\d+)?$/.test(x.v) ? +x.v : 0; if (v > 14000 && v < 73000) { was(r, c, x.s); G[r][c] = { k: 'date', v }; nd++; } }
  const nOpen = sumV('open'), how = seps.map(([p, v]) => [p, firstIsMonth(p) ? 'month' : 'day']), oneWay = new Set(how.map(h => h[1])).size < 2;
  for (const c of cols) for (const r of rows) { const x = G[r][c]; if (x && x.k === 'date') G[r][c] = x.nice || (x.nice = niceDate(x)); }
  note(nd, `${many(nd, 'date')} stored as text turned into real dates${!how.length ? '' : oneWay ? `, read ${how[0][1]} first` : `: ${how.map(h => `“${h[0]}” dates read ${h[1]} first`).join(', ')}`}`);
  note(how.length && !oneWay ? nOpen : 0, `${many(nOpen, 'date')} like 04-07-2024 could be read two ways, so the pattern of the other dates with the same separator was followed`);

  // One way of writing each name: capitals, spaces and hyphens
  let ns = 0; const set1 = (r, c, v) => { was(r, c, G[r][c].v); G[r][c] = { k: 'text', v, s: v }; ns++; }, MONEY = { 'inr': 'INR', '₹': 'INR', 'rs': 'INR', 'rs.': 'INR', 'rupees': 'INR', '€': 'EUR', 'euro': 'EUR', '£': 'GBP', 'us$': 'USD', 'usd': 'USD', 'eur': 'EUR', 'gbp': 'GBP', 'aed': 'AED' };
  if (opt.spelling) for (const c of cols) {
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text'); if (!t.length || isKey(c) || c === serial || usual[c] === 'n' || usual[c] === 'd') continue;
    if (/\be ?mail\b/.test(w[c])) { for (const r of t) if (G[r][c].v.includes('@') && G[r][c].v !== G[r][c].v.toLowerCase()) set1(r, c, G[r][c].v.toLowerCase()); continue; }
    if (/\bcurrency\b/.test(w[c])) { for (const r of t) { const m = MONEY[G[r][c].v.toLowerCase()]; if (m && m !== G[r][c].v) set1(r, c, m); } continue; }
    const uniq = new Set(t.map(r => G[r][c].v.toLowerCase())).size, isCat = cat.includes(c); if (!isCat && (uniq > t.length * .5 || ID.test(w[c]))) continue;
    const keyOf = v => { const k = v.toLowerCase(); return isCat && !/\d/.test(k) ? k.replace(/[\s\-_.]/g, '') || k : k; }, g = new Map();
    for (const r of t) { const v = G[r][c].v, k = keyOf(v); if (!g.has(k)) g.set(k, new Map()); g.get(k).set(v, (g.get(k).get(v) || 0) + 1); }
    const neat = s => /^[A-Z][a-z]+([ -][A-Z][a-z]+)*$/.test(s), plain = s => s === s.toLowerCase() || s === s.toUpperCase(), best = new Map();
    for (const [k, m] of g) if (m.size > 1) { const all = [...m.values()].reduce((a, b) => a + b, 0), l = [...m].sort((a, b) => b[1] - a[1] || plain(a[0]) - plain(b[0])); best.set(k, (l.find(e => neat(e[0]) && e[1] >= all * .1) || l[0])[0]); }
    for (const r of t) { const b = best.get(keyOf(G[r][c].v)); if (b && b !== G[r][c].v) set1(r, c, b); }
  }
  note(ns, `${many(ns, 'name')} written differently made the same`);

  // Names typed in ALL CAPS or all small letters, where most of the column uses normal capitals
  let ncap = 0; const SMALL = /^(of|and|the|for|in|on|at|to|with|by|de|la|van|von|bin|al)$/i, WORDS = { 'wi-fi': 'Wi-Fi', wifi: 'WiFi' };
  if (opt.spelling) for (const c of cols) {
    if (usual[c] === 'n' || usual[c] === 'd' || flagCol.has(c) || ID.test(w[c]) || /\b(e ?mail|url|link|website|user ?name|password|currency|note|notes|comment|comments|remark|remarks|description|code|unit|size|symbol|ticker|model)\b/.test(w[c])) continue;
    const t = rows.filter(r => G[r][c] && G[r][c].k === 'text' && /[a-z]{2}/i.test(G[r][c].v)), V = r => G[r][c].v, caps = v => { if (v.includes(' ') && v === v.toUpperCase() && !/\d/.test(v)) return true; const l = v.match(/[A-Za-z]{4,}/g) || []; return l.some(x => x === x.toUpperCase()) && l.every(x => x === x.toUpperCase() || /\([^)]*$/.test(v.slice(0, v.indexOf(x)))); }, low = v => v === v.toLowerCase();
    const good = t.filter(r => !caps(V(r)) && !low(V(r))); if (t.length < 4 || good.length < t.length * .5 || good.filter(r => /^[A-Z\d]/.test(V(r))).length < good.length * .9) continue;
    if (good.filter(r => V(r).split(' ').slice(1).some(x => /^[a-z]{4,}/.test(x))).length > good.length * .3) continue; // sentence style, not titles
    const known = new Map(); for (const r of good) for (const x of V(r).match(/[\p{L}\d]+/gu) || []) if (/[A-Z]/.test(x)) known.set(x.toLowerCase(), x);
    const fixW = (x, i) => { const k = x.toLowerCase(); return known.get(k) || (x.length <= 3 && x === x.toUpperCase() ? x : i && SMALL.test(k) ? k : k[0].toUpperCase() + k.slice(1)); };
    for (const r of t) {
      const v = V(r), parts = v.split(' '); if (!(low(v) || (caps(v) && parts.length > 1))) continue;
      const s = parts.map((x, i) => WORDS[x.toLowerCase()] || x.replace(/[\p{L}\d]+/gu, (y, at) => /\d/.test(y) ? y : fixW(y, i + at))).join(' ');
      if (s !== v) { was(r, c, v); G[r][c] = { k: 'text', v: s, s }; ncap++; }
    }
  }
  note(ncap, `${many(ncap, 'name')} in ALL CAPS or small letters given normal capitals`);

  // One number format down each column
  for (const c of cols) {
    const n = rows.filter(r => G[r][c] && G[r][c].k === 'num'), zs = {}; for (const r of n) { const z = G[r][c].z || 'General'; zs[z] = (zs[z] || 0) + 1; }
    const k = Object.keys(zs); if (k.length < 2 || k.some(z => /[%dmyhE]/i.test(z.replace(/general|\[[^\]]*\]|"[^"]*"/gi, '')))) continue;
    const z = k.sort((a, b) => zs[b] - zs[a])[0]; for (const r of n) if ((G[r][c].z || 'General') !== z) G[r][c] = { ...G[r][c], z: z === 'General' ? undefined : z, s: String(G[r][c].v), nice: undefined };
  }

  // One kind of value in each column. If it must be text, the numbers in it become text too, so 46 and "46" match.
  let nkind = 0; const mixedCols = [];
  for (const c of cols) {
    if (dc.includes(c)) continue; const v = rows.filter(r => has(G[r][c])), n = v.filter(r => G[r][c].k === 'num'), t = v.filter(r => G[r][c].k === 'text'); if (!n.length || !t.length) continue;
    const numericText = t.filter(r => toNumber(G[r][c].v) != null || /^\d+$/.test(G[r][c].v)).length;
    if (numericText || n.length < v.length * .6) { for (const r of n) { was(r, c, G[r][c].s); const s = String(G[r][c].v); G[r][c] = { k: 'text', v: s, s }; nkind++; } mixedCols.push(heads[c]); }
  }
  note(nkind, `${many(nkind, 'number')} kept as text so the whole column matches (${mixedCols.join(', ')})`);

  // Quantity x price less discount = total. Learned only if most rows agree.
  const pick = (re, no) => { const l = cols.filter(c => re.test(w[c]) && !(no && no.test(w[c])) && rows.filter(r => G[r][c] && G[r][c].k === 'num').length > rows.length * .5); return l.length === 1 ? l[0] : -1; };
  const S4 = { q: pick(/\b(qty|quantity|units)\b/), p: pick(/\b(unit price|price)\b/, /total/), d: pick(/\bdiscount\b/, /amount|value/), t: pick(/\b(total|amount|sales)\b/, /tax|discount|sub/) };
  const nv = (r, c) => { const x = G[r][c]; return x && x.k === 'num' ? x.v : null; }, near = (a, b) => Math.abs(a - b) <= Math.max(.015, Math.abs(b) * 2e-6), calc = (q, p, d) => q * p * (1 - d / 100);
  let sale = Object.values(S4).every(c => c >= 0) && new Set(Object.values(S4)).size === 4, nf = 0;
  if (sale) {
    let n = 0, ok = 0; for (const r of rows) { const [q, p, d, t] = 'qpdt'.split('').map(k => nv(r, S4[k])); if (q == null || p == null || d == null || t == null) continue; n++; if (near(t, calc(q, p, d))) ok++; }
    sale = n >= 5 && ok >= n * .6;
    // 0.2 in a column of whole percents: change it to 20 only where the total proves it
    if (sale) for (const r of rows) { const [q, p, d, t] = 'qpdt'.split('').map(k => nv(r, S4[k])); if (d && Math.abs(d) < 2 && q && p && t != null && near(t, calc(q, p, d * 100)) && !near(t, calc(q, p, d))) { const v = +(d * 100).toPrecision(12); was(r, S4.d, String(d)); G[r][S4.d] = { k: 'num', v, s: fmt(v) }; nf++; pctCol.add(S4.d); } }
  }
  note(nf, `${many(nf, 'discount')} written like 0.2 changed to 20, proved by the row’s total`);

  // Total rows and exact copies move out; nothing is thrown away
  const cmp = cols.filter(c => c !== serial), key = r => JSON.stringify(cmp.map(c => { const x = G[r][c]; return !x ? '' : x.k === 'text' ? x.v.toLowerCase() : x.v; })), seen = new Map(), keep = [];
  let nt = 0, nc = 0;
  // Name rows by their own ID. Excel's row number is used only when the file has no ID that is different on every row.
  const show = x => x.k === 'text' || x.k === 'num' ? String(x.v) : x.s, join = (r, l) => l.length && G[r] && l.every(c => has(G[r][c]) && !G[r][c].gap) ? l.map(c => show(G[r][c])).join(' / ') : '';
  const single = l => { const s = new Set(); let n = 0; for (const r of rows) { const v = join(r, l).toLowerCase(); if (!v || TOTAL.test(v)) continue; n++; s.add(v); } return n > 1 && n >= rows.length * .9 - 1 && s.size === n; };
  const tagCols = [keys, serial >= 0 ? [serial] : [], autoIds].find(l => l.length && single(l)) || [], tagName = tagCols.map(c => heads[c]).join(' + '), idOf = r => join(r, tagCols);
  const tag = r => idOf(r) ? `${tagName} ${idOf(r)}` : `Excel row ${r + 1}`, tags = a => a.every(idOf) ? `${tagName} ${a.map(idOf).join(', ')}` : a.map(tag).join(', ');
  for (const r of rows) {
    const lab = [cols, cmp].some(l => { const c = l.find(c => has(G[r][c])); return c != null && G[r][c].k === 'text' && TOTAL.test(G[r][c].v); }) && cols.some(c => G[r][c] && G[r][c].k === 'num');
    const k = key(r), dup = !lab && cmp.filter(c => has(G[r][c])).length > 1 && seen.has(k);
    if (!lab && !seen.has(k)) seen.set(k, r);
    if (!(lab || (dup && opt.copies)) || opt.back.has(r)) { keep.push(r); continue; }
    lab ? nt++ : nc++; removed.push({ r, of: lab ? -1 : seen.get(k), why: lab ? 'Total row' : `Exact copy of ${tag(seen.get(k))}` });
  }
  note(nc, `${many(nc, 'exact copy').replace(/copys$/, 'copies')} moved to Removed rows${serial >= 0 ? `, compared without ${heads[serial]}` : ''}`); note(nt, `${many(nt, 'total row')} moved to Removed rows`);

  // What a person should look at. Row numbers are the ones in the original file.
  const grid = Array.from({ length: last + 1 }, () => []); for (const r of keep) grid[r] = G[r];
  // Checks that need to know what a column means
  const bad = [], flag = (type, r, c, title, detail) => bad.push({ type, row: r + 1, cols: [c], rows: [r + 1], title, detail }), workedOut = new Set(); let filledIn = 0;
  // Repairs. Each is counted even when it is off, so the reader can be offered it.
  const can = { fill: 0, mail: 0, same: [], aside: 0 }, put = (r, c, v) => { if (!changed.has(r + ':' + c)) was(r, c, G[r][c] ? G[r][c].v : ''); G[r][c] = { k: 'text', v, s: v, made: true }; };
  const texts = cols.filter(c => usual[c] !== 'n' && usual[c] !== 'd' && !dc.includes(c) && c !== serial && !isKey(c)), txt = (r, c) => { const x = G[r][c]; return x && x.k === 'text' ? x.v : null; };
  let nMail = 0, nText = 0, nSame = 0;
  for (const c of cols.filter(c => /\be ?mail\b/.test(w[c]))) {
    const good = keep.map(r => txt(r, c)).filter(v => v && /^[^\s@]+@[^\s@]+\.[^\s@.]{2,}$/.test(v)), dom = {}; for (const v of good) { const d = v.split('@')[1]; dom[d] = (dom[d] || 0) + 1; }
    for (const r of keep) { const m = (txt(r, c) || '').match(/^([^\s@]+) ([^\s@]+\.[^\s@.]{2,})$/); if (m && dom[m[2]] >= 3) { can.mail++; if (opt.mail) { was(r, c, G[r][c].v); G[r][c] = { k: 'text', v: `${m[1]}@${m[2]}`, s: `${m[1]}@${m[2]}` }; nMail++; } } }
    // Name inside the address, used only if that holds for nearly every complete row
    const nc2 = cols.filter(k => /\bname\b/.test(w[k]) && !/product|item|company|file|user/.test(w[k])); if (nc2.length !== 1) continue;
    const from = v => { const m = (v || '').match(/^([a-z]+)[._]([a-z]+)\d*[@ ]/); return m && m[1].length > 1 && m[2].length > 1 ? [m[1], m[2]] : null; }, cap = s => s[0].toUpperCase() + s.slice(1);
    let n = 0, ok = 0; for (const r of keep) { const a = txt(r, nc2[0]), b = txt(r, c); if (!a || !b || !b.includes('@')) continue; n++; const f = from(b); if (f && f.join(' ') === a.toLowerCase()) ok++; }
    if (n >= 20 && ok >= n * .98) for (const r of keep) if (!has(G[r][nc2[0]])) { const f = from(txt(r, c)); if (f) { can.fill++; if (opt.fill) { put(r, nc2[0], f.map(cap).join(' ')); nText++; } } }
  }
  // One column decides another, as a city decides its state
  const few = texts.filter(c => cat.includes(c)), sizes = new Map(few.map(c => [c, new Set(keep.map(r => txt(r, c)).filter(Boolean)).size]));
  for (const b of few) {
    if (sizes.get(b) < 2 || !keep.some(r => !has(G[r][b]))) continue;
    for (const a of few) {
      if (a === b || sizes.get(a) <= sizes.get(b)) continue;
      const m = new Map(); let ok = true, n = 0; for (const r of keep) { const x = txt(r, a), y = txt(r, b); if (!x || !y) continue; n++; const e = m.get(x); if (!e) m.set(x, { y, n: 1 }); else if (e.y !== y) { ok = false; break; } else e.n++; }
      if (!ok || n < 20 || n < m.size * 3) continue;
      for (const r of keep) if (!has(G[r][b]) && txt(r, a)) { const e = m.get(txt(r, a)); if (e && e.n >= 3) { can.fill++; if (opt.fill) { put(r, b, e.y); nText++; } } }
      break;
    }
  }
  // A column that only ever holds one value
  for (const c of few) if (sizes.get(c) === 1) { const f = keep.filter(r => txt(r, c)), g = keep.filter(r => !has(G[r][c])); if (f.length >= 20 && g.length && f.length >= keep.length * .5) { const v = txt(f[0], c); can.same.push({ h: heads[c], v, n: g.length }); if (opt.same) for (const r of g) { put(r, c, v); nSame++; } } }
  if (sale) {
    const prices = new Set(keep.map(r => nv(r, S4.p))), whole = x => near(x, Math.round(x)) ? Math.round(x) : null;
    for (const r of keep) {
      const [q, p, d, t] = 'qpdt'.split('').map(k => nv(r, S4[k])), gap = 'qpdt'.split('').filter((k, i) => [q, p, d, t][i] == null && !has(G[r][S4[k]]));
      if (!gap.length) { if (q != null && p != null && d != null && t != null && !near(t, calc(q, p, d))) flag('total', r, S4.t, `${heads[S4.t]} is ${fmt(t)}, but works out as ${fmt(calc(q, p, d))}`, `${heads[S4.q]} × ${heads[S4.p]}, less ${heads[S4.d]}. The difference is ${fmt(t - calc(q, p, d))}.`); continue; }
      if (gap.length > 1 || (q != null && q <= 0) || (d != null && (d < 0 || d >= 100)) || (t != null && t <= 0)) continue;
      let v = null; const k = gap[0];
      if (k === 't') v = +calc(q, p, d).toFixed(2); else if (k === 'q') v = whole(t / (p * (1 - d / 100))); else if (k === 'p') { v = whole(t / (q * (1 - d / 100))); if (!prices.has(v)) v = null; } else { v = whole((1 - t / (q * p)) * 100); if (v < 0 || v > 99) v = null; }
      if (v == null || !(k === 'd' || v > 0)) continue;
      workedOut.add(r + ':' + S4[k]); can.fill++;
      if (opt.fill) { was(r, S4[k], ''); G[r][S4[k]] = { k: 'num', v, s: fmt(v), made: true }; filledIn++; }
      else flag('missing', r, S4[k], `${heads[S4[k]]} is blank, but works out as ${fmt(v)}`, 'Worked out exactly from the other numbers on the row. Turn on “Fill blanks” under Repairs to use it.');
    }
  }
  note(filledIn, `${many(filledIn, 'blank number')} filled in from the other numbers on the same row`);
  note(nText, `${many(nText, 'blank')} filled in from another column on the same row, where the file shows they always match`);
  note(nMail, `${many(nMail, 'email')} had the missing @ put back`);
  note(nSame, `${many(nSame, 'blank')} filled with the only value the column ever holds (${can.same.map(s => `${s.h}: ${s.v}`).join(', ')})`);
  for (const c of cols) {
    const mail = /\be ?mail\b/.test(w[c]), tel = /\b(phone|mobile|tel|telephone|whatsapp)\b/.test(w[c]), qty = /\b(qty|quantity)\b/.test(w[c]), pct = pctCol.has(c) || (/\b(discount|percent|percentage|pct)\b/.test(w[c]) && !/amount|value/.test(w[c]) && keep.filter(r => Math.abs(nv(r, c) || 0) > 1).length > keep.length * .3);
    let shapes = null; if (ID.test(w[c]) && !NOT_ID.test(w[c]) && !tel) { const m = {}; let n = 0; for (const r of keep) if (G[r][c] && G[r][c].k === 'text') { const z = G[r][c].v.replace(/\d+/g, d => '9'.repeat(d.length)); m[z] = (m[z] || 0) + 1; n++; } const top = Object.entries(m).sort((a, b) => b[1] - a[1])[0]; if (top && n > 10 && top[1] >= n * .9) shapes = top[0]; }
    // Many cells with the same odd shape are one problem, not hundreds
    if (shapes) {
      const off = keep.filter(r => G[r][c] && G[r][c].k === 'text' && G[r][c].v.replace(/\d+/g, d => '9'.repeat(d.length)) !== shapes);
      if (off.length > 20) { const cut = /^9+$/.test(shapes) && off.filter(r => /^\d+$/.test(G[r][c].v) && G[r][c].v.length < shapes.length).length > off.length * .9; bad.push({ type: 'invalid', row: off[0] + 1, cols: [c], rows: off.map(r => r + 1), title: `${heads[c]} has an unusual format on ${off.length.toLocaleString('en-GB')} rows`, detail: `For example “${G[off[0]][c].v}”. Nearly all the others look like ${shapes}, where 9 is any digit.${cut ? ' A 0 at the front was probably lost, which happens when Excel treats a code as a number.' : ''}` }); shapes = null; }
    }
    for (const r of keep) {
      const x = G[r][c]; if (!has(x)) continue; const v = String(x.v), n = nv(r, c), digits = v.replace(/\D/g, '');
      if (x.k === 'text' && v.includes('\ufffd')) flag('invalid', r, c, `${heads[c]} “${v}” has damaged characters`, 'A letter was lost before this file was saved. Find the right spelling at the source.');
      else if (mail && !/^[^\s@]+@[^\s@]+\.[^\s@.]{2,}$/.test(v)) flag('invalid', r, c, `${heads[c]} “${v}” is not a valid address`, v.includes('@') ? 'Check the spelling.' : /^\S+ \S+\.\w{2,}$/.test(v) ? `The @ sign is missing. It may be ${v.replace(' ', '@')}.` : 'The @ sign is missing.');
      else if (tel && (/^(\d)\1+$/.test(digits.slice(-10)) || digits.length < 7)) flag('invalid', r, c, `${heads[c]} “${v}” is not a real number`, 'It looks like a filler value.');
      else if (qty && n != null && n <= 0) flag('invalid', r, c, `${heads[c]} is ${fmt(n)}`, 'A sale needs at least 1. It may be a return or a typing slip.');
      else if (pct && n != null && (n < 0 || n > 100)) flag('invalid', r, c, `${heads[c]} is ${fmt(n)}, outside 0 to 100`, 'A percentage off can’t be below 0 or above 100.');
      else if (pct && n && Math.abs(n) < 1) flag('invalid', r, c, `${heads[c]} is ${n}, which may mean ${fmt(n * 100)}`, 'The other rows use whole percents.');
      else if (shapes && x.k === 'text' && v.replace(/\d+/g, d => '9'.repeat(d.length)) !== shapes) flag('invalid', r, c, `${heads[c]} “${v}” has an unusual format`, `Nearly all the others look like ${shapes}, where 9 is any digit.`);
    }
  }
  // Impossible values: counted, and emptied only if asked. The old value stays in Data issues and Needs review.
  let nAside = 0;
  for (const f of bad) if (f.type === 'invalid' && / is not a real number$|outside 0 to 100$| is -?[\d,.]+$/.test(f.title)) { can.aside++; if (opt.aside) { const r = f.row - 1, c = f.cols[0]; was(r, c, G[r][c].s); G[r][c] = undefined; f.title += ', now emptied'; nAside++; } }
  note(nAside, `${many(nAside, 'impossible value')} emptied, with the old value kept in the issues column`);
  const already = new Set(bad.map(f => f.row + ':' + f.cols[0])), totalDone = sale;
  const idCheck = { cols: keys, name: keys.map(c => heads[c]).join(' + '), blank: [], repeat: [], values: 0 };
  if (keys.length) {
    const m = new Map(); for (const r of keep) { const k = join(r, keys).toLowerCase(); if (!k) { idCheck.blank.push(r); continue; } m.has(k) ? m.get(k).push(r) : m.set(k, [r]); }
    for (const l of m.values()) if (l.length > 1) { idCheck.values++; idCheck.repeat.push(...l); }
  }
  const idFinds = [], h1 = idCheck.name;
  if (idCheck.values > 100) idFinds.push({ type: 'dup', row: idCheck.repeat[0] + 1, cols: keys, rows: idCheck.repeat.map(r => r + 1), title: `${h1} is not unique: ${idCheck.values.toLocaleString('en-GB')} values are used more than once`, detail: `${idCheck.repeat.length.toLocaleString('en-GB')} rows share an ID with another row. This column may not be the real unique ID.` });
  else if (idCheck.values) { const m = new Map(); for (const r of idCheck.repeat) { const k = join(r, keys).toLowerCase(); m.has(k) ? m.get(k).push(r + 1) : m.set(k, [r + 1]); } for (const l of m.values()) idFinds.push({ type: 'dup', row: l[0], cols: keys, rows: l, title: `${h1} ${join(l[0] - 1, keys)} is used on ${l.length} rows`, detail: `${tags(l.slice(0, 12).map(n => n - 1))}${l.length > 12 ? ' and more' : ''}, with different details.` + (l.length === 2 && cols.filter(c => !isKey(c) && has(G[l[0] - 1][c]) && has(G[l[1] - 1][c]) && G[l[0] - 1][c].v !== G[l[1] - 1][c].v).length > cols.length * .4 ? ' Most columns differ, so this looks like one number given to two real entries, not a copy.' : '') }); }
  const review = checkSheet({ grid, head: first - 1, heads, width: W }, { tag, tags }).filter(f => !(f.type === 'dup' && f.cols.length === 1 && isKey(f.cols[0])) && !(f.type === 'odd' && f.cols.every(c => already.has(f.row + ':' + c))) && !(totalDone && f.type === 'total' && f.cols[0] === S4.t)).concat(idFinds, bad).sort((a, b) => ORDER.indexOf(a.type) - ORDER.indexOf(b.type) || a.row - b.row);

  // Each row's own list of problems
  const issues = new Map(), add1 = (r, t) => { if (!issues.has(r)) issues.set(r, []); issues.get(r).push(t); }, full = new Set(cols.filter(c => !/note|comment|remark/.test(w[c]) && keep.filter(r => has(G[r][c])).length >= keep.length * .5));
  for (const r of keep) for (const c of full) if (!has(G[r][c])) add1(r, `${heads[c]} missing`); else if (G[r][c].made) add1(r, `${heads[c]} was worked out`);
  for (const f of review) if (f.type !== 'spelling' && f.type !== 'missing') for (const n of (f.type === 'dup' ? f.rows : [f.row])) if (G[n - 1]) add1(n - 1, f.title);

  // Blanks. Text gets a word. Numbers and dates stay truly empty unless asked, because a word would stop sums and date filters.
  let nb = 0, ng = 0, left = 0;
  for (const c of cols) {
    const texty = usual[c] !== 'n' && usual[c] !== 'd' && !dc.includes(c) && c !== serial && (cat.includes(c) || full.has(c)), word = texty ? opt.blanks : full.has(c) && c !== serial ? opt.gaps : '';
    for (const r of keep) if (!has(G[r][c])) { G[r][c] = undefined; if (word) { if (!changed.has(r + ':' + c)) was(r, c, ''); G[r][c] = { k: 'text', v: word, s: word, gap: true }; texty ? nb++ : ng++; } else left++; }
  }
  note(nb, `${many(nb, 'blank')} in text columns labelled “${opt.blanks}”`);
  note(ng, `${many(ng, 'blank')} in number and date columns labelled “${opt.gaps}”`);
  note(left, `${many(left, 'blank')} left empty`);

  let units = null;
  for (let r = head + 1; r < first; r++) if (head >= 0 && src[r] && has(src[r][0]) && /^units?\b/i.test(src[r][0].s)) units = heads.map((_, c) => has(src[r][c]) ? src[r][c].s : '');
  const skipped = []; src.forEach((x, r) => { if (r !== head && (r < first || r > last) && x.some(has)) skipped.push({ r, text: x.filter(has).slice(0, 4).map(y => y.s.trim().slice(0, 60)).join(' | ') }); });
  const numc = cols.filter(c => c !== serial && !isKey(c) && !(ID.test(w[c]) && !NOT_ID.test(w[c])) && keep.filter(r => G[r][c] && G[r][c].k === 'num').length > keep.length * .5);
  return { heads, cols, G, keep, removed, review, can, issues, tagCols, tagName, idOf, idCheck, newId, autoIds, log, changed, left, skipped, units, range: { head, first, last }, serial, id, cat, numc, dateNote, monthFirst, manyCopies: nc > rows.length * .1, wide: numc.length >= 6 && cols.length - numc.length <= 3 };
}

function longTable(R) {
  const ids = R.cols.filter(c => !R.numc.includes(c)), out = [];
  for (const c of R.numc) for (const r of R.keep) if (has(R.G[r][c])) out.push([...ids.map(i => R.G[r][i]), { k: 'text', v: R.heads[c] }, R.G[r][c], ...(R.units ? [{ k: 'text', v: R.units[c] }] : [])]);
  return { heads: [...ids.map(i => R.heads[i]), 'Measure', 'Value', ...(R.units ? ['Unit'] : [])], rows: out };
}
function bookWriter(XLSX) {
  const wb = XLSX.utils.book_new(), cell = x => !has(x) ? null : x.k === 'text' ? { t: 's', v: x.v.slice(0, 32767) } : x.k === 'bool' ? { t: 'b', v: x.v } : { t: 'n', v: x.v, ...(x.z ? { z: x.z } : {}) };
  const add = (name, heads, rows) => {
    const ws = {}, wide = heads.map(h => String(h).length);
    heads.forEach((h, c) => ws[XLSX.utils.encode_cell({ r: 0, c })] = { t: 's', v: String(h) });
    rows.forEach((row, r) => row.forEach((x, c) => { const y = x != null && typeof x !== 'object' ? { t: typeof x === 'number' ? 'n' : 's', v: x } : cell(x); if (!y) return; ws[XLSX.utils.encode_cell({ r: r + 1, c })] = y; const l = x.k === 'date' ? 13 : String(y.v).length; if (l > wide[c]) wide[c] = l; }));
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rows.length, c: heads.length - 1 } }); ws['!cols'] = wide.map(n => ({ wch: Math.min(Math.max(n + 2, 10), 50) })); ws['!autofilter'] = { ref: ws['!ref'] };
    XLSX.utils.book_append_sheet(wb, ws, name);
  };
  return { add, done: () => XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) };
}
// Every sheet of a file in one workbook. list: [{ name, R }]
function makeAll(XLSX, list, noTable, { rowNo = true, long = false, issues = true } = {}) {
  const B = bookWriter(XLSX), used = new Set(['needs review', 'removed rows', 'what changed']);
  const free = n => { let x = n.slice(0, 31), k = 2; while (used.has(x.toLowerCase())) x = `${n.slice(0, 27)} (${k++})`; used.add(x.toLowerCase()); return x; };
  for (const s of list) used.has(s.name.toLowerCase()) || (used.add(s.name.toLowerCase()), s.out = s.name);
  const at = (R, r) => R.idOf(r) ? `${R.tagName} ${R.idOf(r)}` : `Excel row ${r + 1}`, rev = [], rem = [], log = [];
  for (const s of list) {
    const R = s.R, h = R.cols.map(c => R.heads[c]), no = rowNo && !R.tagCols.length;
    B.add(s.out || free(s.name), [...(R.newId ? [h.includes('Row ID') ? 'New row ID' : 'Row ID'] : []), ...h, ...(no ? ['Original Excel row'] : []), ...(issues && R.issues.size ? ['Data issues'] : [])], R.keep.map((r, i) => [...(R.newId ? [i + 1] : []), ...R.cols.map(c => R.G[r][c]), ...(no ? [r + 1] : []), ...(issues && R.issues.size ? [(R.issues.get(r) || []).join('; ') || 'None'] : [])]));
    if (long && R.wide) { const L = longTable(R); B.add(free(s.name + ' dashboard'), L.heads, L.rows); }
    for (const f of R.review) rev.push([s.name, at(R, f.row - 1), f.cols.map(c => R.heads[c]).join(', '), f.title, f.detail]);
    for (const x of R.removed) rem.push([s.name, at(R, x.r), x.why, R.cols.filter(c => has(R.G[x.r][c])).map(c => `${R.heads[c]}: ${R.G[x.r][c].s}`).join(' | ')]);
    if (R.dateNote) log.push([s.name, `CHECK: dates were read ${R.monthFirst ? 'month' : 'day'} first, but the file doesn’t make the order clear`]);
    for (const l of R.log) log.push([s.name, l.text]);
    if (!R.log.length) log.push([s.name, 'Already clean, nothing changed']);
    for (const k of R.skipped) log.push([s.name, `Skipped Excel row ${k.r + 1}, outside the table: ${k.text}`]);
  }
  for (const n of noTable) log.push([n, 'Not included: no table was found on this sheet']);
  B.add('Needs review', ['Sheet', 'Row', 'Column', 'Problem', 'Details'], rev);
  B.add('Removed rows', ['Sheet', 'Row', 'Why', 'What was in it'], rem);
  B.add('What changed', ['Sheet', 'Change'], log);
  return B.done();
}
function makeBook(XLSX, R, { rowNo = true, long = false, issues = true } = {}) {
  rowNo = rowNo && !R.tagCols.length; const { add, done } = bookWriter(XLSX);
  const h = R.cols.map(c => R.heads[c]), line = r => R.cols.map(c => R.G[r][c]), name = h.includes('Row ID') ? 'New row ID' : 'Row ID';
  add('Clean data', [...(R.newId ? [name] : []), ...h, ...(rowNo ? ['Original Excel row'] : []), ...(issues && R.issues.size ? ['Data issues'] : [])], R.keep.map((r, i) => [...(R.newId ? [i + 1] : []), ...line(r), ...(rowNo ? [r + 1] : []), ...(issues && R.issues.size ? [(R.issues.get(r) || []).join('; ') || 'None'] : [])]));
  if (long) { const L = longTable(R); add('Dashboard data', L.heads, L.rows); }
  const t = R.tagCols.length, lead = t ? R.tagName : 'Original Excel row', g = r => !t ? r + 1 : R.idOf(r) ? (t === 1 ? R.G[r][R.tagCols[0]] : R.idOf(r)) : `Blank, Excel row ${r + 1}`;
  add('Needs review', [lead, 'Column', 'Problem', 'Details'], R.review.map(f => [g(f.row - 1), f.cols.map(c => R.heads[c]).join(', '), f.title, f.detail]));
  add('Removed rows', [...(t ? [] : ['Original Excel row']), 'Why', ...h], R.removed.map(x => [...(t ? [] : [x.r + 1]), x.why, ...line(x.r)]));
  add('What changed', ['Change'], [...R.log.map(l => [l.text]), ...R.skipped.map(s => [`Skipped Excel row ${s.r + 1}, outside the table: ${s.text}`])]);
  return done();
}
if (typeof module !== 'undefined') module.exports = { openFile, cleanSheet, makeBook, makeAll, longTable, stripChars, trimEdges };
