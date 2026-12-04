// Yomi-Office Open Source v0.1.9 — Excel 2025 data-import functions (Feature Check #6/#11):
// IMPORTTEXT(path, [delimiter], [skip_rows], [take_rows], [encoding], [locale])
// IMPORTCSV(path, [skip_rows], [take_rows], [locale])
// The file is read asynchronously (Host.readPath on Android/Windows, fetch() for http(s) URLs);
// while it loads the cell shows #GETTING_DATA like Excel, then every open workbook is recalculated.
import { defFn, Ref, num, str, isArr } from './formula.js';
import { Err, E, errOf } from './model.js';
import { registerMeta } from './functions.js';
import { parseInput } from './numfmt.js';

const chk = v => { if (v instanceof Err) throw v; return v; };
const LOOK = 'Tra cứu & Tham chiếu';
function scalar(c, v) { if (v instanceof Ref) return c.deref(v, true); if (isArr(v)) return v[0][0]; return v; }
function def(name, cat, sig, desc, f) { defFn(name, f); if (registerMeta) registerMeta(name, cat, sig, desc); }

// cache: key -> { state: 'loading' | 'ok' | 'err', text, err }
const CACHE = {};
export function _importCache() { return CACHE; }   // for selftest / unit tests

function decode(bytes, enc) {
  enc = String(enc || 'utf-8').toLowerCase();
  if (typeof bytes === 'string') return bytes;
  try { return new TextDecoder(enc === 'utf8' ? 'utf-8' : enc).decode(bytes); }
  catch (e) { return new TextDecoder('utf-8').decode(bytes); }
}
function recalcAll() {
  const sh = typeof window !== 'undefined' && window.OOS;
  if (!sh || !sh.docs) return;
  sh.docs.forEach(d => { if (d.kind === 'excel' && d.recalc) { try { d.recalc(true); if (d.grid && d.grid.redraw) d.grid.redraw(); } catch (e) {} } });
}
async function load(path, enc) {
  if (/^https?:\/\//i.test(path)) {
    const r = await fetch(path); if (!r.ok) throw new Error('HTTP ' + r.status);
    return decode(new Uint8Array(await r.arrayBuffer()), enc);
  }
  const Host = (await import('../core/host.js')).Host;
  const f = await Host.readPath(path);
  if (!f || !f.bytes) throw new Error('not found');
  return decode(f.bytes, enc);
}
function fetchText(path, enc) {
  const k = path + '\u0001' + (enc || '');
  const e = CACHE[k];
  if (e) { if (e.state === 'ok') return e.text; if (e.state === 'err') throw errOf('#CONNECT!'); throw E.GETTING; }
  CACHE[k] = { state: 'loading' };
  load(path, enc).then(t => { CACHE[k] = { state: 'ok', text: t }; recalcAll(); },
    () => { CACHE[k] = { state: 'err' }; recalcAll(); });
  throw E.GETTING;
}

// RFC 4180 style split with quotes; delimiter may be a multi-char string
export function splitDelimited(text, delim) {
  text = String(text).replace(/^﻿/, '');
  if (delim == null || delim === '') {
    const first = text.split(/\r?\n/, 1)[0] || '';
    delim = first.indexOf('\t') >= 0 ? '\t' : (first.split(';').length > first.split(',').length ? ';' : ',');
  }
  const rows = []; let row = [], cur = '', q = false, i = 0;
  const n = text.length, dl = delim.length;
  while (i < n) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i += 2; continue; } q = false; i++; continue; }
      cur += ch; i++; continue;
    }
    if (ch === '"' && cur === '') { q = true; i++; continue; }
    if (text.substr(i, dl) === delim) { row.push(cur); cur = ''; i += dl; continue; }
    if (ch === '\r' || ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; i += (ch === '\r' && text[i + 1] === '\n') ? 2 : 1; continue; }
    cur += ch; i++;
  }
  if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
  return rows;
}
function typed(s) {
  if (s === '') return '';
  const p = parseInput(s);
  return (p && (typeof p.v === 'number' || typeof p.v === 'boolean')) ? p.v : s;
}
// skip/take like Excel: negative skip = drop from the end, negative take = keep the last n
export function shapeRows(rows, skip, take) {
  skip = skip == null ? 0 : Math.trunc(skip); take = take == null ? null : Math.trunc(take);
  if (skip > 0) rows = rows.slice(skip); else if (skip < 0) rows = rows.slice(0, Math.max(0, rows.length + skip));
  if (take != null) { if (take === 0) throw E.VALUE; rows = take > 0 ? rows.slice(0, take) : rows.slice(Math.max(0, rows.length + take)); }
  if (!rows.length) throw E.CALC;
  const w = rows.reduce((m, r) => Math.max(m, r.length), 0);
  return rows.map(r => { const o = r.map(typed); while (o.length < w) o.push(E.NA); return o; });
}
function optNum(c, v) { v = scalar(c, v); return v == null || v === '' ? null : chk(num(v)); }

def('IMPORTTEXT', LOOK, 'path, [delimiter], [skip_rows], [take_rows], [encoding], [locale]',
  'Nhập dữ liệu từ tệp văn bản (TXT/TSV/CSV, đường dẫn trên máy hoặc URL) thành mảng tràn.',
  (a, x, c) => {
    const path = chk(str(scalar(c, a[0]))); if (!path) throw E.VALUE;
    const d = a[1] == null ? null : chk(str(scalar(c, a[1])));
    const enc = a[4] == null ? '' : chk(str(scalar(c, a[4])));
    return shapeRows(splitDelimited(fetchText(path, enc), d || null), optNum(c, a[2]), optNum(c, a[3]));
  });
def('IMPORTCSV', LOOK, 'path, [skip_rows], [take_rows], [locale]',
  'Nhập tệp CSV (UTF-8, phân cách dấu phẩy) thành mảng tràn.',
  (a, x, c) => {
    const path = chk(str(scalar(c, a[0]))); if (!path) throw E.VALUE;
    return shapeRows(splitDelimited(fetchText(path, ''), ','), optNum(c, a[1]), optNum(c, a[2]));
  });
