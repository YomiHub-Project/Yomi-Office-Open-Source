// v0.2.1: khổ giấy đầy đủ, chú thích chân/cuối, phong bì, nhãn, trộn thư điện tử (trước đây chỉ hiện thông báo)
import { h, esc, $$ } from '../core/util.js';
import { toast, dialog, formDlg, promptDlg } from '../core/ui.js';
import Host from '../core/host.js';
import { JSZipLib, utf8Encode, b64FromBytes } from '../core/util.js';

// twip; tên hiển thị
export const SIZES = { A4: [11906, 16838, 'A4 (21 × 29,7 cm)'], A3: [16838, 23811, 'A3 (29,7 × 42 cm)'], A5: [8391, 11906, 'A5 (14,8 × 21 cm)'], B4: [14570, 20636, 'B4 JIS (25,7 × 36,4 cm)'], B5: [10318, 14570, 'B5 JIS (18,2 × 25,7 cm)'], Letter: [12240, 15840, 'Letter (21,6 × 27,9 cm)'], Legal: [12240, 20160, 'Legal (21,6 × 35,6 cm)'], Executive: [10440, 15120, 'Executive (18,4 × 26,7 cm)'], Tabloid: [15840, 24480, 'Tabloid (27,9 × 43,2 cm)'], DL: [6237, 12474, 'Phong bì DL (11 × 22 cm)'], C5: [9185, 12983, 'Phong bì C5 (16,2 × 22,9 cm)'], 'No10': [5940, 13680, 'Phong bì số 10 (10,5 × 24,1 cm)'] };
export function twOf(v) { if (SIZES[v]) return SIZES[v].slice(0, 2); const m = /^C:(\d+):(\d+)$/.exec(v || ''); return m ? [+m[1], +m[2]] : SIZES.A4.slice(0, 2); }
export function pxOf(v) { return twOf(v).map(x => Math.round(x / 15)); }
export function sizeName(w, h) { const a = Math.min(w, h), b = Math.max(w, h); return Object.keys(SIZES).find(k => Math.abs(SIZES[k][0] - a) < 60 && Math.abs(SIZES[k][1] - b) < 60) || 'C:' + a + ':' + b; }
export function sizeOpts(cur) { const l = Object.keys(SIZES).map(k => [k, SIZES[k][2]]); if (cur && !SIZES[cur]) { const t = twOf(cur); l.unshift([cur, 'Tùy chỉnh (' + t.map(x => (x / 1440 * 2.54).toFixed(1).replace('.', ',')).join(' × ') + ' cm)']); } return l; }
export async function customSize(doc, set) { const t = twOf(doc.pageSize), cm = x => Math.round(x / 1440 * 254) / 100; const v = await formDlg('Khổ giấy tùy chỉnh', [{ key: 'w', type: 'number', label: 'Rộng (cm)', value: cm(t[0]), step: 0.1 }, { key: 'h', type: 'number', label: 'Cao (cm)', value: cm(t[1]), step: 0.1 }]); if (!v) return; const f = x => Math.round((parseFloat(String(x).replace(',', '.')) || 0) / 2.54 * 1440), a = f(v.w), b = f(v.h); if (a < 720 || b < 720 || a > 31680 || b > 31680) return toast('Khổ giấy phải từ 1,3 cm đến 55,8 cm', 'err'); doc.orientation = a > b ? 'landscape' : 'portrait'; set(sizeName(a, b)); }

// ---- chú thích chân trang / cuối tài liệu
export function addNote(d, W, end, textV) {
  const k = end ? 'endnote' : 'footnote', c = end ? 'wd-enref' : 'wd-fnref'; let n = 0; $$('.wd-' + k + ',.' + c, d.body).forEach(e => { n = Math.max(n, parseInt(e.getAttribute('data-note-id'), 10) || 0); }); n++; const lab = $$('.' + c, d.body).length + 1;
  W.insertHtml(d, '<sup class="' + c + '" data-note-id="' + n + '">[' + lab + ']</sup>'); const note = h('div.wd-' + k, { 'data-note-id': String(n) }, textV), last = $$('.wd-' + k, d.body).pop() || (end ? null : null); if (last && last.nextSibling) d.body.insertBefore(note, last.nextSibling); else { const e1 = !end && d.body.querySelector('.wd-endnote'); if (e1) d.body.insertBefore(note, e1); else d.body.appendChild(note); } d.markDirty(); d.updatePages(); return n;
}
export async function noteCmd(d, W, end) { const v = await promptDlg(end ? 'Nội dung chú thích cuối tài liệu:' : 'Nội dung chú thích chân trang:', '', end ? 'Chú thích cuối' : 'Chú thích chân trang'); if (v) addNote(d, W, end, v); }

// ---- phong bì
const lines = t => String(t || '').split('\n').map(x => esc(x)).join('<br>');
export async function envelope(d) {
  const v = await formDlg('Phong bì', [{ key: 'size', type: 'select', label: 'Khổ', value: 'DL', options: ['DL', 'C5', 'No10'].map(k => [k, SIZES[k][2]]) }, { key: 'from', type: 'textarea', label: 'Người gửi', value: d._envFrom || '', rows: 3 }, { key: 'to', type: 'textarea', label: 'Người nhận', value: '', rows: 4 }, { key: 'merge', type: 'checkbox', label: 'Dùng trường trộn cho người nhận', value: !!(d._mergeData && d._mergeData.length) }]); if (!v) return; d._envFrom = v.from; return makeEnvelope(d, v);
}
export async function makeEnvelope(d, v) {
  const n = d.shell.newDoc('word', { name: 'Phong bì' }); await ready(d.shell, n); const F = (d._mergeFields || ['Tên', 'Địa chỉ']), to = v.merge ? F.slice(0, 4).map(f => '<span class="wd-mergefield" data-mf="' + esc(f) + '">«' + esc(f) + '»</span>').join('<br>') : lines(v.to); n.pageSize = v.size; n.orientation = 'landscape'; n.margins = [38, 38, 38, 38];
  n.body.innerHTML = '<p style="margin-bottom:0pt">' + (lines(v.from) || '<br>') + '</p><p style="margin-top:' + (v.size === 'C5' ? 120 : 70) + 'pt;margin-left:' + (v.size === 'C5' ? 400 : 380) + 'px">' + (to || '<br>') + '</p>'; if (v.merge) { n._mergeFields = d._mergeFields; n._mergeData = d._mergeData; n._fieldMap = d._fieldMap; } n._mergeType = 'envelopes'; n.applyPageStyle(); n.updatePages(); n.pushHistory(); n.markDirty(); return n;
}
export async function ready(shell, n) { for (let i = 0; i < 100 && !(shell.cur === n && n.body); i++) await new Promise(r => setTimeout(r, 40)); }

// ---- nhãn: bảng cố định đúng khổ
export const LABELS = [['3x8', '24 nhãn/tờ — 7 × 3,7 cm (3 × 8)', 3, 8, 7, 3.7], ['3x7', '21 nhãn/tờ — 7 × 4,2 cm (3 × 7)', 3, 7, 7, 4.2], ['2x7', '14 nhãn/tờ — 10,5 × 4,2 cm (2 × 7)', 2, 7, 10.5, 4.2], ['2x5', '10 danh thiếp — 9 × 5,4 cm (2 × 5)', 2, 5, 9, 5.4], ['5x13', '65 nhãn/tờ — 3,8 × 2,1 cm (5 × 13)', 5, 13, 3.8, 2.1]];
export function labelHtml(L, cell) { const w = L[4] * 37.795, H = L[5] * 37.795; const row = '<tr style="height:' + Math.round(H) + 'px">' + Array(L[2]).fill('<td style="border:none;vertical-align:middle;text-align:center">' + (cell || '<br>') + '</td>').join('') + '</tr>'; return '<table class="wd-table wd-labels" data-tbl-style="TableNormal" style="border:none;table-layout:fixed;width:' + Math.round(w * L[2]) + 'px;margin-left:auto;margin-right:auto"><tbody>' + Array(L[3]).fill(row).join('') + '</tbody></table>'; }
export async function labels(d) {
  const v = await formDlg('Nhãn và danh thiếp', [{ key: 'k', type: 'select', label: 'Loại', value: '3x8', options: LABELS.map(l => [l[0], l[1]]) }, { key: 't', type: 'textarea', label: 'Nội dung mỗi nhãn', value: '', rows: 4 }, { key: 'merge', type: 'checkbox', label: 'Mỗi nhãn một người nhận (dùng danh sách trộn thư)', value: !!(d._mergeData && d._mergeData.length) }]); if (v) return makeLabels(d, v);
}
export async function makeLabels(d, v) {
  const L = LABELS.find(l => l[0] === v.k), n = d.shell.newDoc('word', { name: 'Nhãn' }); await ready(d.shell, n); const F = d._mergeFields || ['Tên', 'Địa chỉ'], cell = v.merge ? F.slice(0, 4).map(f => '<span class="wd-mergefield" data-mf="' + esc(f) + '">«' + esc(f) + '»</span>').join('<br>') : lines(v.t);
  n.margins = [Math.max(10, Math.round((1123 - L[5] * L[3] * 37.795) / 2) - 8), 8, 8, 8]; n.body.innerHTML = labelHtml(L, cell) + '<p style="font-size:1pt;margin:0"><br></p>'; n._mergeType = 'labels'; if (v.merge) { n._mergeFields = d._mergeFields; n._mergeData = d._mergeData; n._fieldMap = d._fieldMap; } n.applyPageStyle(); n.updatePages(); n.pushHistory(); n.markDirty(); return n;
}
// trộn nhãn: mỗi ô một bản ghi, đủ số tờ
export function mergeLabels(doc, recs, fill) { const t = doc.body.querySelector('table.wd-labels'); if (!t) return null; const per = t.querySelectorAll('td').length, cell = t.querySelector('td').innerHTML; let out = ''; for (let i = 0; i < recs.length; i += per) { const c = t.cloneNode(true); $$('td', c).forEach((td, k) => { td.innerHTML = recs[i + k] ? fill(cell, recs[i + k]) : '<br>'; }); out += (i ? '<div class="wd-pagebreak"></div>' : '') + c.outerHTML; } return out; }

// ---- thư điện tử: mỗi người một tệp .eml (mở bằng Outlook/Thunderbird ở dạng thư nháp), không tự gửi
export function emlOf(to, subject, html) { const b = s => b64FromBytes(utf8Encode(s)), wrap = s => s.replace(/.{1,76}/g, '$&\r\n'), safe = s => String(s || '').replace(/[\r\n]+/g, ' '); return 'X-Unsent: 1\r\nTo: ' + safe(to) + '\r\nSubject: =?utf-8?B?' + b(safe(subject)) + '?=\r\nMIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\nContent-Transfer-Encoding: base64\r\n\r\n' + wrap(b('<html><body>' + html + '</body></html>')); }
export async function mergeEmail(doc, recs, fill, opt) {
  const F = doc._mergeFields || Object.keys(recs[0] || {}); const v = opt || await formDlg('Trộn thư điện tử', [{ key: 'f', type: 'select', label: 'Cột địa chỉ email', value: F.find(f => /mail/i.test(f)) || F[0], options: F.map(f => [f, f]) }, { key: 's', label: 'Chủ đề', value: doc.name }]); if (!v) return null;
  const Z = await JSZipLib(), z = new Z(), body = doc.body.cloneNode(true); let n = 0, bad = 0; recs.forEach((r, i) => { const a = String(r[v.f] || '').trim(); if (!/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(a)) { bad++; return; } n++; z.file('thu-' + ('00' + (i + 1)).slice(-3) + '.eml', emlOf(a, fill(esc(v.s), r).replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'), fill(body.innerHTML, r))); });
  if (!n) { toast('Không có địa chỉ email hợp lệ trong cột «' + v.f + '»', 'err'); return null; } const y = await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }); if (opt) return y; await Host.saveFile('Thu dien tu - ' + doc.name.replace(/\.[^.]+$/, '') + '.zip', y); toast('Đã tạo ' + n + ' thư nháp .eml' + (bad ? ', bỏ qua ' + bad + ' dòng thiếu email' : '') + '. Mở từng tệp để gửi.', 'ok'); return y;
}
export function startMerge(d, type, pick) { d._mergeType = type; if (!(d._mergeData && d._mergeData.length)) return pick(d); toast((type === 'email' ? 'Thư điện tử' : 'Thư') + ': đã có ' + d._mergeData.length + ' người nhận. Chèn trường trộn rồi bấm Hoàn tất & Trộn.', 'ok'); }
