// v0.2.1: thuộc tính tài liệu thật (đọc/ghi docProps/core.xml) thay cho hộp thoại 0.2.0 chỉ báo "đã lưu" mà không ghi gì.
import { h, JSZipLib, VERSION } from './util.js';
import { dialog, toast } from './ui.js';
import { settings } from './store.js';

const esc = s => String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const FIELDS = [['title', 'dc:title'], ['subject', 'dc:subject'], ['author', 'dc:creator'], ['keywords', 'cp:keywords'], ['comments', 'dc:description'], ['modifiedBy', 'cp:lastModifiedBy'], ['category', 'cp:category']];
const iso = v => { const d = v ? new Date(v) : new Date(); return (isNaN(d.getTime()) ? new Date() : d).toISOString().replace(/\.\d+Z$/, 'Z'); };

export function coreXml(info, fallbackTitle) {
  const i = Object.assign({ title: fallbackTitle || '' }, info || {}); if (i.author === undefined) i.author = APP; const now = iso();
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    FIELDS.filter(f => i[f[0]]).map(f => '<' + f[1] + '>' + esc(i[f[0]]) + '</' + f[1] + '>').join('') +
    '<dcterms:created xsi:type="dcterms:W3CDTF">' + iso(i.created) + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>';
}
const APP = 'Yomi-Office Open Source';
export function parseCore(xml) {
  const x = new DOMParser().parseFromString(xml, 'application/xml'); const o = {}; const get = n => { const e = x.getElementsByTagName(n)[0] || x.getElementsByTagName(n.slice(n.indexOf(':') + 1))[0];   /* Chrome 44 (Android 6) chỉ tìm theo tên không có tiền tố */ return e ? e.textContent : ''; };
  FIELDS.forEach(f => { o[f[0]] = get(f[1]); }); o.created = get('dcterms:created') || null; o.modified = get('dcterms:modified') || null; return o;
}
export async function readInfo(bytes) {
  if (!bytes || bytes[0] !== 0x50 || bytes[1] !== 0x4B) return null;
  try { const Z = await JSZipLib(); const z = await Z.loadAsync(bytes); const f = z.file('docProps/core.xml'); return f ? parseCore(await f.async('string')) : null; } catch (e) { return null; }
}
export function attach(doc, info) { doc.info = info || null; if (doc.wb) doc.wb.info = doc.info; }

export function openProperties(doc) {
  const i = doc.info || {}; const F = {}; const row = (k, label, v) => { F[k] = h('input.inp', { value: v || '' }); return h('div.form-row', h('label.lbl', label), F[k]); };
  const when = v => v ? new Date(v).toLocaleString('vi-VN') : 'Chưa có (tài liệu chưa lưu)';
  const body = h('div.form', row('title', 'Tiêu đề', i.title || doc.name), row('subject', 'Chủ đề', i.subject), row('author', 'Tác giả', i.author === undefined ? settings().userName : i.author), row('keywords', 'Từ khóa', i.keywords), row('category', 'Danh mục', i.category), row('comments', 'Ghi chú', i.comments),
    h('div.hint', 'Ngày tạo: ' + when(i.created) + ' · Sửa lần cuối: ' + when(i.modified) + (i.modifiedBy ? ' bởi ' + i.modifiedBy : '')), h('div.hint', 'Được ghi vào tệp .docx, .xlsx, .pptx ở lần lưu kế tiếp. Yomi-Office ' + VERSION));
  const put = clear => { const o = { created: i.created, modified: i.modified, modifiedBy: clear ? '' : settings().userName }; for (const k in F) o[k] = clear ? '' : F[k].value.trim(); attach(doc, o); doc.markDirty(); };
  return dialog({ title: 'Thuộc tính tài liệu', width: 480, body, buttons: [{ label: 'Áp dụng', primary: true, run: () => { put(false); toast('Đã đặt thuộc tính, sẽ ghi khi lưu tệp', 'ok'); } }, { label: 'Xóa thông tin cá nhân', run: () => { put(true); toast('Đã xóa tên tác giả và thuộc tính. Bình luận và nội dung không đổi.', 'ok', 4000); } }, { label: 'Đóng', value: null }] });
}
