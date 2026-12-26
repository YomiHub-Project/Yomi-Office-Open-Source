// v0.2.1: Lịch sử phiên bản thật (0.2.0 lưu vào localStorage, không tự tạo và nút Khôi phục không chạy).
// Bản chụp nằm trong IndexedDB (kho 'docs'): danh sách 'verlist:<khóa>' + dữ liệu 'ver:<khóa>:<ts>'.
import { h, ic, fmtSize, relTime } from './util.js';
import { dialog, toast, confirmDlg } from './ui.js';
import { idbGet, idbPut, idbDel } from './store.js';

const MAX = 15, MAX_BYTES = 60e6, GAP = 5 * 60e3;
const keyOf = doc => doc.path || doc.id;
const listOf = async k => { const r = await idbGet('docs', 'verlist:' + k); return (r && r.list) || []; };
const putList = (k, list) => idbPut('docs', { id: 'verlist:' + k, list });
export function supports(doc) { return !!doc && doc.kind !== 'pdf' && !!doc.restore && !!doc.snapshot; }
function hash(t) { let a = 5381; for (let i = 0; i < t.length; i++) a = ((a << 5) + a + t.charCodeAt(i)) | 0; return a + ':' + t.length; }

export async function list(doc) { return supports(doc) ? listOf(keyOf(doc)) : []; }
export async function capture(doc, reason, force) {
  if (!supports(doc)) return null;
  const k = keyOf(doc), L = await listOf(k), now = Date.now();
  if (!force && L.length && now - L[0].ts < GAP) return null;
  if (!force && doc._verSlow) return null;   // sổ rất lớn: chỉ chụp khi mở/lưu để không đứng máy giữa lúc gõ
  const t0 = Date.now(); const data = JSON.stringify(doc.snapshot()); const sig = hash(data); doc._verSlow = Date.now() - t0 > 1200;
  if (L.length && L[0].sig === sig) return null;
  if (data.length > MAX_BYTES) return null;
  let ts = now; while (L.some(v => v.ts === ts)) ts++;
  await idbPut('docs', { id: 'ver:' + k + ':' + ts, data }); L.unshift({ ts, reason, size: data.length, sig, name: doc.name });
  let sum = 0; const keep = []; for (const v of L) { sum += v.size; if (keep.length < MAX && (sum <= MAX_BYTES || !keep.length)) keep.push(v); else await idbDel('docs', 'ver:' + k + ':' + v.ts); }
  await putList(k, keep); return keep[0];
}
export async function read(doc, ts) { const r = await idbGet('docs', 'ver:' + keyOf(doc) + ':' + ts); return r ? JSON.parse(r.data) : null; }
export async function remove(doc, ts) { const k = keyOf(doc); await idbDel('docs', 'ver:' + k + ':' + ts); await putList(k, (await listOf(k)).filter(v => v.ts !== ts)); }
export async function restoreTo(doc, ts) {
  const d = await read(doc, ts); if (!d) throw new Error('Không đọc được phiên bản này');
  await capture(doc, 'Trước khi khôi phục', true); await doc.restore(d); doc.markDirty(); return true;
}
export async function openCopy(doc, ts) {
  const d = await read(doc, ts); if (!d) throw new Error('Không đọc được phiên bản này'); const t = new Date(ts);
  const p = n => ('0' + n).slice(-2); const c = new doc.constructor(doc.shell, { name: doc.name + ' (bản ' + p(t.getHours()) + 'h' + p(t.getMinutes()) + ' ' + p(t.getDate()) + '-' + p(t.getMonth() + 1) + ')' });
  await c.restore(d); doc.shell.docs.push(c); doc.shell.showDoc(c); c.markDirty(); return c;
}

export async function openBackupCenter(doc) {
  if (!supports(doc)) return toast('Loại tài liệu này không có lịch sử phiên bản', 'warn');
  const box = h('div', { style: { maxHeight: '340px', overflowY: 'auto' } }); let shut = () => {};
  const act = fn => async () => { try { await fn(); } catch (e) { toast('Lỗi: ' + (e.message || e), 'err'); } };
  const draw = async () => {
    const L = await list(doc); box.innerHTML = '';
    if (!L.length) box.appendChild(h('div.hint', 'Chưa có phiên bản nào. Phiên bản được tạo khi mở, khi lưu và mỗi 5 phút khi có thay đổi.'));
    L.forEach(v => box.appendChild(h('div', { style: { display: 'flex', alignItems: 'center', padding: '6px 0', borderBottom: '1px solid rgba(128,128,128,.25)' } },
      h('div', { style: { flex: '1' } }, h('div', new Date(v.ts).toLocaleString('vi-VN')), h('div.hint', v.reason + ' · ' + relTime(v.ts) + ' · ' + fmtSize(v.size))),
      h('button.btn', { onclick: act(async () => { shut(null); await openCopy(doc, v.ts); }) }, 'Mở bản sao'),
      h('button.btn', { onclick: act(async () => { if (await confirmDlg('Thay nội dung hiện tại bằng phiên bản này? Nội dung hiện tại được giữ thành một phiên bản.', 'Khôi phục phiên bản')) { shut(null); await restoreTo(doc, v.ts); toast('Đã khôi phục phiên bản', 'ok'); } }) }, 'Khôi phục'),
      h('button.btn', { title: 'Xóa phiên bản', onclick: act(async () => { await remove(doc, v.ts); await draw(); }) }, ic('trash-2', 14)))));
  };
  await draw();
  return dialog({ title: 'Lịch sử phiên bản: ' + doc.name, width: 600, body: box, onOpen: (b, close) => { shut = close; }, buttons: [{ label: 'Tạo phiên bản ngay', run: async () => { const v = await capture(doc, 'Tạo thủ công', true); toast(v ? 'Đã tạo phiên bản' : 'Nội dung chưa đổi so với phiên bản gần nhất'); await draw(); return false; } }, { label: 'Đóng', primary: true, value: null }] });
}
