// v0.2.0: Thẻ chi tiết thực thể (Entity Card) như Excel 365 — bấm biểu tượng ▣ trong ô có giá trị ENTITY, hoặc Ctrl+Shift+F5.
// Liệt kê các trường; nút "Chèn" ghi công thức =A1.Trường vào ô trống đầu tiên bên phải (giống nút "Trích xuất vào lưới" của Excel).
import { h, ic, esc } from '../core/util.js';
import { dialog, toast } from '../core/ui.js';
import { colName } from './model.js';
import { isEntity } from './entity.js';

const fieldRef = name => /^[A-Za-zÀ-ỹ_][\wÀ-ỹ]*$/.test(name) ? name : '[' + String(name).replace(/]/g, ']]') + ']';
const shown = v => isEntity(v) ? v.text : v == null ? '' : typeof v === 'number' ? String(Math.round(v * 1e10) / 1e10) : String(v && v.code ? v.code : v);

export function showEntityCard(doc, r, c) {
  const s = doc.wb.cur; const cell = s.get(r, c); const v = cell && cell.v;
  if (!isEntity(v)) { toast('Ô này không chứa kiểu dữ liệu thực thể (ENTITY)', 'err'); return false; }
  const at = colName(c) + (r + 1);
  const firstEmpty = () => { let cc = c + 1; while (s.get(r, cc) && (s.get(r, cc).v != null && s.get(r, cc).v !== '' || s.get(r, cc).f)) cc++; return cc; };
  const insert = f => { const cc = firstEmpty(); doc.setInput(r, cc, '=' + at + '.' + fieldRef(f.name)); toast('Đã chèn =' + at + '.' + fieldRef(f.name) + ' vào ' + colName(cc) + (r + 1)); };
  const rows = v.fields.map(f => { const b = h('button.btn', { title: 'Chèn trường vào ô trống bên phải' }, ic('corner-down-right', 13), ' Chèn'); b.addEventListener('click', () => insert(f));
    return h('tr', h('td.ec-name', f.name), h('td.ec-val', shown(f.value)), h('td', b)); });
  const all = h('button.btn', ic('columns-3', 13), ' Chèn tất cả trường'); all.addEventListener('click', () => v.fields.forEach(f => insert(f)));
  dialog({ title: (v.icon ? v.icon + ' ' : '▣ ') + v.text, width: 460,
    body: h('div.entity-card',
      h('div.muted', 'Thẻ thực thể của ô ' + at + (v.basic !== undefined ? ' · giá trị gốc: ' + shown(v.basic) : '') + ' · ' + v.fields.length + ' trường'),
      v.fields.length ? h('table.ec-table', h('tbody', rows)) : h('p.muted', 'Thực thể chưa có trường. Dùng ENTITY("Tên","Trường1",Giá trị1,…) hoặc ' + at + '.SetFields(…).'),
      v.fields.length ? h('div.ec-actions', all) : null),
    buttons: [{ label: 'Đóng', primary: true }] });
  return true;
}
// Ô (r,c) có giá trị thực thể và điểm bấm nằm trên biểu tượng ở đầu ô?
export function hitEntityIcon(grid, r, c, px) { const cell = grid.sheet.get(r, c); if (!cell || !isEntity(cell.v)) return false; const rc = grid.cellRect(r, c); return px - rc.x <= 20 * grid.z; }
