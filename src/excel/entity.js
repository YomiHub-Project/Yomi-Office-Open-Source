// Yomi-Office Open Source v0.1.9 — kiểu dữ liệu tự tạo (Entity) + hàm dấu chấm của Excel 365 (Feature Check #6/#11):
// ENTITY, FORMATNUMBER, .SetFields, .RemoveFields, .SetEntityText, .GetFields, .GetFieldNames, .GetFieldValues,
// .HasField, .SetIcon, .SetNumberFormat; FIELDVALUE / A2.Field đọc trường của Entity.
// Cú pháp dấu chấm (A2.Team, A2.SetFields(...)) được bộ phân tích công thức (formula.js) đổi thành FIELDVALUE / .TÊNHÀM(giá trị, …).
import { defFn, FN, Ref, num, str, isArr } from './formula.js';
import { Err, E, errOf, key } from './model.js';
import { registerMeta } from './functions.js';

const LOOK = 'Tra cứu & Tham chiếu', TEXT = 'Văn bản';
const chk = v => { if (v instanceof Err) throw v; return v; };
function def(name, cat, sig, desc, f) { defFn(name, f); if (registerMeta) registerMeta(name, cat, sig, desc); }
function scalar(c, v) { if (v instanceof Ref) return c.deref(v, true); if (isArr(v)) return v[0][0]; return v; }
function cellVal(c, v) { if (v instanceof Ref) return v.rows === 1 && v.cols === 1 ? c.deref(v, true) : c.deref(v); return v; }
function list(c, v) { if (v == null) return []; if (v instanceof Ref) v = c.deref(v); if (isArr(v)) { const o = []; v.forEach(r => r.forEach(x => o.push(x))); return o; } return [v]; }

export class Entity {
  constructor(text, fields, basic, extra) {
    this._entity = true; this.text = text == null ? '' : String(text);
    this.fields = fields || [];            // [{ name, value }] — tên không phân biệt hoa thường, giữ cách viết cuối cùng
    if (basic !== undefined) this.basic = basic; // giá trị gốc (số/chuỗi có thêm trường)
    if (extra) { if (extra.icon) this.icon = extra.icon; if (extra.fmt) this.fmt = extra.fmt; }
  }
  find(name) { const n = String(name).toLowerCase(); for (let i = 0; i < this.fields.length; i++) if (this.fields[i].name.toLowerCase() === n) return i; return -1; }
  get(name) { const i = this.find(name); return i < 0 ? undefined : this.fields[i].value; }
  copy() { return new Entity(this.text, this.fields.map(f => ({ name: f.name, value: f.value })), this.basic, { icon: this.icon, fmt: this.fmt }); }
  toString() { return this.text; }
  toJSON() { return this.text; }   // ảnh chụp/JSON: lưu văn bản hiển thị, công thức sẽ tính lại khi mở
}
export const isEntity = v => !!(v && v._entity);

function displayOf(v) { if (isEntity(v)) return v.text; if (v == null) return ''; const s = str(v); return s instanceof Err ? '' : s; }
// value → Entity có thể sửa (số/chuỗi có thêm trường giữ nguyên giá trị gốc)
function asEntity(v) {
  if (v instanceof Err) throw v;
  if (isEntity(v)) return v.copy();
  if (v == null || v === '') throw E.VALUE;
  return new Entity(displayOf(v), [], v);
}
// cặp tên/giá trị: tên có thể là mảng (A2.GetFieldNames()) đi cùng mảng giá trị
function setPairs(c, e, args) {
  if (args.length % 2) throw E.VALUE;
  for (let i = 0; i < args.length; i += 2) {
    const names = list(c, args[i]).map(x => chk(str(x)));
    let vals = cellVal(c, args[i + 1]);
    if (names.length > 1) { const vl = list(c, vals); if (vl.length !== names.length) throw E.VALUE; names.forEach((n, k) => put(e, n, vl[k])); }
    else put(e, names[0], vals);
  }
  return e;
}
function put(e, name, value) {
  if (!name) throw E.VALUE;
  if (value instanceof Err) throw value;
  const i = e.find(name);
  if (i >= 0) e.fields[i] = { name, value }; else e.fields.push({ name, value });
}
function fieldOut(v) { return isEntity(v) ? v.text : (v == null ? '' : v); }

def('ENTITY', LOOK, 'text, field_names, field_values, [field_names, field_values], …', 'Tạo kiểu dữ liệu (thực thể) có văn bản hiển thị và các trường.', (a, x, c) => {
  const t = chk(str(scalar(c, a[0]))); if (a.length < 3) throw E.VALUE;
  return setPairs(c, new Entity(t, []), a.slice(1));
});
def('.SETFIELDS', LOOK, 'value.SetFields(field_name, field_value, …)', 'Trả về bản sao của giá trị với các trường được thêm/cập nhật.', (a, x, c) => setPairs(c, asEntity(scalar(c, a[0])), a.slice(1)));
def('.REMOVEFIELDS', LOOK, 'value.RemoveFields(field_name, …)', 'Trả về bản sao của giá trị không còn các trường đã nêu.', (a, x, c) => {
  const e = asEntity(scalar(c, a[0])); const names = []; a.slice(1).forEach(v => list(c, v).forEach(n => names.push(String(chk(str(n))).toLowerCase())));
  e.fields = e.fields.filter(f => names.indexOf(f.name.toLowerCase()) < 0);
  if (!e.fields.length && e.basic !== undefined) return e.basic;
  return e;
});
def('.SETENTITYTEXT', LOOK, 'value.SetEntityText(text)', 'Đổi văn bản hiển thị của thực thể.', (a, x, c) => { const e = asEntity(scalar(c, a[0])); e.text = chk(str(scalar(c, a[1]))); return e; });
def('.SETICON', LOOK, 'value.SetIcon(icon)', 'Gắn biểu tượng cho thực thể (ký tự/emoji hiển thị trước văn bản).', (a, x, c) => { const e = asEntity(scalar(c, a[0])); e.icon = chk(str(scalar(c, a[1]))); return e; });
function wantNames(c, a) { const o = []; a.forEach(v => list(c, v).forEach(n => o.push(chk(str(n))))); return o; }
function fieldsOf(v) { if (isEntity(v)) return v; throw errOf('#FIELD!'); }
def('.GETFIELDS', LOOK, 'value.GetFields([field_name], …)', 'Mảng 2 cột: tên trường và giá trị.', (a, x, c) => {
  const e = fieldsOf(scalar(c, a[0])); const ns = wantNames(c, a.slice(1));
  const fs = ns.length ? ns.map(n => { const i = e.find(n); if (i < 0) throw errOf('#FIELD!'); return e.fields[i]; }) : e.fields;
  if (!fs.length) throw E.CALC;
  return fs.map(f => [f.name, fieldOut(f.value)]);
});
def('.GETFIELDNAMES', LOOK, 'value.GetFieldNames()', 'Danh sách tên trường (tràn xuống).', (a, x, c) => { const e = fieldsOf(scalar(c, a[0])); if (!e.fields.length) throw E.CALC; return e.fields.map(f => [f.name]); });
def('.GETFIELDVALUES', LOOK, 'value.GetFieldValues([field_name], …)', 'Giá trị của các trường (một tên → một giá trị).', (a, x, c) => {
  const e = fieldsOf(scalar(c, a[0])); const ns = wantNames(c, a.slice(1));
  if (ns.length === 1) { const v = e.get(ns[0]); if (v === undefined) throw errOf('#FIELD!'); return v; }
  const fs = ns.length ? ns.map(n => { const i = e.find(n); if (i < 0) throw errOf('#FIELD!'); return e.fields[i]; }) : e.fields;
  if (!fs.length) throw E.CALC;
  return fs.map(f => [fieldOut(f.value)]);
});
def('.HASFIELD', LOOK, 'value.HasField(field_name)', 'TRUE nếu giá trị có trường đã nêu.', (a, x, c) => { const v = scalar(c, a[0]); return isEntity(v) && v.find(chk(str(scalar(c, a[1])))) >= 0; });
// FIELDVALUE: đọc trường của Entity; kiểu dữ liệu trực tuyến (Cổ phiếu/Địa lý) ngoại tuyến vẫn #FIELD!
def('FIELDVALUE', LOOK, 'value, field_name', 'Lấy trường từ kiểu dữ liệu (thực thể tự tạo; Cổ phiếu/Địa lý cần trực tuyến).', (a, x, c) => {
  const v = scalar(c, a[0]); if (v instanceof Err) throw v;
  if (!isEntity(v)) throw errOf('#FIELD!');
  const r = v.get(chk(str(scalar(c, a[1])))); if (r === undefined) throw errOf('#FIELD!');
  return r == null ? 0 : r;
});

// FORMATNUMBER / .SetNumberFormat: trả về SỐ (SUM, so sánh vẫn dùng được) + định dạng ưu tiên khi ô để General
function prefFmt(ctx, fmt) {
  const s = ctx && ctx.sheet; if (!s) return;
  if (!s.prefFmt) s.prefFmt = {};
  const k = key(ctx.r, ctx.c); if (fmt) s.prefFmt[k] = fmt; else delete s.prefFmt[k];
}
function formatNumber(a, ctx, c) {
  const v = scalar(c, a[0]);
  const fmt = a[1] == null ? '' : chk(str(scalar(c, a[1])));
  if (isEntity(v)) { const e = v.copy(); e.fmt = fmt || undefined; return e; }
  const n = chk(num(v)); prefFmt(ctx, fmt); return n;
}
def('FORMATNUMBER', TEXT, 'value, [number_format]', 'Gắn định dạng số ưu tiên vào chính con số (khác TEXT: vẫn là số).', formatNumber);
def('.SETNUMBERFORMAT', TEXT, 'value.SetNumberFormat([number_format])', 'Giống FORMATNUMBER, dùng được trong chuỗi hàm dấu chấm.', formatNumber);

// VALUETOTEXT / ARRAYTOTEXT với thực thể → văn bản hiển thị (nối chuỗi trực tiếp với thực thể vẫn #VALUE! như Excel)
['VALUETOTEXT', 'ARRAYTOTEXT'].forEach(n => {
  const d = FN[n]; if (!d || d._entityWrapped) return;
  const f0 = d.f, conv = v => isEntity(v) ? v.text : v;
  d.f = (a, x, c) => {   // giữ nguyên cờ (scalar…) của hàm gốc, chỉ đổi thực thể → văn bản hiển thị
    let v = a[0];
    if (v instanceof Ref) { const m = c.deref(v); v = (v.rows === 1 && v.cols === 1) ? conv(m[0][0]) : m.map(r => r.map(conv)); }
    else if (isArr(v)) v = v.map(r => r.map(conv)); else v = conv(v);
    return f0([v].concat(a.slice(1)), x, c);
  };
  d._entityWrapped = true;
});
