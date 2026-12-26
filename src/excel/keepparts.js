// v0.2.1: giữ nguyên điều khiển biểu mẫu / ActiveX / OLE / nút xoay… của trang tính khi lưu lại .xlsx/.xlsm (0.2.0 làm mất).
// Các tệp thành phần liên quan được chép nguyên văn, tên thêm tiền tố k_ để không trùng tệp do ứng dụng tạo.
import { bytesToDataUrl, b64FromBytes, utf8Decode, utf8Encode } from '../core/util.js';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', kp = p => p.replace(/([^/]+)$/, m => /^k_/.test(m) ? m : 'k_' + m), relPath = p => p.replace(/([^/]+)$/, '_rels/$1.rels');
const norm = (base, t) => { if (t.charAt(0) === '/') return t.slice(1); const a = base.split('/'); a.pop(); t.split('/').forEach(x => { if (x === '..') a.pop(); else if (x !== '.') a.push(x); }); return a.join('/'); };
const unb64 = s => { const b = atob(s), o = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) o[i] = b.charCodeAt(i); return o; };
const kid = (e, n) => { for (let c = e && e.firstChild; c; c = c.nextSibling) if (c.localName === n) return c; return null; };

let _ct = { zip: null, map: null };
async function ctOf(zip) { if (_ct.zip === zip) return _ct.map; const t = await zip.file('[Content_Types].xml').async('string'), m = { d: {}, o: {} }; t.replace(/<Default\s[^>]*>/g, x => { m.d[/Extension="([^"]+)"/.exec(x)[1].toLowerCase()] = /ContentType="([^"]+)"/.exec(x)[1]; return x; }); t.replace(/<Override\s[^>]*>/g, x => { m.o[/PartName="\/?([^"]+)"/.exec(x)[1]] = /ContentType="([^"]+)"/.exec(x)[1]; return x; }); _ct = { zip, map: m }; return m; }
async function take(zip, path, parts, depth) {
  const k = kp(path); if (parts[k] || depth > 4) return k; const f = zip.file(path); if (!f) return null; const m = await ctOf(zip); let bytes = await f.async('uint8array'); parts[k] = { b: '', ct: m.o[path] || m.d[path.split('.').pop().toLowerCase()] || 'application/octet-stream' };
  parts[k].b = b64FromBytes(bytes); const rf = zip.file(relPath(path)); if (rf) { let t = await rf.async('string'); const l = []; t.replace(/<Relationship\s[^>]*>/g, x => { l.push(x); return x; }); for (const x of l) { if (/TargetMode="External"/.test(x)) continue; const tg = /Target="([^"]+)"/.exec(x)[1]; await take(zip, norm(path, tg), parts, depth + 1); t = t.replace(x, x.replace('Target="' + tg + '"', 'Target="' + kp(tg) + '"')); } parts[k].r = t; } return k;
}
// gọi sau khi đọc trang; root = <worksheet>, srels = { id: {target (đường dẫn đủ), type} }
export async function readControls(zip, s, root, srels) {
  const c = kid(root, 'controls'), o = kid(root, 'oleObjects'); let ac = null; if (!c && !o) for (let n = root.firstChild; n; n = n.nextSibling) if (n.localName === 'AlternateContent' && n.getElementsByTagNameNS('*', 'controls').length) ac = n; if (!c && !o && !ac) return;
  const S = new XMLSerializer(), ids = {}, parts = {}, rels = []; let xml = [o, c, ac].filter(Boolean).map(e => S.serializeToString(e)).join(''); xml = xml.replace(/<mc:Choice(?![^>]*xmlns:x14=)([^>]*Requires="x14")/g, '<mc:Choice xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"$1'); xml.replace(/r:id="([^"]+)"/g, (m, i) => { ids[i] = 1; return m; });
  for (const i in ids) { const r = srels[i]; if (!r) continue; const k = await take(zip, r.target, parts, 0); if (k) rels.push([i, r.type, k]); } const lg = kid(root, 'legacyDrawing'); let vml = null; if (lg) { const id = lg.getAttribute('r:id') || lg.getAttributeNS(REL, 'id'), r = srels[id]; if (r) { const tmp = {}; const k = await take(zip, r.target, tmp, 0); if (k) { vml = utf8Decode(unb64(tmp[k].b)); s._vmlRels = tmp[k].r; delete tmp[k]; Object.assign(parts, tmp); } } }
  s.ctl = { xml, rels, parts, vml, vrels: s._vmlRels || null }; delete s._vmlRels;
}
// đối tượng vẽ không hiển thị trong ứng dụng (điều khiển ẩn, hình ở cột ẩn): giữ nguyên XML nếu không trỏ tới tệp khác
export function keepAnchor(s, el, theFix) { const x = new XMLSerializer().serializeToString(el); if (/r:(id|embed|link|pict)="/.test(x)) return false; (s.rawA = s.rawA || []).push(x); return true; }
export function writeControls(zip, s, ct, srels, noteShapes, n) {
  const k = s.ctl; if (!k) return null; for (const p in k.parts) { if (zip.file(p)) continue; zip.file(p, unb64(k.parts[p].b)); if (k.parts[p].r) zip.file(relPath(p), k.parts[p].r); ct.push('<Override PartName="/' + p + '" ContentType="' + k.parts[p].ct + '"/>'); }
  let xml = k.xml; k.rels.forEach((r, i) => { srels.push('<Relationship Id="rIdK' + i + '" Type="' + r[1] + '" Target="/' + r[2] + '"/>'); xml = xml.split('r:id="' + r[0] + '"').join('r:id="rIdK' + i + '"'); }); let legacy = '';
  if (k.vml) { let v = k.vml.replace(/<v:shape\s(?:(?!<\/v:shape>)[\s\S])*?ObjectType="Note"[\s\S]*?<\/v:shape>/g, ''); if (noteShapes) { const b = +(/<o:idmap[^>]*data="(\d+)/.exec(v) || [0, 1])[1] * 1024 + 700; v = v.replace(/<\/xml>\s*$/, (/id="_x0000_t202"/.test(v) ? '' : '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>') + noteShapes.replace(/_x0000_s(\d+)/g, (m, d) => '_x0000_s' + (b + +d - 1025)) + '</xml>'); }
    zip.file('xl/drawings/vmlDrawingK' + n + '.vml', utf8Encode(v)); if (k.vrels) zip.file('xl/drawings/_rels/vmlDrawingK' + n + '.vml.rels', k.vrels); srels.push('<Relationship Id="rIdV1" Type="' + REL + '/vmlDrawing" Target="../drawings/vmlDrawingK' + n + '.vml"/>'); legacy = '<legacyDrawing r:id="rIdV1"/>'; }
  return { legacy, xml };
}
// nền trang tính
export async function readBgPic(zip, s, root, srels) { const p = kid(root, 'picture'), id = p && (p.getAttribute('r:id') || p.getAttributeNS(REL, 'id')), r = id && srels[id], f = r && zip.file(r.target); if (!f) return; const e = r.target.split('.').pop().toLowerCase(), m = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' }[e]; if (m) s.bg = bytesToDataUrl(await f.async('uint8array'), m); }
export function bgPic(zip, s, ct, srels, n) { const m = /^data:image\/(png|jpeg|gif|bmp);base64,([\s\S]*)$/.exec(s.bg || ''); if (!m) return ''; const f = 'xl/media/bg' + n + '.' + m[1]; zip.file(f, unb64(m[2])); ct.push('<Override PartName="/' + f + '" ContentType="image/' + m[1] + '"/>'); srels.push('<Relationship Id="rIdBG" Type="' + REL + '/image" Target="/' + f + '"/>'); return '<picture r:id="rIdBG"/>'; }
