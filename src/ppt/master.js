// v0.2.0: Trang chiếu Cái (Slide Master) — A6 PowerPoint #18 (P0). Đặt một lần nền, phông chữ, màu tiêu đề, chân trang, số trang, logo
// cho TẤT CẢ trang chiếu (và trang mới tạo sau đó). Đối tượng do bản cái thêm có o.fromMaster = true, khóa không cho chọn nhầm, ghi ra .pptx
// như hình bình thường nên Microsoft PowerPoint/LibreOffice hiển thị giống hệt.
import { formDlg, toast } from '../core/ui.js';
import { bytesToDataUrl } from '../core/util.js';
import Host from '../core/host.js';
import { SW, SH } from './ppt.js';

const uid = () => 'm' + Math.random().toString(36).slice(2, 9);
export function applyMasterToSlide(doc, s) {
  const M = doc.master; if (!M) return;
  s.objects = s.objects.filter(o => !o.fromMaster);
  if (M.bg) s.bg = M.bg;
  s.objects.forEach(o => { if (o.type === 'text') { if (M.font) o.font = M.font; if (M.titleColor && o.ph === 'title') o.color = M.titleColor; } });
  const add = o => s.objects.push(Object.assign({ id: uid(), fromMaster: true, locked: true }, o.type === 'text' && M.font ? { font: M.font } : {}, o));
  if (M.footer) add({ type: 'text', x: 80, y: SH - 52, w: 760, h: 36, html: M.footer.replace(/</g, '&lt;'), fontSize: 12, color: M.footerColor || '#7f7f7f', align: 'left' });
  if (M.slideNo) add({ type: 'text', x: SW - 200, y: SH - 52, w: 120, h: 36, html: '‹#›', fontSize: 12, color: M.footerColor || '#7f7f7f', align: 'right', field: 'slidenum' });
  if (M.logo) add({ type: 'image', x: SW - 40 - (M.logoW || 140), y: 24, w: M.logoW || 140, h: M.logoH || 70, src: M.logo, alt: 'Logo' });
}
export function applyMasterAll(doc) { doc.slides.forEach(s => applyMasterToSlide(doc, s)); }

export async function masterDialog(doc) {
  const M = doc.master || {};
  const v = await formDlg('Trang chiếu Cái — áp dụng cho mọi trang chiếu', [
    { key: 'bg', type: 'color', label: 'Màu nền', value: M.bg || '#ffffff' },
    { key: 'font', label: 'Phông chữ toàn bộ (để trống = giữ nguyên)', value: M.font || '' },
    { key: 'titleColor', type: 'color', label: 'Màu tiêu đề', value: M.titleColor || (doc.theme && doc.theme.colors ? doc.theme.colors[0] : '#1f3864') },
    { key: 'footer', label: 'Chân trang (vd tên công ty, ngày)', value: M.footer || '' },
    { key: 'footerColor', type: 'color', label: 'Màu chân trang', value: M.footerColor || '#7f7f7f' },
    { key: 'slideNo', type: 'checkbox', label: 'Hiện số trang', value: !!M.slideNo },
    { key: 'logo', type: 'checkbox', label: (M.logo ? 'Giữ / đổi logo' : 'Chèn logo') + ' (góc trên phải)', value: !!M.logo },
    { key: 'off', type: 'checkbox', label: 'Tắt Trang chiếu Cái (gỡ chân trang/số trang/logo khỏi mọi trang)', value: false }
  ]);
  if (!v) return;
  if (v.off) { doc.change('Tắt Trang chiếu Cái', () => { doc.slides.forEach(s => { s.objects = s.objects.filter(o => !o.fromMaster); }); doc.master = null; }); return toast('Đã tắt Trang chiếu Cái'); }
  let logo = M.logo || null, lw = M.logoW, lh = M.logoH;
  if (v.logo && (!M.logo || confirm('Chọn ảnh logo mới? (Hủy = giữ logo cũ)'))) {
    const f = (await Host.openFiles('image/*', false) || [])[0];
    if (f) { const ext = (f.name.split('.').pop() || 'png').toLowerCase(); logo = bytesToDataUrl(f.bytes, 'image/' + (ext === 'jpg' ? 'jpeg' : ext)); const im = new Image(); await new Promise(r => { im.onload = r; im.onerror = r; im.src = logo; }); const k = Math.min(160 / (im.naturalWidth || 160), 80 / (im.naturalHeight || 80)); lw = Math.round((im.naturalWidth || 160) * k); lh = Math.round((im.naturalHeight || 80) * k); }
  }
  if (!v.logo) logo = null;
  doc.change('Trang chiếu Cái', () => { doc.master = { bg: v.bg && v.bg.toLowerCase() !== '#ffffff' ? v.bg : null, font: (v.font || '').trim() || null, titleColor: v.titleColor || null, footer: (v.footer || '').trim(), footerColor: v.footerColor, slideNo: !!v.slideNo, logo, logoW: lw, logoH: lh }; applyMasterAll(doc); });
  toast('Đã áp dụng Trang chiếu Cái cho ' + doc.slides.length + ' trang chiếu');
}
