// v0.2.1: Đọc to văn bản. Windows/Web: speechSynthesis; Android: TextToSpeech qua Bridge (WebView không có speechSynthesis).
import { h, ic } from './util.js';
import { toast } from './ui.js';
import { settings, saveSettings } from './store.js';

const N = () => (window.OOSNative && window.OOSNative.ttsSpeak ? window.OOSNative : null);
export function chunks(t) {   // câu ≤ 220 ký tự: Chrome tự dừng khi đọc đoạn dài
  const out = []; String(t || '').replace(/\u00a0/g, ' ').split(/\n+/).forEach(p => { (p.match(/[^.!?;…]+[.!?;…]*\s*/g) || []).forEach(s => { s = s.trim(); while (s.length > 220) { let k = s.lastIndexOf(' ', 220); if (k < 60) k = 220; out.push(s.slice(0, k)); s = s.slice(k).trim(); } if (/[^\s.!?;…,\-–•]/.test(s)) out.push(s); }); }); return out;
}
export function langOf(t) { return /[ăâđêôơưàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ]/i.test(t) ? 'vi-VN' : 'en-US'; }
export function textOf(doc) {
  if (doc.kind === 'word') { const s = window.getSelection(); if (s.rangeCount && !s.isCollapsed && doc.body.contains(s.anchorNode)) return s.toString(); let r = null; if (s.rangeCount && doc.body.contains(s.anchorNode)) { r = document.createRange(); r.setStart(s.anchorNode, s.anchorOffset); r.setEnd(doc.body, doc.body.childNodes.length); } const blocks = Array.prototype.filter.call(doc.body.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,td,th,blockquote'), e => !e.querySelector('p,li,td')); const t = blocks.filter(e => !r || r.intersectsNode(e)).map(e => e.textContent).join('\n'); return t.trim() ? t : doc.body.innerText || ''; }
  if (doc.kind === 'ppt') { const pl = x => { const d = document.createElement('div'); d.innerHTML = String(x || '').replace(/<(br|\/p|\/li|\/div)[^>]*>/gi, '\n'); return d.textContent; }; const o = doc.selectedObj; if (o && (o.html || o.text)) return o.text || pl(o.html); return doc.slide.objects.map(q => q.text || pl(q.html)).filter(Boolean).concat(doc.slide.notes ? ['Ghi chú. ' + pl(doc.slide.notes)] : []).join('\n'); }
  if (doc.kind === 'excel') { const s = doc.wb.cur, R = s.sel.ranges || []; const a = R.length ? R[R.length - 1] : { r1: s.sel.r, r2: s.sel.r, c1: s.sel.c, c2: s.sel.c }; const u = s.used(), out = []; for (let r = a.r1; r <= Math.min(a.r2, u.r2) && out.length < 2000; r++) for (let c = a.c1; c <= Math.min(a.c2, u.c2); c++) { const t = doc.grid.display(r, c).text; if (t) out.push(t); } return out.join('.\n'); }
  return '';
}
let S = null;
export function stop() { if (!S) return; const s = S; S = null; s.dead = true; const n = N(); try { if (n) n.ttsStop(); else window.speechSynthesis.cancel(); } catch (e) {} if (s.bar.parentNode) s.bar.parentNode.removeChild(s.bar); }
function say() {
  const s = S; if (!s) return; if (s.i >= s.list.length) return stop(); s.lbl.textContent = (s.i + 1) + '/' + s.list.length + ' · ' + s.list[s.i].slice(0, 60); const tok = ++s.tok; const done = ok => { if (S !== s || tok !== s.tok || s.paused) return; if (ok === false) { stop(); return toast('Máy chưa cài giọng đọc cho ngôn ngữ này', 'err', 4000); } s.i++; say(); };
  const n = N(); if (n) { window.__oosTts = (id, ok) => { if (+id === tok) done(ok); }; n.ttsSpeak(s.list[s.i], s.lang, s.rate, String(tok)); return; }
  const u = new SpeechSynthesisUtterance(s.list[s.i]); u.lang = s.lang; u.rate = s.rate; const v = window.speechSynthesis.getVoices().filter(q => q.lang.replace('_', '-').toLowerCase().indexOf(s.lang.slice(0, 2)) === 0)[0]; if (v) u.voice = v;
  u.onend = () => done(true); u.onerror = e => { if (!/interrupted|canceled/.test(e.error || '')) done(false); }; s.u = u; window.speechSynthesis.speak(u);
}
export function readAloud(doc) {
  if (S) { stop(); return false; }
  if (!N() && !window.speechSynthesis) { toast('Thiết bị này không có bộ đọc văn bản', 'err'); return false; }
  const t = textOf(doc), list = chunks(t); if (!list.length) { toast('Không có văn bản để đọc', 'warn'); return false; }
  const rate = +settings().ttsRate || 1; const lbl = h('span', { style: { flex: '1', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', margin: '0 8px' } });
  const halt = () => { S.tok++; const n = N(); if (n) n.ttsStop(); else window.speechSynthesis.cancel(); };
  const go = d => { if (!S) return; halt(); S.i = Math.max(0, Math.min(S.list.length - 1, S.i + d)); if (!S.paused) setTimeout(say, 60); };
  const pb = h('button.btn', { title: 'Tạm dừng / Tiếp tục', onclick: () => { if (!S) return; S.paused = !S.paused; pb.innerHTML = ''; pb.appendChild(ic(S.paused ? 'play' : 'pause', 14)); if (S.paused) halt(); else setTimeout(say, 60); } }, ic('pause', 14));
  const sp = h('select.inp', { title: 'Tốc độ đọc', style: { width: '74px' } }, [0.5, 0.75, 1, 1.25, 1.5, 2].map(r => h('option', { value: r }, r + '×'))); sp.value = String(rate); sp.addEventListener('change', () => { if (!S) return; S.rate = +sp.value; saveSettings({ ttsRate: S.rate }); go(0); });
  const bar = h('div.oos-tts', { role: 'toolbar', style: { position: 'fixed', right: '16px', bottom: '40px', width: '420px', maxWidth: '92vw', zIndex: 500, display: 'flex', alignItems: 'center', padding: '6px', background: 'var(--panel,#fff)', color: 'var(--text,#222)', border: '1px solid rgba(128,128,128,.5)', boxShadow: '0 4px 14px rgba(0,0,0,.25)' } },
    h('button.btn', { title: 'Câu trước', onclick: () => go(-1) }, ic('skip-back', 14)), pb, h('button.btn', { title: 'Câu sau', onclick: () => go(1) }, ic('skip-forward', 14)), lbl, sp, h('button.btn', { title: 'Dừng đọc', onclick: stop }, ic('x', 14)));
  document.body.appendChild(bar); S = { list, i: 0, rate, lang: langOf(t), bar, lbl, tok: 0, paused: false }; say(); return true;
}
