// v0.2.1: màn hình thứ hai thật cho Chế độ Diễn giả (0.2.0 chỉ hiện thông báo).
// Android: android.app.Presentation + WebView (Bridge.extOpen/extPush/extClose). Windows: cửa sổ riêng không viền trên màn hình phụ. Trình duyệt: cửa sổ bật lên.
// Trang chiếu được gửi dưới dạng HTML đã dựng; trang nhận (#extshow) chỉ việc hiển thị.
import Host from '../core/host.js';
const CH = 'oos-ext';
export function chan(on) {   // BroadcastChannel; trình duyệt cũ dùng sự kiện storage
  if (window.BroadcastChannel) { const c = new BroadcastChannel(CH); c.onmessage = e => on(e.data); return { post: m => c.postMessage(m), close: () => c.close() }; }
  const f = e => { if (e.key === CH && e.newValue) { try { on(JSON.parse(e.newValue)); } catch (x) {} } }; window.addEventListener('storage', f);
  return { post: m => { try { localStorage.setItem(CH, JSON.stringify(Object.assign({ n: Math.random() }, m))); localStorage.removeItem(CH); } catch (x) {} }, close: () => window.removeEventListener('storage', f) };
}
// chép DOM của trang chiếu; canvas → ảnh, tắt tiếng để không phát hai lần
export function snapHtml(el) {
  const c = el.cloneNode(true), a = el.querySelectorAll('canvas'), b = c.querySelectorAll('canvas');
  for (let i = 0; i < a.length; i++) { const im = document.createElement('img'); try { im.src = a[i].toDataURL('image/png'); } catch (e) {} im.setAttribute('style', (b[i].getAttribute('style') || '') + ';width:' + a[i].offsetWidth + 'px;height:' + a[i].offsetHeight + 'px'); b[i].parentNode.replaceChild(im, b[i]); }
  [].forEach.call(c.querySelectorAll('audio'), x => x.parentNode.removeChild(x)); [].forEach.call(c.querySelectorAll('video'), x => { x.muted = true; x.setAttribute('muted', ''); });
  return c.innerHTML;
}
export async function open(onState) {
  const nat = Host.ext && Host.ext(); let last = null, on = false, ch = null, beat = null, win = null, dead = false;
  const state = (v, name) => { if (dead) return; on = v; onState(v, name); };
  if (nat) {   // Android
    window.__extState = (v, name) => { state(!!v, name); if (v && last) nat.extPush(JSON.stringify(last)); };
    const ok = nat.extOpen(); if (!ok) state(false);
  } else {
    ch = chan(m => { if (!m) return; if (m.t === 'ready') { state(true, m.name); if (last) ch.post(last); } else if (m.t === 'bye') state(false); else if (m.t === 'key') document.dispatchEvent(new KeyboardEvent('keydown', { key: m.key, bubbles: true })); });
    if (Host.kind === 'windows') { const r = await Host.extWindow(); if (!r) state(false); }
    else { win = window.open(location.pathname + '#extshow', 'oos-ext', 'width=960,height=540'); if (!win) state(false); }
    beat = setInterval(() => ch.post({ t: 'beat' }), 2000);
  }
  const send = m => { if (nat) { if (on) nat.extPush(JSON.stringify(m)); } else ch.post(m); };
  return {
    push(el, w, h2, cls, dur) { last = { t: 'slide', html: snapHtml(el), bg: el.style.background, w, h: h2, cls: cls || '', dur: dur || '' }; send(last); last = Object.assign({}, last, { cls: '', dur: '' }); },
    black(v) { send({ t: 'black', v: !!v }); }, laser(x, y) { send({ t: 'laser', x, y }); }, on: () => on,
    close() { dead = true; clearInterval(beat); if (nat) { window.__extState = null; nat.extClose(); } else { ch.post({ t: 'close' }); setTimeout(() => ch.close(), 300); if (win) try { win.close(); } catch (e) {} } }
  };
}
// phía nhận
export function receiver() {
  document.title = 'Yomi-Office: màn hình trình chiếu'; document.body.innerHTML = ''; document.body.className = 'pp-ext'; document.body.setAttribute('style', 'margin:0;background:#000;overflow:hidden;position:fixed;left:0;top:0;right:0;bottom:0;cursor:none');
  const s = document.createElement('div'), lz = document.createElement('div'), bk = document.createElement('div'); s.className = 'pp-show-slide'; document.body.appendChild(s); document.body.appendChild(lz); document.body.appendChild(bk);
  lz.setAttribute('style', 'position:fixed;width:18px;height:18px;margin:-9px 0 0 -9px;border-radius:50%;background:#ff2020;box-shadow:0 0 12px 5px rgba(255,40,40,.65);display:none;z-index:9;pointer-events:none'); bk.setAttribute('style', 'position:fixed;left:0;top:0;right:0;bottom:0;background:#000;z-index:8;display:none');
  let cur = null, seen = Date.now(), ch = null; const fit = () => { if (!cur) return; const k = Math.min(window.innerWidth / cur.w, window.innerHeight / cur.h); s.style.position = 'absolute'; s.style.width = cur.w + 'px'; s.style.height = cur.h + 'px'; s.style.webkitTransformOrigin = s.style.transformOrigin = '0 0'; s.style.webkitTransform = s.style.transform = 'scale(' + k + ')'; s.style.left = (window.innerWidth - cur.w * k) / 2 + 'px'; s.style.top = (window.innerHeight - cur.h * k) / 2 + 'px'; return k; };
  const bye = () => { try { window.chrome.webview.postMessage('close'); } catch (e) { window.close(); } };
  const take = m => { if (!m) return; seen = Date.now();
    if (m.t === 'slide') { cur = m; s.className = 'pp-show-slide'; s.innerHTML = m.html; s.style.background = m.bg || '#fff'; fit(); if (m.cls) { void s.offsetWidth; s.className = m.cls; s.style.webkitAnimationDuration = s.style.animationDuration = m.dur; } }
    else if (m.t === 'black') bk.style.display = m.v ? 'block' : 'none';
    else if (m.t === 'laser') { if (m.x == null || !cur) { lz.style.display = 'none'; return; } const r = s.getBoundingClientRect(); lz.style.left = r.left + r.width * m.x + 'px'; lz.style.top = r.top + r.height * m.y + 'px'; lz.style.display = 'block'; }
    else if (m.t === 'close') bye(); };
  window.__ext = take; window.addEventListener('resize', fit);
  if (/[?&]ext=native/.test(location.search)) return;
  ch = chan(take); ch.post({ t: 'ready', name: screen.width + '×' + screen.height }); window.addEventListener('beforeunload', () => ch.post({ t: 'bye' }));
  setInterval(() => { if (Date.now() - seen > 9000) bye(); }, 3000);
  document.addEventListener('keydown', e => ch.post({ t: 'key', key: e.key }));
}
