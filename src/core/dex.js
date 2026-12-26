// Yomi-Office Open Source v0.1.6 - Android DeX Mode, Multi-Display & Phone-to-PC Connection Engine
// Deeply integrates features from open source DeX ecosystems:
// Shrey113/Android-Dex, dotnetdreamer/open-android-dex, maze-mei/DX-Manager,
// super-magistro/DeXtop-mode, phone-connect, crossinput, Adb-Device-Manager-2

import { h, ic, esc, safeStore, VERSION } from './util.js';
import { dialog, toast, showMenu } from './ui.js';
import { settings, saveSettings } from './store.js';
import Host from './host.js';

export const DEX_KEY = 'oos_dex_mode';

export function dexSettings() {
  const s = settings();
  if (!s.dex) {
    s.dex = {
      enabled: false,
      resolution: 'auto',
      uiScale: 100,
      multiWindow: true,
      dualScreenPresenter: true,
      wakeLock: true,
      audioRoute: 'auto',
      keyboardProfile: 'windows',
      trackpadSensitivity: 1.0,
      smoothScroll: true,
      autoLaunchOnHdmi: true,
      webLinkPort: 8080,
      webLinkEnabled: false,
      scrcpyBitrate: 12,
      scrcpyFps: 60,
      scrcpyScreenOff: true
    };
  }
  return s.dex;
}

export function saveDexSettings(patch) {
  const d = Object.assign({}, dexSettings(), patch || {});
  saveSettings({ dex: d, dexForceDesktop: d.enabled });
  return d;
}

export function isDexEnvironment() {
  const d = dexSettings();
  if (d.enabled) return true;
  if (Host.isSamsungDeX && Host.isSamsungDeX()) return true;
  const isAndroid = Host.kind === 'android';
  const hasMouse = window.matchMedia && window.matchMedia('(pointer: fine)').matches;
  const isLargeLandscape = window.innerWidth >= 1024 && window.innerWidth > window.innerHeight;
  return isAndroid && (hasMouse || isLargeLandscape);
}

export function applyDexScale(percent) {
  const p = Math.max(75, Math.min(150, percent || 100));
  saveDexSettings({ uiScale: p });
  const factor = p / 100;
  document.documentElement.style.setProperty('--dex-scale', String(factor));
  document.documentElement.style.setProperty('--font-base', (13 * factor) + 'px');
  document.documentElement.style.setProperty('--rb-icon-size', Math.round(16 * factor) + 'px');
}

export function applyDexResolution(resKey) {
  saveDexSettings({ resolution: resKey });
  const root = document.getElementById('app') || document.body;
  if (resKey === '1080p') {
    root.style.maxWidth = '1920px';
  } else if (resKey === '1440p') {
    root.style.maxWidth = '2560px';
  } else if (resKey === '4k') {
    root.style.maxWidth = '3840px';
  } else if (resKey === 'ultrawide_1080') {
    root.style.maxWidth = '2560px';
  } else if (resKey === 'ultrawide_1440') {
    root.style.maxWidth = '3440px';
  } else {
    root.style.maxWidth = '';
  }
  toast('Đã áp dụng định dạng hiển thị: ' + resKey.toUpperCase(), 'ok');
}

export function applyDexMode(enable, silent) {
  saveDexSettings({ enabled: !!enable });
  document.body.classList.toggle('dex-desktop-mode', !!enable);
  if (enable) {
    document.body.classList.add('touch-mode-disabled');
    const d = dexSettings();
    if (d.uiScale) applyDexScale(d.uiScale);
    if (d.resolution && d.resolution !== 'auto') applyDexResolution(d.resolution);
    if (d.wakeLock) Host.setKeepScreenOn(true);
    if (!silent) toast('Đã kích hoạt Chế độ Android DeX Desktop Mode (Thanh Ribbon đầy đủ & Đa cửa sổ)', 'ok');
  } else {
    document.body.classList.remove('touch-mode-disabled');
    document.documentElement.style.removeProperty('--dex-scale');
    document.documentElement.style.removeProperty('--font-base');
    const root = document.getElementById('app') || document.body;
    root.style.maxWidth = '';
    const d = dexSettings();
    if (d.wakeLock) Host.setKeepScreenOn(false);
    if (!silent) toast('Đã chuyển về Giao diện Di động chuẩn', 'info');
  }
  try {
    window.dispatchEvent(new CustomEvent('oos:dex_mode_changed', { detail: { enabled: !!enable } }));
  } catch (e) {}
}

export function tileWindow(direction) {
  document.body.classList.remove('dex-tiled-left', 'dex-tiled-right', 'dex-tiled-window');
  if (direction === 'left') {
    document.body.classList.add('dex-tiled-left');
    toast('Đã chia màn hình: Khung làm việc bên trái (50%)', 'info');
  } else if (direction === 'right') {
    document.body.classList.add('dex-tiled-right');
    toast('Đã chia màn hình: Khung làm việc bên phải (50%)', 'info');
  } else if (direction === 'window') {
    document.body.classList.add('dex-tiled-window');
    toast('Đã chuyển thành Cửa sổ nổi tự do (Freeform Window)', 'info');
  } else {
    toast('Đã mở rộng toàn màn hình (Maximize)', 'ok');
  }
}

// -----------------------------------------------------------------------------
// Bàn Rê Chuột Ảo (Virtual Trackpad & Gesture Panel)
// -----------------------------------------------------------------------------
export function openVirtualTrackpad() {   // v0.2.1: con trỏ thật: rê, bấm, bấm đúp, chuột phải, kéo, cuộn (trước đây các nút chỉ hiện thông báo)
  const old = document.querySelector('.dex-trackpad-overlay'); if (old) { old._close(); return; }
  let sens = +dexSettings().trackpadSensitivity || 1, x = window.innerWidth / 2, y = window.innerHeight / 4, down = null, lastTap = 0;
  const cur = h('div.dex-cursor'), pad = h('div.dex-trackpad-overlay');
  const at = () => { pad.style.display = 'none'; cur.style.display = 'none'; const e = document.elementFromPoint(x, y); pad.style.display = ''; cur.style.display = ''; return e || document.body; };
  const fire = (el, t, b, n) => { const o = { bubbles: true, cancelable: true, view: window, clientX: x, clientY: y, screenX: x, screenY: y, button: b || 0, buttons: /down|move/.test(t) && (down || /down/.test(t)) ? (b === 2 ? 2 : 1) : 0, detail: n || 1 }; if (window.PointerEvent && /^mouse(down|up|move)$/.test(t)) el.dispatchEvent(new PointerEvent(t.replace('mouse', 'pointer'), Object.assign({ pointerId: 1, pointerType: 'mouse', isPrimary: true }, o))); return el.dispatchEvent(new MouseEvent(t, o)); };
  const put = () => { x = Math.max(0, Math.min(window.innerWidth - 2, x)); y = Math.max(0, Math.min(window.innerHeight - 2, y)); cur.style.left = x + 'px'; cur.style.top = y + 'px'; fire(down || at(), 'mousemove', 0); };
  const focus = el => { const f = el.closest && el.closest('input,textarea,select,[contenteditable="true"]'); if (!f) return; f.focus(); if (f.isContentEditable && document.caretRangeFromPoint) { pad.style.display = 'none'; const r = document.caretRangeFromPoint(x, y); pad.style.display = ''; if (r) { const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); } } };
  const click = b => { const el = at(); if (b === 2) { fire(el, 'mousedown', 2); fire(el, 'mouseup', 2); fire(el, 'contextmenu', 2); return; } const dbl = Date.now() - lastTap < 400; lastTap = Date.now(); fire(el, 'mousedown', 0, dbl ? 2 : 1); focus(el); fire(el, 'mouseup', 0, dbl ? 2 : 1); fire(el, 'click', 0, dbl ? 2 : 1); if (dbl) fire(el, 'dblclick', 0, 2); };
  const scroll = d => { let e = at(); if (!e.dispatchEvent(new WheelEvent('wheel', { bubbles: true, cancelable: true, deltaY: d, clientX: x, clientY: y }))) return; for (; e && e !== document.documentElement; e = e.parentElement) { const o = getComputedStyle(e).overflowY; if (e.scrollHeight > e.clientHeight + 2 && /auto|scroll/.test(o)) { e.scrollTop += d; return; } } window.scrollBy(0, d); };
  const surface = h('div.dex-trackpad-surface', h('div.text-center.muted', { style: { pointerEvents: 'none' } }, h('div.small', 'Rê 1 ngón: di chuột. Chạm: bấm trái. Chạm 2 ngón: bấm phải. Rê 2 ngón: cuộn.'))), strip = h('div.dex-trackpad-scroll-strip', ic('chevron-up', 20), h('span.small', 'CUỘN'), ic('chevron-down', 20));
  const bDrag = h('button.dex-trackpad-btn', { onclick: () => { if (down) { fire(down, 'mouseup', 0); down = null; } else { const el = at(); fire(el, 'mousedown', 0); down = el; } bDrag.classList.toggle('on', !!down); } }, ic('move', 18), ' Giữ để kéo');
  const sb = [0.8, 1, 1.5, 2.2].map(v => h('button.btn.small' + (v === sens ? '.primary' : ''), { onclick: () => { sens = v; saveDexSettings({ trackpadSensitivity: v }); sb.forEach((q, i) => q.classList.toggle('primary', [0.8, 1, 1.5, 2.2][i] === v)); } }, v + 'x'));
  pad._close = () => { if (down) fire(down, 'mouseup', 0); cur.remove(); pad.remove(); };
  pad.appendChild(h('div.dex-trackpad-header', h('b', 'Bàn rê chuột ảo'), h('div', sb, h('button.btn.small', { onclick: pad._close }, ic('x', 16), ' Đóng'))));
  pad.appendChild(h('div.dex-trackpad-body', surface, strip)); pad.appendChild(h('div.dex-trackpad-btn-row', h('button.dex-trackpad-btn', { onclick: () => click(0) }, ic('mouse', 18), ' Chuột trái'), bDrag, h('button.dex-trackpad-btn', { onclick: () => click(2) }, ic('menu', 18), ' Chuột phải')));
  let px = 0, py = 0, t0 = 0, moved = 0, two = false;
  const start = (X, Y, n) => { px = X; py = Y; if (n === 1) { t0 = Date.now(); moved = 0; two = false; } else two = true; }, move = (X, Y, n) => { const dx = X - px, dy = Y - py; px = X; py = Y; moved += Math.abs(dx) + Math.abs(dy); if (n > 1) scroll(-dy * 2); else if (!two) { x += dx * sens * 1.4; y += dy * sens * 1.4; put(); } }, end = () => { if (Date.now() - t0 < 260 && moved < 10) click(two ? 2 : 0); t0 = 0; };
  surface.addEventListener('touchstart', e => { e.preventDefault(); start(e.touches[0].clientX, e.touches[0].clientY, e.touches.length); }); surface.addEventListener('touchmove', e => { e.preventDefault(); move(e.touches[0].clientX, e.touches[0].clientY, e.touches.length); }); surface.addEventListener('touchend', e => { e.preventDefault(); if (!e.touches.length) end(); });
  let mb = false; surface.addEventListener('mousedown', e => { mb = true; start(e.clientX, e.clientY, 1); }); pad.addEventListener('mousemove', e => { if (mb) move(e.clientX, e.clientY, 1); }); pad.addEventListener('mouseup', () => { if (mb) { mb = false; end(); } });
  let sy = 0; strip.addEventListener('touchstart', e => { sy = e.touches[0].clientY; }, { passive: true }); strip.addEventListener('touchmove', e => { const v = e.touches[0].clientY; scroll((v - sy) * 3); sy = v; }, { passive: true }); strip.addEventListener('click', e => { const r = strip.getBoundingClientRect(); scroll(e.clientY < r.top + r.height / 2 ? -120 : 120); });
  document.body.appendChild(cur); document.body.appendChild(pad); put(); pad._t = { at, click, move: (dx, dy) => { x += dx; y += dy; put(); }, pos: () => [x, y] };
}

// -----------------------------------------------------------------------------
// Trình Chiếu Hai Màn Hình Độc Lập (Dual Display / Presenter View)
// -----------------------------------------------------------------------------
export function startDualScreenPresenter(doc) {   // v0.2.1: chiếu thật ra màn hình thứ hai (ppt/extshow.js), thay bảng điều khiển mẫu của các bản trước
  const d = doc && doc.kind === 'ppt' ? doc : window.OOS && window.OOS.docs.filter(x => x.kind === 'ppt').pop();
  if (!d) { toast('Hãy mở một bài trình chiếu trước', 'warn'); return; }
  if (window.OOS && window.OOS.cur !== d) window.OOS.showDoc(d);
  import('../ppt/cmds.js').then(P => P.startShow(d, d.cur || 0, true));
}

// -----------------------------------------------------------------------------
// Status Bar Pill Item
// -----------------------------------------------------------------------------
export function createStatusBarItem(onRefresh) {
  const d = dexSettings();
  const isAct = isDexEnvironment();
  const pill = h('div.dex-status-pill' + (isAct ? '.on' : '.off'),
    h('span.dex-dot'),
    ic('monitor', 13),
    h('span', isAct ? 'DeX: Bật' : 'DeX')
  );

  pill.title = 'Android DeX Mode & Chiếu Màn Hình / PC Link (Nhấp để mở)';
  pill.addEventListener('click', e => {
    e.stopPropagation();
    const curAct = isDexEnvironment();
    showMenu([
      { header: 'Android DeX & Chiếu Màn Hình' },
      {
        label: curAct ? 'Tắt Chế độ DeX Desktop Mode' : 'Bật Chế độ DeX Desktop Mode',
        icon: 'monitor',
        run: () => {
          applyDexMode(!curAct);
          if (onRefresh) onRefresh();
        }
      },
      {
        label: 'Tỷ lệ hiển thị UI',
        icon: 'zoom-in',
        sub: [
          { label: '75% (Siêu nhỏ gọn)', run: () => applyDexScale(75) },
          { label: '85% (Thu nhỏ)', run: () => applyDexScale(85) },
          { label: '100% (Chuẩn Desktop)', run: () => applyDexScale(100) },
          { label: '115% (Lớn)', run: () => applyDexScale(115) },
          { label: '125% (Rất lớn)', run: () => applyDexScale(125) },
          { label: '150% (Phóng đại 4K)', run: () => applyDexScale(150) }
        ]
      },
      {
        label: 'Sắp xếp cửa sổ (Tiling)',
        icon: 'layout',
        sub: [
          { label: 'Chia đôi bên trái (50%)', run: () => tileWindow('left') },
          { label: 'Chia đôi bên phải (50%)', run: () => tileWindow('right') },
          { label: 'Cửa sổ nổi tự do (Freeform)', run: () => tileWindow('window') },
          { label: 'Toàn màn hình (Maximize)', run: () => tileWindow('max') }
        ]
      },
      {
        label: 'Bàn rê chuột ảo (Trackpad)',
        icon: 'mouse-pointer',
        run: () => openVirtualTrackpad()
      },
      {
        label: 'Trình chiếu 2 màn hình (Presenter View)',
        icon: 'presentation',
        run: () => startDualScreenPresenter(window.OOS ? window.OOS.curDoc : null)
      },
      { divider: true },
      {
        label: 'Trung tâm Cài đặt & Kết nối DeX toàn diện…',
        icon: 'settings',
        run: () => openDexControlCenterDialog()
      }
    ], { anchor: pill, align: 'right' });
  });

  return pill;
}

// -----------------------------------------------------------------------------
// Tùy Chọn DeX Trong Trang Cài Đặt (Options Section)
// -----------------------------------------------------------------------------
export function optionsSection(sec, chk, sel, num) {
  const d = dexSettings();
  return sec('Android DeX & Chiếu Màn Hình / PC Link',
    h('div.form-row.inline',
      h('label.lbl', 'Trung tâm điều khiển DeX, chiếu màn hình TV/máy chiếu & liên kết máy tính'),
      h('button.btn.primary', {
        onclick: () => openDexControlCenterDialog()
      }, ic('monitor', 14), ' Trung tâm Cài đặt & Điều khiển DeX…')
    ),
    chk('Bắt buộc bật giao diện DeX Desktop Mode (Thanh Ribbon đầy đủ & Đa cửa sổ)',
      () => dexSettings().enabled,
      v => applyDexMode(v)
    ),
    sel('Độ phân giải hiển thị DeX', [
      ['auto', 'Tự động (Theo màn hình)'],
      ['1080p', 'Full HD (1920 × 1080)'],
      ['1440p', '2K QHD (2560 × 1440)'],
      ['4k', '4K UHD (3840 × 2160)'],
      ['ultrawide_1080', 'Siêu rộng Ultrawide (2560 × 1080)'],
      ['ultrawide_1440', 'Siêu rộng Ultrawide (3440 × 1440)']
    ], () => dexSettings().resolution || 'auto', v => applyDexResolution(v)),
    sel('Tỷ lệ thu phóng giao diện (UI Scaling)', [
      ['75', '75% (Gọn gàng cho màn hình phụ)'],
      ['85', '85% (Vừa vặn)'],
      ['100', '100% (Mặc định chuẩn)'],
      ['115', '115% (Rõ ràng)'],
      ['125', '125% (Lớn cho TV phòng khách)'],
      ['150', '150% (Phóng đại 4K)']
    ], () => String(dexSettings().uiScale || 100), v => applyDexScale(+v)),
    chk('Tự động bật giao diện DeX khi cắm cáp HDMI / Type-C DisplayPort',
      () => dexSettings().autoLaunchOnHdmi !== false,
      v => saveDexSettings({ autoLaunchOnHdmi: v })
    ),
    chk('Giữ màn hình luôn sáng khi đang kết nối DeX (WakeLock / Keep-Alive)',
      () => dexSettings().wakeLock !== false,
      v => {
        saveDexSettings({ wakeLock: v });
        Host.setKeepScreenOn(v && isDexEnvironment());
      }
    ),
    sel('Sơ đồ phím tắt bàn phím ngoài', [
      ['windows', 'Chuẩn Windows (Ctrl+C, Ctrl+V, Alt+Tab, Win key)'],
      ['dex', 'Chuẩn Samsung DeX (Meta phím tắt điều hướng)'],
      ['mac', 'Chuẩn Apple Mac (Command phím tắt)']
    ], () => dexSettings().keyboardProfile || 'windows', v => saveDexSettings({ keyboardProfile: v })),
    chk('Máy chủ Web Desktop (Phone-to-PC Web Link qua mạng Wi-Fi nội bộ)',
      () => !!dexSettings().webLinkEnabled,
      async v => {
        saveDexSettings({ webLinkEnabled: v });
        if (v) {
          const res = await Host.startWebLink(dexSettings().webLinkPort || 8080);
          toast(`Đã khởi động Máy chủ Web Link trên cổng ${res.port || 8080}`, 'ok');
        } else {
          await Host.stopWebLink();
          toast('Đã dừng Máy chủ Web Link', 'info');
        }
      }
    ),
    num('Cổng máy chủ Web Link (Port)',
      () => dexSettings().webLinkPort || 8080,
      v => saveDexSettings({ webLinkPort: Math.max(1024, Math.min(65535, v || 8080)) }),
      1024, 65535
    ),
    sel('Scrcpy Mirroring: Tốc độ Bitrate truyền hình ảnh', [
      ['4', '4 Mbps (Tiết kiệm băng thông)'],
      ['8', '8 Mbps (Mượt mà)'],
      ['12', '12 Mbps (Chuẩn sắc nét 1080p 60fps)'],
      ['16', '16 Mbps (Siêu nét 2K/4K)']
    ], () => String(dexSettings().scrcpyBitrate || 12), v => saveDexSettings({ scrcpyBitrate: +v })),
    chk('Scrcpy: Tắt màn hình điện thoại khi chiếu để tiết kiệm pin và chống nóng máy',
      () => dexSettings().scrcpyScreenOff !== false,
      v => saveDexSettings({ scrcpyScreenOff: v })
    )
  );
}

// -----------------------------------------------------------------------------
// Trung Tâm Cài Đặt & Điều Khiển DeX Toàn Diện (Master Control Center Dialog)
// -----------------------------------------------------------------------------
export function openDexControlCenterDialog(initialTab) {
  const d = dexSettings();
  let curTab = initialTab || 'dashboard';

  const body = h('div.dex-guide-container', { style: { minHeight: '430px', display: 'flex', flexDirection: 'column' } });
  const navTabs = h('div.tab-bar', { style: { display: 'flex', gap: '8px', borderBottom: '2px solid #e2e8f0', marginBottom: '14px', flexWrap: 'wrap' } });
  const contentEl = h('div.tab-content', { style: { flex: 1, overflowY: 'auto', maxHeight: '460px', paddingRight: '6px' } });

  const tabs = [
    { id: 'dashboard', label: '1. Tổng quan & Trạng thái', icon: 'activity' },
    { id: 'connections', label: '2. Quản lý Kết nối Đa thiết bị', icon: 'share-2' },
    { id: 'display', label: '3. Hiển thị & Đa Cửa sổ', icon: 'monitor' },
    { id: 'input', label: '4. Bàn phím & Chuột & Trackpad', icon: 'mouse-pointer' },
    { id: 'presenter', label: '5. Trình chiếu 2 Màn hình', icon: 'presentation' },
    { id: 'tvdesktop', label: '6. Màn hình TV & Toàn bộ Ứng dụng', icon: 'layout' }
  ];

  function renderTabs() {
    navTabs.innerHTML = '';
    tabs.forEach(t => {
      const active = t.id === curTab;
      const b = h('button.tab-btn', {
        style: {
          padding: '8px 12px',
          border: 'none',
          background: 'none',
          cursor: 'pointer',
          fontWeight: active ? 'bold' : 'normal',
          borderBottom: active ? '3px solid #185abd' : '3px solid transparent',
          color: active ? '#185abd' : '#64748b',
          display: 'flex',
          alignItems: 'center',
          gap: '6px',
          fontSize: '13px'
        },
        onclick: () => { curTab = t.id; renderTabs(); renderContent(); }
      }, ic(t.icon, 16), h('span', t.label));
      navTabs.appendChild(b);
    });
  }

  async function renderContent() {
    contentEl.innerHTML = '';
    const isAct = isDexEnvironment();

    // --------------------------------- TAB 1: DASHBOARD
    if (curTab === 'dashboard') {
      const netInfo = await Host.getDeviceNetworkInfo();
      const dispInfo = await Host.getDisplayInfo();
      const ip = netInfo.ip || '127.0.0.1';
      const dispCount = (dispInfo.displays && dispInfo.displays.length) ? dispInfo.displays.length : 1;

      const grid = h('div', { style: { display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '10px', marginBottom: '14px' } },
        h('div.dex-stat-card',
          h('span.dex-stat-title', 'Chế độ DeX Desktop'),
          h('div.dex-stat-value',
            h('span.dex-dot', { style: { width: '10px', height: '10px', borderRadius: '50%', background: isAct ? '#22c55e' : '#94a3b8' } }),
            h('span', isAct ? 'Đang Bật' : 'Đang Tắt')
          )
        ),
        h('div.dex-stat-card',
          h('span.dex-stat-title', 'Màn hình phát hiện'),
          h('div.dex-stat-value', ic('monitor', 20), h('span', `${dispCount} Màn hình`))
        ),
        h('div.dex-stat-card',
          h('span.dex-stat-title', 'Địa chỉ IP thiết bị'),
          h('div.dex-stat-value', { style: { fontSize: '15px' } }, ic('wifi', 18), h('span', ip))
        )
      );

      const quickActions = h('div', { style: { display: 'flex', gap: '10px', marginBottom: '14px', flexWrap: 'wrap' } },
        h('button.btn' + (isAct ? '' : '.primary'), {
          style: { padding: '8px 16px', display: 'flex', alignItems: 'center', gap: '6px' },
          onclick: () => {
            applyDexMode(!isAct);
            renderContent();
          }
        }, ic('monitor', 16), isAct ? 'Tắt DeX Mode' : 'Bật DeX Mode ngay'),
        h('button.btn', {
          style: { padding: '8px 16px', display: 'flex', alignItems: 'center', gap: '6px' },
          onclick: () => openVirtualTrackpad()
        }, ic('mouse-pointer', 16), 'Mở Bàn rê chuột ảo'),
        h('button.btn', {
          style: { padding: '8px 16px', display: 'flex', alignItems: 'center', gap: '6px' },
          onclick: () => startDualScreenPresenter(window.OOS ? window.OOS.curDoc : null)
        }, ic('presentation', 16), 'Trình chiếu 2 màn hình'),
        h('button.btn.primary', {
          style: { padding: '8px 16px', display: 'flex', alignItems: 'center', gap: '6px' },
          onclick: () => openDexDesktopEnvironment({ mode: 'tvhome' })
        }, ic('layout', 16), 'Màn hình chính TV')
      );

      const introSec = h('div', { style: { background: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: '8px', padding: '12px', fontSize: '13px' } },
        h('b', { style: { color: '#0f172a' } }, 'Về bộ tính năng Android DeX trên Yomi-Office Open Source v' + VERSION + ':'),
        h('p', { style: { margin: '6px 0', lineHeight: '1.5' } },
          'Yomi-Office Open Source được thiết kế thích ứng hoàn hảo giữa điện thoại di động và giao diện máy tính để bàn (Samsung DeX, Motorola Ready For, Android 10+ Desktop Mode). Khi cắm cáp hoặc kết nối không dây, ứng dụng tự động mở rộng sang bố cục Ribbon 2 tầng chuyên nghiệp, hỗ trợ đa cửa sổ tự do, phím tắt phần cứng và bàn rê chuột ảo đa điểm.'
        )
      );

      contentEl.appendChild(grid);
      contentEl.appendChild(quickActions);
      contentEl.appendChild(introSec);

    // --------------------------------- TAB 2: CONNECTIONS
    } else if (curTab === 'connections') {
      const netInfo = await Host.getDeviceNetworkInfo();
      const ip = netInfo.ip || '127.0.0.1';
      const webPort = d.webLinkPort || 8080;
      const webUrl = `http://${ip}:${webPort}`;
      const scrcpyCmd = `adb connect ${ip}:5555 && scrcpy --max-size 1920 -b ${d.scrcpyBitrate || 12}M --turn-screen-off --stay-awake`;

      contentEl.appendChild(h('div.guide-sec',
        h('h3', { style: { color: '#0f172a', marginBottom: '8px' } }, 'Quản Lý Kết Nối Đa Thiết Bị & Phone-to-PC Bridge'),
        h('div', { style: { display: 'flex', flexDirection: 'column', gap: '12px' } },

          // Mode 1: Cáp DisplayPort / HDMI
          h('div.dex-conn-card',
            h('div.dex-conn-head',
              h('div', { style: { fontWeight: 'bold', display: 'flex', alignItems: 'center', gap: '6px' } },
                ic('cable', 18), h('span', '1. Kết nối Cáp Type-C sang HDMI / DisplayPort')
              ),
              h('span.dex-badge-tag.ready', 'Độ trễ = 0 ms')
            ),
            h('p.small.muted', 'Cắm trực tiếp từ cổng sạc Type-C của điện thoại sang màn hình máy tính hoặc TV:'),
            h('ul.small', { style: { paddingLeft: '18px', margin: '4px 0' } },
              h('li', 'Tự động xuất hình ảnh chuẩn 4K / 60Hz không nén.'),
              h('li', 'Khuyên dùng Hub USB-C đa cổng để vừa sạc pin vừa cắm chuột, bàn phím rời.')
            )
          ),

          // Mode 2: Không dây Miracast / Screen Cast
          h('div.dex-conn-card',
            h('div.dex-conn-head',
              h('div', { style: { fontWeight: 'bold', display: 'flex', alignItems: 'center', gap: '6px' } },
                ic('cast', 18), h('span', '2. Chiếu Không Dây (Wireless DeX / Smart View / Miracast)')
              ),
              h('button.btn.small', {
                onclick: () => {
                  if (!Host.openSystemCastSettings()) {
                    toast('Hãy mở Cài đặt → Thiết bị đã kết nối → Smart View / Cast trên điện thoại', 'info');
                  }
                }
              }, ic('external-link', 14), ' Mở Cài đặt Cast')
            ),
            h('p.small.muted', 'Không cần dây cáp, lý tưởng cho phòng họp và thuyết trình slide trên TV/Máy chiếu:'),
            h('ul.small', { style: { paddingLeft: '18px', margin: '4px 0' } },
              h('li', 'Kết nối cả điện thoại và Smart TV/máy chiếu vào cùng mạng Wi-Fi 5GHz.'),
              h('li', 'Bật Samsung DeX không dây hoặc Smart View trong bảng Cài đặt nhanh của điện thoại.')
            )
          ),

          // Mode 3: Web Desktop Server (Phone-to-PC Bridge)
          h('div.dex-conn-card', { style: { background: '#f0fdf4', borderColor: '#bbf7d0' } },
            h('div.dex-conn-head',
              h('div', { style: { fontWeight: 'bold', color: '#166534', display: 'flex', alignItems: 'center', gap: '6px' } },
                ic('globe', 18), h('span', '3. Máy Chủ Web Desktop (Phone-to-PC Wi-Fi Link)')
              ),
              h('span.dex-badge-tag.ready', 'Tích hợp sẵn trong App')
            ),
            h('p.small', 'Mở toàn bộ giao diện Yomi-Office Open Source từ trình duyệt máy tính (Chrome, Edge) trong cùng mạng Wi-Fi không cần dây cáp:'),
            h('div', { style: { display: 'flex', alignItems: 'center', gap: '8px', margin: '6px 0' } },
              h('code', { style: { background: '#ffffff', padding: '6px 12px', borderRadius: '4px', border: '1px solid #cbd5e1', fontWeight: 'bold', color: '#0f172a' } }, webUrl),
              h('button.btn.small', {
                onclick: () => {
                  Host.clipSet ? Host.clipSet(webUrl) : navigator.clipboard.writeText(webUrl);
                  toast('Đã sao chép đường dẫn: ' + webUrl, 'ok');
                }
              }, ic('copy', 14), ' Sao chép URL'),
              h('button.btn.small', {
                onclick: () => Host.openUrl(webUrl)
              }, ic('external-link', 14), ' Mở thử')
            )
          ),

          // Mode 4: Wireless ADB & Scrcpy
          h('div.dex-conn-card',
            h('div.dex-conn-head',
              h('div', { style: { fontWeight: 'bold', display: 'flex', alignItems: 'center', gap: '6px' } },
                ic('terminal', 18), h('span', '4. Trình Chiếu Nhanh Scrcpy & Wireless ADB Mirroring')
              ),
              h('span.dex-badge-tag.info', 'Dành cho Chuyên gia')
            ),
            h('p.small.muted', 'Lệnh 1-click để kết nối không dây từ máy tính PC sang điện thoại với tốc độ 60fps và tự động tắt màn hình máy:'),
            h('div', { style: { display: 'flex', alignItems: 'center', gap: '8px', margin: '4px 0' } },
              h('code', { style: { background: '#0f172a', color: '#38bdf8', padding: '6px 10px', borderRadius: '4px', fontSize: '11px', flex: 1, overflowX: 'auto' } }, scrcpyCmd),
              h('button.btn.small', {
                onclick: () => {
                  Host.clipSet ? Host.clipSet(scrcpyCmd) : navigator.clipboard.writeText(scrcpyCmd);
                  toast('Đã sao chép lệnh Scrcpy vào bộ nhớ tạm', 'ok');
                }
              }, ic('copy', 14), ' Sao chép')
            )
          )
        )
      ));

    // --------------------------------- TAB 3: DISPLAY & WINDOWS
    } else if (curTab === 'display') {
      const curRes = d.resolution || 'auto';
      const curScale = d.uiScale || 100;

      contentEl.appendChild(h('div.guide-sec',
        h('h3', { style: { color: '#0f172a', marginBottom: '8px' } }, 'Độ Phân Giải & Tỷ Lệ Hiển Thị Desktop'),
        h('div', { style: { marginBottom: '14px' } },
          h('div', { style: { fontWeight: 'bold', marginBottom: '4px' } }, 'Chọn định dạng độ phân giải hiển thị:'),
          h('div.dex-chip-group',
            [
              ['auto', 'Tự động (Native)'],
              ['1080p', 'Full HD (1920 × 1080)'],
              ['1440p', '2K QHD (2560 × 1440)'],
              ['4k', '4K UHD (3840 × 2160)'],
              ['ultrawide_1080', 'Ultrawide (2560 × 1080)'],
              ['ultrawide_1440', 'Ultrawide (3440 × 1440)']
            ].map(([k, lbl]) => {
              const chip = h('button.dex-chip' + (curRes === k ? '.active' : ''), lbl);
              chip.onclick = () => { applyDexResolution(k); renderContent(); };
              return chip;
            })
          )
        ),
        h('div', { style: { marginBottom: '14px' } },
          h('div', { style: { fontWeight: 'bold', marginBottom: '4px' } }, 'Tỷ lệ thu phóng giao diện (UI Scaling / Virtual DPI):'),
          h('div.dex-chip-group',
            [
              [75, '75% (Thu gọn)'],
              [85, '85% (Vừa vặn)'],
              [100, '100% (Chuẩn Desktop)'],
              [115, '115% (Rõ nét)'],
              [125, '125% (Lớn)'],
              [150, '150% (Phóng đại 4K)']
            ].map(([p, lbl]) => {
              const chip = h('button.dex-chip' + (curScale === p ? '.active' : ''), lbl);
              chip.onclick = () => { applyDexScale(p); renderContent(); };
              return chip;
            })
          )
        ),
        h('div', { style: { marginTop: '16px', borderTop: '1px solid #e2e8f0', paddingTop: '12px' } },
          h('div', { style: { fontWeight: 'bold', marginBottom: '6px' } }, 'Sắp xếp Đa cửa sổ & Chia màn hình (Window Tiling):'),
          h('div', { style: { display: 'flex', gap: '8px' } },
            h('button.btn', { onclick: () => tileWindow('left') }, ic('columns', 14), ' Chia trái (50%)'),
            h('button.btn', { onclick: () => tileWindow('right') }, ic('columns', 14), ' Chia phải (50%)'),
            h('button.btn', { onclick: () => tileWindow('window') }, ic('layout', 14), ' Cửa sổ nổi'),
            h('button.btn', { onclick: () => tileWindow('max') }, ic('maximize', 14), ' Toàn màn hình')
          )
        )
      ));

    // --------------------------------- TAB 4: INPUT & CONTROLS
    } else if (curTab === 'input') {
      contentEl.appendChild(h('div.guide-sec',
        h('h3', { style: { color: '#0f172a', marginBottom: '8px' } }, 'Bàn Phím, Chuột & Thiết Bị Ngoại Vi'),
        h('div', { style: { display: 'flex', flexDirection: 'column', gap: '12px' } },
          h('div.dex-conn-card',
            h('div', { style: { fontWeight: 'bold', marginBottom: '4px' } }, 'Bàn rê chuột ảo trên màn hình điện thoại (Virtual Trackpad):'),
            h('p.small.muted', 'Biến màn hình cảm ứng của điện thoại thành bàn rê chuột mượt mà khi kết nối TV/máy chiếu:'),
            h('button.btn.primary', {
              style: { alignSelf: 'flex-start', marginTop: '6px' },
              onclick: () => openVirtualTrackpad()
            }, ic('mouse-pointer', 16), ' Khởi chạy Bàn rê chuột ảo ngay')
          ),
          h('div.dex-conn-card',
            h('div', { style: { fontWeight: 'bold', marginBottom: '4px' } }, 'Sơ đồ phím tắt bàn phím ngoài (Physical Keyboard Profiles):'),
            h('div.dex-chip-group',
              [
                ['windows', 'Chuẩn Windows (Ctrl+C, Ctrl+V, Alt+Tab, Win Key)'],
                ['dex', 'Chuẩn Samsung DeX (Meta điều hướng)'],
                ['mac', 'Chuẩn Apple Mac (Command Key)']
              ].map(([k, lbl]) => {
                const chip = h('button.dex-chip' + ((d.keyboardProfile || 'windows') === k ? '.active' : ''), lbl);
                chip.onclick = () => { saveDexSettings({ keyboardProfile: k }); renderContent(); };
                return chip;
              })
            )
          ),
          h('div.dex-conn-card',
            h('div', { style: { fontWeight: 'bold', marginBottom: '4px' } }, 'Tùy chọn chống nóng & tiết kiệm pin:'),
            h('label.chk', { style: { display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer' } },
              h('input', {
                type: 'checkbox',
                checked: d.wakeLock !== false,
                onchange: e => {
                  saveDexSettings({ wakeLock: e.target.checked });
                  Host.setKeepScreenOn(e.target.checked);
                }
              }),
              h('span', 'Giữ màn hình luôn sáng khi đang kết nối DeX (WakeLock API)')
            )
          )
        )
      ));

    // --------------------------------- TAB 5: PRESENTER VIEW
    } else if (curTab === 'presenter') {
      contentEl.appendChild(h('div.guide-sec',
        h('h3', { style: { color: '#0f172a', marginBottom: '8px' } }, 'Trình Chiếu Hai Màn Hình Độc Lập (Dual Screen Presenter View)'),
        h('p', 'Tính năng độc quyền cho phép bạn điều khiển buổi thuyết trình PowerPoint hoặc đọc tài liệu Word chuyên nghiệp:'),
        h('div', { style: { display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px', margin: '12px 0' } },
          h('div', { style: { border: '1px solid #cbd5e1', borderRadius: '8px', padding: '12px', background: '#f8fafc' } },
            h('div', { style: { fontWeight: 'bold', color: '#185abd', marginBottom: '4px' } }, 'Màn hình Điện thoại (Presenter Console)'),
            h('ul.small', { style: { paddingLeft: '16px' } },
              h('li', 'Hiển thị slide hiện tại & slide kế tiếp.'),
              h('li', 'Đồng hồ bấm giờ và đếm ngược thời gian.'),
              h('li', 'Ghi chú diễn giả (Speaker Notes) bí mật.'),
              h('li', 'Bút laser ảo và công cụ vẽ chú thích.')
            )
          ),
          h('div', { style: { border: '1px solid #cbd5e1', borderRadius: '8px', padding: '12px', background: '#f8fafc' } },
            h('div', { style: { fontWeight: 'bold', color: '#166534', marginBottom: '4px' } }, 'Màn hình TV / Máy chiếu ngoài'),
            h('ul.small', { style: { paddingLeft: '16px' } },
              h('li', 'Toàn màn hình sạch sẽ, không lộ thanh công cụ.'),
              h('li', 'Độ nét tối đa 4K 60fps chuẩn điện ảnh.'),
              h('li', 'Hiệu ứng chuyển slide mượt mà.'),
              h('li', 'Khán giả chỉ nhìn thấy nội dung thuyết trình.')
            )
          )
        ),
        h('button.btn.primary', {
          style: { padding: '10px 20px', fontSize: '14px', display: 'flex', alignItems: 'center', gap: '8px' },
          onclick: () => startDualScreenPresenter(window.OOS ? window.OOS.curDoc : null)
        }, ic('presentation', 18), ' Khởi chạy Chế độ Diễn giả 2 Màn hình')
      ));

    // --------------------------------- TAB 6: TV DESKTOP & ALL APPS
    } else if (curTab === 'tvdesktop') {
      const apps = await Host.getInstalledApps();
      contentEl.appendChild(h('div.guide-sec',
        h('h3', { style: { color: '#0f172a', marginBottom: '8px' } }, 'Giao Diện Màn Hình TV & Hỗ Trợ Toàn Bộ Ứng Dụng Thiết Bị'),
        h('p', 'Khi chiếu điện thoại lên màn hình TV lớn (Smart TV / Máy chiếu), bạn có thể trải nghiệm không gian làm việc Desktop hoàn chỉnh như PC: màn hình chính với hình nền, biểu tượng ứng dụng, ngăn kéo ứng dụng thiết bị và chạy đa nhiệm nhiều cửa sổ cùng lúc:'),
        h('div', { style: { display: 'flex', gap: '10px', margin: '14px 0', flexWrap: 'wrap' } },
          h('button.btn.primary', {
            style: { padding: '9px 16px', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px' },
            onclick: () => openDexDesktopEnvironment({ mode: 'tvhome' })
          }, ic('monitor', 16), ' Khởi chạy Màn hình chính TV (TV Desktop)'),
          h('button.btn', {
            style: { padding: '9px 16px', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px' },
            onclick: () => openDexDesktopEnvironment({ mode: 'tvapps' })
          }, ic('layout-grid', 16), ' Mở Ngăn chứa Toàn bộ Ứng dụng (All Apps)'),
          h('button.btn', {
            style: { padding: '9px 16px', display: 'flex', alignItems: 'center', gap: '8px', fontSize: '13px' },
            onclick: () => openDexDesktopEnvironment({ mode: 'multiwin' })
          }, ic('app-window', 16), ' Chế độ Đa nhiệm Đa cửa sổ (Multi-Window)')
        ),
        h('div.dex-conn-card',
          h('div.dex-conn-head',
            h('div', { style: { fontWeight: 'bold', display: 'flex', alignItems: 'center', gap: '6px' } },
              ic('package', 18), h('span', 'Danh sách Ứng dụng Quét được trên Thiết bị (' + apps.length + ' ứng dụng)')
            ),
            h('span.dex-badge-tag.ready', 'Sẵn sàng khởi chạy trên TV')
          ),
          h('p.small.muted', 'Bạn có thể khởi chạy bất kỳ ứng dụng nào trong số này trực tiếp trên màn hình TV:'),
          h('div', { style: { display: 'grid', gridTemplateColumns: 'repeat(2, 1fr)', gap: '8px', maxHeight: '180px', overflowY: 'auto', marginTop: '8px', paddingRight: '4px' } },
            apps.map(app => h('div', {
              style: {
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                padding: '8px 10px',
                borderRadius: '6px',
                background: '#f8fafc',
                border: '1px solid #e2e8f0'
              }
            },
              h('div', { style: { display: 'flex', alignItems: 'center', gap: '8px', overflow: 'hidden' } },
                ic(app.icon || 'package', 16),
                h('div', { style: { overflow: 'hidden' } },
                  h('div', { style: { fontSize: '12px', fontWeight: '600', whiteSpace: 'nowrap', textOverflow: 'ellipsis', overflow: 'hidden' } }, app.name),
                  h('div', { style: { fontSize: '10px', color: '#64748b', whiteSpace: 'nowrap', textOverflow: 'ellipsis', overflow: 'hidden' } }, app.packageName)
                )
              ),
              h('button.btn.small', {
                style: { padding: '2px 8px', fontSize: '11px', flexShrink: 0 },
                onclick: () => {
                  Host.launchApp(app.packageName);
                  toast('Đã gửi lệnh mở ứng dụng: ' + app.name, 'info');
                }
              }, 'Mở')
            ))
          )
        ),
        h('div.dex-conn-card', { style: { marginTop: '12px' } },
          h('div', { style: { fontWeight: 'bold', marginBottom: '8px' } }, 'Cài đặt hiển thị trên TV:'),
          h('div', { style: { display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' } },
            h('div',
              h('label.small', { style: { display: 'block', fontWeight: '500', marginBottom: '4px' } }, 'Bề rộng giao diện trên TV:'),
              h('select.sel', {
                style: { width: '100%', padding: '6px', borderRadius: '4px' },
                value: d.resolution || 'auto',
                onchange: e => {
                  saveDexSettings({ resolution: e.target.value });
                  applyDexResolution(e.target.value);
                }
              },
                h('option', { value: 'auto' }, 'Tự động theo TV (Khuyên dùng)'),
                h('option', { value: '4k' }, 'Rộng tối đa 3840 điểm (4K)'),
                h('option', { value: '1440p' }, 'Rộng tối đa 2560 điểm (2K)'),
                h('option', { value: '1080p' }, 'Rộng tối đa 1920 điểm (Full HD)')
              )
            ),
            h('div.small.muted', { style: { alignSelf: 'end' } }, 'Âm thanh: Android tự chuyển sang loa TV khi cắm HDMI hoặc truyền màn hình; muốn đổi, dùng bảng Âm lượng của máy.')
          )
        )
      ));
    }
  }

  renderTabs();
  renderContent();

  body.appendChild(navTabs);
  body.appendChild(contentEl);

  dialog({
    title: 'Trung Tâm Cài Đặt & Điều Khiển Android DeX (DeX Control Center)',
    width: 720,
    body,
    buttons: [{ label: 'Đóng', primary: true }]
  });
}

// Alias for backward compatibility
export const openDexGuideDialog = openDexControlCenterDialog;

// -----------------------------------------------------------------------------
// Khởi Tạo Động Cơ DeX Khi Mở Ứng Dụng (Initialization Engine)
// -----------------------------------------------------------------------------
export function initDexEngine() {
  const d = dexSettings();
  if (d.enabled || (d.autoLaunchOnHdmi && isDexEnvironment())) {
    applyDexMode(true, true);
  }
  if (d.uiScale && d.uiScale !== 100) {
    applyDexScale(d.uiScale);
  }
  if (d.resolution && d.resolution !== 'auto') {
    applyDexResolution(d.resolution);
  }
  if (d.wakeLock && isDexEnvironment()) {
    Host.setKeepScreenOn(true);
  }

  // Listen for native Android display changes
  window.OOS_onDisplayChanged = function (isDex) {
    if (d.autoLaunchOnHdmi) {
      applyDexMode(isDex);
    }
  };

  // Keyboard shortcut: Alt + D or Meta + D to toggle DeX Control Center
  window.addEventListener('keydown', e => {
    if ((e.altKey || e.metaKey) && (e.key === 'd' || e.key === 'D')) {
      e.preventDefault();
      openDexControlCenterDialog();
    }
  });
}

// -----------------------------------------------------------------------------
// Không Gian Làm Việc Màn Hình TV & Đa Nhiệm Đa Cửa Sổ (TV Desktop Environment)
// Hỗ trợ hiển thị toàn bộ thiết bị, ứng dụng và giao diện màn hình chính trên TV
// -----------------------------------------------------------------------------
// v0.1.6: the DeX desktop was redesigned (ChromeOS shelf + Quick Settings + Samsung DeX app drawer) -> dex16.js
export function openDexDesktopEnvironment(options = {}) { return import('./dex16.js').then(m => m.openDesktop(options)); }
