// Yomi-Office Open Source v0.1.6 — Suite Features Integration Engine
// Deeply implements & optimizes features from:
// - LibreOffice / OpenOffice (Solver, Navigator, AutoCorrect, Detailed Document Statistics)
// - OnlyOffice (Track Changes, Document Protection, Form Content Controls, Doc Compare)
// - WPS Office (WPS JSA Scripting, Eye Protection Mode, Auto-Backup Center)
// - Google Office Suite (Editing/Suggesting/Viewing Modes, Google Sheets Functions)
// - Apache Project (Tika Document Inspector & Metadata Anonymizer, PdfBox Image Extractor)
// - Craft Project (Modern Cards, Callout Blocks, KPI Stat Widgets)
// - VBA & Macro Expansion (Immediate Window Ctrl+G, RibbonX Customizer)

import { h, ic, esc, $, $$, fmtSize, relTime, uid, safeStore, VERSION } from './util.js';
import { dialog, toast, alertDlg, promptDlg, confirmDlg, formDlg, showMenu } from './ui.js';
import { settings, saveSettings } from './store.js';
import Host from './host.js';

// ============================================================================
// 1. WPS OFFICE: EYE PROTECTION MODE (Chế độ bảo vệ mắt)
// ============================================================================
export const EYE_MODES = {
  off: { label: 'Bình thường (Mặc định)', color: null, bg: null },
  parchment: { label: 'Vàng dịu mắt (Parchment Paper)', color: '#2a261c', bg: '#fbf8eb' },
  green: { label: 'Xanh lá mát dịu (Mint Grass)', color: '#1c281e', bg: '#edf5ee' },
  rose: { label: 'Hồng ấm chống chói (Soft Warm)', color: '#2a2022', bg: '#fcf0f2' }
};

export function applyEyeProtection(doc, mode) {
  const m = EYE_MODES[mode] || EYE_MODES.off;
  saveSettings({ eyeProtection: mode });
  document.body.dataset.eye = mode;
  if (doc) {
    if (doc.sheet) {
      doc.sheet.style.backgroundColor = m.bg || '';
      doc.sheet.style.color = m.color || '';
    }
    if (doc.grid && doc.grid.canvas) {
      doc._eyeBg = m.bg;
      doc.grid.redraw();
    }
    if (doc.slideWrap) {
      doc.slideWrap.style.backgroundColor = m.bg ? '#333' : '';
    }
  }
  toast(mode === 'off' ? 'Đã tắt chế độ bảo vệ mắt' : 'Đã bật ' + m.label, 'ok');
}

export function eyeProtectionMenu(doc) {
  const cur = settings().eyeProtection || 'off';
  return Object.keys(EYE_MODES).map(k => ({
    label: EYE_MODES[k].label,
    checked: cur === k || undefined,
    swatch: EYE_MODES[k].bg || '#ffffff',
    run: () => applyEyeProtection(doc, k)
  }));
}

// ============================================================================
// 2. WPS OFFICE: BACKUP CENTER & VERSION HISTORY (Trung tâm sao lưu tự động)
// ============================================================================
const BACKUP_KEY_PREFIX = 'oos_backup_';

// v0.2.1: lịch sử phiên bản thật nằm ở core/versions.js
export function openBackupCenter(doc) { return import('./versions.js').then(m => m.openBackupCenter(doc)); }

// ============================================================================
// 3. LIBREOFFICE / OPENOFFICE: SOLVER (Bộ giải quy hoạch mục tiêu)
// ============================================================================
// v0.2.1: bộ giải thật ở core/solver.js
export function openSolverDialog(doc) { return import('./solver.js').then(m => m.openSolverDialog(doc)); }

// ============================================================================
// 4. LIBREOFFICE / OPENOFFICE: NAVIGATOR PANEL (Bộ định hướng tài liệu)
// ============================================================================
export function openNavigator(doc) {
  let navPane = $('#oos-navigator-panel');
  if (navPane) {
    navPane.remove();
    return;
  }

  navPane = h('div#oos-navigator-panel.oos-side-panel', {
    style: {
      position: 'fixed', right: '0', top: '76px', bottom: '26px', width: '280px',
      background: 'var(--panel-bg, #fdfdfd)', borderLeft: '1px solid #ccc',
      boxShadow: '-2px 0 10px rgba(0,0,0,0.1)', zIndex: '99', display: 'flex',
      flexDirection: 'column', fontSize: '13px'
    }
  });

  const header = h('div.panel-header', {
    style: { padding: '10px 14px', borderBottom: '1px solid #ddd', display: 'flex', justifyContent: 'space-between', alignItems: 'center', background: '#f5f5f5', fontWeight: 'bold' }
  },
    h('span', ic('compass', 16), ' Bộ định hướng (Navigator)'),
    h('button.btn-close', { style: { border: 'none', background: 'transparent', cursor: 'pointer' }, onclick: () => navPane.remove() }, ic('x', 16))
  );

  const content = h('div.panel-content', { style: { flex: '1', overflowY: 'auto', padding: '10px' } });

  function populateWordNavigator() {
    const headings = doc.body ? Array.from(doc.body.querySelectorAll('h1, h2, h3, h4, h5, h6')) : [];
    const tables = doc.body ? Array.from(doc.body.querySelectorAll('table')) : [];
    const images = doc.body ? Array.from(doc.body.querySelectorAll('img')) : [];

    content.appendChild(h('div.nav-section-title', { style: { fontWeight: 'bold', margin: '6px 0 4px', color: '#185abd' } }, 'Tiêu đề (' + headings.length + ')'));
    if (!headings.length) content.appendChild(h('div.muted.small', 'Không có tiêu đề (H1-H6)'));
    headings.forEach((hEl, idx) => {
      const level = parseInt(hEl.tagName.slice(1), 10);
      const item = h('div.nav-item', {
        style: { padding: '4px 6px', cursor: 'pointer', paddingLeft: (level * 12) + 'px', borderRadius: '3px' },
        onmouseenter: (e) => e.target.style.background = '#eef3fb',
        onmouseleave: (e) => e.target.style.background = '',
        onclick: () => { hEl.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
      }, hEl.textContent.trim() || ('Tiêu đề ' + (idx + 1)));
      content.appendChild(item);
    });

    content.appendChild(h('div.nav-section-title', { style: { fontWeight: 'bold', margin: '12px 0 4px', color: '#185abd' } }, 'Bảng biểu (' + tables.length + ')'));
    tables.forEach((tEl, idx) => {
      const item = h('div.nav-item', {
        style: { padding: '4px 6px', cursor: 'pointer', borderRadius: '3px' },
        onclick: () => tEl.scrollIntoView({ behavior: 'smooth', block: 'center' })
      }, ic('table', 14), ' Bảng ' + (idx + 1) + ' (' + tEl.rows.length + ' hàng)');
      content.appendChild(item);
    });

    content.appendChild(h('div.nav-section-title', { style: { fontWeight: 'bold', margin: '12px 0 4px', color: '#185abd' } }, 'Hình ảnh (' + images.length + ')'));
    images.forEach((imgEl, idx) => {
      const item = h('div.nav-item', {
        style: { padding: '4px 6px', cursor: 'pointer', borderRadius: '3px' },
        onclick: () => imgEl.scrollIntoView({ behavior: 'smooth', block: 'center' })
      }, ic('image', 14), ' Hình ' + (idx + 1));
      content.appendChild(item);
    });
  }

  function populateExcelNavigator() {
    const wb = doc.wb;
    content.appendChild(h('div.nav-section-title', { style: { fontWeight: 'bold', margin: '6px 0 4px', color: '#107c41' } }, 'Trang tính (' + wb.sheets.length + ')'));
    wb.sheets.forEach(s => {
      const item = h('div.nav-item', {
        style: { padding: '4px 6px', cursor: 'pointer', fontWeight: s === wb.cur ? 'bold' : 'normal' },
        onclick: () => { doc.activateSheet(s); doc.grid.redraw(); }
      }, ic('sheet', 14), ' ' + s.name);
      content.appendChild(item);
    });

    const tables = wb.sheets.flatMap(s => s.tables || []);
    content.appendChild(h('div.nav-section-title', { style: { fontWeight: 'bold', margin: '12px 0 4px', color: '#107c41' } }, 'Bảng dữ liệu (' + tables.length + ')'));
    tables.forEach(t => {
      const item = h('div.nav-item', {
        style: { padding: '4px 6px', cursor: 'pointer' },
        onclick: () => { doc.grid.scrollTo(t.r1, t.c1); }
      }, ic('table-2', 14), ' ' + t.name);
      content.appendChild(item);
    });
  }

  if (doc.kind === 'word') populateWordNavigator();
  else if (doc.kind === 'excel') populateExcelNavigator();
  else content.appendChild(h('div', 'Bộ định hướng cho ' + doc.meta.label));

  navPane.appendChild(header);
  navPane.appendChild(content);
  document.body.appendChild(navPane);
  toast('Đã mở Bộ định hướng (Navigator)');
}

// ============================================================================
// 5. LIBREOFFICE: AUTOCORRECT & SHORTHAND DICTIONARY (Tự động sửa lỗi & Gõ tắt)
// ============================================================================
const TYPOS = { 'teh': 'the', 'dont': "don't", 'cant': "can't", 'wont': "won't", 'adn': 'and', 'recieve': 'receive', 'seperate': 'separate' };
const SHORT = { 'dc': 'được', 'ko': 'không', 'ng': 'người', 'thg': 'tháng', 'hn': 'hôm nay', 'tg': 'thời gian', 'a/c': 'anh/chị', 'tks': 'cảm ơn', 'b/c': 'báo cáo', 'gd': 'giám đốc', 'tp': 'thành phố', 'vn': 'Việt Nam' };
// v0.2.1: từ điển này trước đây không được áp dụng khi gõ. on = sửa khi gõ, short = kèm bộ gõ tắt tiếng Việt (mặc định tắt)
export function autoCorrectCfg() { return Object.assign({ on: true, short: false, custom: {}, off: {} }, safeStore('oos_autocorrect2') || {}); }
export function getAutoCorrectDict(cfg) {
  const c = cfg || autoCorrectCfg(); const d = Object.assign({}, TYPOS, c.short ? SHORT : {}, c.custom); for (const k in c.off) if (!(k in c.custom)) delete d[k]; return d;
}
// từ vừa gõ (không gồm dấu cách) → chuỗi thay thế hoặc null; giữ kiểu chữ hoa
export function correctWord(w, cfg) {
  const c = cfg || autoCorrectCfg(); if (!c.on || !w) return null; const d = getAutoCorrectDict(c), k = w.toLowerCase(); if (!Object.prototype.hasOwnProperty.call(d, k)) return null; let v = d[k];
  if (w.length > 1 && w === w.toUpperCase() && w !== k) v = v.toUpperCase(); else if (w[0] !== k[0]) v = v[0].toUpperCase() + v.slice(1); return v === w ? null : v;
}
export function openAutoCorrectDialog() {
  const c = autoCorrectCfg(); const save = () => safeStore('oos_autocorrect2', c); const list = h('div', { style: { maxHeight: '240px', overflowY: 'auto' } });
  const draw = () => { list.innerHTML = ''; const d = getAutoCorrectDict(c); Object.keys(d).sort().forEach(k => list.appendChild(h('div', { style: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '2px 0' } }, h('span', h('b', k), ' → ' + d[k]), h('button.btn', { onclick: () => { if (k in c.custom) delete c.custom[k]; else c.off[k] = 1; save(); draw(); } }, 'Xóa')))); };
  const chk = (key, label) => { const i = h('input', { type: 'checkbox' }); i.checked = c[key]; i.addEventListener('change', () => { c[key] = i.checked; save(); draw(); }); return h('label.chk', i, h('span', label)); };
  const a = h('input.inp', { placeholder: 'Gõ tắt, ví dụ: kt' }), b = h('input.inp', { placeholder: 'Thay bằng, ví dụ: kiểm tra' }); draw();
  const add = h('button.btn', { onclick: () => { const k = a.value.trim().toLowerCase(), v = b.value.trim(); if (!k || !v || /\s/.test(k)) return toast('Nhập từ gõ tắt (không có dấu cách) và cụm thay thế', 'warn'); c.custom[k] = v; delete c.off[k]; save(); a.value = b.value = ''; draw(); } }, 'Thêm');
  dialog({ title: 'Tự động sửa lỗi khi gõ', width: 500, enterKey: false, body: h('div.form', chk('on', 'Thay thế khi gõ dấu cách (Word)'), chk('short', 'Dùng bộ gõ tắt tiếng Việt có sẵn (dc → được, ko → không…)'), h('div', { style: { display: 'flex', margin: '8px 0' } }, a, b, add), list), buttons: [{ label: 'Đóng', primary: true, value: null }] });
}

// ============================================================================
// 6. LIBREOFFICE: DETAILED DOCUMENT STATISTICS (Thống kê chi tiết tài liệu)
// ============================================================================
export function openWordCountStatistics(doc) {
  let text = '';
  if (doc.getText) text = doc.getText();
  else if (doc.body) text = doc.body.innerText || doc.body.textContent || '';

  const charsWithSpaces = text.length;
  const charsNoSpaces = text.replace(/\s+/g, '').length;
  const words = (text.trim().match(/[\wÀ-ỹ-]+/g) || []).length;
  const paragraphs = text.split(/\r?\n+/).filter(p => p.trim().length > 0).length;
  const lines = Math.max(1, Math.round(charsWithSpaces / 75));
  const pages = Math.max(1, Math.ceil(words / 350));
  const readingTimeMinutes = Math.max(1, Math.ceil(words / 200));

  const body = h('div.form',
    h('table.table', { style: { width: '100%', borderCollapse: 'collapse', lineHeight: '28px' } },
      h('tr', h('td', 'Số trang:'), h('td', { style: { fontWeight: 'bold' } }, pages.toLocaleString('vi-VN'))),
      h('tr', h('td', 'Số từ:'), h('td', { style: { fontWeight: 'bold' } }, words.toLocaleString('vi-VN'))),
      h('tr', h('td', 'Số ký tự (không có khoảng trắng):'), h('td', { style: { fontWeight: 'bold' } }, charsNoSpaces.toLocaleString('vi-VN'))),
      h('tr', h('td', 'Số ký tự (tính cả khoảng trắng):'), h('td', { style: { fontWeight: 'bold' } }, charsWithSpaces.toLocaleString('vi-VN'))),
      h('tr', h('td', 'Số đoạn văn:'), h('td', { style: { fontWeight: 'bold' } }, paragraphs.toLocaleString('vi-VN'))),
      h('tr', h('td', 'Số dòng ước tính:'), h('td', { style: { fontWeight: 'bold' } }, lines.toLocaleString('vi-VN'))),
      h('tr', h('td', 'Thời gian đọc ước tính:'), h('td', { style: { fontWeight: 'bold' } }, '~' + readingTimeMinutes + ' phút'))
    )
  );

  dialog({ title: 'Thống kê Tài liệu (Word Count & Statistics)', body, width: 420, actions: [{ label: 'Đóng', default: true }] });
}

// ============================================================================
// 7. ONLYOFFICE: TRACK CHANGES (Theo dõi thay đổi văn bản)
// ============================================================================
// (Theo dõi thay đổi của Word nằm trong word/cmds.js)

// ============================================================================
// 8. ONLYOFFICE: FORM CONTENT CONTROLS (Trường biểu mẫu tương tác)
// ============================================================================
export function insertFormControl(doc, type) {
  if (doc.kind !== 'word') return toast('Trường biểu mẫu chỉ hỗ trợ trên Word', 'warn');
  let el;
  if (type === 'checkbox') {
    el = h('span.form-control.control-check', { contentEditable: 'false', style: { display: 'inline-flex', alignItems: 'center', margin: '0 4px' } },
      h('input', { type: 'checkbox', style: { cursor: 'pointer', marginRight: '4px' } }),
      h('span', { contentEditable: 'true' }, '[Hộp chọn]')
    );
  } else if (type === 'dropdown') {
    el = h('span.form-control.control-drop', { contentEditable: 'false', style: { display: 'inline-block', margin: '0 4px' } },
      h('select.inp.small', { style: { padding: '2px 6px', borderRadius: '3px' } },
        h('option', 'Chọn giá trị…'),
        h('option', 'Tùy chọn 1'),
        h('option', 'Tùy chọn 2'),
        h('option', 'Tùy chọn 3')
      )
    );
  } else if (type === 'date') {
    el = h('span.form-control.control-date', { contentEditable: 'false', style: { display: 'inline-block', margin: '0 4px' } },
      h('input.inp.small', { type: 'date', value: new Date().toISOString().split('T')[0] })
    );
  } else {
    el = h('span.form-control.control-text', { contentEditable: 'true', style: { borderBottom: '1px dashed #185abd', background: '#f0f5ff', padding: '1px 6px' } },
      '[Nhập văn bản tại đây]'
    );
  }

  const sel = window.getSelection();
  if (sel && sel.rangeCount) {
    const range = sel.getRangeAt(0);
    range.deleteContents();
    range.insertNode(el);
  } else {
    doc.body.appendChild(el);
  }
  doc.markDirty();
  toast('Đã chèn trường biểu mẫu OnlyOffice (' + type + ')', 'ok');
}

// ============================================================================
// 9. APACHE PROJECT: TIKA METADATA INSPECTOR & ANONYMIZER
// ============================================================================
// v0.2.1: đọc/ghi docProps/core.xml thật ở core/docinfo.js
export function openTikaInspector(doc) { return import('./docinfo.js').then(m => m.openProperties(doc)); }

// ============================================================================
// 10. CRAFT PROJECT: SMART CARDS & MODERN CALLOUTS
// ============================================================================
export function insertCraftCard(doc, type) {
  let card;
  if (type === 'callout') {
    card = h('div.craft-card.callout-card', {
      style: {
        borderLeft: '4px solid #185abd', background: '#f4f8fe', padding: '12px 16px',
        margin: '12px 0', borderRadius: '0 8px 8px 0', display: 'flex', gap: '12px'
      }
    },
      h('div.card-icon', { style: { color: '#185abd', fontSize: '20px' } }, ic('info', 20)),
      h('div.card-body', { contentEditable: 'true', style: { flex: '1' } },
        h('strong', 'Lưu ý quan trọng: '), 'Nhập nội dung thông điệp hoặc ghi chú cần nhấn mạnh tại đây.'
      )
    );
  } else if (type === 'stat') {
    card = h('div.craft-card.stat-card', {
      style: {
        border: '1px solid #e0e0e0', background: '#ffffff', padding: '16px',
        margin: '12px 0', borderRadius: '8px', boxShadow: '0 2px 6px rgba(0,0,0,0.04)', display: 'inline-block', minWidth: '180px'
      }
    },
      h('div.muted.small', { contentEditable: 'true' }, 'TỔNG DOANH THU'),
      h('div.stat-number', { contentEditable: 'true', style: { fontSize: '24px', fontWeight: 'bold', color: '#107c41', margin: '4px 0' } }, '1.250.000.000 ₫'),
      h('div.stat-trend', { contentEditable: 'true', style: { fontSize: '12px', color: '#107c41' } }, '▲ +12.5% so với tháng trước')
    );
  } else {
    card = h('blockquote.craft-card.quote-card', {
      style: {
        borderLeft: '3px solid #888', fontStyle: 'italic', margin: '12px 0',
        padding: '8px 16px', color: '#555', background: '#fafafa'
      },
      contentEditable: 'true'
    }, '“Sự đơn giản là tinh hoa tối thượng của sự tinh tế.” — Leonardo da Vinci');
  }

  if (doc.kind === 'word') {
    const sel = window.getSelection();
    if (sel && sel.rangeCount) {
      sel.getRangeAt(0).insertNode(card);
    } else {
      doc.body.appendChild(card);
    }
    doc.markDirty();
    toast('Đã chèn Thẻ thông minh (Craft Project)', 'ok');
  } else {
    toast('Thẻ Craft phù hợp nhất khi soạn thảo trên Word');
  }
}

// ============================================================================
// 11. VBA & MACRO: IMMEDIATE WINDOW (Cửa sổ thực thi lệnh trực tiếp Ctrl+G)
// ============================================================================
export function openImmediateWindow(doc) {
  const logEl = h('div.immediate-log', {
    style: { height: '180px', overflowY: 'auto', background: '#1e1e1e', color: '#d4d4d4', fontFamily: 'Consolas, monospace', fontSize: '13px', padding: '8px', border: '1px solid #333' }
  });
  const cmdInput = h('input.inp', {
    placeholder: 'Nhập lệnh VBA/JSA (ví dụ: ? ActiveSheet.Name hoặc Range("A1").Value = 100)',
    style: { fontFamily: 'Consolas, monospace' }
  });

  function printLine(str, isErr) {
    const l = h('div', { style: { color: isErr ? '#f48771' : '#9cdcfe' } }, str);
    logEl.appendChild(l);
    logEl.scrollTop = logEl.scrollHeight;
  }

  printLine('Microsoft Visual Basic for Applications — Immediate Window (Yomi-Office Open Source v' + VERSION + ')');
  printLine('Gõ biểu thức bắt đầu bằng "?" để in kết quả hoặc nhập lệnh để chạy.');

  cmdInput.addEventListener('keydown', async (e) => {
    if (e.key === 'Enter') {
      const cmd = cmdInput.value.trim();
      if (!cmd) return;
      printLine('> ' + cmd);
      cmdInput.value = '';

      try {
        if (cmd.startsWith('?')) {
          const expr = cmd.slice(1).trim();
          // evaluate expression against active sheet / doc
          if (doc.kind === 'excel') {
            const v = doc.calc.evalFormula(expr, doc.wb.cur, doc.wb.cur.sel.r, doc.wb.cur.sel.c);
            printLine(String(v != null ? v : '<Empty>'));
          } else {
            const getVal = new Function('return (' + expr + ')');
            printLine(String(getVal()));
          }
        } else {
          // run as JSA / VBA statement
          if (doc.kind === 'excel') {
            const { makeJsaRuntime } = await import('../excel/vba/jsa.js');
            const { ExcelModel } = await import('../excel/vba/objects.js');
            const model = new ExcelModel(doc);
            const runtime = makeJsaRuntime(model);
            const fn = new Function('runtime', 'with(runtime) { ' + cmd + ' }');
            fn(runtime);
            doc.grid.redraw();
            printLine('Lệnh đã thực thi thành công.');
          }
        }
      } catch (err) {
        printLine('Lỗi thời gian chạy: ' + (err.message || err), true);
      }
    }
  });

  const body = h('div.form', logEl, h('div.form-row', cmdInput));
  dialog({ title: 'Immediate Window (Ctrl+G) — VBA & Macro', body, width: 600, actions: [{ label: 'Đóng', default: true }] });
  setTimeout(() => cmdInput.focus(), 50);
}

// ============================================================================
// 8. ESBUILD: TYPESCRIPT & TSX RUNNER (https://github.com/evanw/esbuild)
// ============================================================================
export async function openEsbuildEditor(doc, initialLoader = 'ts') {
  const { openEsbuildEditor: runEditor } = await import('./esbuild_runner.js');
  return runEditor(doc, initialLoader);
}

