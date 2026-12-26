// v0.2.0: Hoạt hình PowerPoint đủ 4 nhóm như Microsoft PowerPoint — Xuất hiện (entr), Nhấn mạnh (emph), Thoát (exit), Đường chuyển động (path).
// Tồn đọng v0.1.9 (chỉ có hiệu ứng xuất hiện). Mô hình:
//   o.anim      = kiểu xuất hiện (giữ tương thích v0.0.7–v0.1.9), o.animEmph / o.animExit / o.animPath = kiểu nhấn mạnh / thoát / đường chuyển động
//   o.animPathD = chuỗi đường đi gốc của PowerPoint (pathCustom, tọa độ tương đối theo kích thước slide: "M 0 0 L 0.25 0.1 E")
//   o.animStart = 'click' | 'with' | 'after', o.animDur = giây, o.animDelay = giây trễ
//   s.animOrder = [[idĐốiTượng, 'entr'|'emph'|'exit'|'path', start?, dur?, delay?], …] thứ tự phát (đọc từ <p:timing>, hoặc thứ tự người dùng thêm)
export const EFFECTS = {
  entr: [['fadeIn', 'Mờ dần vào'], ['appear', 'Hiện ra'], ['flyLeft', 'Bay vào từ trái'], ['flyBottom', 'Bay vào từ dưới'], ['zoomIn', 'Phóng to'], ['bounce', 'Nảy'], ['spin', 'Xoay vào'], ['wipeIn', 'Lau vào']],
  emph: [['pulse', 'Nhịp đập'], ['growShrink', 'Phóng to/Thu nhỏ'], ['spinEmph', 'Xoay tròn'], ['teeter', 'Lắc lư'], ['blink', 'Nhấp nháy']],
  exit: [['fadeOut', 'Mờ dần ra'], ['disappear', 'Biến mất'], ['flyOutLeft', 'Bay ra bên trái'], ['flyOutBottom', 'Bay ra phía dưới'], ['zoomOut', 'Thu nhỏ biến mất']],
  path: [['pathRight', 'Đường thẳng sang phải'], ['pathLeft', 'Đường thẳng sang trái'], ['pathDown', 'Đường thẳng xuống'], ['pathUp', 'Đường thẳng lên'], ['pathCircle', 'Vòng tròn'], ['pathCustom', 'Đường tùy chỉnh (từ tệp)']]
};
export const CLASS_NAME = { entr: 'Xuất hiện', emph: 'Nhấn mạnh', exit: 'Thoát', path: 'Đường chuyển động' };
const FIELD = { entr: 'anim', emph: 'animEmph', exit: 'animExit', path: 'animPath' };
export const fieldOf = cls => FIELD[cls];
export function labelOf(cls, type) { const e = (EFFECTS[cls] || []).find(x => x[0] === type); return e ? e[1] : type; }
// đường đi tương đối (theo slide) cho các kiểu đường dựng sẵn — giống mặc định của PowerPoint (đường thẳng 25 % chiều rộng/cao)
export const PATHS = { pathRight: 'M 0 0 L 0.25 0 E', pathLeft: 'M 0 0 L -0.25 0 E', pathDown: 'M 0 0 L 0 0.25 E', pathUp: 'M 0 0 L 0 -0.25 E',
  pathCircle: 'M 0 0 C 0.069 0 0.125 0.056 0.125 0.125 C 0.125 0.194 0.069 0.25 0 0.25 C -0.069 0.25 -0.125 0.194 -0.125 0.125 C -0.125 0.056 -0.069 0 0 0 Z' };

// Thứ tự phát của một slide: dùng s.animOrder nếu hợp lệ, phần còn thiếu bổ sung theo thứ tự đối tượng (xuất hiện → đường → nhấn mạnh → thoát)
export function sequence(s) {
  const out = []; const seen = {};
  const push = (o, cls, start, dur, delay) => { const k = o.id + '|' + cls; if (seen[k] || !o[FIELD[cls]]) return; seen[k] = 1; const dVal = delay != null ? +delay : (o.animDelay != null ? +o.animDelay : 0); out.push({ o, cls, type: o[FIELD[cls]], start: start || o.animStart || 'click', dur: dur || o.animDur || null, delay: dVal > 0 ? dVal : 0 }); };
  (s.animOrder || []).forEach(a => { const o = s.objects.find(x => x.id === a[0]); if (o) push(o, a[1], a[2], a[3], a[4]); });
  s.objects.forEach(o => ['entr', 'path', 'emph', 'exit'].forEach(cls => push(o, cls, o.animStart, o.animDur, o.animDelay)));
  return out;
}
// v0.2.1 (#11): Di chuyển hiệu ứng thứ idx lên sớm hơn (delta < 0) hoặc muộn hơn (delta > 0) trong s.animOrder
export function moveOrder(s, idx, delta) {
  const seq = sequence(s);
  if (!seq.length) return false;
  const to = idx + delta;
  if (idx < 0 || idx >= seq.length || to < 0 || to >= seq.length || idx === to) return false;
  s.animOrder = seq.map(a => [a.o.id, a.cls, a.start || 'click', a.dur != null ? a.dur : null, a.delay || 0]);
  const item = s.animOrder.splice(idx, 1)[0];
  s.animOrder.splice(to, 0, item);
  return true;
}
// Đặt/xóa một hiệu ứng (giao diện Ribbon). type null = xóa.
export function setEffect(s, o, cls, type) {
  const f = FIELD[cls]; if (!f) return;
  if (!o.id) o.id = 'o' + Math.random().toString(36).slice(2, 9);
  s.animOrder = (s.animOrder || []).filter(a => !(a[0] === o.id && a[1] === cls));
  if (type && type !== 'none') { o[f] = type; s.animOrder.push([o.id, cls]); if (cls === 'path' && type !== 'pathCustom') delete o.animPathD; }
  else delete o[f];
  if (!s.animOrder.length) delete s.animOrder;
}

// ---------------------------------------------------------------- ĐỌC <p:timing>
// không phụ thuộc tiền tố namespace (p:, a:) — giống pptx.js
const at = (el, n) => { if (!el || !el.attributes) return null; for (let i = 0; i < el.attributes.length; i++) if (el.attributes[i].localName === n) return el.attributes[i].value; return null; };
const kid = (el, n) => { if (!el) return null; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) return c; return null; };
const kids = (el, n) => el ? Array.prototype.slice.call(el.getElementsByTagNameNS('*', n)) : [];
function directDelayMs(ct) {
  const scl = kid(ct, 'stCondLst');
  const cond = scl ? kid(scl, 'cond') : null;
  if (!cond) return 0;
  const v = at(cond, 'delay');
  if (!v || v === 'indefinite') return 0;
  const n = parseInt(v, 10);
  return isNaN(n) || n < 0 ? 0 : n;
}
function entrOf(id, sub) { if (id === 1) return 'appear'; if (id === 2) return sub === 8 ? 'flyLeft' : 'flyBottom'; if (id === 22) return 'wipeIn'; if (id === 53 || id === 23 || id === 31) return 'zoomIn'; if (id === 26) return 'bounce'; if (id === 21 || id === 8) return 'spin'; return 'fadeIn'; }
function exitOf(id, sub) { if (id === 1) return 'disappear'; if (id === 2) return sub === 8 ? 'flyOutLeft' : 'flyOutBottom'; if (id === 53 || id === 23 || id === 31) return 'zoomOut'; return 'fadeOut'; }
function emphOf(ct) {
  const rot = kids(ct, 'animRot')[0]; if (rot) { const by = Math.abs(+at(rot, 'by') || 0); return by >= 10800000 ? 'spinEmph' : 'teeter'; }
  const sc = kids(ct, 'animScale')[0]; if (sc) { const c = kids(ct, 'cTn').find(x => at(x, 'autoRev') === '1'); return c ? 'pulse' : 'growShrink'; }
  if (kids(ct, 'set').some(x => /visibility/.test(x.textContent || '')) || +at(ct, 'presetID') === 35) return 'blink';
  return 'pulse';
}
function pathOf(ct) { const m = kids(ct, 'animMotion')[0]; const d = m ? (at(m, 'path') || '') : ''; const norm = d.replace(/\s+/g, ' ').trim(); for (const k in PATHS) if (PATHS[k] === norm) return { type: k }; return { type: 'pathCustom', d: norm || PATHS.pathRight }; }
// doc: Document của slideN.xml; s: slide đã đọc (đối tượng có _spid). Trả số hiệu ứng đọc được.
export function readTiming(doc, s) {
  const order = []; const byId = {};
  s.objects.forEach(o => { if (o._spid) byId[o._spid] = o; if (!o.id) o.id = 'o' + Math.random().toString(36).slice(2, 9); });
  let groupEndMs = 0;
  kids(doc, 'cTn').forEach(ct => {
    const cls = at(ct, 'presetClass'); if (!FIELD[cls] && cls !== 'emph') return;
    const tg = kids(ct, 'spTgt')[0]; const o = tg && byId[at(tg, 'spid')]; if (!o) return;
    const id = +at(ct, 'presetID'), sub = +at(ct, 'presetSubtype');
    let type; if (cls === 'entr') type = entrOf(id, sub); else if (cls === 'exit') type = exitOf(id, sub); else if (cls === 'emph') type = emphOf(ct); else { const p = pathOf(ct); type = p.type; if (p.d && type === 'pathCustom') o.animPathD = p.d; }
    if (o[FIELD[cls]] && order.some(a => a[0] === o.id && a[1] === cls)) return;
    o[FIELD[cls]] = type;
    const nt = at(ct, 'nodeType'); const start = nt === 'withEffect' ? 'with' : nt === 'afterEffect' ? 'after' : 'click';
    const cts = kids(ct, 'cTn'); const beh = cts.map(x => +at(x, 'dur') * (at(x, 'autoRev') === '1' && !at(x, 'repeatCount') ? 2 : 1)).filter(x => x > 1); const dur = beh.length ? Math.max.apply(null, beh) / 1000 : null;
    const durMs = Math.round((dur || 0.5) * 1000);
    const rawDelayMs = directDelayMs(ct);
    if (start === 'click') groupEndMs = 0;
    const extraMs = start === 'after' ? Math.max(0, rawDelayMs - groupEndMs) : rawDelayMs;
    const delaySec = Math.round(extraMs) / 1000;
    if (start !== 'with') groupEndMs = rawDelayMs + durMs;
    else groupEndMs = Math.max(groupEndMs, rawDelayMs + durMs);
    if (delaySec > 0 && o.animDelay == null) o.animDelay = delaySec;
    order.push([o.id, cls, start, dur, delaySec]);
  });
  if (order.length) s.animOrder = order;
  return order.length;
}

// ---------------------------------------------------------------- GHI <p:timing>
// list: [{ id: spid, cls, type, start, dur, d }] theo thứ tự phát
export function writeTiming(list) {
  if (!list.length) return '';
  let n = 3; const tgt = id => '<p:tgtEl><p:spTgt spid="' + id + '"/></p:tgtEl>';
  const setVis = (id, c, val, delay) => '<p:set><p:cBhvr><p:cTn id="' + c + '" dur="1" fill="hold"><p:stCondLst><p:cond delay="' + (delay || 0) + '"/></p:stCondLst></p:cTn>' + tgt(id) + '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="' + val + '"/></p:to></p:set>';
  const animXY = (id, c, ms, attr, from, to) => '<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="' + c + '" dur="' + ms + '" fill="hold"/>' + tgt(id) + '<p:attrNameLst><p:attrName>' + attr + '</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="' + from + '"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="' + to + '"/></p:val></p:tav></p:tavLst></p:anim>';
  const effect = (id, c, ms, tr, filt) => '<p:animEffect transition="' + tr + '" filter="' + filt + '"><p:cBhvr><p:cTn id="' + c + '" dur="' + ms + '"/>' + tgt(id) + '</p:cBhvr></p:animEffect>';
  const clicks = []; let cur = null;
  list.forEach((a, i) => { const st = i === 0 && a.start !== 'click' ? 'click' : a.start; if (st === 'click' || !cur) { cur = []; clicks.push(cur); } cur.push(Object.assign({}, a, { start: st === 'click' ? 'click' : st })); });
  const pars = clicks.map(group => {
    const c0 = n; n += 2; let t = 0;
    const effs = group.map(a => {
      const ms = Math.round((a.dur || 0.5) * 1000), c = n; n += 6; const extraDelay = Math.max(0, Math.round((a.delay || 0) * 1000)); const delay = (a.start === 'after' ? t : 0) + extraDelay; if (a.start !== 'with') t = delay + ms; else t = Math.max(t, delay + ms);
      let pid = 10, sub = 0, body = '';
      if (a.cls === 'entr') {
        const E = { fadeIn: [10, 0], appear: [1, 0], flyLeft: [2, 8], flyBottom: [2, 4], wipeIn: [22, 4], zoomIn: [53, 16], bounce: [26, 0], spin: [21, 1] }[a.type] || [10, 0]; pid = E[0]; sub = E[1];
        body = setVis(a.id, c + 1, 'visible');
        if (a.type === 'flyLeft') body += animXY(a.id, c + 2, ms, 'ppt_x', '0-#ppt_w/2', '#ppt_x');
        else if (a.type === 'flyBottom') body += animXY(a.id, c + 2, ms, 'ppt_y', '1+#ppt_h/2', '#ppt_y');
        else if (a.type === 'wipeIn') body += effect(a.id, c + 2, ms, 'in', 'wipe(down)');
        else if (a.type === 'spin') body += effect(a.id, c + 2, ms, 'in', 'wheel(1)');
        else if (a.type !== 'appear') body += effect(a.id, c + 2, ms, 'in', 'fade');
      } else if (a.cls === 'exit') {
        const E = { fadeOut: [10, 0], disappear: [1, 0], flyOutLeft: [2, 8], flyOutBottom: [2, 4], zoomOut: [53, 16] }[a.type] || [10, 0]; pid = E[0]; sub = E[1];
        if (a.type === 'flyOutLeft') body = animXY(a.id, c + 2, ms, 'ppt_x', '#ppt_x', '0-#ppt_w/2');
        else if (a.type === 'flyOutBottom') body = animXY(a.id, c + 2, ms, 'ppt_y', '#ppt_y', '1+#ppt_h/2');
        else if (a.type !== 'disappear') body = effect(a.id, c + 2, ms, 'out', 'fade');
        body += setVis(a.id, c + 1, 'hidden', a.type === 'disappear' ? 0 : ms - 1);
      } else if (a.cls === 'emph') {
        const E = { pulse: 26, growShrink: 6, spinEmph: 8, teeter: 32, blink: 35 }[a.type] || 26; pid = E;
        if (a.type === 'spinEmph') body = '<p:animRot by="21600000"><p:cBhvr><p:cTn id="' + (c + 2) + '" dur="' + ms + '" fill="hold"/>' + tgt(a.id) + '<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>';
        else if (a.type === 'teeter') body = '<p:animRot by="120000"><p:cBhvr><p:cTn id="' + (c + 2) + '" dur="' + Math.round(ms / 4) + '" autoRev="1" repeatCount="2000" fill="hold"/>' + tgt(a.id) + '<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>';
        else if (a.type === 'blink') body = '<p:set><p:cBhvr><p:cTn id="' + (c + 2) + '" dur="' + Math.round(ms / 2) + '" autoRev="1" fill="hold"/>' + tgt(a.id) + '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>';
        else body = '<p:animScale><p:cBhvr><p:cTn id="' + (c + 2) + '" dur="' + (a.type === 'pulse' ? Math.round(ms / 2) : ms) + '"' + (a.type === 'pulse' ? ' autoRev="1"' : '') + ' fill="hold"/>' + tgt(a.id) + '</p:cBhvr><p:by x="' + (a.type === 'pulse' ? 105000 : 150000) + '" y="' + (a.type === 'pulse' ? 105000 : 150000) + '"/></p:animScale>';
      } else { // path
        pid = 0; const d = a.type === 'pathCustom' ? (a.d || PATHS.pathRight) : PATHS[a.type] || PATHS.pathRight;
        body = '<p:animMotion origin="layout" path="' + d + '" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn id="' + (c + 2) + '" dur="' + ms + '" fill="hold"/>' + tgt(a.id) + '<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>';
      }
      const nt = a.start === 'with' ? 'withEffect' : a.start === 'after' ? 'afterEffect' : 'clickEffect';
      return '<p:par><p:cTn id="' + c + '" presetID="' + pid + '" presetClass="' + a.cls + '" presetSubtype="' + sub + '" fill="hold" nodeType="' + nt + '"><p:stCondLst><p:cond delay="' + delay + '"/></p:stCondLst><p:childTnLst>' + body + '</p:childTnLst></p:cTn></p:par>';
    });
    return '<p:par><p:cTn id="' + c0 + '" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="' + (c0 + 1) + '" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' + effs.join('') + '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>';
  });
  return '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' + pars.join('') + '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';
}

// ---------------------------------------------------------------- TRÌNH CHIẾU
// Chia chuỗi hiệu ứng thành các "bước bấm" (Cùng lúc / Sau mục trước gộp vào bước trước)
export function clickSteps(seq) { const steps = []; seq.forEach((a, i) => { if (i === 0 || a.start === 'click') steps.push([]); steps[steps.length - 1].push(a); }); return steps; }
// Đường đi tương đối → điểm cuối (px) theo kích thước slide
function endPoint(d, SW, SH) { const nums = String(d || '').replace(/[A-Za-z]/g, ' ').trim().split(/\s+/).map(Number).filter(x => !isNaN(x)); if (nums.length < 2) return [0, 0]; return [nums[nums.length - 2] * SW, nums[nums.length - 1] * SH]; }
// Phát một bước: elOf(o) trả phần tử DOM của đối tượng. Trả thời gian (ms) của bước.
export function playStep(step, elOf, SW, SH) {
  let t = 0, prevStart = 0, total = 0;
  step.forEach(a => {
    const el = elOf(a.o); if (!el) return;
    const ms = Math.round((a.dur || 0.5) * 1000);
    const extraDelay = Math.max(0, Math.round((a.delay || 0) * 1000));
    const base = a.start === 'after' ? t : a.start === 'with' ? prevStart : 0;
    const delay = base + extraDelay;
    prevStart = delay;
    if (a.start !== 'with') t = delay + ms; else t = Math.max(t, delay + ms);
    total = Math.max(total, delay + ms);
    setTimeout(() => {
      el.style.webkitAnimationDuration = el.style.animationDuration = ms + 'ms';
      if (a.cls === 'entr') { el.style.opacity = ''; el.style.visibility = ''; restart(el, 'anim-' + a.type); }
      else if (a.cls === 'emph') restart(el, 'anim-' + a.type);
      else if (a.cls === 'exit') { restart(el, 'anim-' + a.type); setTimeout(() => { el.style.visibility = 'hidden'; }, a.type === 'disappear' ? 0 : ms); }
      else if (a.cls === 'path') {
        if (a.type === 'pathCircle') { restart(el, 'anim-pathCircle'); return; }
        const p = endPoint(a.type === 'pathCustom' ? a.o.animPathD : PATHS[a.type], SW, SH);
        const base = el.dataset.baseTf != null ? el.dataset.baseTf : (el.dataset.baseTf = el.style.transform || '');
        el.style.webkitTransition = el.style.transition = 'transform ' + ms + 'ms ease-in-out, -webkit-transform ' + ms + 'ms ease-in-out';
        const tf = 'translate(' + p[0].toFixed(1) + 'px,' + p[1].toFixed(1) + 'px) ' + base; el.style.webkitTransform = el.style.transform = tf;
      }
    }, delay);
  });
  return total;
}
function restart(el, cls) { Array.prototype.slice.call(el.classList).forEach(c => { if (c.indexOf('anim-') === 0) el.classList.remove(c); }); void el.offsetWidth; el.classList.add(cls); }
// Trạng thái ban đầu khi vào slide: đối tượng có hiệu ứng xuất hiện bị ẩn tới khi phát
export function prepareSlide(seq, elOf) { const done = {}; seq.forEach(a => { if (done[a.o.id]) return; done[a.o.id] = 1; if (a.cls === 'entr') { const el = elOf(a.o); if (el) el.style.opacity = '0'; } }); }
