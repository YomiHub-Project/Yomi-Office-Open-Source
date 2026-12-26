// PPTX read/write (Office Open XML PresentationML)
import { coreXml } from '../core/docinfo.js';
import { geomXml, readGeom } from '../core/geom.js';
import { readChartXml, addChartPart } from '../core/chartpart.js';
import { ommlWriter, eqShapeXml, eqLatexOf, dropFallback } from '../math/omml_out.js';
import { pngOf, readSp } from '../excel/drawsp.js';
import { JSZipLib, esc, extOf, bytesToDataUrl, dataUrlToBytes, utf8Decode } from '../core/util.js';
import { THEMES, blankSlide, layoutObjects } from './templates.js';
import { SW, SH } from './ppt.js';
import { readTiming, writeTiming, sequence } from './anim.js';
import * as PK from './pkg.js';

const EMU = 914400 / 96; // emu per px for our 1280x720 logical canvas scaled; we use EMU per px with 96dpi then map
// PPTX default slide 13.333in x 7.5in = 12192000 x 6858000 EMU for 16:9; map to SW x SH px
// v0.0.7 fix: computed from literals — ppt.js ↔ pptx.js import each other, so SW/SH are still undefined while this module
// initialises (EMUX was NaN → every exported .pptx had x/y/cx/cy="NaN" and Microsoft PowerPoint refused to open it).
// v0.2.1: khổ khác 16:9 (4:3, A4, băng-rôn…) co đều vào khung 1280x720; SCALE.k đổi cỡ chữ theo cùng tỉ lệ
let EMUX = 9525, EMUY = 9525, FK = 1;
export function setPage(cx, cy) { EMUX = EMUY = Math.max((cx || 12192000) / 1280, (cy || 6858000) / 720); FK = EMUX / 9525; return { cx: cx || 12192000, cy: cy || 6858000, w: (cx || 12192000) / EMUX, h: (cy || 6858000) / EMUY }; }
function parseXml(t) { return new DOMParser().parseFromString(t, 'application/xml'); }
function all(el, n) { if (!el) return []; return Array.prototype.slice.call(el.getElementsByTagNameNS('*', n)); }
function kid(el, n) { if (!el) return null; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) return c; return null; }
function kids(el, n) { const o = []; if (!el) return o; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) o.push(c); return o; }
function at(el, n) { if (!el) return null; for (let i = 0; i < el.attributes.length; i++) if (el.attributes[i].localName === n) return el.attributes[i].value; return null; }

// ================================================================ READ
export async function readPptx(bytes) {
  const JSZip = await JSZipLib(); const zip = await JSZip.loadAsync(bytes);
  const txt = async p => { const f = zip.file(p); return f ? f.async('string') : null; };
  const presXml = await txt('ppt/presentation.xml');
  let ratio = '16:9', pg = setPage(), extra = null;
  let showOpts = null;
  if (presXml) {
    const pdoc = parseXml(presXml);
    const sz = all(pdoc, 'sldSz')[0];
    if (sz) { const cx = +at(sz, 'cx'), cy = +at(sz, 'cy'); ratio = Math.abs(cx / cy - 4 / 3) < 0.05 ? '4:3' : '16:9'; pg = setPage(cx, cy); }
    const pp = await txt('ppt/presProps.xml'); showOpts = (pp && parseShowPr(parseXml(pp))) || parseShowPr(pdoc); extra = PK.readPresExtra(pdoc);
  }
  const presRels = await relsOf(zip, 'ppt/_rels/presentation.xml.rels');
  // v0.0.7: PowerPoint VBA (.pptm/.ppsm/.potm)
  let vba = null; const vf = zip.file('ppt/vbaProject.bin');
  if (vf) { try { const O = await import('../excel/vba/ovba.js'); const pj = O.readVbaProject(await vf.async('uint8array')); const sf = zip.file('oos/vba-source.json'); if (sf) pj.modules = O.applySidecar(pj.modules, await sf.async('string')); pj.modules.forEach(m => { delete m.rawCode; }); vba = { modules: pj.modules, shortcuts: {}, codepage: pj.codepage }; } catch (e) { console.warn('VBA', e); vba = { modules: [], shortcuts: {}, error: String(e.message || e) }; } }
  // theme (first)
  let theme = Object.assign({}, THEMES[0]);
  const themeXml = await txt('ppt/theme/theme1.xml');
  if (themeXml) { const tx = parseXml(themeXml); const cs = all(tx, 'clrScheme')[0]; if (cs) { const grab = n => { const e = kid(cs, n); if (!e) return null; const c = kid(e, 'srgbClr'); return c ? '#' + at(c, 'val') : null; }; const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map(grab).filter(Boolean); if (accents.length) theme.colors = accents; const fs = all(tx, 'latin')[0]; if (fs && at(fs, 'typeface')) theme.font = at(fs, 'typeface'); theme.name = at(all(tx, 'theme')[0], 'name') || 'Chủ đề'; } }
  // slide order
  const sldIds = all(parseXml(presXml), 'sldId');
  const slides = [], pkgKey = 'k' + Math.random().toString(36).slice(2), order = sldIds.map(e => { const r = presRels[relIdOf(e)]; return r ? PK.abs('ppt/', r.target) : ''; });
  for (const sid of sldIds) {
    const relId = relIdOf(sid); const rel = presRels[relId];
    if (!rel) continue;
    const path = PK.abs('ppt/', rel.target);
    const sx = await txt(path); if (!sx) continue;
    const srels = await relsOf(zip, path.replace(/([^/]+)$/, '_rels/$1.rels'));
    setPage(pg.cx, pg.cy); const sdoc = parseXml(sx), slide = await parseSlide(zip, sdoc, srels, theme, { order, path });
    if (sdoc.documentElement.getAttribute('show') === '0') slide.hidden = true; slide.sid = +sid.getAttribute('id'); PK.applyExtra(slide, extra, relIdOf(sid));
    await PK.readBg(zip, sdoc, srels, theme, slide, path);
    // notes
    slide.notes = await PK.readNotes(zip, srels, path); await PK.readComments(zip, srels, path, slide);
    slide.pk = { k: pkgKey, p: path, i: slide.sid, h: PK.fp(slide) };
    slides.push(slide);
  }
  slides.forEach(x => { delete x.sid; });
  return { slides: slides.length ? slides : [blankSlide('title', theme)], theme, ratio, vba, showOpts, pg, customShows: PK.showsOf(extra, slides), pkg: { bytes, key: pkgKey, theme: JSON.stringify(theme), show: JSON.stringify(showOpts), vba: JSON.stringify(vba && vba.modules) } };
}
function parseShowPr(pdoc) {
  const sp = all(pdoc, 'showPr')[0];
  if (!sp) return null;
  const opts = {
    loop: at(sp, 'loop') === '1',
    noanim: at(sp, 'showAnimation') === '0',
    playNarrations: at(sp, 'showNarration') !== '0',
    useTimings: at(sp, 'useTimings') !== '0',
    showMediaControls: true,
    keepSlidesUpdated: false,
    presenterView: false,
    pen: '#e81123'
  };
  const pc = kid(sp, 'penClr');
  const pcs = pc ? kid(pc, 'srgbClr') : null;
  if (pcs && at(pcs, 'val')) opts.pen = '#' + at(pcs, 'val');
  const yo = all(sp, 'yomiShowOpts')[0];
  if (yo) {
    if (at(yo, 'showMediaControls') != null) opts.showMediaControls = at(yo, 'showMediaControls') !== '0';
    if (at(yo, 'keepSlidesUpdated') != null) opts.keepSlidesUpdated = at(yo, 'keepSlidesUpdated') === '1';
    if (at(yo, 'presenterView') != null) opts.presenterView = at(yo, 'presenterView') === '1';
  }
  return opts;
}
export async function relsOf(zip, path) { const f = zip.file(path); if (!f) return {}; const t = await f.async('string'); const m = {}; all(parseXml(t), 'Relationship').forEach(r => { m[at(r, 'Id')] = { target: at(r, 'Target'), type: at(r, 'Type') }; }); return m; }
function relIdOf(el) {
  if (!el) return null;
  const rid = el.getAttribute('r:id') || (el.getAttributeNS && (el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || el.getAttributeNS('http://schemas.microsoft.com/office/2006/relationships', 'id')));
  if (rid) return rid;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === 'id' && /relationships/.test(a.namespaceURI || '')) return a.value;
  }
  return at(el, 'id');
}
// trải phẳng nhóm: đổi toạ độ con về toạ độ trang rồi đọc như hình thường
function flatten(par, out) {
  for (let n = par.firstChild; n; n = par.one ? null : n.nextSibling) {
    if (n.nodeType !== 1) continue;
    if (n.localName === 'AlternateContent') { const c = kid(n, 'Choice') || kid(n, 'Fallback'); if (c) flatten(c, out); continue; }
    if (n.localName !== 'grpSp') { out.push(n); continue; }
    const gx = kid(kid(n, 'grpSpPr'), 'xfrm'), g = m => { const e = kid(gx, m); return e ? { x: +at(e, 'x') || 0, y: +at(e, 'y') || 0, cx: +at(e, 'cx') || 0, cy: +at(e, 'cy') || 0 } : null; }; const off = g('off'), ext = g('ext'), co = g('chOff'), ce = g('chExt'), sub = []; 
    if (off && ext && co && ce) { const kx = ce.cx ? ext.cx / ce.cx : 1, ky = ce.cy ? ext.cy / ce.cy : 1; for (let c = n.firstChild; c; c = c.nextSibling) { if (c.nodeType !== 1) continue; const xf = c.localName === 'graphicFrame' ? kid(c, 'xfrm') : kid(kid(c, c.localName === 'grpSp' ? 'grpSpPr' : 'spPr'), 'xfrm'); if (!xf) continue; const o = kid(xf, 'off'), e = kid(xf, 'ext'); if (o) { o.setAttribute('x', Math.round(off.x + (+at(o, 'x') - co.x) * kx)); o.setAttribute('y', Math.round(off.y + (+at(o, 'y') - co.y) * ky)); } if (e) { e.setAttribute('cx', Math.round(+at(e, 'cx') * kx)); e.setAttribute('cy', Math.round(+at(e, 'cy') * ky)); } } }
    flatten(n, sub); sub.forEach(x => out.push(x));
  }
}
async function parseSlide(zip, doc, rels, theme, ctx) {   // ctx.keep: ghi lại XML gốc của từng hình để lưu nguyên vẹn hình không sửa
  const s = { id: 's' + Math.random().toString(36).slice(2), layout: 'blank', objects: [], notes: '', transition: null, bg: null };
  const tr = all(doc, 'transition')[0]; const te = tr && Array.prototype.find.call(tr.childNodes, c => c.nodeType === 1); if (te) { s.transition = mapTransition(te.localName); const dir = at(te, 'dir'), ori = at(te, 'orient'); if (dir || ori) s.trOpt = (ori ? ori + '-' : '') + (dir || ''); if (te.localName === 'sndAc') s.transition = null; const spd = at(tr, 'dur') || at(tr, 'p14:dur'); if (spd && +spd > 0) s.trDur = +spd / 1000; } // v0.2.0 Tùy chọn hiệu ứng (hướng)
  if (tr && +at(tr, 'advTm')) s.timing = Math.round(+at(tr, 'advTm') / 100) / 10; await PK.readTrSound(zip, tr, rels, ctx, s);
  const keep = ctx && ctx.keep; if (keep) PK.rawParts(doc, keep);
  const spTree = all(dropFallback(doc), 'spTree')[0]; if (!spTree) return s;
  const nodes = []; let gn = 0, ti = -1; for (let c = spTree.firstChild; c; c = c.nextSibling) { if (c.nodeType !== 1) continue; ti = keep && c._raw != null ? c._raw : ti + 1; const from = nodes.length, isG = c.localName === 'grpSp'; const box = { firstChild: c, one: true }; flatten(box, nodes); for (let i = from; i < nodes.length; i++) { nodes[i]._top = ti; if (isG && nodes.length - from > 1) nodes[i]._grp = 'g' + gn; } if (isG) gn++; }   // v0.2.1: nhóm hình (grpSp) và mc:AlternateContent trước đây bị bỏ qua
  for (const node of nodes) {
    const ln = node.localName;
    const n0 = s.objects.length;
    if (ln === 'sp' && PK.isInk(node)) { (s.ink = s.ink || []).push(PK.readInk(node, EMUX)); if (keep) keep.ink.push(node._top); continue; }
    if (ln === 'sp') { if (ctx && ctx.order) Object.defineProperty(rels, '_order', { value: ctx.order, enumerable: false, configurable: true }); const lx = eqLatexOf(node); if (lx != null) { const f = xfrmOf(node); s.objects.push({ id: 'o' + Math.random().toString(36).slice(2), type: 'equation', latex: lx, x: f.x, y: f.y, w: f.w, h: f.h, rot: f.rot }); } else { const o = parseShape(node, theme, rels); if (o) s.objects.push(o); } }
    else if (ln === 'cxnSp') { const f = xfrmOf(node); const T = theme.colors || [], o = readSp(node, [theme.bg || 'FFFFFF', theme.fg || '000000', 'E7E6E6', '44546A'].concat(T).map(c => String(c).replace('#', '')), { x: f.x, y: f.y, w: f.w, h: f.h }); if (o) s.objects.push(o); }
    else if (ln === 'pic') { const o = (await PK.readMedia(zip, node, rels, ctx, xfrmOf(node))) || (await parsePic(node, rels, zip)); if (o && o.narration) { s.narration = o.src; if (keep) keep.nar = node._top; } else if (o) s.objects.push(o); }
    else if (ln === 'graphicFrame') { const o = await parseGraphic(node, rels, zip); if (o) s.objects.push(o); }
    if (s.objects.length > n0) { const ob = s.objects[s.objects.length - 1]; if (node._grp) ob.grp = node._grp; { const nv = all(node, 'cNvPr')[0]; if (nv && /^(1|true)$/.test(at(nv, 'hidden') || '')) ob.hidden = true; } if (FK !== 1 && ob.fontSize) ob.fontSize = Math.round(ob.fontSize / FK * 100) / 100; if (keep) Object.defineProperty(ob, '_node', { value: node, enumerable: false }); }
    if (s.objects.length > n0) { const c = all(node, 'cNvPr')[0]; if (c) Object.defineProperty(s.objects[s.objects.length - 1], '_spid', { value: at(c, 'id'), enumerable: false, configurable: true }); }
  }
  // v0.2.0: đọc đủ 4 nhóm hoạt hình trong <p:timing> (xuất hiện, nhấn mạnh, thoát, đường chuyển động) theo đúng thứ tự phát → s.animOrder.
  // (v0.1.9 chỉ đọc 'entr' và đổi chỗ đối tượng để khớp thứ tự — làm sai thứ tự lớp; nay giữ nguyên thứ tự lớp)
  readTiming(doc, s);
  { const phs = s.objects.map(o => o.ph).filter(Boolean); if (phs.indexOf('title') >= 0) s.layout = phs.indexOf('subtitle') >= 0 ? 'title' : phs.some(x => /^body/.test(x)) ? (phs.indexOf('body2') >= 0 ? 'two' : 'content') : 'titleonly'; }
  return s;
}
function xfrmOf(sp) { const x = all(sp, 'xfrm')[0]; if (!x) return { x: 60, y: 60, w: 400, h: 200 }; const off = kid(x, 'off'), ext = kid(x, 'ext'); const rot = at(x, 'rot'); return { x: off ? +at(off, 'x') / EMUX : 60, y: off ? +at(off, 'y') / EMUY : 60, w: ext ? +at(ext, 'cx') / EMUX : 400, h: ext ? +at(ext, 'cy') / EMUY : 200, rot: rot ? +rot / 60000 : 0 }; }
function parseShape(sp, theme, rels) {
  const f = xfrmOf(sp);
  const txBody = all(sp, 'txBody')[0];
  let html = '', ph = null; let fontSize = null, align = null, bold = false, color = null, font = null, charSpacing = null;
  let cols = null, textDir = null, valign = null;
  const phEl = all(sp, 'ph')[0]; if (phEl) { const t = at(phEl, 'type');
    // v0.0.7: placeholder without its own position inherits it from the layout/master (PowerPoint default 16:9 positions)
    if (!all(sp, 'xfrm')[0]) { const D = { ctrTitle: [120, 130, 1040, 270], subTitle: [160, 410, 960, 190], title: [88, 38, 1104, 139] }[t] || [88, 192, 1104, 457]; f.x = D[0]; f.y = D[1]; f.w = D[2]; f.h = D[3]; } ph = t === 'ctrTitle' || t === 'title' ? 'title' : t === 'subTitle' ? 'subtitle' : t === 'body' ? 'body' : (!t || t === 'obj') && at(phEl, 'idx') ? (at(phEl, 'idx') === '1' ? 'body' : 'body' + at(phEl, 'idx')) : null; }
  if (txBody) {
    const bodyPr = kid(txBody, 'bodyPr');
    if (bodyPr) {
      const nc = +at(bodyPr, 'numCol');
      if (nc > 1) cols = Math.min(3, Math.max(1, nc));
      const vt = at(bodyPr, 'vert');
      if (vt && vt !== 'horz') textDir = vt;
      const anc = at(bodyPr, 'anchor');
      if (anc === 'ctr') valign = 'middle';
      else if (anc === 'b') valign = 'bottom';
      else if (anc === 't') valign = 'top';
    }
    const paras = kids(txBody, 'p');
    html = paras.map(p => {
      const runs = kids(p, 'r'); const pPr = kid(p, 'pPr'); if (pPr && at(pPr, 'algn')) align = { ctr: 'center', r: 'right', l: 'left', just: 'justify' }[at(pPr, 'algn')];
      const text = runs.map(r => {
        const rpr = kid(r, 'rPr');
        let t = esc(all(r, 't').map(x => x.textContent).join(''));
        if (rpr) {
          if (at(rpr, 'b') === '1') { t = '<b>' + t + '</b>'; bold = true; }
          if (at(rpr, 'i') === '1') t = '<i>' + t + '</i>';
          if (at(rpr, 'sz') && !fontSize) fontSize = +at(rpr, 'sz') / 100;
          if (at(rpr, 'spc') != null && charSpacing == null) charSpacing = parseInt(at(rpr, 'spc'), 10);
          const lat = kid(rpr, 'latin');
          if (lat && at(lat, 'typeface') && !font) font = at(lat, 'typeface');
          const c = kid(rpr, 'solidFill');
          if (c) { const sc = kid(c, 'srgbClr'); if (sc && !color) color = '#' + at(sc, 'val'); }
        }
        return t;
      }).join('');
      const bullet = pPr && kid(pPr, 'buChar');
      return (bullet ? '<div>• ' : '<div>') + (text || '<br>') + '</div>';
    }).join('');
    if (paras.length === 1) html = html.replace(/^<div>|<\/div>$/g, '');
  }
  const spPr = all(sp, 'spPr')[0]; const sf = spPr && kid(spPr, 'solidFill');
  const fill = sf && kid(sf, 'srgbClr');
  let opacity = null;
  if (fill) { const alp = kid(fill, 'alpha'); if (alp && at(alp, 'val') != null) opacity = Math.round(+at(alp, 'val') / 1000) / 100; }
  // v0.2.0: màu tô theo chủ đề (schemeClr accent1–6) — trước đây bỏ qua nên hình dùng màu mặc định
  const sch = sf && kid(sf, 'schemeClr'); const schCol = sch ? ({ accent1: 0, accent2: 1, accent3: 2, accent4: 3, accent5: 4, accent6: 5 }[at(sch, 'val')] != null ? theme.colors[{ accent1: 0, accent2: 1, accent3: 2, accent4: 3, accent5: 4, accent6: 5 }[at(sch, 'val')]] : /^(bg1|lt1)$/.test(at(sch, 'val')) ? '#FFFFFF' : /^(tx1|dk1)$/.test(at(sch, 'val')) ? '#000000' : null) : null;
  const geom = all(sp, 'prstGeom')[0]; const xe0 = spPr && kid(spPr, 'xfrm') && kid(kid(spPr, 'xfrm'), 'ext'), shapeType = geom ? at(geom, 'prst') : spPr && kid(spPr, 'custGeom') ? 'custom' : null, geoName = shapeType ? readGeom(spPr, xe0 && at(xe0, 'cx'), xe0 && at(xe0, 'cy')) : 'rect';
  const fillCol = fill ? '#' + at(fill, 'val') : (spPr && kid(spPr, 'noFill') ? 'none' : schCol);
  // v0.2.1: stroke & width
  let stroke = 'none', strokeW = 0;
  const lnEl = spPr && kid(spPr, 'ln');
  if (lnEl) {
    const lw = +at(lnEl, 'w');
    if (lw > 0) strokeW = Math.round((lw / 12700) * 10) / 10;
    const lsf = kid(lnEl, 'solidFill');
    const lsc = lsf && kid(lsf, 'srgbClr');
    if (lsc && at(lsc, 'val')) stroke = '#' + at(lsc, 'val');
  }
  // v0.2.1: effects (<a:effectLst> outerShdw / glow)
  let effect = null, effectCfg = null;
  const effLst = spPr && kid(spPr, 'effectLst');
  if (effLst) {
    const shdw = kid(effLst, 'outerShdw');
    const glw = kid(effLst, 'glow');
    if (shdw || glw) {
      effect = (shdw && glw) ? 'both' : (shdw ? 'shadow' : 'glow');
      effectCfg = {};
      if (shdw) {
        const scEl = kid(shdw, 'srgbClr');
        if (scEl && at(scEl, 'val')) effectCfg.shadowColor = '#' + at(scEl, 'val');
        if (at(shdw, 'blurRad') != null) effectCfg.shadowBlur = Math.round(+at(shdw, 'blurRad') / 12700 * 10) / 10;
        if (at(shdw, 'dist') != null) effectCfg.shadowDist = Math.round(+at(shdw, 'dist') / 12700 * 10) / 10;
        if (at(shdw, 'dir') != null) effectCfg.shadowDir = Math.round(+at(shdw, 'dir') / 60000);
      }
      if (glw) {
        const gcEl = kid(glw, 'srgbClr');
        if (gcEl && at(gcEl, 'val')) effectCfg.glowColor = '#' + at(gcEl, 'val');
        if (at(glw, 'rad') != null) effectCfg.glowRad = Math.round(+at(glw, 'rad') / 12700 * 10) / 10;
      }
    }
  }
  // v0.2.1: Slide Zoom / Summary Zoom metadata (cNvPr descr or hlinkClick ppaction://hlinksldjump)
  let zoomTarget = null, zoomKind = null, link = null;
  const cNvPr = all(sp, 'cNvPr')[0];
  if (cNvPr) {
    const descr = at(cNvPr, 'descr') || '';
    const zm = /^yomi:zoom:(\d+)(?::(\w+))?/.exec(descr);
    if (zm) {
      zoomTarget = parseInt(zm[1], 10);
      zoomKind = zm[2] || 'slide';
      link = 'slide:' + (zoomTarget + 1);
    }
    const hl = kid(cNvPr, 'hlinkClick');
    if (hl && at(hl, 'action') === 'ppaction://hlinksldjump') {
      const hrid = relIdOf(hl);
      const hrel = hrid && rels ? rels[hrid] : null;
      if (hrel && hrel.target) {
        const sm = /slide(\d+)\.xml/i.exec(hrel.target), oi = rels._order ? rels._order.indexOf(PK.abs('ppt/slides/', hrel.target)) : -1;
        if (sm && zoomTarget == null) {
          zoomTarget = oi >= 0 ? oi : Math.max(0, parseInt(sm[1], 10) - 1);
          zoomKind = zoomKind || 'slide';
          link = 'slide:' + (zoomTarget + 1);
        }
      }
    }
  }
  const extra = {};
  if (font) extra.font = font;
  if (charSpacing) extra.charSpacing = charSpacing;
  if (cols && cols > 1) extra.cols = cols;
  if (textDir) extra.textDir = textDir;
  if (valign) extra.valign = valign;
  if (effect) { extra.effect = effect; extra.effectCfg = effectCfg; }
  if (opacity != null && opacity < 1) extra.opacity = opacity;
  if (strokeW > 0) extra.strokeW = strokeW;
  if (zoomTarget != null) { extra.zoomTarget = zoomTarget; extra.zoomKind = zoomKind || 'slide'; extra.link = link; }
  // v0.2.0 (lỗi QA v0.1.9, PowerPoint-04): hình KHÔNG phải hình chữ nhật (roundRect, ellipse…) hoặc hình chữ nhật có màu tô, có chữ, không phải placeholder
  // → giữ là "shape" có chữ (trước đây thành hộp văn bản: mất hình dạng và màu nền)
  if (txBody && html && !ph && ((shapeType && shapeType !== 'rect') || (fillCol && fillCol !== 'none') || zoomTarget != null)) return Object.assign({ id: 'o' + Math.random().toString(36).slice(2), type: 'shape', shape: geoName, x: f.x, y: f.y, w: f.w, h: f.h, rot: f.rot, fill: fillCol || theme.colors[0], stroke: stroke, text: html, color: color || null, b: bold || undefined, fontSize: fontSize || undefined, align: align || undefined }, extra);
  if (!txBody && shapeType && shapeType !== 'rect') return Object.assign({ id: 'o' + Math.random().toString(36).slice(2), type: 'shape', shape: geoName, x: f.x, y: f.y, w: f.w, h: f.h, rot: f.rot, fill: fillCol || theme.colors[0], stroke: stroke }, extra);
  if (html || ph) return Object.assign({ id: 'o' + Math.random().toString(36).slice(2), type: 'text', ph, x: f.x, y: f.y, w: f.w, h: f.h, rot: f.rot, html, fontSize: fontSize || (ph === 'title' ? 40 : ph === 'subtitle' ? 24 : 18), align, b: bold, color }, extra);
  return Object.assign({ id: 'o' + Math.random().toString(36).slice(2), type: 'shape', shape: geoName, x: f.x, y: f.y, w: f.w, h: f.h, rot: f.rot, fill: fillCol || theme.colors[0], stroke: stroke, text: html }, extra);
}
async function parsePic(pic, rels, zip) {
  const f = xfrmOf(pic); const blip = all(pic, 'blip')[0]; const rid = blip && (at(blip, 'embed') || at(blip, 'link'));
  const rel = rid && rels[rid]; if (!rel) return null;
  const file = zip.file('ppt/' + rel.target.replace(/^\.\.\//, '')); if (!file) return null;
  const b = await file.async('uint8array'); const ext = extOf(rel.target);
  return { id: 'o' + Math.random().toString(36).slice(2), type: 'image', src: bytesToDataUrl(b, ext === 'png' ? 'image/png' : ext === 'gif' ? 'image/gif' : ext === 'svg' ? 'image/svg+xml' : 'image/jpeg'), x: f.x, y: f.y, w: f.w, h: f.h, rot: f.rot, alt: (all(pic, 'cNvPr')[0] && at(all(pic, 'cNvPr')[0], 'descr')) || '' };
}
async function parseGraphic(gf, rels, zip) {
  const f = xfrmOf(gf); const tbl = all(gf, 'tbl')[0];
  if (tbl) { const rows = kids(tbl, 'tr').map(tr => kids(tr, 'tc').map(tc => esc(all(tc, 't').map(x => x.textContent).join(' ')))); return { id: 'o' + Math.random().toString(36).slice(2), type: 'table', rows, header: true, x: f.x, y: f.y, w: f.w, h: f.h, fontSize: 16 }; }
  const chart = all(gf, 'chart')[0];
  if (chart) { const rel = rels[relIdOf(chart)], file = rel && zip.file('ppt/' + rel.target.replace(/^\/ppt\//, '').replace(/^\.\.\//, '')); const c = file && readChartXml(await file.async('string')); if (c) return Object.assign({ id: 'o' + Math.random().toString(36).slice(2), type: 'chart', x: f.x, y: f.y, w: f.w, h: f.h }, c); }   // v0.2.1: đọc số liệu thật
  const blip = all(gf, 'blip')[0]; if (blip) { const o = await parsePic(gf, rels, zip); if (o) return o; }
  return null;
}
function mapEntrance(id, sub) { if (id === 2) return sub === 8 ? 'flyLeft' : 'flyBottom'; if (id === 53 || id === 23 || id === 31) return 'zoomIn'; if (id === 26) return 'bounce'; if (id === 21 || id === 8) return 'spin'; return 'fadeIn'; }   // 1 Appear, 10 Fade, 2 Fly In (8 = từ trái, 4 = từ dưới), 53 Grow & Turn/Zoom, 26 Bounce, 21 Wheel
function mapTransition(n) { return { fade: 'fade', push: 'push', wipe: 'wipe', split: 'split', cut: 'cut', zoom: 'zoom', morph: 'morph', cover: 'push', pull: 'wipe' }[n] || 'fade'; }

// ================================================================ WRITE
function xmlEsc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function hex(c) { if (!c) return null; c = String(c).replace('#', ''); if (c.length === 3) c = c.split('').map(x => x + x).join(''); return /^[0-9a-f]{6}$/i.test(c) ? c.toUpperCase() : null; }
function plainRuns(html, baseStyle) {
  const div = document.createElement('div'); div.innerHTML = html || '';
  const paras = [];
  const blocks = div.childNodes.length && Array.prototype.some.call(div.childNodes, n => n.nodeType === 1 && /DIV|P/.test(n.tagName)) ? Array.prototype.filter.call(div.childNodes, n => n.nodeType === 1 && /DIV|P/.test(n.tagName)) : [div];
  blocks.forEach(b => { const runs = []; collectRuns(b, {}, runs); const bullet = /^•\s/.test(b.textContent); paras.push({ runs, bullet }); });
  if (!paras.length) paras.push({ runs: [{ text: div.textContent || '', st: {} }], bullet: false });
  return paras;
}
function collectRuns(node, st, out) {
  node.childNodes.forEach(n => {
    if (n.nodeType === 3) { if (n.data) out.push({ text: n.data.replace(/^•\s/, ''), st: Object.assign({}, st) }); return; }
    if (n.nodeType !== 1) return;
    const s2 = Object.assign({}, st); const t = n.tagName;
    if (t === 'B' || t === 'STRONG') s2.b = true; if (t === 'I' || t === 'EM') s2.i = true; if (t === 'U') s2.u = true; if (t === 'BR') { out.push({ text: '\n', st: s2 }); return; }
    if (n.style && n.style.color) s2.color = n.style.color;
    collectRuns(n, s2, out);
  });
}
export async function writePptx(doc, macro) {
  if (doc._pkg && doc.slides.some(s => s.pk && s.pk.k === doc._pkg.key)) { try { return await PK.writeInto(doc, macro, { parseSlide, slideXml, relsXml, showPrXml, setPage, all, relIdOf, relsOf, themeXml }); } catch (e) { console.error('Giữ nguyên gói .pptx gốc không được, ghi lại từ đầu', e); } }
  const JSZip = await JSZipLib(); const zip = new JSZip();
  const theme = doc.theme; const images = [];
  const pg = setPage(doc.pg && doc.pg.cx, doc.pg && doc.pg.cy), cx = Math.round(pg.cx), cy = Math.round(pg.cy);
  const ct = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>', '<Default Extension="xml" ContentType="application/xml"/>', '<Default Extension="png" ContentType="image/png"/>', '<Default Extension="jpeg" ContentType="image/jpeg"/>', '<Default Extension="jpg" ContentType="image/jpeg"/>', '<Default Extension="gif" ContentType="image/gif"/>', '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>', '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>', '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>', '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>', '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'];
  const sldIdList = []; const presRels = ['<Relationship Id="rIdM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>', '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'];
  const X = await PK.prep(doc, doc.slides, ommlWriter, pngOf), notes = []; X.bg = doc.theme.bg;
  doc.slides.forEach((s, i) => {
    const n = i + 1; const srels = ['<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout' + (LAYOUT_NO[s.layout] || 4) + '.xml"/>'];
    ct.push('<Override PartName="/ppt/slides/slide' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>');
    presRels.push('<Relationship Id="rId' + (10 + n) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + n + '.xml"/>');
    sldIdList.push('<p:sldId id="' + (255 + n) + '" r:id="rId' + (10 + n) + '"/>');
    PK.addNotes(zip, ct, srels, n, s, notes); PK.addComments(zip, ct, srels, n, s);
    zip.file('ppt/slides/slide' + n + '.xml', slideXml(s, theme, images, srels, n, X));
    if (srels.length > 1) zip.file('ppt/slides/_rels/slide' + n + '.xml.rels', relsXml(srels));
    else zip.file('ppt/slides/_rels/slide' + n + '.xml.rels', relsXml(srels));
  });
  for (let i = 0; i < X.charts.length; i++) await addChartPart(zip, ct, 'ppt', i + 1, X.charts[i]);
  images.forEach(im => zip.file('ppt/media/' + im.name, im.bytes)); PK.mediaTypes(images).forEach(t => { if (ct.indexOf(t) < 0) ct.push(t); });
  const nm = notes.length ? PK.notesMaster(zip, ct, presRels, themeXml(theme)) : ''; PK.commentAuthors(zip, ct, presRels, doc.slides); PK.presProps(zip, ct, presRels, showPrXml(doc));
  zip.file('ppt/presentation.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM"/></p:sldMasterIdLst>' + nm + '<p:sldIdLst>' + sldIdList.join('') + '</p:sldIdLst><p:sldSz cx="' + cx + '" cy="' + cy + '"/><p:notesSz cx="6858000" cy="9144000"/>' + PK.showsXml(doc, i => 'rId' + (11 + i)) + PK.sectionsXml(doc, i => 256 + i) + '</p:presentation>');
  if (macro) {
    const O = await import('../excel/vba/ovba.js'); const { jsaToVba } = await import('../excel/vba/jsa.js');
    const user = ((doc.vba && doc.vba.modules) || []).filter(m => m.name !== '__Immediate' && m.type !== 'document');
    const mods = user.map(m => ({ name: m.name, type: m.type === 'class' ? 'class' : 'module', code: m.type === 'jsa' ? jsaToVba(m.code) : m.code }));
    zip.file('ppt/vbaProject.bin', O.writeVbaProject(mods, { name: 'VBAProject', host: 'ppt' }));
    zip.file('oos/vba-source.json', O.vbaSidecar(user.map(m => ({ name: m.name, type: m.type || 'module', code: m.code, wcode: m.type === 'jsa' ? jsaToVba(m.code) : m.code }))));
    presRels.push('<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>');
    ct.push('<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>', '<Default Extension="json" ContentType="application/json"/>');
    for (let i = 0; i < ct.length; i++) ct[i] = ct[i].replace('application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml');
  }
  zip.file('ppt/_rels/presentation.xml.rels', relsXml(presRels));
  zip.file('ppt/theme/theme1.xml', themeXml(theme));
  zip.file('ppt/slideMasters/slideMaster1.xml', masterXml());
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', relsXml([1, 2, 3, 4].map(k => '<Relationship Id="rIdL' + k + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout' + k + '.xml"/>').concat(['<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'])));
  [1, 2, 3, 4].forEach(k => {
    zip.file('ppt/slideLayouts/slideLayout' + k + '.xml', layoutXml(k));
    if (k > 1) ct.push('<Override PartName="/ppt/slideLayouts/slideLayout' + k + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>');
    zip.file('ppt/slideLayouts/_rels/slideLayout' + k + '.xml.rels', relsXml(['<Relationship Id="rIdM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>']));
  });
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ct.join('') + '</Types>');
  zip.file('_rels/.rels', relsXml(['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>', '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>', '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>']));
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', coreXml(doc.info, doc.name));
  zip.file('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office PowerPoint</Application><Slides>' + doc.slides.length + '</Slides></Properties>');
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
function relsXml(list) { return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list.join('') + '</Relationships>'; }
// v0.0.7: placeholders map onto the real layouts (Title Slide / Title and Content / Title Only / Blank) so PowerPoint
// recognises titles (Shapes.Title, outline view, "New Slide" layouts) in files written by Yomi-Office Open Source.
const LAYOUT_NO = { title: 1, section: 1, content: 2, two: 2, compare: 2, caption: 2, picture: 2, titleonly: 3, blank: 4 };
function phTag(ph, layout) {
  const cover = LAYOUT_NO[layout] === 1;
  if (ph === 'title') return '<p:ph type="' + (cover ? 'ctrTitle' : 'title') + '"/>';
  if (ph === 'subtitle') return cover ? '<p:ph type="subTitle" idx="1"/>' : '<p:ph idx="1"/>';
  if (ph === 'body') return '<p:ph idx="1"/>';
  const m = /(\d+)$/.exec(ph || ''); return '<p:ph idx="' + (m ? +m[1] : 2) + '"/>';
}
function showPrXml(doc) {
  const so = Object.assign({ loop: false, noanim: false, playNarrations: true, useTimings: true, showMediaControls: true, keepSlidesUpdated: false, presenterView: false, pen: '#e81123' }, doc._showOpts || {}, doc.showOpts || {});
  const attrs = (so.loop ? ' loop="1"' : '') + ' showNarration="' + (so.playNarrations !== false ? '1' : '0') + '" useTimings="' + (so.useTimings !== false ? '1' : '0') + '"' + (so.noanim ? ' showAnimation="0"' : '');
  const penHex = hex(so.pen) || 'E81123';
  const ext = '<p:extLst><p:ext uri="{7A6F5A21-2026-4E01-9B10-000000000210}"><yomiShowOpts xmlns="http://yomi-office.local/ppt" showMediaControls="' + (so.showMediaControls !== false ? '1' : '0') + '" keepSlidesUpdated="' + (so.keepSlidesUpdated ? '1' : '0') + '" presenterView="' + (so.presenterView ? '1' : '0') + '"/></p:ext></p:extLst>';
  return '<p:showPr' + attrs + '><p:present/><p:sldAll/><p:penClr><a:srgbClr val="' + penHex + '"/></p:penClr>' + ext + '</p:showPr>';
}
function bodyPrAttrs(o, defaultAnchor) {
  let s = '';
  if (o.cols && o.cols > 1) s += ' numCol="' + Math.min(3, Math.max(2, Math.round(o.cols))) + '"';
  if (o.textDir && o.textDir !== 'horz') s += ' vert="' + xmlEsc(o.textDir) + '"';
  const v = o.valign || defaultAnchor || '';
  if (v === 'middle' || v === 'ctr') s += ' anchor="ctr"';
  else if (v === 'bottom' || v === 'b') s += ' anchor="b"';
  else if (v === 'top' || v === 't') s += ' anchor="t"';
  return s;
}
function effectLstXml(o) {
  if (!o || !o.effect || o.effect === 'none') return '';
  const cfg = o.effectCfg || {};
  let inner = '';
  if (o.effect === 'shadow' || o.effect === 'both') {
    const sCol = hex(cfg.shadowColor) || '000000';
    const blur = Math.round((cfg.shadowBlur != null ? cfg.shadowBlur : 8) * 12700);
    const dist = Math.round((cfg.shadowDist != null ? cfg.shadowDist : 5) * 12700);
    const dir = Math.round((cfg.shadowDir != null ? cfg.shadowDir : 45) * 60000);
    inner += '<a:outerShdw blurRad="' + blur + '" dist="' + dist + '" dir="' + dir + '" algn="tl" rotWithShape="0"><a:srgbClr val="' + sCol + '"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>';
  }
  if (o.effect === 'glow' || o.effect === 'both') {
    const gCol = hex(cfg.glowColor) || 'FFC000';
    const rad = Math.round((cfg.glowRad != null ? cfg.glowRad : 10) * 12700);
    inner += '<a:glow rad="' + rad + '"><a:srgbClr val="' + gCol + '"><a:alpha val="60000"/></a:srgbClr></a:glow>';
  }
  return inner ? '<a:effectLst>' + inner + '</a:effectLst>' : '';
}
// R (tuỳ chọn): phần giữ nguyên từ trang gốc — xem pkg.js
function slideXml(s, theme, images, srels, n, X, R) {
  let shapes = R ? R.lead : ''; let idc = R ? R.nextId : 2; const seg = []; const pre = X.pre || '';
  const E = (px, which) => Math.round(px * (which === 'x' ? EMUX : EMUY));
  const spids = {};
  const zoomRel = o => {
    if (o.zoomTarget == null) return { descr: '', hlink: '' };
    const rid = pre + 'rIdZ' + idc;
    srels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="' + (X.slideFile ? X.slideFile(Math.max(0, o.zoomTarget)) : 'slide' + (Math.max(0, o.zoomTarget) + 1) + '.xml') + '"/>');
    return {
      descr: ' descr="yomi:zoom:' + Math.max(0, o.zoomTarget) + ':' + xmlEsc(o.zoomKind || 'slide') + '"',
      hlink: '<a:hlinkClick r:id="' + rid + '" action="ppaction://hlinksldjump"/>'
    };
  };
  const flush = o => { if (o.hidden && !/^[\s\S]{0,400}?<p:cNvPr\b[^>]*\bhidden=/.test(shapes)) shapes = shapes.replace(/<p:cNvPr /, '<p:cNvPr hidden="1" '); seg.push({ o, g: o.grp, x: shapes }); shapes = ''; };
  const one = o => {
    const kept = R && R.nodes.get(o); if (kept) { shapes += kept.xml; if (kept.id) spids[o.id] = kept.id; return; }
    if (o.type === 'video') { shapes += PK.mediaXml(o, idc, xmlEsc, images, srels, X, E); spids[o.id] = idc++; return; }
    const id0 = idc;
    const xfrm = '<a:xfrm' + (o.rot ? ' rot="' + Math.round(o.rot * 60000) + '"' : '') + '><a:off x="' + E(o.x, 'x') + '" y="' + E(o.y, 'y') + '"/><a:ext cx="' + E(o.w, 'x') + '" cy="' + E(o.h, 'y') + '"/></a:xfrm>';
    if (o.type === 'text' || (o.type === 'shape' && !o.shape)) {
      const paras = plainRuns(o.field === 'slidenum' ? String(n) : o.html); // v0.2.0 số trang của Trang chiếu Cái
      const body = paras.map(p => '<a:p>' + (p.bullet ? '<a:pPr' + (o.align ? ' algn="' + algn(o.align) + '"' : '') + '><a:buChar char="•"/></a:pPr>' : (o.align ? '<a:pPr algn="' + algn(o.align) + '"/>' : '')) + p.runs.map(r => runXml(r, o)).join('') + '</a:p>').join('') || '<a:p><a:endParaRPr/></a:p>';
      const z = zoomRel(o);
      const phXml = o.ph ? '<p:nvSpPr><p:cNvPr id="' + (idc++) + '" name="' + (o.ph) + '"' + z.descr + '>' + z.hlink + '</p:cNvPr><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>' + phTag(o.ph, s.layout) + '</p:nvPr></p:nvSpPr>' : '<p:nvSpPr><p:cNvPr id="' + (idc++) + '" name="TextBox"' + z.descr + '>' + z.hlink + '</p:cNvPr><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>';
      shapes += '<p:sp>' + phXml + '<p:spPr>' + xfrm + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + effectLstXml(o) + '</p:spPr><p:txBody><a:bodyPr wrap="square"' + bodyPrAttrs(o) + '><a:normAutofit/></a:bodyPr><a:lstStyle/>' + body + '</p:txBody></p:sp>';
    } else if (o.type === 'shape') {
      const z = zoomRel(o);
      const alp = (o.opacity != null && o.opacity < 1) ? '<a:alpha val="' + Math.round(Math.max(0, Math.min(1, o.opacity)) * 100000) + '"/>' : '';
      const fill = hex(o.fill) ? '<a:solidFill><a:srgbClr val="' + hex(o.fill) + '">' + alp + '</a:srgbClr></a:solidFill>' : '<a:noFill/>';
      const lnW = o.strokeW ? ' w="' + Math.round(o.strokeW * 12700) + '"' : '';
      const ln = hex(o.stroke) ? '<a:ln' + lnW + '><a:solidFill><a:srgbClr val="' + hex(o.stroke) + '"/></a:solidFill></a:ln>' : '';
      const text = o.text ? '<p:txBody><a:bodyPr wrap="square"' + bodyPrAttrs(o, 'ctr') + '/><a:lstStyle/>' + plainRuns(o.text).map(p => '<a:p><a:pPr algn="' + algn(o.align || 'center') + '"/>' + p.runs.map(r => runXml(r, { color: o.color || '#FFFFFF', b: o.b, font: o.font, fontSize: o.fontSize, charSpacing: o.charSpacing })).join('') + '</a:p>').join('') + '</p:txBody>' : '<p:txBody><a:bodyPr/><a:p/></p:txBody>';
      shapes += '<p:sp><p:nvSpPr><p:cNvPr id="' + (idc++) + '" name="Shape"' + z.descr + '>' + z.hlink + '</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' + xfrm + geomXml(o.shape) + fill + ln + effectLstXml(o) + '</p:spPr>' + text + '</p:sp>';
    } else if (o.type === 'image') {
      const src = X.png.get(o) || o.src || ''; const m = /^data:image\/(png|jpe?g|gif)/.exec(src); if (!m) return; const ext = m[1] === 'jpg' ? 'jpeg' : m[1];
      const name = pre + 'image' + (images.length + 1) + '.' + ext; images.push({ name, bytes: dataUrlToBytes(src) });
      const rid = pre + 'rIdImg' + images.length; srels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/' + name + '"/>');
      shapes += '<p:pic><p:nvPicPr><p:cNvPr id="' + (idc++) + '" name="Picture" descr="' + xmlEsc(o.alt || '') + '"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>' + xfrm + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + effectLstXml(o) + '</p:spPr></p:pic>';
    } else if (o.type === 'table') {
      shapes += tableXml(o, E, idc++);
    } else if (o.type === 'equation') { shapes += eqShapeXml('p', idc++, o.latex || '', X.omml(o.latex || '', 'a'), xfrm);
    } else if (o.type === 'chart') {   // v0.2.1: biểu đồ thật, bấm "Sửa dữ liệu" được trong PowerPoint
      const k = X.charts.push(Object.assign({}, o, { data: o.data || { cats: ['Quý 1', 'Quý 2', 'Quý 3', 'Quý 4'], series: [{ name: 'Chuỗi 1', values: [4.3, 2.5, 3.5, 4.5] }] } })); srels.push('<Relationship Id="' + pre + 'rIdCh' + k + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + (k + (X.chart0 || 0)) + '.xml"/>');
      shapes += '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + (idc++) + '" name="Chart ' + k + '" descr="' + xmlEsc(o.alt || '') + '"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' + xfrm.replace('<a:xfrm', '<p:xfrm').replace('</a:xfrm>', '</p:xfrm>') + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="' + pre + 'rIdCh' + k + '"/></a:graphicData></a:graphic></p:graphicFrame>';
    }
    if (idc > id0 && o.id) spids[o.id] = id0; // v0.2.0: mọi đối tượng có hình → spid để ghi hoạt hình
  };
  s.objects.forEach(o => { if (!seg.length && shapes) { seg.push({ x: shapes }); shapes = ''; } one(o); flush(o); }); if (shapes) seg.push({ x: shapes });
  shapes = PK.groupXml(seg, s.objects, E, () => idc++, R) + PK.inkXml(s, () => idc++, E, R) + PK.narrationXml(s, () => idc++, xmlEsc, images, srels, X, E, R) + (R ? R.tail : '');
  const bg = R && R.bg != null ? R.bg : PK.bgXml(s.bg || (X.bg !== '#ffffff' ? X.bg : null), images, srels, X);
  const trans = R && R.trans != null ? R.trans : PK.transXml(s, s.transition ? '<p:' + trPrst(s.transition) + trAttrs(s) + '/>' : '', images, srels, X);
  const timing = R && R.timing(spids) || writeTiming(sequence(s).filter(a => spids[a.o.id]).map(a => ({ id: spids[a.o.id], cls: a.cls, type: a.type, start: a.start, dur: a.dur, delay: a.delay || 0, d: a.o.animPathD }))); // v0.2.1: 4 nhóm hoạt hình + độ trễ
  if (R) return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld' + R.attrs(s.hidden) + '><p:cSld' + R.csld + '>' + bg + '<p:spTree>' + R.head + shapes + '</p:spTree>' + R.csldTail + '</p:cSld>' + R.clr + trans + timing + R.ext + '</p:sld>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"' + (s.hidden ? ' show="0"' : '') + '><p:cSld>' + bg + '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + shapes + '</p:spTree></p:cSld>' + '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' + trans + timing + '</p:sld>';
}
function runXml(r, o) { const st = r.st || {}; const sz = o && o.fontSize ? ' sz="' + Math.round(o.fontSize * FK * 100) + '"' : ''; const b = (st.b || (o && o.b)) ? ' b="1"' : ''; const it = st.i ? ' i="1"' : ''; const u = st.u ? ' u="sng"' : ''; const spc = (o && o.charSpacing) ? ' spc="' + Math.round(o.charSpacing) + '"' : ''; const col = hex(st.color || (o && o.color)); const fill = col ? '<a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill>' : ''; const font = o && o.font ? '<a:latin typeface="' + xmlEsc(o.font) + '"/>' : ''; return '<a:r><a:rPr lang="vi-VN"' + sz + b + it + u + spc + '>' + fill + font + '</a:rPr><a:t>' + xmlEsc(r.text) + '</a:t></a:r>'; }
// v0.2.0: thuộc tính hướng của hiệu ứng chuyển trang (Tùy chọn hiệu ứng) — theo schema PresentationML: push/wipe/cover/pull dir=l|r|u|d, split orient=horz|vert dir=in|out
function trAttrs(s) { const o = s.trOpt; if (!o) return ''; const t = trPrst(s.transition);
  if (t === 'split') { const m = /^(horz|vert)-(in|out)$/.exec(o); return m ? ' orient="' + m[1] + '" dir="' + m[2] + '"' : ''; }
  if ((t === 'push' || t === 'wipe') && /^[lrud]$/.test(o)) return ' dir="' + o + '"'; if (t === 'zoom' && /^(in|out)$/.test(o)) return ' dir="' + o + '"'; return ''; }
export const TR_OPTIONS = { push: [['l', 'Từ phải'], ['r', 'Từ trái'], ['u', 'Từ dưới'], ['d', 'Từ trên']], wipe: [['l', 'Từ phải'], ['r', 'Từ trái'], ['u', 'Từ dưới'], ['d', 'Từ trên']], split: [['vert-out', 'Dọc ra ngoài'], ['vert-in', 'Dọc vào trong'], ['horz-out', 'Ngang ra ngoài'], ['horz-in', 'Ngang vào trong']], zoom: [['in', 'Vào'], ['out', 'Ra']] };
function algn(a) { return { left: 'l', center: 'ctr', right: 'r', justify: 'just' }[a] || 'l'; }
function trPrst(t) { return { fade: 'fade', push: 'push', wipe: 'wipe', split: 'split', cut: 'cut', zoom: 'zoom', morph: 'fade', fall: 'fade', flip: 'fade' }[t] || 'fade'; }
function tableXml(o, E, id) {
  const rows = o.rows || []; const ncol = rows[0] ? rows[0].length : 1; const cw = Math.round(E(o.w, 'x') / ncol);
  const rh = Math.round(E(o.h, 'y') / Math.max(1, rows.length));
  let grid = '<a:tblGrid>' + Array(ncol).fill('<a:gridCol w="' + cw + '"/>').join('') + '</a:tblGrid>';
  const trs = rows.map((row, ri) => '<a:tr h="' + rh + '">' + row.map(cell => '<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="' + Math.round((o.fontSize || 16) * FK * 100) + '"' + (ri === 0 && o.header ? ' b="1"' : '') + '/><a:t>' + xmlEsc((cell || '').replace(/<[^>]+>/g, '')) + '</a:t></a:r></a:p></a:txBody><a:tcPr' + (ri === 0 && o.header ? '><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></a:tcPr>' : '/>') + '</a:tc>').join('') + '</a:tr>').join('');
  return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="' + E(o.x, 'x') + '" y="' + E(o.y, 'y') + '"/><a:ext cx="' + E(o.w, 'x') + '" cy="' + E(o.h, 'y') + '"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>' + grid + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
}
function themeXml(theme) {
  const acc = (theme.colors || THEMES[0].colors).map(hex);
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="' + xmlEsc(theme.name || 'Office') + '"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' + acc.map((c, i) => '<a:accent' + (i + 1) + '><a:srgbClr val="' + (c || '4472C4') + '"/></a:accent' + (i + 1) + '>').join('') + '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="' + xmlEsc(theme.font || 'Calibri') + '"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="' + xmlEsc(theme.font || 'Calibri') + '"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>';
}
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const CLR = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
function phSp(id, name, ph, x, y, w, hh, text) {
  const xf = x == null ? '<p:spPr/>' : '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + hh + '"/></a:xfrm></p:spPr>';
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + name + '"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>' + ph + '</p:nvPr></p:nvSpPr>' + xf + '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN"/><a:t>' + text + '</a:t></a:r></a:p></p:txBody></p:sp>';
}
function masterXml() {
  const lvl = (n, sz) => '<a:lvl' + n + 'pPr marL="' + (228600 + (n - 1) * 457200) + '" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="' + sz + '"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl' + n + 'pPr>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sldMaster ' + NS + '><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>' + GRP +
    phSp(2, 'Title Placeholder 1', '<p:ph type="title"/>', 838200, 365125, 10515600, 1325563, 'Bấm để sửa tiêu đề') +
    phSp(3, 'Text Placeholder 2', '<p:ph type="body" idx="1"/>', 838200, 1825625, 10515600, 4351338, 'Bấm để sửa nội dung') +
    '</p:spTree></p:cSld><p:clrMap ' + CLR + '/><p:sldLayoutIdLst>' + [1, 2, 3, 4].map(k => '<p:sldLayoutId id="' + (2147483648 + k) + '" r:id="rIdL' + k + '"/>').join('') + '</p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>' + lvl(1, 2800) + lvl(2, 2400) + lvl(3, 2000) + '</p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>';
}
function layoutXml(k) {
  const L = {
    1: ['title', 'Title Slide', phSp(2, 'Title 1', '<p:ph type="ctrTitle"/>', 1524000, 1122363, 9144000, 2387600, 'Bấm để sửa tiêu đề') + phSp(3, 'Subtitle 2', '<p:ph type="subTitle" idx="1"/>', 1524000, 3602038, 9144000, 1655762, 'Bấm để sửa phụ đề')],
    2: ['obj', 'Title and Content', phSp(2, 'Title 1', '<p:ph type="title"/>', null, 0, 0, 0, 'Bấm để sửa tiêu đề') + phSp(3, 'Content Placeholder 2', '<p:ph idx="1"/>', null, 0, 0, 0, 'Bấm để sửa nội dung')],
    3: ['titleOnly', 'Title Only', phSp(2, 'Title 1', '<p:ph type="title"/>', null, 0, 0, 0, 'Bấm để sửa tiêu đề')],
    4: ['blank', 'Blank', '']
  }[k || 4];
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sldLayout ' + NS + ' type="' + L[0] + '" preserve="1"><p:cSld name="' + L[1] + '"><p:spTree>' + GRP + L[2] + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';
}
