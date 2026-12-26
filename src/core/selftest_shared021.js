// v0.2.1: tự kiểm tra phần dùng chung: Solver, Lịch sử phiên bản, SmartArt, Đọc to, Tự sửa lỗi, Thuộc tính tài liệu
import { JSZipLib } from './util.js';
export async function run(t, shell) {
  const wait = ms => new Promise(r => setTimeout(r, ms));
  const mk = async kind => { const prev = shell.cur; shell.newDoc(kind); for (let i = 0; i < 80 && !(shell.cur && shell.cur !== prev && shell.cur.kind === kind); i++) await wait(40); await wait(30); return shell.cur; };
  const near = (a, b, e) => Math.abs(a - b) <= (e || 1e-6);
  await t('v021 Solver: tuyến tính, số nguyên, vô nghiệm, không bị chặn, phi tuyến', async () => {
    const S = await import('./solver.js'); const x = await mk('excel'); const v = (r, c) => x.wb.cur.value(r, c);
    [['3', 'D1', '=3*A1+5*B1'], ['0', 'D2', '=3*A1+2*B1'], ['0', 'D3', '=(A1-3)^2+(B1+1)^2+2']].forEach((q, i) => x.setInput(i, 3, q[2])); x.setInput(0, 0, '7'); x.setInput(0, 1, '8');
    const cons = [{ cell: 'A1', op: '<=', val: '4' }, { cell: 'B1', op: '<=', val: '6' }, { cell: 'D2', op: '<=', val: '18' }];
    const a = S.solve(x, { target: 'D1', goal: 'max', vars: 'A1:B1', nonneg: true, cons }); if (a.status !== 'ok' || !near(a.obj, 36) || !near(a.x[0], 2) || !near(a.x[1], 6)) throw new Error('LP ' + JSON.stringify(a));
    if (v(0, 0) !== 7 || v(0, 1) !== 8) throw new Error('không trả lại giá trị cũ');
    const b = S.solve(x, { target: 'D1', goal: 'max', vars: 'A1:B1', nonneg: true, cons: [{ cell: 'D2', op: '<=', val: '11.5' }, { cell: 'A1', op: '>=', val: '1' }, { cell: 'A1:B1', op: 'int', val: '' }] }); if (b.status !== 'ok' || !near(b.obj, 23) || b.x[0] !== 1 || b.x[1] !== 4) throw new Error('ILP ' + JSON.stringify(b));
    const c = S.solve(x, { target: 'D1', goal: 'max', vars: 'A1:B1', nonneg: true, cons: [{ cell: 'A1', op: '>=', val: '5' }, { cell: 'A1', op: '<=', val: '4' }] }); if (c.status !== 'infeasible') throw new Error('vô nghiệm: ' + c.status);
    const d = S.solve(x, { target: 'D1', goal: 'max', vars: 'A1:B1', nonneg: true, cons: [] }); if (d.status !== 'unbounded') throw new Error('không chặn: ' + d.status);
    const e = S.solve(x, { target: 'D3', goal: 'min', vars: 'A1:B1', nonneg: false, cons: [] }); if (e.status !== 'ok' || !near(e.obj, 2, 1e-4) || !near(e.x[0], 3, 1e-2)) throw new Error('phi tuyến ' + JSON.stringify(e));
    S.applySolution(x, a); if (!near(v(0, 3), 36)) throw new Error('áp dụng'); x.undo(); if (v(0, 0) !== 7) throw new Error('hoàn tác'); return a.method + ' ' + a.evals + ' lần tính, ' + e.evals + ' lần (phi tuyến)';
  });
  await t('v021 Lịch sử phiên bản: tạo, mở bản sao, khôi phục', async () => {
    const V = await import('./versions.js'); const w = await mk('word'); w.body.innerHTML = '<p>Bản một</p>'; const a = await V.capture(w, 'thử', true); if (await V.capture(w, 'thử', true)) throw new Error('tạo trùng'); w.body.innerHTML = '<p>Bản hai</p>'; await V.capture(w, 'thử', true);
    if ((await V.list(w)).length < 2) throw new Error('danh sách'); await V.restoreTo(w, a.ts); if (w.body.textContent.indexOf('Bản một') < 0) throw new Error('khôi phục'); const n = shell.docs.length; const c = await V.openCopy(w, (await V.list(w))[0].ts); if (shell.docs.length !== n + 1 || c.body.textContent.indexOf('Bản hai') < 0) throw new Error('bản sao');
    const x = await mk('excel'); x.setInput(0, 0, '5'); x.setInput(0, 1, '=A1*2'); const q = await V.capture(x, 'thử', true); x.setInput(0, 0, '9'); await V.restoreTo(x, q.ts); if (x.wb.cur.value(0, 1) !== 10) throw new Error('Excel ' + x.wb.cur.value(0, 1));
    const p = await mk('ppt'); const s = p.slides.length; const z = await V.capture(p, 'thử', true); (await import('../ppt/cmds.js')).newSlide(p); await V.restoreTo(p, z.ts); if (p.slides.length !== s) throw new Error('PowerPoint'); for (const d of [w, x, p]) for (const k of await V.list(d)) await V.remove(d, k.ts); return 'Word, Excel, PowerPoint';
  });
  await t('v021 SmartArt: 8 kiểu, chèn vào Word, Excel, PowerPoint', async () => {
    const A = await import('./smartart.js'); const txt = 'Giám đốc\n  Kế toán\n  Kỹ thuật\n    Tổ 1\n    Tổ 2\nBan kiểm soát'; const cnt = [];
    A.LAYOUTS.forEach(l => { const it = A.layout(l[0], txt, 640, 380); if (!it.length || it.some(o => ![o.x, o.y, o.w, o.h].every(isFinite) || o.x < -2 || o.y < -2 || o.x + o.w > 642 || o.y + o.h > 382)) throw new Error(l[0] + ' vượt khung ' + JSON.stringify(it.filter(o => o.x < -2 || o.y < -2 || o.x + o.w > 642 || o.y + o.h > 382)[0])); cnt.push(it.length); });
    const p = await mk('ppt'), n0 = p.slide.objects.length; const n = await A.insert(p, { kind: 'process', text: 'A\nB\nC' }); if (p.slide.objects.length !== n0 + n) throw new Error('PowerPoint'); await A.insert(p, { kind: 'list', text: 'A\nB' }, p.slide.objects.filter(o => o.sa)[0]); if (p.slide.objects.filter(o => o.sa).length !== 2) throw new Error('cập nhật'); const b = await p.save('pptx'); const q = await mk('ppt'); await q.load(b, 'pptx'); if (JSON.stringify(q.slides[0].objects).indexOf('"A"') < 0) throw new Error('mất chữ khi lưu .pptx');
    const w = await mk('word'); w.body.focus(); await A.insert(w, { kind: 'hierarchy', text: txt }); if (!w.body.querySelector('img[data-smartart]')) throw new Error('Word'); const x = await mk('excel'); await A.insert(x, { kind: 'cycle', text: 'A\nB\nC' }); if (!x.wb.cur.objects.some(o => o.sa && /^data:image\/png/.test(o.src))) throw new Error('Excel'); return cnt.join('/') + ' hình';
  });
  await t('v021 Đọc to: tách câu, nhận tiếng Việt, lấy chữ 3 ứng dụng', async () => {
    const R = await import('./readaloud.js'); const c = R.chunks('Câu một. Câu hai!\n\n' + new Array(80).join('dài ') + '.'); if (c[0] !== 'Câu một.' || c[1] !== 'Câu hai!' || c.some(s => s.length > 220)) throw new Error(JSON.stringify(c).slice(0, 200)); if (R.langOf('Xin chào Việt Nam') !== 'vi-VN' || R.langOf('Hello') !== 'en-US') throw new Error('ngôn ngữ');
    const w = await mk('word'); w.body.innerHTML = '<p>Xin chào</p><table><tbody><tr><td>Ô bảng</td></tr></tbody></table>'; window.getSelection().removeAllRanges(); const a = R.textOf(w); if (!/Xin chào\nÔ bảng/.test(a)) throw new Error('Word ' + a); const x = await mk('excel'); x.setInput(0, 0, 'Doanh thu'); x.wb.cur.sel.ranges = [{ r1: 0, c1: 0, r2: 3, c2: 3 }]; if (R.textOf(x) !== 'Doanh thu') throw new Error('Excel ' + R.textOf(x)); const p = await mk('ppt'); p.selectedObj = null; p.slide.objects.push({ id: 'zz', type: 'text', x: 0, y: 0, w: 10, h: 10, html: '<b>Trang</b> một' }); if (R.textOf(p).indexOf('Trang một') < 0) throw new Error('PowerPoint'); return window.speechSynthesis ? 'speechSynthesis' : 'cần cầu nối Android';
  });
  await t('v021 Word: tự sửa lỗi khi gõ + danh sách tự động', async () => {
    const U = await import('./suites.js'); const c = { on: true, short: true, custom: { kt: 'kiểm tra' }, off: {} }; if (U.correctWord('Teh', c) !== 'The' || U.correctWord('kt', c) !== 'kiểm tra' || U.correctWord('KO', c) !== 'KHÔNG' || U.correctWord('ko', { on: true, short: false, custom: {}, off: {} }) !== null) throw new Error('từ điển');
    const w = await mk('word'); w.body.innerHTML = '<p>viết teh </p>'; const W = await import('../word/cmds.js'); const put = n => { const r = document.createRange(); r.setStart(n, n.data.length); r.collapse(true); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); }; w.body.focus(); put(w.body.firstChild.firstChild); W.autoFormat(w, { inputType: 'insertText', data: ' ' }); if (!/viết the\s$/.test(w.body.textContent)) throw new Error(w.body.textContent);
    w.body.innerHTML = '<p>- </p>'; put(w.body.firstChild.firstChild); W.autoFormat(w, { inputType: 'insertText', data: ' ' }); if (!w.body.querySelector('ul li')) throw new Error('danh sách: ' + w.body.innerHTML); return 'ok';
  });
  await t('v021 Thuộc tính tài liệu: ghi và đọc lại docx / xlsx / pptx', async () => {
    const D = await import('./docinfo.js'); for (const k of [['word', 'docx'], ['excel', 'xlsx'], ['ppt', 'pptx']]) { const d = await mk(k[0]); D.attach(d, { title: 'Báo cáo & <thử>', author: 'Nguyễn A', keywords: 'x', created: '2020-01-02T03:04:05Z' }); const i = await D.readInfo(await d.save(k[1])); if (!i || i.title !== 'Báo cáo & <thử>' || i.author !== 'Nguyễn A' || i.created.indexOf('2020-01-02') !== 0) throw new Error(k[1] + ' ' + JSON.stringify(i)); D.attach(d, { title: '', author: '' }); const j = await D.readInfo(await d.save(k[1])); if (j.author || j.title) throw new Error('chưa xóa: ' + JSON.stringify(j)); }
    const z = await JSZipLib(); if (!z) throw new Error('zip'); return 'docx, xlsx, pptx';
  });
}
