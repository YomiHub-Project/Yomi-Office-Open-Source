import asyncio, http.server, threading, functools, base64, sys
from playwright.async_api import async_playwright
root = 'dist-modern-b'; port = 8840
class Q(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
    extensions_map = dict(http.server.SimpleHTTPRequestHandler.extensions_map, **{'.js': 'text/javascript', '.wasm': 'application/wasm'})
srv = http.server.ThreadingHTTPServer(('127.0.0.1', port), functools.partial(Q, directory=root)); threading.Thread(target=srv.serve_forever, daemon=True).start()
JS = r'''async () => {
  const wait = ms => new Promise(r => setTimeout(r, ms)); const b64 = u => { let s = ''; for (let i = 0; i < u.length; i++) s += String.fromCharCode(u[i]); return btoa(s); };
  const S = window.OOS || window.__oosShell; const nd = async k => { S.newDoc(k); await wait(1500); return S.cur; };
  // Excel-10: bảng số + macro tính tổng, tô màu, hàm tự định nghĩa
  const x = await nd('excel');
  const rows = [['Mặt hàng', 'Số lượng', 'Đơn giá', 'Thành tiền'], ['Xi măng', 120, 95000], ['Cát vàng', 80, 210000], ['Đá 1x2', 60, 320000], ['Thép D10', 45, 18500], ['Tổng cộng']];
  rows.forEach((r, i) => r.forEach((v, c) => x.setInput(i, c, String(v))));
  for (let i = 1; i <= 4; i++) x.setInput(i, 3, '=B' + (i + 1) + '*C' + (i + 1));
  x.setInput(5, 3, '=SUM(D2:D5)'); x.setInput(7, 0, 'Bấm Nhà phát triển › Macro › TinhLai để chạy; ô D9 dùng hàm tự định nghĩa ThueVAT()'); x.setInput(8, 3, '=ThueVAT(D6)');
  x.wb.vba = { modules: [{ name: 'Module1', type: 'module', code: 'Attribute VB_Name = "Module1"\nSub TinhLai()\n    Dim i As Long\n    For i = 2 To 5\n        Cells(i, 4).Value = Cells(i, 2).Value * Cells(i, 3).Value\n        If Cells(i, 4).Value > 10000000 Then Cells(i, 4).Interior.Color = RGB(255, 235, 156)\n    Next i\n    Range("D6").Value = Application.WorksheetFunction.Sum(Range("D2:D5"))\n    MsgBox "Đã tính lại: " & Format(Range("D6").Value, "#,##0") & " đồng"\nEnd Sub\n\nFunction ThueVAT(soTien As Double) As Double\n    ThueVAT = soTien * 0.1\nEnd Function\n' }], shortcuts: {} };
  const xb = await x.save('xlsm');
  // Word-10: văn bản + macro chèn ngày và đếm từ
  const w = await nd('word'); w.body.innerHTML = '<h1>Biên bản kiểm thử macro Word</h1><p>Tài liệu mẫu công khai của Yomi-Office Open Source v0.2.0 (dữ liệu giả lập).</p><p>Chạy macro <b>ChenNgayVaDemTu</b> để chèn ngày hôm nay và đếm số từ.</p>';
  w.vba = { modules: [{ name: 'NewMacros', type: 'module', code: 'Attribute VB_Name = "NewMacros"\nSub ChenNgayVaDemTu()\n    ActiveDocument.Content.InsertAfter vbCr & "Ngày lập: " & Format(Date, "dd/mm/yyyy")\n    MsgBox "Số từ: " & ActiveDocument.Words.Count\nEnd Sub\n' }], shortcuts: {} };
  const wb = await w.save('docm');
  // PowerPoint-08: macro tạo slide tổng kết và đếm slide
  const p = await nd('ppt');
  p.vba = { modules: [{ name: 'Module1', type: 'module', code: 'Attribute VB_Name = "Module1"\nSub TaoSlideTongKet()\n    Dim sld As Object\n    Set sld = ActivePresentation.Slides.Add(ActivePresentation.Slides.Count + 1, 2)\n    sld.Shapes(1).TextFrame.TextRange.Text = "Tổng kết"\n    sld.Shapes(2).TextFrame.TextRange.Text = "Bản trình bày có " & ActivePresentation.Slides.Count & " trang chiếu"\nEnd Sub\n' }], shortcuts: {} };
  const pb = await p.save('pptm');
  return { x: b64(xb), w: b64(wb), p: b64(pb) };
}'''
async def main():
    async with async_playwright() as pw:
        b = await pw.chromium.launch(); pg = await b.new_page(); pg.on('pageerror', lambda e: print('PAGEERROR', e))
        await pg.goto(f'http://127.0.0.1:{port}/index.html'); await asyncio.sleep(2)
        r = await pg.evaluate(JS)
        out = '/mnt/user-data/outputs/v020test/'
        for k, n in [('x', 'Excel-10 Macro VBA tinh lai va ham tu dinh nghia.xlsm'), ('w', 'Word-10 Macro VBA chen ngay va dem tu.docm'), ('p', 'PowerPoint-08 Macro VBA tao slide tong ket.pptm')]:
            open(out + n, 'wb').write(base64.b64decode(r[k])); print(n, len(base64.b64decode(r[k])))
        await b.close()
asyncio.run(main())
