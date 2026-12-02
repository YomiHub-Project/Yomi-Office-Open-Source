# Báo cáo kiểm thử Windows v0.1.8

- Thời gian: 2026-11-25 19:34:08
- Kết quả tổng: **30 PASS / 9 FAIL**

| KQ | Nhóm | Hạng mục | Chi tiết | Giờ |
|---|---|---|---|---|
| PASS | Matrix | All 25 Windows deliverables | missing= | 19:22:50 |
| PASS | ARM64 | WebView2Loader arm64 + edition.txt | hashMatch=True edition=Win10-11-ARM64 | 19:23:13 |
| PASS | APPX | Authenticode signature | status=UnknownError subj=CN=OfficeOpenSourceDev | 19:23:39 |
| PASS | Installer | Win7-8.1-x86 -Setup.exe /S + msi=false | exit=0 reg=True(0.1.8) noMsiFlag=True exe=True ver=0.1.8 msi=False | 19:24:15 |
| PASS | Installer | Win7-8.1-x64 -Setup.exe /S + msi=false | exit=0 reg=True(0.1.8) noMsiFlag=True exe=True ver=0.1.8 msi=False | 19:24:51 |
| PASS | Installer | Win10-11-x86 -Setup.exe /S + msi=false | exit=0 reg=True(0.1.8) noMsiFlag=True exe=True ver=0.1.8 msi=False | 19:25:25 |
| PASS | Installer | Win10-11-x64 -Setup.exe /S + msi=false | exit=0 reg=True(0.1.8) noMsiFlag=True exe=True ver=0.1.8 msi=False | 19:25:57 |
| PASS | Feature | LOK --convert DOCX->PDF | exit=0 pdf=112045 B | 19:26:14 |
| PASS | Feature | POST /api/scan_office | found=5000 files | 19:26:30 |
| FAIL | Feature | Web #selftest via Chrome headless | browser=chrome.exe matched=False | 19:26:30 |
| FAIL | Feature | Screenshot #tool=devscan | 05_ui_devscan.png | 19:26:31 |
| FAIL | Feature | Screenshot #new=pdf | 06_ui_pdf.png | 19:26:31 |
| FAIL | Feature | Screenshot #new=mathtype | 07_ui_mathtype.png | 19:26:32 |
| FAIL | Feature | Screenshot #tool=scan | 08_ui_camscanner.png | 19:26:32 |
| FAIL | Feature | Screenshot #tool=ai | 09_ui_ai_freeclaude.png | 19:26:32 |
| FAIL | Compare | test-doc-01.doc | yomi=False title=test-doc-01.doc - Yomi-Office Open Source msOffice=True size=942592 | 19:27:07 |
| PASS | Compare | test-doc-02.docx | yomi=True title=test-doc-02.docx - Yomi-Office Open Source msOffice=True size=378072 | 19:27:35 |
| PASS | Compare | test-doc-03.xlsm | yomi=True title=test-doc-03.xlsm - Yomi-Office Open Source msOffice=True size=767510 | 19:27:56 |
| PASS | Compare | test-doc-04.xlsm | yomi=True title=test-doc-04.xlsm - Yomi-Office Open Source msOffice=True size=961658 | 19:28:16 |
| PASS | Compare | test-doc-05.xlsm | yomi=True title=test-doc-05.xlsm - Yomi-Office Open Source msOffice=True size=961997 | 19:28:33 |
| FAIL | Compare | test-doc-06.xlsm | yomi=False title=Đang mở test-doc-06.xlsm msOffice=False size=15851594 | 19:29:25 |
| PASS | Compare | test-doc-07.pptx | yomi=True title=test-doc-07.pptx - Yomi-Office Open Source msOffice=True size=722655 | 19:29:43 |
| PASS | Compare | test-doc-08.pptx | yomi=True title=test-doc-08.pptx - Yomi-Office Open Source msOffice=True size=2600908 | 19:29:52 |
| PASS | Compare | test-doc-09.pptx | yomi=True title=test-doc-09.pptx - Yomi-Office Open Source msOffice=True size=2010726 | 19:30:02 |
| PASS | Compare | test-doc-10.pptx | yomi=True title=test-doc-10.pptx - Yomi-Office Open Source msOffice=True size=3404010 | 19:30:11 |
| PASS | Compare | test-doc-11.pptx | yomi=True title=test-doc-11.pptx - Yomi-Office Open Source msOffice=True size=5787304 | 19:30:21 |
| PASS | Compare | test-doc-12.pptx | yomi=True title=test-doc-12.pptx - Yomi-Office Open Source msOffice=True size=4026198 | 19:30:30 |
| PASS | Compare | test-doc-13.pptx | yomi=True title=test-doc-13.pptx - Yomi-Office Open Source msOffice=True size=1823471 | 19:30:41 |
| PASS | Compare | test-doc-14.pptx | yomi=True title=test-doc-14.pptx - Yomi-Office Open Source msOffice=True size=894526 | 19:30:50 |
| PASS | Compare | test-doc-15.pptx | yomi=True title=test-doc-15.pptx - Yomi-Office Open Source msOffice=True size=1808712 | 19:31:01 |
| PASS | Compare | test-doc-16.docx | yomi=True title=test-doc-16.docx - Yomi-Office Open Source msOffice=True size=34026 | 19:31:28 |
| PASS | Compare | test-doc-17.docx | yomi=True title=test-doc-17.docx - Yomi-Office Open Source msOffice=True size=277989156 | 19:32:29 |
| FAIL | Compare | test-doc-18.xlsx | yomi=False title=Đang mở test-doc-18.xlsx msOffice=True size=6876891 | 19:33:11 |
| PASS | Compare | test-doc-19.pptx | yomi=True title=test-doc-19.pptx - Yomi-Office Open Source msOffice=True size=49250 | 19:33:22 |
| PASS | Compare | test-doc-20.pptx | yomi=True title=test-doc-20.pptx - Yomi-Office Open Source msOffice=True size=49250 | 19:33:32 |
| PASS | Compare | test-doc-21.pptx | yomi=True title=test-doc-21.pptx - Yomi-Office Open Source msOffice=True size=49250 | 19:33:42 |
| PASS | Compare | test-doc-22.pptx | yomi=True title=test-doc-22.pptx - Yomi-Office Open Source msOffice=True size=1083675 | 19:33:53 |
| PASS | Compare | test-doc-23.xlsx | yomi=True title=test-doc-23.xlsx - Yomi-Office Open Source msOffice=True size=11067625 | 19:34:06 |
| PASS | Video | windows_v018_qa.mp4 | size=18,087,984 B | 19:34:08 |