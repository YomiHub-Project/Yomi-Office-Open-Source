# 103: chủ dự án yêu cầu (26/11 08:51) bổ sung mục About của repo: mô tả, trang chủ (GitHub Pages), topics
$ErrorActionPreference = 'Continue'
$OWNER = 'YomiHub-Project'; $REPO = 'Yomi-Office-Open-Source'; $API = "https://api.github.com/repos/$OWNER/$REPO"
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
$cred = "protocol=https`nhost=github.com`n`n" | & $git credential fill 2>$null
$tok = (($cred | Where-Object { $_ -like 'password=*' }) -replace '^password=', '')
if (-not $tok) { Say 'DỪNG: không lấy được đăng nhập GitHub'; exit 3 }
$H = @{ Authorization = "Bearer $tok"; Accept = 'application/vnd.github+json'; 'User-Agent' = 'YomiOfficePublisher'; 'X-GitHub-Api-Version' = '2022-11-28' }
try {
  $home_ = 'https://yomihub-project.github.io/Yomi-Office-Open-Source/'
  try { $pg = Invoke-RestMethod "$API/pages" -Headers $H; if ($pg.html_url) { $home_ = $pg.html_url }; Say "GitHub Pages: $($pg.html_url) (trạng thái $($pg.status))" } catch { Say "không đọc được Pages: $($_.Exception.Message)" }
  $desc = 'Bộ ứng dụng văn phòng mã nguồn mở cho Android 6.0+ và Windows 7+: Word, Excel, PowerPoint, PDF (đọc, OCR, ghép, chuyển đổi), CamScanner, MathType, Trợ lý A.I — dùng được offline. Open-source office suite for Android & Windows.'
  $body = @{ description = $desc; homepage = $home_; has_issues = $true } | ConvertTo-Json
  $r = Invoke-RestMethod $API -Method Patch -Headers $H -Body ([Text.Encoding]::UTF8.GetBytes($body)) -ContentType 'application/json; charset=utf-8'
  Say "mô tả: $($r.description)"; Say "trang chủ: $($r.homepage)"
  $topics = @('office-suite','office','word','excel','powerpoint','pdf','pdf-reader','ocr','document-scanner','mathtype','libreoffice','android','windows','open-source','offline','docx','xlsx','pptx','ai-assistant','vietnamese')
  $t = Invoke-RestMethod "$API/topics" -Method Put -Headers $H -Body (@{ names = $topics } | ConvertTo-Json) -ContentType 'application/json'
  Say ("topics ({0}): {1}" -f $t.names.Count, ($t.names -join ', '))
} catch { Say ("LỖI: " + $_.Exception.Message) } finally { $tok = $null; $H = $null }
Say 'XONG'
