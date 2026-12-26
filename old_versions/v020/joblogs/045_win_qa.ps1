# v0.2.0 (Claude) — A5 kiểm thử Windows sau job 044. Job 044 đếm tệp mới không đệ quy (bộ cài nằm trong thư mục con) nên luôn báo FAIL dù build đạt → kiểm lại đúng ở đây.
$v = Split-Path -Parent $PSScriptRoot
$OUT = Join-Path (Split-Path -Parent (Split-Path -Parent $v)) 'output\v0.2.0\Windows'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
while (-not (Test-Path "$v\joblogs\044_win_retry.done")) { Start-Sleep 20 }
if (Test-Path "$v\coord\QA_DONE.txt") { Say "QA_DONE đã có (job 044 tự chạy A5) — bỏ qua"; return }
$since = Get-Date '2026-12-07 18:24'
$new = @(Get-ChildItem $OUT -Recurse -File | Where-Object { $_.LastWriteTime -gt $since -and $_.Extension -in '.exe','.msi','.zip','.appxbundle' })
$new | Sort-Object FullName | ForEach-Object { Say ("   {0} {1:n1} MB {2:HH:mm}" -f $_.Name, ($_.Length/1MB), $_.LastWriteTime) }
Say "tệp bộ cài mới (đệ quy): $($new.Count)"
if ($new.Count -lt 19 -or (Select-String "$v\joblogs\044_win_retry.log" -Pattern 'EXCEPTION' -Quiet)) { Say "FAIL  build Windows lượt 2 chưa đủ tệp"; return }
Set-Content "$v\coord\WIN_DONE.txt" ("A4 lượt 2 (REBUILD C7) xong " + (Get-Date -Format o)) -Encoding UTF8
Say "PASS  build Windows lượt 2; A5 kiểm thử Windows"
Get-Process OfficeOpenSource, soffice.bin -EA SilentlyContinue | Stop-Process -Force -EA SilentlyContinue
& "$v\src\platform\test_compare_v020.ps1"
Set-Content "$v\coord\QA_DONE.txt" ("A5 xong (Claude) " + (Get-Date -Format o)) -Encoding UTF8
Say "XONG"