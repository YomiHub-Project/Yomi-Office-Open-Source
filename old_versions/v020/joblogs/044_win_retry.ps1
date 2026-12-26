# v0.2.0 (Claude, tiếp quản) — làm lại bước 2-3 của job 043 (lỗi trích dẫn đường dẫn có dấu cách khi gọi build Windows)
$v = Split-Path -Parent $PSScriptRoot
$OUT = Join-Path (Split-Path -Parent (Split-Path -Parent $v)) 'output\v0.2.0\Windows'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
Say "build lại Windows (-SkipWeb) từ dist mới (REBUILD C7)"
Push-Location (Split-Path -Parent $v)
$code = 0
try { & "$v\src\platform\build_v020_windows.ps1" -SkipWeb -BuildDir "$env:TEMP\yomi_v020_build" 2>&1 | ForEach-Object { "$_" } | Out-File -Encoding utf8 "$v\joblogs\044_win_build2.out" } catch { Say "EXCEPTION build: $_"; $code = 1 }
Pop-Location
Get-Content "$v\joblogs\044_win_build2.out" -Tail 20
$new = @(Get-ChildItem $OUT -File | Where-Object { $_.LastWriteTime -gt (Get-Item "$v\joblogs\044_win_retry.ps1").LastWriteTime -and $_.Extension -in '.exe','.msi','.zip','.appxbundle' })
Say "tệp bộ cài mới: $($new.Count)"
if ($code -ne 0 -or $new.Count -lt 19) { Say "FAIL  build Windows lượt 2"; return }
Set-Content "$v\coord\WIN_DONE.txt" ("A4 lượt 2 (REBUILD C7) xong " + (Get-Date -Format o)) -Encoding UTF8
Say "PASS  build Windows lượt 2; A5 kiểm thử Windows"
Get-Process OfficeOpenSource, soffice.bin -EA SilentlyContinue | Stop-Process -Force -EA SilentlyContinue
& "$v\src\platform\test_compare_v020.ps1"
Set-Content "$v\coord\QA_DONE.txt" ("A5 xong (Claude) " + (Get-Date -Format o)) -Encoding UTF8
Say "XONG"