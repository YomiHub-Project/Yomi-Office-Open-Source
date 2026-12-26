# v0.2.0 Claude tiếp quản A4/A5 của Antigravity (hết hạn mức).
# 1) chờ build_v020_windows.ps1 (PID 24116) xong → ghi WIN_DONE.txt (job 042 sẽ build lại web + APK có C7)
# 2) chờ WEB_DONE.txt mới (REBUILD C7) → build lại Windows từ dist mới (-SkipWeb)
# 3) A5: test_compare_v020.ps1 (cài/chạy/gỡ, selftest, Test Office Public, so sánh MS Office 16) → QA_DONE.txt
$v = Split-Path -Parent $PSScriptRoot
$OUT = Join-Path (Split-Path -Parent (Split-Path -Parent $v)) 'output\v0.2.0\Windows'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
function List { Get-ChildItem $OUT -Recurse -File | Where-Object { $_.Extension -in '.exe','.msi','.zip','.appxbundle','.cer','.json','.md' } | ForEach-Object { Say ("   {0} {1:n1} MB {2:HH:mm}" -f $_.Name, ($_.Length/1MB), $_.LastWriteTime) } }
while (Get-Process -Id 24116 -EA SilentlyContinue) { Start-Sleep 20 }
Say "A4 lượt 1 (Antigravity khởi chạy) đã kết thúc"; List
Set-Content "$v\coord\WIN_DONE.txt" ("A4 lượt 1 xong (Claude ghi khi tiếp quản) " + (Get-Date -Format o)) -Encoding UTF8
while (-not ((Test-Path "$v\coord\WEB_DONE.txt") -and ((Get-Content "$v\coord\WEB_DONE.txt" -Raw) -match 'REBUILD C7'))) { Start-Sleep 20 }
Say "WEB_DONE mới → build lại Windows (-SkipWeb)"
$p = Start-Process powershell -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',"$v\src\platform\build_v020_windows.ps1",'-SkipWeb','-BuildDir',"$env:TEMP\yomi_v020_build") -WorkingDirectory (Split-Path -Parent $v) -PassThru -Wait -NoNewWindow -RedirectStandardOutput "$v\joblogs\043_win_build2.out" -RedirectStandardError "$v\joblogs\043_win_build2.err"
Say "build Windows lượt 2 exit=$($p.ExitCode)"; Get-Content "$v\joblogs\043_win_build2.out" -Tail 15; Get-Content "$v\joblogs\043_win_build2.err" -Tail 10; List
if ($p.ExitCode -ne 0) { Say "FAIL  build Windows lượt 2"; return }
Set-Content "$v\coord\WIN_DONE.txt" ("A4 lượt 2 (REBUILD C7) xong " + (Get-Date -Format o)) -Encoding UTF8
Say "A5 kiểm thử Windows"
Get-Process OfficeOpenSource, soffice.bin -EA SilentlyContinue | Stop-Process -Force -EA SilentlyContinue
& "$v\src\platform\test_compare_v020.ps1"
Set-Content "$v\coord\QA_DONE.txt" ("A5 xong (Claude) " + (Get-Date -Format o)) -Encoding UTF8
Say "XONG"