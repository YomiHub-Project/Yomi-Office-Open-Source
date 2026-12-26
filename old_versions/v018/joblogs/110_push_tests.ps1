# 110: kiểm tra repo GitHub so với bản cục bộ, đẩy thư mục tests/ (đã làm sạch dữ liệu cá nhân) + 2 tệp đã làm sạch
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path $V 'publish\Yomi-Office-Open-Source'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
& $git -C $R fetch origin 2>&1 | Out-String | Write-Output
Say ("local HEAD : " + (& $git -C $R rev-parse HEAD))
Say ("origin/main: " + (& $git -C $R rev-parse origin/main))
Say ("ahead/behind (local...origin): " + (& $git -C $R rev-list --left-right --count HEAD...origin/main))
Say '--- khác biệt nội dung HEAD vs origin/main:'; & $git -C $R diff --stat HEAD origin/main 2>&1 | Select-Object -Last 5 | Out-String | Write-Output
Say '--- trạng thái làm việc:'; & $git -C $R status --short 2>&1 | Select-Object -First 30 | Out-String | Write-Output
$big = Get-ChildItem (Join-Path $R 'tests') -Recurse -File | Where-Object { $_.Length -gt 95MB }
if ($big) { Say ("DỪNG: tệp quá 95MB: " + ($big.FullName -join ', ')); Say 'XONG'; return }
& $git -C $R add -- tests TECHNICAL_UPDATE_NOTES.md platform/test_compare_v018.ps1 2>&1 | Out-String | Write-Output
Say '--- staged:'; & $git -C $R diff --cached --stat 2>&1 | Select-Object -Last 4 | Out-String | Write-Output
$mf = "$env:TEMP\yo_tests_msg.txt"
[IO.File]::WriteAllText($mf, "Add tests/: v0.1.8 test screenshots, videos and logs (personal data removed)`n`nAnh chup, video va nhat ky kiem thu Android (emulator 6/14, Galaxy Note 9), Windows va website. Da loai bo tai lieu that, serial thiet bi, duong dan may, email; lam mo video. Bo serial va ten tai lieu khoi TECHNICAL_UPDATE_NOTES.md va test_compare_v018.ps1.`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01C7DNQBZdmHY1kP1RmtpdJg`n", (New-Object Text.UTF8Encoding($false)))
& $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output
Remove-Item $mf -EA SilentlyContinue
$p = (& $git -C $R push origin HEAD:main 2>&1) -join ' '; Say "push: $p"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("HEAD: " + (& $git -C $R log --oneline -1) + " | origin/main: " + (& $git -C $R rev-parse --short origin/main))
$n = (& $git -C $R ls-tree -r --name-only origin/main -- tests | Measure-Object).Count
Say "Số tệp trong tests/ trên GitHub: $n"
Say '--- còn lại chưa commit:'; & $git -C $R status --short 2>&1 | Select-Object -First 15 | Out-String | Write-Output
Say 'XONG'
