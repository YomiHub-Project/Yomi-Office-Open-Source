# 106: đưa bản sửa wp_inline_office.py + wp-export mới + tệp WXR lên Yomi-Website
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path (Split-Path -Parent $V) 'website\Yomi-Website'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
& $git -C $R add -- tools/wp_inline_office.py wp-export/yomi-office README.md 2>$null
Say '--- staged:'; & $git -C $R diff --cached --stat 2>&1 | Out-String | Write-Output
$mf = "$env:TEMP\yw_msg.txt"
[IO.File]::WriteAllText($mf, "WordPress Yomi-Office: sua wp_inline_office.py (thuoc tinh style cua khung boc bi cat boi dau nhay kep; bo class truoc khi xu ly phan tu con lam mat .logo img, .stat b, .footer-links a); xuat lai 8 trang; them tep nhap WXR va ghi chu README`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01PnzRAttmmfY79gWkeRAa1B`n", (New-Object Text.UTF8Encoding($false)))
& $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output; Remove-Item $mf -EA SilentlyContinue
$p = (& $git -C $R push origin HEAD 2>&1) -join ' '; Say "push: $p"
Say ("HEAD: " + (& $git -C $R log --oneline -1)); Say 'XONG'
