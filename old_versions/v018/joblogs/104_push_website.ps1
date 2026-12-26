# 104: đưa website Yomi-Office (8 trang + WordPress export) lên repo YomiHub-Project/Yomi-Website
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path (Split-Path -Parent $V) 'website\Yomi-Website'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
Say ("autocrlf=" + (& $git -C $R config --get core.autocrlf))
& $git -C $R pull --ff-only 2>&1 | Out-String | Write-Output
& $git -C $R add -- yomi-office wp-export/yomi-office tools/wp_inline_office.py index.html en/index.html README.md 2>&1 | Out-String | Write-Output
Say '--- staged:'; & $git -C $R diff --cached --stat 2>&1 | Out-String | Write-Output
Say '--- còn lại chưa stage:'; & $git -C $R status --short 2>&1 | Select-Object -First 15 | Out-String | Write-Output
$mf = "$env:TEMP\yw_msg.txt"
[IO.File]::WriteAllText($mf, "Website Yomi-Office Open Source: Trang Chu, Tai Xuong, Huong Dan Su Dung, Chinh Sach Quyen Rieng Tu (vi + en) trong yomi-office/; WordPress export (tools/wp_inline_office.py); lien ket tu Trang Chu YomiHub; README`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01PnzRAttmmfY79gWkeRAa1B`n", (New-Object Text.UTF8Encoding($false)))
& $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output
Remove-Item $mf -EA SilentlyContinue
$p = (& $git -C $R push origin HEAD 2>&1) -join ' '; Say "push: $p"
Say ("HEAD: " + (& $git -C $R log --oneline -1))
Say 'XONG'
