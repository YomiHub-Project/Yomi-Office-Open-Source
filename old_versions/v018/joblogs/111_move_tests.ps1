# 111: dong bo voi commit moi tren GitHub (test/tests), chuyen tests/ -> test/tests/, day len
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path $V 'publish\Yomi-Office-Open-Source'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
Say '--- commit moi tren GitHub:'; & $git -C $R log -1 --format='%h | %an | %ad | %s' origin/main 2>&1 | Out-String | Write-Output
& $git -C $R pull --rebase -q origin main 2>&1 | Out-String | Write-Output
Say ("sau rebase: " + (& $git -C $R log --oneline -3 | Out-String))
$dst = Join-Path $R 'test\tests'; New-Item -ItemType Directory -Force $dst | Out-Null
Get-ChildItem (Join-Path $R 'tests') | ForEach-Object { & $git -C $R mv -- ("tests/" + $_.Name) ("test/tests/" + $_.Name) 2>&1 | Out-String | Write-Output }
& $git -C $R add -- test/tests 2>&1 | Out-Null
Say '--- staged:'; & $git -C $R diff --cached --stat 2>&1 | Select-Object -Last 3 | Out-String | Write-Output
$mf = "$env:TEMP\yo_tests_msg2.txt"
[IO.File]::WriteAllText($mf, "Move test evidence to test/tests/`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01C7DNQBZdmHY1kP1RmtpdJg`n", (New-Object Text.UTF8Encoding($false)))
& $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output
Remove-Item $mf -EA SilentlyContinue
$p = (& $git -C $R push origin HEAD:main 2>&1) -join ' '; Say "push: $p"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("HEAD: " + (& $git -C $R rev-parse --short HEAD) + " | origin/main: " + (& $git -C $R rev-parse --short origin/main))
$n = (& $git -C $R ls-tree -r --name-only origin/main -- test/tests | Measure-Object).Count
$n2 = (& $git -C $R ls-tree -r --name-only origin/main -- tests | Measure-Object).Count
Say "Tep trong test/tests tren GitHub: $n | con trong tests/: $n2"
Say '--- trang thai:'; & $git -C $R status --short 2>&1 | Select-Object -First 10 | Out-String | Write-Output
Say 'XONG'
