# 112: rebase len origin/main roi day
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path $V 'publish\Yomi-Office-Open-Source'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
Say '--- status truoc:'; & $git -C $R status --short 2>&1 | Select-Object -First 10 | Out-String | Write-Output
& $git -C $R fetch origin 2>&1 | Out-Null
& $git -C $R rebase origin/main 2>&1 | Out-String | Write-Output
Say ("log: " + (& $git -C $R log --oneline -4 | Out-String))
$p = (& $git -C $R push origin HEAD:main 2>&1) -join ' '; Say "push: $p"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("HEAD: " + (& $git -C $R rev-parse --short HEAD) + " | origin/main: " + (& $git -C $R rev-parse --short origin/main))
Say ("Tep trong test/tests tren GitHub: " + ((& $git -C $R ls-tree -r --name-only origin/main -- test/tests | Measure-Object).Count) + " | tests/: " + ((& $git -C $R ls-tree -r --name-only origin/main -- tests | Measure-Object).Count))
& $git -C $R ls-tree -r -l origin/main -- test/tests | Sort-Object { [long](($_ -split '\s+')[3]) } -Descending | Select-Object -First 3 | Out-String | Write-Output
Say 'XONG'
