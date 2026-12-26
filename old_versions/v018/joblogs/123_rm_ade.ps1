$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path $V 'publish\Yomi-Office-Open-Source'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("ahead/behind: " + (& $git -C $R rev-list --left-right --count HEAD...origin/main))
& $git -C $R rm -q -- "test/tests/ADE_4.5_Installer.exe" 2>&1 | Out-String | Write-Output
$mf = "$env:TEMP\yo_msg4.txt"
[IO.File]::WriteAllText($mf, "Remove third-party ADE 4.5 installer from test/tests`n`nAdobe Digital Editions is not part of this project; redistributing its installer may conflict with its license. It remains in git history.`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01C7DNQBZdmHY1kP1RmtpdJg`n", (New-Object Text.UTF8Encoding($false)))
& $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output
Remove-Item $mf -EA SilentlyContinue
$p = (& $git -C $R push origin HEAD:main 2>&1) -join ' '; Say "push: $p"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("HEAD: " + (& $git -C $R rev-parse --short HEAD) + " | origin/main: " + (& $git -C $R rev-parse --short origin/main))
Say ("ADE con tren GitHub: " + ((& $git -C $R ls-tree -r --name-only origin/main -- test/tests | Select-String 'ADE_' | Measure-Object).Count) + " | so tep test/tests: " + ((& $git -C $R ls-tree -r --name-only origin/main -- test/tests | Measure-Object).Count))
'XONG'
