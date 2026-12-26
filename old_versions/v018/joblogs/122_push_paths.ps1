$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $R = Join-Path $V 'publish\Yomi-Office-Open-Source'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("ahead/behind: " + (& $git -C $R rev-list --left-right --count HEAD...origin/main))
& $git -C $R add -- platform/android/app/build.gradle platform/build_v018_android.ps1 platform/build_v018_windows.ps1 platform/windows/Launcher.cs tools/build.js TECHNICAL_UPDATE_NOTES.md "A.I Brain - Second Brain" test/tests 2>&1 | Out-Null
Say '--- staged:'; & $git -C $R diff --cached --stat 2>&1 | Out-String | Write-Output
$mf = "$env:TEMP\yo_msg3.txt"
[IO.File]::WriteAllText($mf, "Build deps moved into v018 (deps, lo); notes and brain updated`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01C7DNQBZdmHY1kP1RmtpdJg`n", (New-Object Text.UTF8Encoding($false)))
& $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output
Remove-Item $mf -EA SilentlyContinue
$p = (& $git -C $R push origin HEAD:main 2>&1) -join ' '; Say "push: $p"
& $git -C $R fetch origin 2>&1 | Out-Null
Say ("HEAD: " + (& $git -C $R rev-parse --short HEAD) + " | origin/main: " + (& $git -C $R rev-parse --short origin/main))
Say '--- status:'; & $git -C $R status --short 2>&1 | Out-String | Write-Output
'XONG'
