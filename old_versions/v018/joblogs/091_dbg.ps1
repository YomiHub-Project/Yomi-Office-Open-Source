Write-Output "start $PSScriptRoot"
$f = Join-Path $PSScriptRoot '090_after_win_publish.ps1'
$e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$null, [ref]$e)
Write-Output ("parse errors: " + $e.Count); $e | ForEach-Object { Write-Output $_.ToString() }
$V = Split-Path -Parent $PSScriptRoot
Write-Output "V=$V"; Write-Output ("WIN_DONE=" + (Test-Path "$V\coord\WIN_DONE.txt")); Write-Output ("070done=" + (Test-Path "$V\joblogs\070_publish.done"))
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match '090_' } | ForEach-Object { Write-Output ("proc " + $_.ProcessId) }
