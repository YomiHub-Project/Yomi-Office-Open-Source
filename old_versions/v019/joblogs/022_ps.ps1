Get-Date -Format HH:mm:ss
Get-CimInstance Win32_Process -Filter "Name='node.exe' OR Name='java.exe' OR Name='powershell.exe'" | ForEach-Object { "{0} {1} {2:n0}MB {3}" -f $_.ProcessId, $_.Name, ($_.WorkingSetSize/1MB), ($_.CommandLine -replace '\s+', ' ').Substring(0, [Math]::Min(170, ($_.CommandLine -replace '\s+',' ').Length)) }
Get-ChildItem "$((Split-Path -Parent $PSScriptRoot))\src" -Directory -Filter 'dist*' | ForEach-Object { "{0} {1:HH:mm:ss}" -f $_.Name, $_.LastWriteTime }
