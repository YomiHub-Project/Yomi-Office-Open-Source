Get-Date -Format HH:mm:ss
Get-CimInstance Win32_Process -Filter "Name='java.exe'" | ForEach-Object { $p = Get-Process -Id $_.ProcessId -EA SilentlyContinue; "{0} cpu={1:n0}s mem={2:n0}MB start={3:HH:mm:ss} {4}" -f $_.ProcessId, $p.CPU, ($_.WorkingSetSize/1MB), $p.StartTime, ($_.CommandLine -replace '\s+',' ').Substring(0,120) }
$b = "$((Split-Path -Parent $PSScriptRoot))\src\platform\android\app\build"
Get-ChildItem $b -Recurse -File -EA SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 6 | ForEach-Object { "{0:HH:mm:ss} {1:n1}MB {2}" -f $_.LastWriteTime, ($_.Length/1MB), $_.FullName.Substring($b.Length) }
