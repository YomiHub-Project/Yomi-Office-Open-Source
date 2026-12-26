Get-CimInstance Win32_Process | Where-Object { $_.Name -match "robocopy|light|candle|csc|makeappx|signtool|7z|tar|powershell|Compress|heat|makensis" } | ForEach-Object { $p = Get-Process -Id $_.ProcessId -EA SilentlyContinue; "{0} {1} cpu={2:n0}s start={3:HH:mm} {4}" -f $_.ProcessId, $_.Name, $p.CPU, $p.StartTime, $_.CommandLine.Substring(0,[math]::Min(150,$_.CommandLine.Length)) }
"---- build dir recent"
Get-ChildItem "$((Split-Path -Parent $PSScriptRoot))\build" -Recurse -File -EA SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 5 | ForEach-Object { "{0:HH:mm:ss} {1:n1}MB {2}" -f $_.LastWriteTime, ($_.Length/1MB), $_.FullName }
"disk: " + (Get-Counter "\PhysicalDisk(_Total)\% Disk Time" -EA SilentlyContinue).CounterSamples[0].CookedValue
