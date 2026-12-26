Get-Date -Format HH:mm:ss
$b = "$((Split-Path -Parent $PSScriptRoot))\src\platform\android\app\build"
Get-ChildItem $b -Recurse -File -EA SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 4 | ForEach-Object { "{0:HH:mm:ss} {1:n1}MB {2}" -f $_.LastWriteTime, ($_.Length/1MB), $_.FullName.Substring($b.Length) }
Get-ChildItem "$b\outputs\apk" -Recurse -Filter *.apk -EA SilentlyContinue | ForEach-Object { "APK {0:HH:mm:ss} {1:n1}MB {2}" -f $_.LastWriteTime, ($_.Length/1MB), $_.Name }
$c = Get-Counter '\Processor(_Total)\% Processor Time','\PhysicalDisk(_Total)\% Disk Time' -EA SilentlyContinue; $c.CounterSamples | ForEach-Object { "{0} = {1:n0}" -f $_.Path, $_.CookedValue }
