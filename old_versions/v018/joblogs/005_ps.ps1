Get-CimInstance Win32_Process -Filter "Name='java.exe'" | ForEach-Object { "{0} start={1} {2}" -f $_.ProcessId, $_.CreationDate, ($_.CommandLine -replace '\s+', ' ').Substring(0, [math]::Min(140, ($_.CommandLine -replace '\s+', ' ').Length)) }
$a = "$((Split-Path -Parent $PSScriptRoot))\src\platform\android\app\build"
Get-ChildItem $a -Recurse -Filter *.apk -EA SilentlyContinue | Select-Object FullName, Length, LastWriteTime | Format-Table -AutoSize | Out-String -Width 250
Get-ChildItem "$a\intermediates" -Directory -EA SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 5 Name, LastWriteTime | Format-Table | Out-String
