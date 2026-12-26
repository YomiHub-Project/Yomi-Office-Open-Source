$ErrorActionPreference = 'Continue'
foreach ($j in '010_build_try_a', '013_build_android_a') {
  Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match $j } | ForEach-Object { "dung $j PID $($_.ProcessId)"; & taskkill.exe /PID $_.ProcessId /T /F 2>&1 }
}
Start-Sleep 3
Get-CimInstance Win32_Process -Filter "Name='java.exe'" | Where-Object { $_.CommandLine -match 'v019' } | ForEach-Object { "java con lai PID $($_.ProcessId): " + $_.CommandLine.Substring(0, [Math]::Min(160, $_.CommandLine.Length)) }
'XONG'
