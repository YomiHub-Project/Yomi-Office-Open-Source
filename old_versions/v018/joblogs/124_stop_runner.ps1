# 124: dong phien - dung runner (sau 20s de job nay kip ghi log)
Start-Sleep -Seconds 20
$p = Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match 'v018\\runner\.ps1' }
foreach ($x in $p) { Stop-Process -Id $x.ProcessId -Force -EA SilentlyContinue; "da dung runner PID $($x.ProcessId)" }
"XONG"
