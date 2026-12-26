$a = Get-NetAdapterStatistics | Measure-Object SentBytes -Sum; Start-Sleep 10; $b = Get-NetAdapterStatistics | Measure-Object SentBytes -Sum
Write-Output ("tốc độ gửi: {0:n2} MB/s" -f (($b.Sum - $a.Sum) / 10MB))
Get-CimInstance Win32_Process -Filter "Name='curl.exe'" | ForEach-Object { Write-Output ("curl {0}: {1}" -f $_.ProcessId, ($_.CommandLine -replace '.*name=','')) }
Get-NetTCPConnection -OwningProcess (Get-Process curl -EA SilentlyContinue).Id -EA SilentlyContinue | Select-Object RemoteAddress, RemotePort, State | Format-Table -AutoSize | Out-String
