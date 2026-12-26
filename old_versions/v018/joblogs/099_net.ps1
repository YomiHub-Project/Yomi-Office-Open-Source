$a = Get-NetAdapterStatistics | Measure-Object SentBytes -Sum; Start-Sleep 15; $b = Get-NetAdapterStatistics | Measure-Object SentBytes -Sum
Write-Output ("tốc độ gửi: {0:n2} MB/s" -f (($b.Sum - $a.Sum) / 15MB))
Get-CimInstance Win32_Process -Filter "Name='curl.exe'" | ForEach-Object { $p = Get-Process -Id $_.ProcessId; Write-Output ("curl {0} từ {1}: {2}" -f $_.ProcessId, $p.StartTime.ToString('HH:mm:ss'), ($_.CommandLine -replace '.*name=','')) }
