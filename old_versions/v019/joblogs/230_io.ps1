$a = @{}; Get-CimInstance Win32_Process | ForEach-Object { $a[$_.ProcessId] = [double]$_.ReadTransferCount + [double]$_.WriteTransferCount }
Start-Sleep 15
$r = Get-CimInstance Win32_Process | ForEach-Object { $d = ([double]$_.ReadTransferCount + [double]$_.WriteTransferCount) - $a[$_.ProcessId]; [pscustomobject]@{ id = $_.ProcessId; n = $_.Name; mbps = [math]::Round($d / 15 / 1MB, 2); cmd = ([string]$_.CommandLine).Substring(0, [math]::Min(110, ([string]$_.CommandLine).Length)) } } | Sort-Object mbps -Descending | Select-Object -First 10
$r | ForEach-Object { "{0,7} MB/s  {1} {2}  {3}" -f $_.mbps, $_.id, $_.n, $_.cmd }
"CPU %: " + [int](Get-CimInstance Win32_Processor | Measure-Object LoadPercentage -Average).Average
$os = Get-CimInstance Win32_OperatingSystem; "RAM trống: {0:n1} GB / {1:n1} GB" -f ($os.FreePhysicalMemory/1MB), ($os.TotalVisibleMemorySize/1MB)
Get-PSDrive D | ForEach-Object { "D: trống {0:n1} GB" -f ($_.Free/1GB) }
