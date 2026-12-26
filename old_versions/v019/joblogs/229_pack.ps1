$w = Get-CimInstance Win32_Process -Filter "ProcessId=16868"; [string]$w.CommandLine
"read=" + $w.ReadTransferCount + " write=" + $w.WriteTransferCount
Start-Sleep 10
$w2 = Get-CimInstance Win32_Process -Filter "ProcessId=16868"; "sau 10s read=" + $w2.ReadTransferCount + " write=" + $w2.WriteTransferCount
