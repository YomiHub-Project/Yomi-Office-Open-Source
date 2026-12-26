$pat = "000_checkpoint_loop|checkpoint_loop\.ps1|static_srv\.js"
$ps = Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -and $_.CommandLine -match $pat -and $_.ProcessId -ne $PID }
"Dừng {0} tiến trình (vòng lưu tiến độ, máy chủ tĩnh):" -f @($ps).Count
foreach ($p in $ps) { "  PID {0} {1}" -f $p.ProcessId, $p.Name; Stop-Process -Id $p.ProcessId -Force -EA SilentlyContinue }
$r = Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -and $_.CommandLine -match "v019\\runner\.ps1" }
"Dừng runner: {0} tiến trình" -f @($r).Count
foreach ($p in $r) { "  PID {0}" -f $p.ProcessId; Stop-Process -Id $p.ProcessId -Force -EA SilentlyContinue }
Start-Sleep 3
$left = Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -and ($_.CommandLine -match $pat -or $_.CommandLine -match "v019\\runner\.ps1") -and $_.ProcessId -ne $PID }
"Còn lại: " + @($left).Count
