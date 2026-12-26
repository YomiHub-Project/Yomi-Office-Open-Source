$L = "D:\A.I Project\A.I <TEST_DOC_17>\Office Open Source Project\v019\build"
$s = (Get-ChildItem "$L\layout_Win7-8.1-x64" -Recurse -File -EA SilentlyContinue | Measure-Object Length -Sum)
"layout x64: {0} tệp, {1:n0} MB" -f $s.Count, ($s.Sum/1MB)
Get-Item "$L\payload_Win7-8.1-x64.gz" -EA SilentlyContinue | ForEach-Object { "payload: {0:n0} MB, ghi lần cuối {1:HH:mm:ss}" -f ($_.Length/1MB), $_.LastWriteTime }
$w = Get-CimInstance Win32_Process -Filter "ProcessId=16868"; if ($w) { "Pack.exe đã đọc {0:n0} MB, ghi {1:n0} MB; ưu tiên {2}" -f ($w.ReadTransferCount/1MB), ($w.WriteTransferCount/1MB), $w.Priority } else { "Pack.exe đã kết thúc" }
$mp = Get-Process MsMpEng -EA SilentlyContinue; if ($mp) { "MsMpEng CPU {0:n0}s" -f $mp.CPU }
