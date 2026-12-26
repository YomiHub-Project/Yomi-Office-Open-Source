$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $V
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$web = "$V\src\dist-modern-a"; $port = 8799
$td = "$env:TEMP\oos019_t"; New-Item -ItemType Directory -Force -Path $td | Out-Null
Copy-Item "$P\Test Office\<TEST_DOC_27>" "$td\t03.xlsm" -Force
$srv = Start-Process node -ArgumentList "`"$V\test\static_srv.js`" `"$web`" $port `"$td`"" -PassThru -WindowStyle Hidden
Start-Sleep 2
# 1) selftest
$log = "$env:TEMP\oos019_st.log"; Remove-Item $log -EA SilentlyContinue
$e1 = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h1`" --enable-logging=stderr --v=0 --window-size=1366,800 `"http://127.0.0.1:$port/index.html#selftest`"" -RedirectStandardError $log -RedirectStandardOutput "$env:TEMP\oos019_o1.txt" -PassThru -WindowStyle Hidden
for ($i = 0; $i -lt 120; $i++) { Start-Sleep 2; if ((Test-Path $log) -and (Select-String -Path $log -Pattern "OOSTEST DONE" -Quiet)) { break } }
Get-Content $log -Encoding UTF8 | Select-String 'OOSTEST' | ForEach-Object { ($_.Line -replace '^.*?"OOSTEST', 'OOSTEST' -replace '", source:.*$', '') }
Stop-Process -Id $e1.Id -Force -EA SilentlyContinue
# 2) mở tệp + chụp ảnh (nội bộ, có dữ liệu thật)
$shot = "$V\shots\internal\web_t03_xlsm.png"; Remove-Item $shot -EA SilentlyContinue
$e2 = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h2`" --hide-scrollbars --window-size=1600,900 --virtual-time-budget=25000 --screenshot=`"$shot`" `"http://127.0.0.1:$port/index.html#openurl=_t/t03.xlsm`"" -PassThru -WindowStyle Hidden
$e2.WaitForExit(90000) | Out-Null
Say ("screenshot=" + (Test-Path $shot))
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos019_h' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
Stop-Process -Id $srv.Id -Force -EA SilentlyContinue
Remove-Item $td -Recurse -Force -EA SilentlyContinue
Say 'XONG'
