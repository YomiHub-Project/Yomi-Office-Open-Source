param([string]$Portable, [string]$Tag)
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$dir = "$env:TEMP\OOS008_st_$Tag"; if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
Expand-Archive $Portable $dir
$lp = Start-Process "$dir\OfficeOpenSource.exe" -PassThru
for ($n = 0; $n -lt 40 -and -not (Test-Path "$dir\data\server.port"); $n++) { Start-Sleep -Milliseconds 250 }
$port = Get-Content "$dir\data\server.port"
$log = "$env:TEMP\oos_st_$Tag.log"; Remove-Item $log -EA SilentlyContinue
$p = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos_sth_$Tag`" --enable-logging=stderr --v=0 --window-size=1366,800 --remote-debugging-port=0 `"http://127.0.0.1:$port/index.html?host=win#selftest`"" -RedirectStandardError $log -RedirectStandardOutput "$env:TEMP\oos_st_dom.txt" -PassThru -WindowStyle Hidden
for ($i = 0; $i -lt 150; $i++) { Start-Sleep 2; if ((Test-Path $log) -and (Select-String -Path $log -Pattern "OOSTEST DONE" -Quiet)) { break } }
Start-Sleep 1
Get-Content $log -Encoding UTF8 | Select-String 'OOSTEST' | ForEach-Object { ($_.Line -replace '^.*?"OOSTEST', 'OOSTEST' -replace '", source:.*$', '') } | ForEach-Object { "[$Tag] $_" }
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos_sth_' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
Get-Process OfficeOpenSource -EA SilentlyContinue | Stop-Process -Force
Remove-Item $dir -Recurse -Force -EA SilentlyContinue
