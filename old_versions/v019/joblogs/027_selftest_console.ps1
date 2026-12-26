$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$log = "$env:TEMP\oos019_console.txt"; Remove-Item $log -EA SilentlyContinue
$bat = "$env:TEMP\oos019_st.cmd"
Set-Content $bat ("@echo off`r`n`"$edge`" --headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h5`" --enable-logging=stderr --v=0 --window-size=1366,800 --timeout=160000 --dump-dom `"http://127.0.0.1:8799/index.html#selftest`" > NUL 2> `"$log`"`r`n") -Encoding ASCII
cmd /c $bat
Get-Content $log -Encoding UTF8 -EA SilentlyContinue | Select-String 'OOSTEST|Uncaught|TypeError|ReferenceError' | Select-Object -First 90 | ForEach-Object { ($_.Line -replace '^.*?:CONSOLE\(\d+\)\] ', '' -replace ', source: .*$', '') }
"log lines: " + @(Get-Content $log -EA SilentlyContinue).Count
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos019_h5' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
