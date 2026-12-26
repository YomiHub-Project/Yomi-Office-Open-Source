$V = Split-Path -Parent $PSScriptRoot
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$log = "$env:TEMP\oos019_console.txt"; Remove-Item $log -EA SilentlyContinue
$c = "`"`"$edge`" --headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h4`" --enable-logging=stderr --v=0 --window-size=1366,800 --timeout=160000 --dump-dom `"http://127.0.0.1:8799/index.html#selftest`" > NUL 2> `"$log`"`""
cmd /c $c
Get-Content $log -Encoding UTF8 | Select-String 'OOSTEST|Uncaught|Error' | Select-Object -First 90 | ForEach-Object { ($_.Line -replace '^.*?:CONSOLE\(\d+\)\] ', '' -replace ', source: .*$', '') }
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos019_h4' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
