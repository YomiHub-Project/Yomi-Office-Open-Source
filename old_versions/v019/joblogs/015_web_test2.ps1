$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $V
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$env:NODE_PATH = "$P\v018\deps\node_modules"
Push-Location "$V\src"; node tools/build.js --profile=modern --out=dist-modern-t 2>&1 | Select-String 'build ok|ERROR' | ForEach-Object { $_.Line }; Pop-Location
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$web = "$V\src\dist-modern-t"; $port = 8799
$td = "$env:TEMP\oos019_t"; New-Item -ItemType Directory -Force -Path $td | Out-Null
Copy-Item "$P\Test Office\<TEST_DOC_27>" "$td\t03.xlsm" -Force
$srv = Start-Process node -ArgumentList "`"$V\test\static_srv.js`" `"$web`" $port `"$td`"" -PassThru -WindowStyle Hidden
Start-Sleep 2
$dom = "$V\joblogs\015_selftest_dom.html"
$e1 = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h1`" --window-size=1366,800 --virtual-time-budget=180000 --dump-dom `"http://127.0.0.1:$port/index.html#selftest`"" -RedirectStandardOutput $dom -PassThru -WindowStyle Hidden
$e1.WaitForExit(240000) | Out-Null
$t = Get-Content $dom -Raw -Encoding UTF8
$m = [regex]::Match($t, '<pre id="oostest-out"[^>]*>([\s\S]*?)</pre>')
if ($m.Success) { [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value) -split "`n" | Where-Object { $_ -match 'FAIL|DONE|v019' } } else { Say ('khong thay ket qua selftest, dom=' + $t.Length) }
$shot = "$V\shots\internal\web_t03_xlsm_b.png"; Remove-Item $shot -EA SilentlyContinue
$e2 = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h2`" --hide-scrollbars --window-size=1600,900 --virtual-time-budget=30000 --screenshot=`"$shot`" `"http://127.0.0.1:$port/index.html#openurl=_t/t03.xlsm`"" -PassThru -WindowStyle Hidden
$e2.WaitForExit(120000) | Out-Null
Say ("screenshot=" + (Test-Path $shot))
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos019_h' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
Stop-Process -Id $srv.Id -Force -EA SilentlyContinue; Remove-Item $td -Recurse -Force -EA SilentlyContinue
Say 'XONG'
