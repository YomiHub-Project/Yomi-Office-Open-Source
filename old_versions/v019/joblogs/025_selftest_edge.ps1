$V = Split-Path -Parent $PSScriptRoot
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$dom = "$V\joblogs\025_selftest_dom.html"
$e1 = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos019_h3`" --window-size=1366,800 --timeout=170000 --dump-dom `"http://127.0.0.1:8799/index.html#selftest`"" -RedirectStandardOutput $dom -PassThru -WindowStyle Hidden
$e1.WaitForExit(240000) | Out-Null
$t = Get-Content $dom -Raw -Encoding UTF8
$m = [regex]::Match($t, '<pre id="oostest-out"[^>]*>([\s\S]*?)</pre>')
if ($m.Success) { [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value) } else { 'khong thay ket qua selftest, dom=' + $t.Length }
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos019_h3' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
