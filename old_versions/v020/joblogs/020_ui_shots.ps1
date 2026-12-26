$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
$web = "$V\src\dist-modern-a"; $port = 8820; $td = "$V\test\files"
New-Item -ItemType Directory -Force -Path "$V\shots\windows" | Out-Null
$srv = Start-Process node -ArgumentList "`"$V\test\static_srv.js`" `"$web`" $port `"$td`"" -PassThru -WindowStyle Hidden
Start-Sleep 2
foreach ($f in @('v020_outline_entity.xlsx', 'v020_anim_roundrect.pptx')) {
  $shot = "$V\shots\windows\web_" + [IO.Path]::GetFileNameWithoutExtension($f) + ".png"; Remove-Item $shot -EA SilentlyContinue
  $e = Start-Process $edge -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$env:TEMP\oos020_h_$f`" --hide-scrollbars --window-size=1500,860 --virtual-time-budget=20000 --screenshot=`"$shot`" `"http://127.0.0.1:$port/index.html#openurl=_t/$f`"" -PassThru -WindowStyle Hidden
  $e.WaitForExit(90000) | Out-Null; Say ("$f screenshot=" + (Test-Path $shot))
}
Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -match 'oos020_h_' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
Stop-Process -Id $srv.Id -Force -EA SilentlyContinue
Say 'XONG'
