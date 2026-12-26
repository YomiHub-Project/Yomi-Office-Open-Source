$V = Split-Path -Parent $PSScriptRoot; $SITE = [IO.Path]::GetFullPath("$V\..\website\Yomi-Website\yomi-office")
$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
$ud = "$env:TEMP\yomi_edge_shot"
function Shot($page, $name, $width, $height) { $u = 'file:///' + ($SITE + '\' + $page).Replace('\', '/').Replace(' ', '%20'); $o = "$V\shots\website\$name"
  $tmp = "$env:TEMP\$name"; Remove-Item $tmp -EA SilentlyContinue
  $argl = "--headless=new --disable-gpu --hide-scrollbars --user-data-dir=`"$ud`" --window-size=$width,$height --screenshot=`"$tmp`" `"$u`""
  $p = Start-Process $edge -ArgumentList $argl -PassThru -WindowStyle Hidden; $p.WaitForExit(60000) | Out-Null
  if (Test-Path $tmp) { Copy-Item $tmp $o -Force }; "$name " + (Test-Path $o) }
Shot 'index.html' 'claude_vi_index_desktop.png' 1366 3500
Shot 'index.html' 'claude_vi_index_mobile.png' 420 5600
