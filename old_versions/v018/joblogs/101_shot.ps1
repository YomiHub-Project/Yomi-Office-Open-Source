$V = Split-Path -Parent $PSScriptRoot; $W = [IO.Path]::GetFullPath("$V\..\website\Yomi-Website\yomi-office")
$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
"edge: $edge"
function Shot($page, $name, $w, $h) { $u = 'file:///' + ($W + '\' + $page).Replace('\', '/').Replace(' ', '%20'); $o = "$V\shots\website\$name"
  $p = Start-Process $edge -ArgumentList @('--headless=new', '--disable-gpu', '--hide-scrollbars', "--window-size=$w,$h", "--screenshot=$o", $u) -PassThru -WindowStyle Hidden; $p.WaitForExit(60000) | Out-Null
  "$name " + (Test-Path $o) }
Shot 'index.html' 'claude_vi_index_desktop.png' 1366 3600
Shot 'index.html' 'claude_vi_index_mobile.png' 420 5200
