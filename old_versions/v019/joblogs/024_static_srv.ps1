$V = Split-Path -Parent $PSScriptRoot
$p = Start-Process node -ArgumentList "`"$V\test\static_srv.js`" `"$V\src\dist-modern`" 8799" -PassThru -WindowStyle Hidden
Set-Content "$V\coord\_static_srv.pid" $p.Id
"static server PID $($p.Id) on 127.0.0.1:8799"
