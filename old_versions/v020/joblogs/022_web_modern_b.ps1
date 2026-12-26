$v = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $v
$env:NODE_PATH = "$P\v018\deps\node_modules"; Set-Location "$v\src"
node tools/build.js --profile=modern --out=dist-modern-b 2>&1 | Select-Object -Last 4
if (Test-Path dist-modern-b\index.html) { tar -czf "$v\claude_work\dist_modern_b.tgz" dist-modern-b; "TGZ " + (Get-Item "$v\claude_work\dist_modern_b.tgz").Length }
"[$(Get-Date -Format HH:mm:ss)] XONG"
