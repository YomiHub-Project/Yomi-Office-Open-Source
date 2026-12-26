$V = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $V
$env:NODE_PATH = "$P\v018\deps\node_modules"
Push-Location "$V\src"
node tools/build.js --profile=modern --out=dist-modern-a 2>&1 | Select-Object -First 40
"exit=$LASTEXITCODE index=" + (Test-Path dist-modern-a\index.html)
Pop-Location
