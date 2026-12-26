$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $SRC = Join-Path $V 'src'; $P = Split-Path -Parent $V
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$env:NODE_PATH = "$P\v018\deps\node_modules"
Push-Location $SRC
node tools/build.js --profile=universal --out=dist-verify 2>&1 | Select-Object -Last 12
Say ("web build (NODE_PATH=v018\deps) exit=$LASTEXITCODE index=" + (Test-Path "$SRC\dist-verify\index.html"))
Remove-Item "$SRC\dist-verify" -Recurse -Force -EA SilentlyContinue
Pop-Location
Say 'XONG'
