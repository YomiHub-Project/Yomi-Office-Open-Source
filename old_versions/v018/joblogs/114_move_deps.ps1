# 114: chuyen phu thuoc build con dung (v005\deps, v016\lo) vao v018 truoc khi don phien ban cu
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $V
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
foreach ($pair in @(@('v005\deps','v018\deps'), @('v016\lo','v018\lo'))) {
  $s = Join-Path $P $pair[0]; $d = Join-Path $P $pair[1]
  if (Test-Path $d) { Say "da ton tai: $d"; continue }
  try { Move-Item -LiteralPath $s -Destination $d -ErrorAction Stop; Say "OK $($pair[0]) -> $($pair[1])" } catch { Say "LOI $($pair[0]): $_" }
}
Say ("node_modules: " + (Test-Path (Join-Path $P 'v018\deps\node_modules\esbuild')) + " | lo android: " + (Test-Path (Join-Path $P 'v018\lo\android\jniLibs')) + " | lo windows: " + ((Get-ChildItem (Join-Path $P 'v018\lo') -Directory | Select-Object -Expand Name) -join ','))
Say 'XONG'
