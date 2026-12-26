$S = "$(Split-Path -Parent $PSScriptRoot)\src"
function Sz($p) { $f = Get-ChildItem $p -Recurse -File -Force -EA SilentlyContinue; "{0,9:n1} MB {1,7} tệp  {2}" -f (($f | Measure-Object Length -Sum).Sum / 1MB), $f.Count, $p.Substring($S.Length) }
Get-ChildItem $S -Force | ForEach-Object { if ($_.PSIsContainer) { Sz $_.FullName } else { "{0,9:n1} MB          {1}" -f ($_.Length / 1MB), $_.Name } }
"--- platform"; Get-ChildItem "$S\platform" -Directory | ForEach-Object { Sz $_.FullName }
"--- platform\android"; Get-ChildItem "$S\platform\android" -Directory -Force | ForEach-Object { Sz $_.FullName }
"--- platform\android\app"; Get-ChildItem "$S\platform\android\app" -Directory -Force | ForEach-Object { Sz $_.FullName }
"--- platform\windows"; Get-ChildItem "$S\platform\windows" -Directory -Force | ForEach-Object { Sz $_.FullName }
"--- tệp > 50MB ngoài build/dist:"; Get-ChildItem $S -Recurse -File -Force -EA SilentlyContinue | Where-Object { $_.Length -gt 50MB -and $_.FullName -notmatch '\\(build|dist[^\\]*|\.gradle|node_modules)\\' } | ForEach-Object { "{0,9:n1} MB {1}" -f ($_.Length / 1MB), $_.FullName.Substring($S.Length) } | Select-Object -First 30
