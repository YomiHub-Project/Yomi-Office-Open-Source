# 117: chuyen tep phien ban cu vao thu muc cach ly _XOA_phien_ban_cu (cung o D:, chua xoa vinh vien)
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $V; $W = Split-Path -Parent $P; $O = Join-Path $W 'output'
$Q = Join-Path $W '_XOA_phien_ban_cu'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$items = @()
foreach ($n in 5..17) { $items += ,@($P, ('v{0:000}' -f $n), 'project') }
foreach ($n in @('app','desktop_client','Screenshot','logs','scripts','tools','logo')) { $items += ,@($P, $n, 'project') }
Get-ChildItem -LiteralPath $P -File | Where-Object { $_.Name -match '\.dmp$|^BUILD_v004_|^TEST_v004_|^PUBLISH_v016_|^RUN_v0(0[5-9]|1[0-7])_BUILD_RUNNER\.bat$|^RELEASE_NOTES_v0\.(0\.\d|1\.[0-7](-1)?)\.md$|^DIAG_EMULATOR\.bat$|^SETUP_TEST_ANDROID6\.bat$' } | ForEach-Object { $items += ,@($P, $_.Name, 'project') }
foreach ($n in @('v0.0.1','v0.0.2','v0.0.3','v0.0.4','v0.0.5','v0.0.6','v0.0.7','v0.0.8','v0.0.9','v0.1.0','v0.1.1','v0.1.2','v0.1.3','v0.1.4','v0.1.5','v0.1.6','v0.1.7','OfficeOpenSource-0.0.1-portable','OfficeOpenSource-0.0.2-portable','OfficeOpenSource-0.0.3-portable','OfficeOpenSource-0.0.4-portable','OfficeOpenSource-0.0.5-portable','Release_v0.1.6','appx_layout','assets','screenshots','screenshots_v004','ziVEgfJd','SHA256_CHECKSUMS.md','version.json')) { $items += ,@($O, $n, 'output') }
$plat = Join-Path $V 'src\platform'
Get-ChildItem -LiteralPath $plat -File | Where-Object { $_.Name -match '^build_v0(0[5-9]|1[0-7])\.ps1$|^test_.*_v0(0[5-9]|1[0-7])\.ps1$|^test_(android|render|windows|compare)\.ps1$|^0[23]0_.*test\.ps1$|^RELEASE_NOTES_v0\.0\.5\.md$' } | ForEach-Object { $items += ,@($plat, $_.Name, 'v018_platform_cu') }
$ok = 0; $fail = 0
foreach ($it in $items) {
  $src = Join-Path $it[0] $it[1]; if (-not (Test-Path -LiteralPath $src)) { continue }
  $dd = Join-Path $Q $it[2]; New-Item -ItemType Directory -Force $dd | Out-Null
  try { Move-Item -LiteralPath $src -Destination (Join-Path $dd $it[1]) -ErrorAction Stop; $ok++; Say "MOVED $($it[2])\$($it[1])" } catch { $fail++; Say "LOI $($it[2])\$($it[1]): $($_.Exception.Message)" }
}
Say "Tong: $ok da chuyen, $fail loi. Thu muc cach ly: $Q"
Say 'XONG'
