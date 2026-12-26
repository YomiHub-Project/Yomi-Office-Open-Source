# 113: kiem ke dung luong (chi doc, KHONG xoa)
$ErrorActionPreference = 'SilentlyContinue'
$V = Split-Path -Parent $PSScriptRoot; $P = Split-Path -Parent $V; $W = Split-Path -Parent $P
function Sz($p) { $s = 0; $n = 0; $o = robocopy $p "$env:TEMP\__nul" /L /S /NJH /BYTES /NFL /NDL /NC /XJ /R:0 /W:0; foreach ($l in $o) { if ($l -match '^\s*Bytes\s*:\s*(\d+)') { $s = [long]$Matches[1] }; if ($l -match '^\s*Files\s*:\s*(\d+)') { $n = [long]$Matches[1] } }; return @($s, $n) }
$out = New-Object System.Collections.Generic.List[string]
foreach ($root in @($P, (Join-Path $W 'output'), 'D:\A.I Project\yh')) {
  $out.Add("=== $root")
  Get-ChildItem -LiteralPath $root -Force | ForEach-Object {
    if ($_.PSIsContainer) { $r = Sz $_.FullName; $out.Add(("{0,10:N1} MB`t{1,7} f`tD`t{2}" -f ($r[0]/1MB), $r[1], $_.Name)) }
    else { $out.Add(("{0,10:N1} MB`t{1,7} f`tF`t{2}" -f ($_.Length/1MB), 1, $_.Name)) }
  }
}
$out | Out-File -Encoding utf8 (Join-Path $V 'joblogs\113_inventory.txt')
'XONG'
