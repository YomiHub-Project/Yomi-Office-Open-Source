$V = Split-Path -Parent $PSScriptRoot; $W = Split-Path -Parent (Split-Path -Parent $V); $Q = Join-Path $W '_XOA_phien_ban_cu'
function Sz($p) { $s = 0; $n = 0; $o = robocopy $p "$env:TEMP\__nul" /L /S /NJH /BYTES /NFL /NDL /NC /XJ /R:0 /W:0; foreach ($l in $o) { if ($l -match '^\s*Bytes\s*:\s*(\d+)') { $s = [long]$Matches[1] }; if ($l -match '^\s*Files\s*:\s*(\d+)') { $n = [long]$Matches[1] } }; return @($s, $n) }
foreach ($g in Get-ChildItem $Q -Directory) { $r = Sz $g.FullName; "{0,-18} {1,10:N1} GB {2,8} tep" -f $g.Name, ($r[0]/1GB), $r[1] }
$r = Sz $Q; "TONG               {0,10:N1} GB {1,8} tep" -f ($r[0]/1GB), $r[1]
$d = Get-PSDrive D; "O D: con trong {0:N1} GB / {1:N1} GB" -f ($d.Free/1GB), (($d.Used+$d.Free)/1GB)
'XONG'
