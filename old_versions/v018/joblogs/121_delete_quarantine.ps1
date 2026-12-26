# 121: xoa vinh vien thu muc cach ly (nguoi dung xac nhan 02/12/2026)
$V = Split-Path -Parent $PSScriptRoot; $W = Split-Path -Parent (Split-Path -Parent $V); $Q = Join-Path $W '_XOA_phien_ban_cu'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
if ((Split-Path -Leaf $Q) -ne '_XOA_phien_ban_cu' -or -not (Test-Path -LiteralPath $Q)) { Say "Khong thay $Q"; 'XONG'; return }
$before = (Get-PSDrive D).Free
cmd /c "rd /s /q `"$Q`"" 2>&1 | Select-Object -First 10
if (Test-Path -LiteralPath $Q) { Say "Con sot: $((Get-ChildItem -LiteralPath $Q -Recurse -Force | Measure-Object).Count) muc" } else { Say 'Da xoa het thu muc cach ly' }
Say ("Giai phong {0:N1} GB, o D: con trong {1:N1} GB" -f (((Get-PSDrive D).Free - $before)/1GB), ((Get-PSDrive D).Free/1GB))
'XONG'
