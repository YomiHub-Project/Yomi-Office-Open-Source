# 090: chờ Windows xong (coord\WIN_DONE.txt) + job 070 xong, rồi tạo version.json/SHA256 và đẩy GitHub đợt 2
$V = Split-Path -Parent $PSScriptRoot
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$deadline = (Get-Date).AddHours(6)
while (-not ((Test-Path "$V\coord\WIN_DONE.txt") -and (Test-Path "$V\joblogs\070_publish.done"))) {
  if ((Get-Date) -gt $deadline) { Say 'HẾT GIỜ CHỜ (6 giờ) — chưa có WIN_DONE.txt'; exit 1 }
  Start-Sleep -Seconds 60
}
Say 'đã có WIN_DONE.txt và 070 xong; chờ 90 s cho tệp ổn định'
Start-Sleep -Seconds 90
Say '--- make_manifest_v018.ps1'
& "$V\publish\make_manifest_v018.ps1"
Say '--- publish_v018.ps1 (đợt 2: mã nguồn + README + tệp còn thiếu/đã đổi)'
& "$V\publish\publish_v018.ps1"
Say 'XONG'
