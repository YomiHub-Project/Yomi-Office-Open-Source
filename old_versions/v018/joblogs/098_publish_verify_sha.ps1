# 098: sau khi 095 xong, chạy lại publish (bỏ qua mã nguồn) để so SHA-256 với GitHub và tải lại tệp cùng dung lượng nhưng khác nội dung (bản đóng gói lại)
$V = Split-Path -Parent $PSScriptRoot
while (Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match '095_publish' }) { Start-Sleep 30 }
Write-Output ("[{0}] 095 đã xong" -f (Get-Date -Format HH:mm:ss))
& "$V\publish\publish_v018.ps1" -SkipSource
