# v0.2.0 (Claude) — phát hành: version.json + SHA256 → đẩy mã nguồn + tạo GitHub Release + tải bộ cài (chủ dự án đồng ý 07/12 16:38)
$v = Split-Path -Parent $PSScriptRoot
& "$v\publish\make_manifest_v020.ps1"
& "$v\publish\publish_v020.ps1"
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"