# 093: chủ dự án yêu cầu đẩy ngay phần đã sẵn sàng (17:05) — mã nguồn + ghi chú + bộ cài đã xong (bỏ qua tệp mới ghi < 5 phút)
$V = Split-Path -Parent $PSScriptRoot
$e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile("$V\publish\publish_v018.ps1", [ref]$null, [ref]$e)
Write-Output ("kiểm tra cú pháp publish_v018.ps1: {0} lỗi" -f $e.Count); if ($e.Count) { $e | ForEach-Object { $_.ToString() }; exit 1 }
& "$V\publish\publish_v018.ps1" -MinAgeSec 300
