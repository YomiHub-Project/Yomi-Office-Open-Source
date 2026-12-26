# 102: chủ dự án yêu cầu (21:22) đưa thư mục "A.I Brain - Second Brain" lên GitHub — chỉ mã nguồn/tài liệu, không tải bộ cài
$V = Split-Path -Parent $PSScriptRoot
$e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile("$V\publish\publish_v018.ps1", [ref]$null, [ref]$e); Write-Output ("cú pháp: {0} lỗi" -f $e.Count); if ($e.Count) { $e | ForEach-Object { $_.ToString() }; exit 1 }
& "$V\publish\publish_v018.ps1" -SkipAssets
