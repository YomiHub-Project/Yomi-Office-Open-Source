# 094: đợt 2 (sửa lỗi trùng tên appxbundle/DevCert.cer ở 2 thư mục) — manifest + publish
$V = Split-Path -Parent $PSScriptRoot
foreach ($f in "$V\publish\publish_v018.ps1", "$V\publish\make_manifest_v018.ps1") { $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$null, [ref]$e); Write-Output ("cú pháp {0}: {1} lỗi" -f (Split-Path -Leaf $f), $e.Count); if ($e.Count) { $e | ForEach-Object { $_.ToString() }; exit 1 } }
& "$V\publish\make_manifest_v018.ps1"
& "$V\publish\publish_v018.ps1"
