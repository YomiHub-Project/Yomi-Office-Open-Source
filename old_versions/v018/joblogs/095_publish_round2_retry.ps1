# 095: chạy lại đợt 2 (094 mất mạng lúc 19:03) — kiểm tra mạng rồi publish
$V = Split-Path -Parent $PSScriptRoot
for ($i = 0; $i -lt 20; $i++) { try { Invoke-WebRequest 'https://api.github.com' -UseBasicParsing -TimeoutSec 15 | Out-Null; Write-Output 'mạng GitHub: OK'; break } catch { Write-Output ('chờ mạng: ' + $_.Exception.Message); Start-Sleep 30 } }
& "$V\publish\publish_v018.ps1"
