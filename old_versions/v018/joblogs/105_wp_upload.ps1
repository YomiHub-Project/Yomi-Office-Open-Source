# 105: tải tệp WXR (8 trang Yomi-Office) lên WordPress.com để nhập — token tạm, hết hạn 09:51
$V = Split-Path -Parent $PSScriptRoot
$F = Join-Path (Split-Path -Parent $V) 'website\Yomi-Website\wp-export\yomi-office\yomi-office-wordpress-import.xml'
Write-Output ("sha256: " + (Get-FileHash $F -Algorithm SHA256).Hash.ToLower())
$r = & "$env:SystemRoot\System32\curl.exe" -sS --fail-with-body --max-time 120 -H "Authorization: Bearer eyJ0eXAiOiJKV1QiLCJhbGciOiJSUzI1NiIsImtpZCI6IndwY29tLTIwMjAtMDQtMTAifQ.eyJhdWQiOiJhc3NldC11cGxvYWQiLCJ1c2VyX2lkIjoyODY5Nzk2ODcsImNvbGxlY3Rpb25faWQiOiJtY3AtaW1wb3J0OjUzNGU2YjgyLTM1YmItNDQ4Yy1iYWEyLWI1ZjU4ZDgzNTczZiIsInJldGVudGlvbl9zZWNvbmRzIjo5MDAsImlzcyI6IndvcmRwcmVzcy5jb20iLCJpYXQiOjE3OTU3NDcwMDYsImV4cCI6MTc5NTc0NzkwNn0.arcfQkojNr9N3VmRyy916asc-XwLOaUZOmJn8Msw5pxlRmVQ8BiH9Whaw9S1QPTueBifau1mvHPbfcNw2VhPBfLYWuz0mKRy5ks4IpD8G2QxnxplJEMkRud31OHqTAEI_fICJSZccw_e52le3ohi_zZIYHilKGVBdz9nlk3UrF63Q5bvqA5UUPf1nFbX8OvjZ6HkE54ur2CSoCQZBY_xLZxjCKyW8N_ZzjUv_4Jhqd3Z5WKyarjJ9121FElQ1nI6hiD3p9UqFx7LpdQ2AosMwQIr529D3JcjCArlRnaVWmt2Ik3o-xGbwAmoeJ98WRprrdLfKnAzFwNWAf-OdOBZKw" -F "file=@$F" 'https://public-api.wordpress.com/wpcom/v2/ai/asset/upload' 2>&1
Write-Output ("kết quả: " + ($r -join ' '))
Write-Output 'XONG'
