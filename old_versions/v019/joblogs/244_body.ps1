$r = Invoke-RestMethod "https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source/releases/tags/v0.1.9" -Headers @{ "User-Agent" = "YomiCheck"; "Cache-Control" = "no-cache" }
"updated: " + $r.updated_at + " body: " + $r.body.Length + " ký tự"
"selftest 56/56 trong body: " + ($r.body -match "#selftest. tr.n Windows 10.11 x64 \| \*\*56/56")
"4/4 tài liệu công khai: " + ($r.body -match "\*\*4/4\*\*")
"23/23: " + ($r.body -match "\*\*23/23\*\*")
($r.body -split "`n" | Select-String "56/56|4/4|23/23" | ForEach-Object { $_.Line.Substring(0, [math]::Min(120, $_.Line.Length)) })
