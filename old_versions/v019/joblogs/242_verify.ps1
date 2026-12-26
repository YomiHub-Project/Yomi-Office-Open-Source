$OUT = Join-Path (Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))) "output\v0.1.9"
$r = Invoke-RestMethod "https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source/releases/tags/v0.1.9" -Headers @{ "User-Agent" = "YomiCheck" }
"Release: {0} draft={1} prerelease={2} assets={3} {4}" -f $r.tag_name, $r.draft, $r.prerelease, $r.assets.Count, $r.html_url
$sha = @{}; Get-Content "$OUT\SHA256_v0.1.9.md" -Encoding UTF8 | ForEach-Object { if ($_ -match "^\| (\S+) \|.*\| ``([0-9a-f]{64})`` \|$") { $sha[$Matches[1]] = $Matches[2] } }
"SHA256_v0.1.9.md: " + $sha.Count + " dòng"
$ok = 0; $bad = 0; $nod = 0
foreach ($a in $r.assets) { if ($sha.ContainsKey($a.name)) { $d = ($a.digest -replace "^sha256:", ""); if (-not $d) { $nod++; "  KHÔNG CÓ DIGEST " + $a.name } elseif ($d -eq $sha[$a.name]) { $ok++ } else { $bad++; "  SAI " + $a.name } } }
"So khớp digest GitHub với SHA256_v0.1.9.md: {0} khớp, {1} sai, {2} chưa có digest" -f $ok, $bad, $nod
$miss = $sha.Keys | Where-Object { -not ($r.assets.name -contains $_) }; "Thiếu trên Release: " + (@($miss).Count)
$l = Invoke-RestMethod "https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source/releases/latest" -Headers @{ "User-Agent" = "YomiCheck" }; "latest = " + $l.tag_name
$c = Invoke-RestMethod "https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source/commits/main" -Headers @{ "User-Agent" = "YomiCheck" }; "main = " + $c.sha.Substring(0,7) + " " + $c.commit.message.Split("`n")[0]
