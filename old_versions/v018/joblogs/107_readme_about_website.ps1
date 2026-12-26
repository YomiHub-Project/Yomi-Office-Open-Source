# 107: README + About của Yomi-Office-Open-Source trỏ sang website mới (Yomi-Website/yomi-office)
$V = Split-Path -Parent $PSScriptRoot
& "$V\publish\publish_v018.ps1" -SkipAssets
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
$cred = "protocol=https`nhost=github.com`n`n" | & $git credential fill 2>$null
$tok = (($cred | Where-Object { $_ -like 'password=*' }) -replace '^password=', '')
$H = @{ Authorization = "Bearer $tok"; Accept = 'application/vnd.github+json'; 'User-Agent' = 'YomiOfficePublisher' }
try {
  $body = @{ homepage = 'https://yomihub-project.github.io/Yomi-Website/yomi-office/' } | ConvertTo-Json
  $r = Invoke-RestMethod 'https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source' -Method Patch -Headers $H -Body $body -ContentType 'application/json'
  Write-Output ("About homepage: " + $r.homepage)
  $t = Invoke-RestMethod 'https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source/topics' -Headers $H
  $names = @($t.names) + @('website') | Select-Object -Unique
  if ($names.Count -le 20) { $t2 = Invoke-RestMethod 'https://api.github.com/repos/YomiHub-Project/Yomi-Office-Open-Source/topics' -Method Put -Headers $H -Body (@{ names = $names } | ConvertTo-Json) -ContentType 'application/json'; Write-Output ("topics: " + $t2.names.Count) } else { Write-Output 'topics: giữ nguyên (đã đủ 20)' }
} catch { Write-Output ("LỖI About: " + $_.Exception.Message) } finally { $tok = $null; $H = $null }
Write-Output 'XONG 107'
