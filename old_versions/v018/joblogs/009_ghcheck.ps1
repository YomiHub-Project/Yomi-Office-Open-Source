"cmdkey targets (chỉ tên):"; (cmdkey /list) | Select-String 'Target:' | Select-String -Pattern 'github' | ForEach-Object { $_.Line.Trim() }
"winget: " + ((Get-Command winget -EA SilentlyContinue).Source)
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' -EA SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 1
"GitHub Desktop: " + $gd.Name
$gdgit = "$($gd.FullName)\resources\app\git\cmd\git.exe"; "desktop git: " + (Test-Path $gdgit)
if (Test-Path $gdgit) { "desktop git system helper: " + (& $gdgit config --system --get-all credential.helper 2>&1) }
Get-ChildItem "$env:USERPROFILE\Documents\GitHub" -Directory -EA SilentlyContinue | Select-Object -Expand Name
"GH repos json:"; Get-Content "$env:APPDATA\GitHub Desktop\*.json" -EA SilentlyContinue | Select-Object -First 0
Get-ChildItem "$env:APPDATA\GitHub Desktop" -EA SilentlyContinue | Select-Object -Expand Name | Select-Object -First 15
