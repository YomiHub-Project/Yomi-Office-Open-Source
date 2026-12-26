$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
"heads: " + ((& $git ls-remote --heads https://github.com/YomiHub-Project/Yomi-Website 2>&1) -join ' | ')
$R = "$(Split-Path -Parent $PSScriptRoot)\..\Yomi-Website"
$R = [IO.Path]::GetFullPath("$(Split-Path -Parent (Split-Path -Parent $PSScriptRoot))\website\Yomi-Website")
if (-not (Test-Path "$R\.git")) { & $git clone https://github.com/YomiHub-Project/Yomi-Website.git $R 2>&1 | Out-Null }
"repo: $R"; & $git -C $R log --oneline -5 2>&1
Get-ChildItem $R -Recurse -File -Force | Where-Object { $_.FullName -notmatch '\\\.git\\' } | ForEach-Object { "{0,9} {1}" -f $_.Length, $_.FullName.Substring($R.Length + 1) } | Select-Object -First 60
