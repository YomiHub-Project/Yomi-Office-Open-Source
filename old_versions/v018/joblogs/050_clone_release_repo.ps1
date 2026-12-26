$V = Split-Path -Parent $PSScriptRoot
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"
$R = "$V\publish\Yomi-Office-Open-Source"
if (-not (Test-Path "$R\.git")) { & $git clone https://github.com/YomiHub-Project/Yomi-Office-Open-Source.git $R 2>&1 }
& $git -C $R pull 2>&1
& $git -C $R log --oneline -10 2>&1
"--- files"; Get-ChildItem $R -Recurse -File -EA SilentlyContinue | Where-Object { $_.FullName -notmatch '\\.git\\' } | ForEach-Object { "{0,10} {1}" -f $_.Length, $_.FullName.Substring($R.Length + 1) } | Select-Object -First 80
