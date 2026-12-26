$env:PATH = "D:\yh\tools\git\cmd;$env:PATH"
"git: " + (& git --version 2>&1)
"gh: " + ((Get-Command gh -EA SilentlyContinue).Source)
if (Get-Command gh -EA SilentlyContinue) { & gh auth status 2>&1 | Select-String -NotMatch 'Token:' }
"credential.helper: " + (& git config --global credential.helper 2>&1)
"user: " + (& git config --global user.name 2>&1) + " <" + (& git config --global user.email 2>&1) + ">"
$cands = @("$env:USERPROFILE\Documents\GitHub", 'D:\A.I Project\GitHub', 'D:\GitHub')
foreach ($c in $cands) { Get-ChildItem $c -Directory -EA SilentlyContinue | Where-Object { $_.Name -match 'Yomi' } | ForEach-Object { $_.FullName + "  remote=" + (& git -C $_.FullName remote get-url origin 2>&1) } }
"ls-remote heads: " + ((& git ls-remote --heads https://github.com/YomiHub-Project/Yomi-Office-Open-Source 2>&1) -join ' | ')
"ls-remote tags: " + ((& git ls-remote --tags https://github.com/YomiHub-Project/Yomi-Office-Open-Source 2>&1 | Select-Object -Last 6) -join ' | ')
