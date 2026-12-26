$V = Split-Path -Parent $PSScriptRoot
& "$V\publish\make_manifest_v019.ps1"
$OUT = Join-Path (Split-Path -Parent (Split-Path -Parent $V)) "output\v0.1.9"
"---- tệp phát hành"
Get-ChildItem $OUT -Recurse -File | Where-Object { $_.Extension -in ".apk",".exe",".msi",".zip",".appxbundle",".cer",".json",".md" } | Sort-Object FullName | ForEach-Object { "{0:HH:mm} {1,8:n1} MB  {2}" -f $_.LastWriteTime, ($_.Length/1MB), $_.FullName.Substring($OUT.Length+1) }
