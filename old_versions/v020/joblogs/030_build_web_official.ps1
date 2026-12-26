# v0.2.0 build web CHÍNH THỨC (Claude): 3 profile dist / dist-modern / dist-legacy → coord\WEB_DONE.txt cho build Windows (Antigravity). Android build riêng sau.
$v = Split-Path -Parent $PSScriptRoot
& "$v\src\platform\build_v020_android.ps1" -SkipAndroid
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"
