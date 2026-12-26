# v0.2.0 kiểm thử Samsung Galaxy Note 9 (máy thật) + DeX + màn hình TV (Claude)
$v = Split-Path -Parent $PSScriptRoot
& "$v\src\platform\test_android_v020.ps1" -Serial <ADB_SERIAL> -Tag note9 -Dex -Tv
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"
