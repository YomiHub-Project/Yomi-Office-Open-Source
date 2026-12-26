# v0.2.0 build 9 APK CHÍNH THỨC (Claude) từ dist / dist-modern / dist-legacy của job 030
$v = Split-Path -Parent $PSScriptRoot
& "$v\src\platform\build_v020_android.ps1" -SkipWeb
Set-Content "$v\coord\ANDROID_DONE.txt" (Get-Date -Format o) -Encoding UTF8
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"
