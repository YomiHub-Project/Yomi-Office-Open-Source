# v0.2.0 kiểm thử emulator Android 6 (API23) rồi Android 14 + TV (API34) — Claude. Chờ job 040 (Note 9) xong trước.
$v = Split-Path -Parent $PSScriptRoot
while (-not (Test-Path "$v\joblogs\040_test_note9.done")) { Start-Sleep 10 }
Write-Output "[$(Get-Date -Format HH:mm:ss)] === Android 6 API23"
& "$v\src\platform\test_android_v020.ps1" -Avd OOS_Android6_API23 -Tag emu6 -MaxFiles 8
Write-Output "[$(Get-Date -Format HH:mm:ss)] === Android 14 API34 + TV"
& "$v\src\platform\test_android_v020.ps1" -Avd YomiHub056_Phone_API34 -Tag emu14 -MaxFiles 6 -Tv
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"