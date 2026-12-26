# v0.2.0 build lại web + 9 APK sau thay đổi C7 (bảng tính > 6 MB mở bằng Web) — Claude.
# Chờ: Antigravity xong A4 (WIN_DONE.txt) để không đè dist* khi Windows đang đóng gói; job 041 emulator xong để không đè APK đang thử.
$v = Split-Path -Parent $PSScriptRoot
while (-not ((Test-Path "$v\coord\WIN_DONE.txt") -and (Test-Path "$v\joblogs\041_test_emulators.done"))) { Start-Sleep 15 }
Write-Output "[$(Get-Date -Format HH:mm:ss)] bắt đầu build lại web"
& "$v\src\platform\build_v020_android.ps1" -SkipAndroid
Set-Content "$v\coord\WEB_DONE.txt" ("REBUILD C7 " + (Get-Date -Format o)) -Encoding UTF8
Write-Output "[$(Get-Date -Format HH:mm:ss)] WEB_DONE ghi lại; build 9 APK"
& "$v\src\platform\build_v020_android.ps1" -SkipWeb
Set-Content "$v\coord\ANDROID_DONE.txt" ("REBUILD C7 " + (Get-Date -Format o)) -Encoding UTF8
Write-Output "[$(Get-Date -Format HH:mm:ss)] kiểm thử lại Note 9 + Android 6 với APK mới"
& "$v\src\platform\test_android_v020.ps1" -Serial <ADB_SERIAL> -Tag note9b -MaxFiles 8
& "$v\src\platform\test_android_v020.ps1" -Avd OOS_Android6_API23 -Tag emu6b -MaxFiles 4
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"