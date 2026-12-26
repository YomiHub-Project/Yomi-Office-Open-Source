# dừng lượt kiểm thử 020 (video sai thư mục), rồi chạy lại
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match '020_test_emulators' } | ForEach-Object { "stop pwsh $($_.ProcessId)"; Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
Get-Process scrcpy, emulator*, qemu* -EA SilentlyContinue | ForEach-Object { "stop $($_.Name) $($_.Id)"; Stop-Process -Id $_.Id -Force -EA SilentlyContinue }
Start-Sleep 5
$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot); $t = "$PROJ\v018\src\platform\test_android_v018.ps1"
"===== Android 6.0 (API 23) emulator ====="
& $t -Avd 'OOS_Android6_API23' -Tag 'emu_android6' -MaxFiles 6
"===== Android 14 (API 34) emulator + TV (màn hình phụ) ====="
& $t -Avd 'YomiHub056_Phone_API34' -Tag 'emu_android14_tv' -MaxFiles 4 -Dex -Tv
