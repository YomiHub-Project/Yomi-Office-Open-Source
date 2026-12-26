Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match '041_retest_emulators' } | ForEach-Object { "dừng job 041 pwsh $($_.ProcessId)"; Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
Get-Process emulator*, qemu-system* -EA SilentlyContinue | ForEach-Object { "dừng $($_.Name) $($_.Id)"; Stop-Process -Id $_.Id -Force -EA SilentlyContinue }
Start-Sleep 6
$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot); $t = "$PROJ\v018\src\platform\test_android_v018.ps1"
"===== Android 6.0 (API 23) emulator — logo mới + video ====="
& $t -Avd 'OOS_Android6_API23' -Tag 'emu_android6_r3' -MaxFiles 8 -Dex
"===== Android 14 (API 34) x86_64 + TV (màn hình phụ thật) + video ====="
& $t -Avd 'YomiHub056_Phone_API34' -Tag 'emu_android14_r3' -MaxFiles 6 -Dex -Tv
