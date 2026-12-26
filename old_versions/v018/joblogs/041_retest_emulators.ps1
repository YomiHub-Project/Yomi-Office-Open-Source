$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot); $t = "$PROJ\v018\src\platform\test_android_v018.ps1"
"===== Android 6.0 (API 23) emulator — bản build lại (logo mới) ====="
& $t -Avd 'OOS_Android6_API23' -Tag 'emu_android6_r2' -MaxFiles 8 -Dex
"===== Android 14 (API 34) x86_64 + TV (màn hình phụ thật) ====="
& $t -Avd 'YomiHub056_Phone_API34' -Tag 'emu_android14_r2' -MaxFiles 6 -Dex -Tv
