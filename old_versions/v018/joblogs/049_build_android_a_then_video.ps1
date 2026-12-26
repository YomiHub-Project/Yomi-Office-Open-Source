$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$PROJ\v018\src\platform\build_v018_android.ps1" -Suffix '-a'
"===== Android 6.0 (API 23) — video đầy đủ trên APK cuối ====="
& "$PROJ\v018\src\platform\test_android_v018.ps1" -Avd 'OOS_Android6_API23' -Tag 'emu_android6_final' -MaxFiles 5 -Dex
