$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$PROJ\v019\src\platform\test_android_v019.ps1" -Avd OOS_Android6_API23 -Tag a6b -MaxFiles 8
& "$PROJ\v019\src\platform\test_android_v019.ps1" -Avd YomiHub056_Phone_API34 -Tag a14b -MaxFiles 6 -Tv
