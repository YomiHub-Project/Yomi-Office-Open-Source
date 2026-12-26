$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$PROJ\v018\src\platform\test_android_v018.ps1" -Avd "YomiHub056_Phone_API34" -Tag "emu_android14_final" -MaxFiles 3
