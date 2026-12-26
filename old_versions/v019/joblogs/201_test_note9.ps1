$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$PROJ\v019\src\platform\test_android_v019.ps1" -Serial <ADB_SERIAL> -Tag note9 -Dex -Tv
