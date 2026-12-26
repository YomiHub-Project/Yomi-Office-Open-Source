$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$PROJ\v019\src\platform\build_v019_android.ps1" -Suffix '-a'
