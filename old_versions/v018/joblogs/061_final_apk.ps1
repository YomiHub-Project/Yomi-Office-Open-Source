$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$PROJ\v018\src\platform\build_v018_android.ps1" -SkipWeb -Suffix "-a"
