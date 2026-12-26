# v0.2.0 build thử (Claude): web 3 profile vào dist*-a + 9 APK để kiểm thử sớm trên emulator/Note 9
$p = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
& "$p\src\platform\build_v020_android.ps1" -Suffix "-a"
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"
