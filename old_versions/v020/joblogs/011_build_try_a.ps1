# v0.2.0 build thử (Claude): web 3 profile vào dist*-a + 9 APK để kiểm thử sớm. Job chạy từ v020\joblogs nên v020 = cha của $PSScriptRoot
$v = Split-Path -Parent $PSScriptRoot
& "$v\src\platform\build_v020_android.ps1" -Suffix "-a"
Write-Output "[$(Get-Date -Format HH:mm:ss)] XONG"
