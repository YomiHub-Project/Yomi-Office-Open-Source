$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$l = "$PROJ\v018\joblogs\061_final_apk.log"
for ($i = 0; $i -lt 180; $i++) { if ((Test-Path $l) -and (Select-String -Path $l -Pattern 'XONG' -Quiet)) { break }; Start-Sleep 10 }
"061 xong, bắt đầu build cuối (web -a + 9 APK)"
& "$PROJ\v018\src\platform\build_v018_android.ps1" -Suffix '-a'
