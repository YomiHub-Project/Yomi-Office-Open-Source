$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot
$adb = Join-Path $env:LOCALAPPDATA 'Android\Sdk\platform-tools\adb.exe'; if (-not (Test-Path $adb)) { $adb = 'D:\yh\tools\android-sdk\platform-tools\adb.exe' }
$ff = 'D:\yh\tools\ffmpeg-9.0.2-essentials_build\bin\ffmpeg.exe'; $d = '<adb-serial>'; $pkg = 'com.officeopensource.office_open_source'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
function A { & $adb -s $d @args 2>&1 }
$out = "$V\video\android"; $shots = "$V\shots\android"
A shell rm -f /sdcard/oos_v1.mp4 /sdcard/oos_v2.mp4 | Out-Null
# đoạn 1
$r1 = Start-Process $adb -ArgumentList "-s $d shell screenrecord --time-limit 170 --bit-rate 6000000 /sdcard/oos_v1.mp4" -PassThru -WindowStyle Hidden
Start-Sleep 2
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" | Out-Null; Say 'mở ứng dụng'; Start-Sleep 8
A shell input tap 77 208 | Out-Null; Say 'bấm nút ☰'; Start-Sleep 3
A shell screencap -p /sdcard/oos_m.png | Out-Null; A pull /sdcard/oos_m.png "$shots\android_note9_05_menu_open.png" | Out-Null
A shell input tap 1000 1200 | Out-Null; Say 'bấm nền mờ để đóng menu'; Start-Sleep 3
A shell screencap -p /sdcard/oos_m.png | Out-Null; A pull /sdcard/oos_m.png "$shots\android_note9_06_menu_closed.png" | Out-Null
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash selftest | Out-Null; Say 'chạy #selftest'; Start-Sleep 45
A shell screencap -p /sdcard/oos_m.png | Out-Null; A pull /sdcard/oos_m.png "$shots\android_note9_07_selftest.png" | Out-Null
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'new=excel' | Out-Null; Say 'Excel mới'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'new=word' | Out-Null; Say 'Word mới'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'new=ppt' | Out-Null; Say 'PowerPoint mới'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'tool=pdfedit' | Out-Null; Say 'Công cụ PDF'; Start-Sleep 12
$r1.WaitForExit(200000) | Out-Null
# đoạn 2
$r2 = Start-Process $adb -ArgumentList "-s $d shell screenrecord --time-limit 150 --bit-rate 6000000 /sdcard/oos_v2.mp4" -PassThru -WindowStyle Hidden
Start-Sleep 2
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'tool=scan' | Out-Null; Say 'CamScanner'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'tool=ai' | Out-Null; Say 'Trợ lý A.I'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'new=mathtype' | Out-Null; Say 'MathType'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'tool=devscan' | Out-Null; Say 'Trên thiết bị'; Start-Sleep 12
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'dex=desktop' | Out-Null; Say 'DeX desktop'; Start-Sleep 14
A shell am force-stop $pkg | Out-Null; A shell am start -n "$pkg/.MainActivity" --es hash 'dex=tvhome' | Out-Null; Say 'TV home'; Start-Sleep 14
$r2.WaitForExit(200000) | Out-Null
Start-Sleep 3
A pull /sdcard/oos_v1.mp4 "$env:TEMP\oos_v1.mp4" | Out-Null; A pull /sdcard/oos_v2.mp4 "$env:TEMP\oos_v2.mp4" | Out-Null
Set-Content "$env:TEMP\oos_list.txt" ("file '" + "$env:TEMP\oos_v1.mp4" + "'`r`nfile '" + "$env:TEMP\oos_v2.mp4" + "'") -Encoding ASCII
$mp4 = "$out\android_note9_v0.1.9.mp4"
& $ff -y -loglevel error -f concat -safe 0 -i "$env:TEMP\oos_list.txt" -c copy $mp4 2>&1
Say ("video: {0} {1:n1} MB" -f (Test-Path $mp4), ((Get-Item $mp4 -EA SilentlyContinue).Length / 1MB))
A shell rm -f /sdcard/oos_v1.mp4 /sdcard/oos_v2.mp4 /sdcard/oos_m.png | Out-Null
A shell am force-stop $pkg | Out-Null
Say 'XONG'
