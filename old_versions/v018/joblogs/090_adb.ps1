$adb = 'D:\yh\tools\android-sdk\platform-tools\adb.exe'
"adb: " + ((& $adb version 2>&1) | Select-Object -First 1)
"--- adb devices -l"; & $adb devices -l 2>&1
$d = '<adb-serial>'
$st = (& $adb -s $d get-state 2>&1) -join ' '; "--- trạng thái Note 9 ($d): $st"
if ($st -match '^device') {
  "model=" + (& $adb -s $d shell getprop ro.product.model) + " | Android " + (& $adb -s $d shell getprop ro.build.version.release) + " (API " + (& $adb -s $d shell getprop ro.build.version.sdk) + ")"
  "pin: " + ((& $adb -s $d shell dumpsys battery | Select-String 'level|USB powered|AC powered') -join ' ; ')
  "ứng dụng: " + ((& $adb -s $d shell dumpsys package com.officeopensource.office_open_source | Select-String 'versionName|versionCode|primaryCpuAbi' | Select-Object -First 3) -join ' ; ')
  "kết nối: " + ((& $adb -s $d shell getprop sys.usb.state) -join '')
}
