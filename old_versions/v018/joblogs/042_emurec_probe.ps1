$adb = "$env:LOCALAPPDATA\Android\Sdk\platform-tools\adb.exe"; $f = "$env:TEMP\oos_probe.webm"
"start: [" + ((& $adb -s emulator-5554 emu screenrecord start --time-limit 6 $f 2>&1) -join ' / ') + "]"
Start-Sleep 8
"stop: [" + ((& $adb -s emulator-5554 emu screenrecord stop 2>&1) -join ' / ') + "]"
Start-Sleep 3; "file: " + (Test-Path $f) + " " + (Get-Item $f -EA SilentlyContinue).Length
"help: " + ((& $adb -s emulator-5554 emu help screenrecord 2>&1) -join ' / ')
"--- adb screenrecord thử (API23 hỗ trợ):"; & $adb -s emulator-5554 shell screenrecord --time-limit 4 /sdcard/p.mp4 2>&1; & $adb -s emulator-5554 shell ls -l /sdcard/p.mp4 2>&1
