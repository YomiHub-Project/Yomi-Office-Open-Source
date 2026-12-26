$adb = "$env:LOCALAPPDATA\Android\Sdk\platform-tools\adb.exe"; $dir = "$env:TEMP\oosseg"; New-Item -ItemType Directory -Force $dir | Out-Null
$j = Start-Job -ArgumentList $adb, 'emulator-5554', $dir -ScriptBlock { param($adb, $dev, $dir)
  $f = "$dir\seg{0:000}.webm" -f 1
  "f=$f"; "start: " + ((& $adb -s $dev emu screenrecord start --time-limit 6 $f 2>&1) -join ' / ')
  Start-Sleep 8; "stop: " + ((& $adb -s $dev emu screenrecord stop 2>&1) -join ' / ') }
Wait-Job $j -Timeout 40 | Out-Null; "state=" + $j.State; Receive-Job $j 2>&1
Get-ChildItem $dir | ForEach-Object { "$($_.Name) $($_.Length)" }
