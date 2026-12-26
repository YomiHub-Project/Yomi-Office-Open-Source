$adb = Join-Path $env:LOCALAPPDATA 'Android\Sdk\platform-tools\adb.exe'; if (-not (Test-Path $adb)) { $adb = 'D:\yh\tools\android-sdk\platform-tools\adb.exe' }
& $adb devices -l 2>&1 | ForEach-Object { $_ -replace '([0-9a-f]{6})[0-9a-f]{10}', '$1**********' }
Get-ChildItem "$env:USERPROFILE\.android\avd" -Filter *.ini | ForEach-Object { 'AVD: ' + $_.BaseName }
