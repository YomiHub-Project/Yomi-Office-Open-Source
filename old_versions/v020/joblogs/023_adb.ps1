$adb = "$env:LOCALAPPDATA\Android\Sdk\platform-tools\adb.exe"; if (-not (Test-Path $adb)) { $adb = "D:\yh\tools\android-sdk\platform-tools\adb.exe" }
& $adb devices -l
Get-ChildItem "$env:USERPROFILE\.android\avd" -Filter *.ini | ForEach-Object { "AVD: " + $_.BaseName }
