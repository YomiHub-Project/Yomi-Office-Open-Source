"ffmpeg: " + ((Get-Command ffmpeg -EA SilentlyContinue).Source)
Get-ChildItem 'D:\', 'D:\yh', 'D:\yh\tools', 'D:\programs', "$env:LOCALAPPDATA\Android\Sdk" -Directory -EA SilentlyContinue | Select-Object -Expand FullName
Get-ChildItem 'D:\', "$env:LOCALAPPDATA" -Recurse -Depth 4 -Filter emulator.exe -EA SilentlyContinue | Select-Object -First 5 -Expand FullName
Get-ChildItem 'D:\', 'C:\Program Files', "$env:LOCALAPPDATA\Microsoft\WinGet" -Recurse -Depth 5 -Filter ffmpeg.exe -EA SilentlyContinue | Select-Object -First 3 -Expand FullName
Get-ChildItem "$env:USERPROFILE\.android\avd" -EA SilentlyContinue | Select-Object -Expand Name
& 'D:\yh\tools\android-sdk\platform-tools\adb.exe' -s <adb-serial> shell getprop ro.build.version.release
& 'D:\yh\tools\android-sdk\platform-tools\adb.exe' -s <adb-serial> shell pm list packages com.officeopensource
& 'D:\yh\tools\android-sdk\platform-tools\adb.exe' -s <adb-serial> shell dumpsys package com.officeopensource.office_open_source | Select-String 'versionName|versionCode|primaryCpuAbi'
