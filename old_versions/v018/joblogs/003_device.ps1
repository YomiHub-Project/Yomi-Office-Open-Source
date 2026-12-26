$adb = 'D:\yh\tools\android-sdk\platform-tools\adb.exe'; $d = '<adb-serial>'
"release=" + (& $adb -s $d shell getprop ro.build.version.release 2>&1)
"sdk=" + (& $adb -s $d shell getprop ro.build.version.sdk 2>&1)
"abi=" + (& $adb -s $d shell getprop ro.product.cpu.abilist 2>&1)
"model=" + (& $adb -s $d shell getprop ro.product.model 2>&1)
"pkg:"; & $adb -s $d shell pm list packages 2>&1 | Select-String 'officeopensource|yomi'
& $adb -s $d shell dumpsys package com.officeopensource.office_open_source 2>&1 | Select-String 'versionName|versionCode|primaryCpuAbi' | Select-Object -First 4
"avd dirs:"; Get-ChildItem 'D:\yh\avd', "$env:USERPROFILE\.android\avd" -EA SilentlyContinue | Select-Object -Expand FullName
& "$env:LOCALAPPDATA\Android\Sdk\emulator\emulator.exe" -list-avds 2>&1
"ffmpeg=" + (Test-Path 'D:\yh\tools\ffmpeg-9.0.2-essentials_build\bin\ffmpeg.exe')
"scrcpy=" + ((Get-ChildItem 'D:\yh\tools\scrcpy' -Recurse -Filter scrcpy.exe -EA SilentlyContinue | Select-Object -First 1 -Expand FullName))
"df D:"; Get-PSDrive D | Select-Object Used, Free
