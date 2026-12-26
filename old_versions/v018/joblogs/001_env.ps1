# v0.1.8 — kiểm tra môi trường build/kiểm thử trên Windows
$PROJ = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
"PROJ=$PROJ"
"node: " + (& node -v 2>&1)
"jdk: " + (Test-Path 'D:\yh\tools\jdk\bin\java.exe')
"sdk: " + (Test-Path 'D:\yh\tools\android-sdk\platform-tools\adb.exe')
"gradle: " + ((Get-ChildItem 'D:\yh\gradle-home\wrapper\dists' -Directory -EA SilentlyContinue | Select-Object -Expand Name) -join ',')
"--- adb devices"; & 'D:\yh\tools\android-sdk\platform-tools\adb.exe' devices -l 2>&1
"--- avds"; & 'D:\yh\tools\android-sdk\emulator\emulator.exe' -list-avds 2>&1
"--- ffmpeg: " + ((Get-Command ffmpeg -EA SilentlyContinue).Source)
Get-ChildItem 'D:\yh\tools' -Directory | Select-Object -Expand Name
"--- Office: " + (Test-Path 'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE')
