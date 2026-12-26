# 115: kiem tra build van chay sau khi chuyen deps/lo vao v018
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; $SRC = Join-Path $V 'src'; $P = Split-Path -Parent $V
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$env:NODE_PATH = "$P\v018\deps\node_modules"
Push-Location $SRC
$env:NODE_PATH = ''   # ep build.js tu tim ../../deps
node tools/build.js --profile=universal --out=dist-verify 2>&1 | Select-Object -Last 4
Say ("web build exit=$LASTEXITCODE index=" + (Test-Path "$SRC\dist-verify\index.html"))
Remove-Item "$SRC\dist-verify" -Recurse -Force -EA SilentlyContinue
Pop-Location
$env:JAVA_HOME = 'D:\yh\tools\jdk'; $env:ANDROID_HOME = 'D:\yh\tools\android-sdk'; $env:ANDROID_SDK_ROOT = $env:ANDROID_HOME; $env:GRADLE_USER_HOME = 'D:\yh\gradle-home'; $env:PATH = "$env:JAVA_HOME\bin;$env:PATH"
$gradle = Get-ChildItem 'D:\yh\gradle-home\wrapper\dists\gradle-8.3-all' -Recurse -Filter gradle.bat | Select-Object -First 1 -Expand FullName
$and = "$SRC\platform\android"
Push-Location $and
& $gradle --offline -q :app:mergeModernReleaseJniLibFolders 2>&1 | Select-Object -Last 8
Say "gradle exit=$LASTEXITCODE"
$so = Get-ChildItem "$and\app\build\intermediates\merged_jni_libs" -Recurse -Filter *.so -EA SilentlyContinue
Say ("so files merged: " + ($so | Measure-Object).Count + " | vi du: " + (($so | Select-Object -First 2 -Expand Name) -join ','))
Pop-Location
Say 'XONG'
