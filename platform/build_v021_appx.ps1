# Yomi-Office Open Source v0.2.1 - Standalone APPX x86/x64/ARM64 + signed APPXBUNDLE builder (Windows 10 1809+ / 11)
param(
  [switch]$RebuildWeb,
  [string]$BuildDir = ''
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$VER  = '0.2.1'
$VERQ = '0.2.1.0'
$APP_SLUG = 'Yomi-Office-Open-Source'
$APP_NAME = 'Yomi-Office Open Source'

$PLAT = $PSScriptRoot
$SRC  = Split-Path -Parent $PLAT
$VDIR = Split-Path -Parent $SRC
$PROJ = Split-Path -Parent $VDIR
$OUT_ROOT = Join-Path (Split-Path -Parent $PROJ) 'output'
$REL_WIN  = Join-Path $OUT_ROOT "v$VER\Windows"
$BLD      = Join-Path $VDIR 'build'
$KIT      = 'C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64'

function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m) }

$w10 = Join-Path $REL_WIN 'Windows 10-11'
New-Item -ItemType Directory -Force -Path $OUT_ROOT, $REL_WIN, $w10, $BLD | Out-Null

$bArgs = @('-AppxOnly')
if (-not $RebuildWeb) { $bArgs += '-SkipWeb' }
if ($BuildDir) { $bArgs += @('-BuildDir', $BuildDir) }
$mainBuild = Join-Path $PLAT 'build_v021_windows.ps1'
if (Test-Path $mainBuild) {
  Say "Delegating to $mainBuild $($bArgs -join ' ')"
  & $mainBuild @bArgs
  if ($LASTEXITCODE -ne 0) { throw "build_v021_windows.ps1 -AppxOnly failed ($LASTEXITCODE)" }
  exit 0
}
throw "Missing $mainBuild"
