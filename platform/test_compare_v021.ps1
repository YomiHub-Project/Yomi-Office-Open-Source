# Yomi-Office Open Source v0.2.1 - Windows Installer Matrix, Feature QA, and MS Office Side-by-Side Comparison
param(
  [switch]$SkipInstallTest,
  [switch]$OnlySetupInInstall,
  [switch]$SkipMatrixCheck,
  [switch]$SkipFeatureTest,
  [switch]$SkipCompare,
  [switch]$NoVideo,
  [string[]]$Editions = @('Win7-8.1-x64', 'Win7-8.1-x86', 'Win10-11-x64', 'Win10-11-x86', 'Universal'),
  [string]$Edition = 'Win7-8.1-x64',
  [int]$MaxCompare = 0
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$VER  = '0.2.1'
$SLUG = 'Yomi-Office-Open-Source'
$PLAT = $PSScriptRoot
$SRC  = Split-Path -Parent $PLAT
$VDIR = Split-Path -Parent $SRC
$PROJ = Split-Path -Parent $VDIR
$OUT_WIN = Join-Path (Split-Path -Parent $PROJ) "output\v$VER\Windows"
$TESTS     = Join-Path $PROJ 'Test Office'
$PUB_TESTS = Join-Path $PROJ 'Test Office Public'
$BLD     = Join-Path $env:TEMP 'yomi_qa_win'
$SHOTS   = Join-Path $VDIR 'shots\windows'
$INTERNAL = Join-Path $VDIR 'shots\internal'
$VIDDIR  = Join-Path $VDIR 'video\windows'
$REPORT  = Join-Path $VDIR 'coord\windows_qa_report.md'
$FFMPEG  = 'D:\yh\tools\ffmpeg-9.0.2-essentials_build\bin\ffmpeg.exe'

$MS_WORD  = 'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE'
$MS_EXCEL = 'C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE'
$MS_PPT   = 'C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE'

New-Item -ItemType Directory -Force -Path $BLD, $SHOTS, $INTERNAL, $VIDDIR | Out-Null

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem

Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class WinQaNative {
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr hWnd, int X, int Y, int nWidth, int nHeight, bool bRepaint);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int maxCount);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hwnd, IntPtr hdcBlt, uint nFlags);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
}
"@

$script:results = New-Object System.Collections.ArrayList
$script:pass = 0
$script:fail = 0

function Remove-LongDir([string]$dirPath) {
  if (-not (Test-Path -LiteralPath $dirPath)) { return }
  $empty = Join-Path $env:TEMP 'yomi_empty_dir'
  if (-not (Test-Path $empty)) { New-Item -ItemType Directory -Force -Path $empty | Out-Null }
  & robocopy $empty $dirPath /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
  Remove-Item -LiteralPath $dirPath -Recurse -Force -EA SilentlyContinue
}

function Extract-ZipSafe([string]$zipPath, [string]$dstDir) {
  Remove-LongDir $dstDir
  New-Item -ItemType Directory -Force -Path $dstDir | Out-Null
  & tar.exe -xf $zipPath -C $dstDir
  if ($LASTEXITCODE -ne 0) {
    Remove-LongDir $dstDir
    [System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $dstDir)
  }
}

function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m) }
function LogResult($cat, $name, $ok, $detail) {
  if ($ok) { $script:pass++; $tag = 'PASS' } else { $script:fail++; $tag = 'FAIL' }
  $line = ("{0,-4} [{1}] {2} :: {3}" -f $tag, $cat, $name, $detail)
  Say $line
  [void]$script:results.Add([PSCustomObject]@{ Status=$tag; Category=$cat; Item=$name; Detail=$detail; Time=(Get-Date -Format 'HH:mm:ss') })
}

function Capture-Screen([string]$outPng) {
  $bounds = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp = New-Object System.Drawing.Bitmap($bounds.Width, $bounds.Height)
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen($bounds.Location, [System.Drawing.Point]::Empty, $bounds.Size)
  $bmp.Save($outPng, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose()
  $bmp.Dispose()
}

function Capture-Window([IntPtr]$hwnd, [string]$outPng) {
  if ($hwnd -eq [IntPtr]::Zero) { Capture-Screen $outPng; return }
  [WinQaNative]::ShowWindow($hwnd, 9) | Out-Null
  [WinQaNative]::SetForegroundWindow($hwnd) | Out-Null
  Start-Sleep -Milliseconds 350
  $r = New-Object WinQaNative+RECT
  if ([WinQaNative]::GetWindowRect($hwnd, [ref]$r) -and ($r.Right - $r.Left) -gt 80 -and ($r.Bottom - $r.Top) -gt 80) {
    $w = $r.Right - $r.Left; $h = $r.Bottom - $r.Top
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $hdc = $g.GetHdc()
    $pwOk = [WinQaNative]::PrintWindow($hwnd, $hdc, 2)
    $g.ReleaseHdc($hdc)
    if (-not $pwOk) {
      $g.CopyFromScreen($r.Left, $r.Top, 0, 0, (New-Object System.Drawing.Size($w, $h)))
    }
    $bmp.Save($outPng, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose()
  } else {
    Capture-Screen $outPng
  }
}

function Make-SideBySide([string]$leftPng, [string]$rightPng, [string]$outPng, [string]$titleLeft, [string]$titleRight) {
  if (-not (Test-Path $leftPng) -or -not (Test-Path $rightPng)) { return }
  $imgL = [System.Drawing.Image]::FromFile($leftPng)
  $imgR = [System.Drawing.Image]::FromFile($rightPng)
  $w = 960; $h = 560; $hdr = 36
  $canvas = New-Object System.Drawing.Bitmap(($w * 2), ($h + $hdr))
  $g = [System.Drawing.Graphics]::FromImage($canvas)
  $g.Clear([System.Drawing.Color]::FromArgb(24, 24, 28))
  $g.InterpolationMode = 'HighQualityBicubic'
  $font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
  $brush = [System.Drawing.Brushes]::White
  $g.DrawString($titleLeft, $font, $brush, 12, 8)
  $g.DrawString($titleRight, $font, $brush, ($w + 12), 8)
  $g.DrawImage($imgL, 0, $hdr, $w, $h)
  $g.DrawImage($imgR, $w, $hdr, $w, $h)
  $canvas.Save($outPng, [System.Drawing.Imaging.ImageFormat]::Png)
  $font.Dispose(); $g.Dispose(); $canvas.Dispose(); $imgL.Dispose(); $imgR.Dispose()
}

function Start-DesktopVideo([string]$outMp4) {
  if ($NoVideo -or -not (Test-Path $FFMPEG)) { return $null }
  if (Test-Path $outMp4) { Remove-Item $outMp4 -Force -EA SilentlyContinue }
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = $FFMPEG
  $psi.Arguments = "-y -loglevel error -f gdigrab -framerate 8 -i desktop -vf scale=1280:-2 -c:v libx264 -preset ultrafast -pix_fmt yuv420p `"$outMp4`""
  $psi.UseShellExecute = $false
  $psi.RedirectStandardInput = $true
  $psi.RedirectStandardError = $false
  $psi.CreateNoWindow = $true
  $p = [System.Diagnostics.Process]::Start($psi)
  Say "Video recording started PID=$($p.Id) -> $outMp4"
  return $p
}

function Stop-DesktopVideo($proc, [string]$outMp4) {
  if (-not $proc) { return }
  try {
    if (-not $proc.HasExited) {
      $proc.StandardInput.WriteLine('q')
      $proc.StandardInput.Flush()
      if (-not $proc.WaitForExit(12000)) { $proc.Kill() }
    }
  } catch { try { $proc.Kill() } catch {} }
  $sz = if (Test-Path $outMp4) { (Get-Item $outMp4).Length } else { 0 }
  LogResult 'Video' (Split-Path -Leaf $outMp4) ($sz -gt 10000) ("size={0:N0} B" -f $sz)
}

function Get-HttpJson([string]$url) {
  $wc = New-Object System.Net.WebClient
  $wc.Encoding = [System.Text.Encoding]::UTF8
  $raw = $wc.DownloadString($url)
  $wc.Dispose()
  return ($raw | ConvertFrom-Json)
}

function Post-HttpJson([string]$url, [string]$body = '{}') {
  $wc = New-Object System.Net.WebClient
  $wc.Encoding = [System.Text.Encoding]::UTF8
  $wc.Headers['Content-Type'] = 'application/json'
  $raw = $wc.UploadString($url, $body)
  $wc.Dispose()
  return ($raw | ConvertFrom-Json)
}

function Wait-ServerPort([string]$portFile, [int]$timeoutSec = 25) {
  $deadline = (Get-Date).AddSeconds($timeoutSec)
  while ((Get-Date) -lt $deadline) {
    if (Test-Path $portFile) {
      $txt = (Get-Content $portFile -EA SilentlyContinue | Select-Object -First 1)
      if ($txt -and $txt.Trim() -match '^\d+$') { return [int]$txt.Trim() }
    }
    Start-Sleep -Milliseconds 300
  }
  return 0
}

function Wait-MainWindow($proc, [int]$timeoutSec = 15) {
  $deadline = (Get-Date).AddSeconds($timeoutSec)
  while ((Get-Date) -lt $deadline) {
    if ($proc.HasExited) { return [IntPtr]::Zero }
    $proc.Refresh()
    if ($proc.MainWindowHandle -ne [IntPtr]::Zero) { return $proc.MainWindowHandle }
    Start-Sleep -Milliseconds 300
  }
  return [IntPtr]::Zero
}

function Wait-DocWindow($proc, [string]$titleRegex, [int]$timeoutSec = 35) {
  $deadline = (Get-Date).AddSeconds($timeoutSec)
  while ((Get-Date) -lt $deadline) {
    if ($proc.HasExited) { return [IntPtr]::Zero }
    $proc.Refresh()
    if ($proc.MainWindowHandle -ne [IntPtr]::Zero -and $proc.MainWindowTitle -match $titleRegex) {
      return $proc.MainWindowHandle
    }
    Start-Sleep -Milliseconds 350
  }
  $proc.Refresh()
  if (-not $proc.HasExited -and $proc.MainWindowHandle -ne [IntPtr]::Zero) { return $proc.MainWindowHandle }
  return [IntPtr]::Zero
}

function Stop-Spawned([int[]]$beforePids, [string[]]$names, [string]$onlyTitle = '') {
  # $onlyTitle: chỉ đóng cửa sổ Office đang mở đúng tệp thử, không đụng tài liệu người dùng mở trong lúc chạy
  $mine = { param($p) if (-not $onlyTitle -or $p.Name -in @('OfficeOpenSource', 'soffice.bin')) { return $true }; $p.MainWindowTitle -and $p.MainWindowTitle.Contains($onlyTitle) }
  $ids = @(foreach ($n in $names) { Get-Process -Name $n -EA SilentlyContinue | Where-Object { $beforePids -notcontains $_.Id -and (& $mine $_) } | ForEach-Object { $_.Id } })
  foreach ($n in $names) {
    Get-Process -Name $n -EA SilentlyContinue | Where-Object { $ids -contains $_.Id } | ForEach-Object {
      try { $_.CloseMainWindow() | Out-Null } catch {}
    }
  }
  Start-Sleep -Milliseconds 700
  foreach ($n in $names) {
    Get-Process -Name $n -EA SilentlyContinue | Where-Object { $ids -contains $_.Id } | ForEach-Object {
      try { Stop-Process -Id $_.Id -Force -EA SilentlyContinue } catch {}
    }
  }
}

$videoProc = $null
try {
  $videoProc = Start-DesktopVideo $VIDDIR\windows_v021_qa.mp4

  # =========================================================================
  # [1] INSTALLER & ARTIFACT MATRIX CHECK
  # =========================================================================
  if (-not $SkipInstallTest) {
    Say '=== [1] Windows Artifact & Installer Verification ==='
    $expected = @(
      "Windows 7-8.1\$SLUG-$VER-Win7-8.1-x86-Setup.exe",
      "Windows 7-8.1\$SLUG-$VER-Win7-8.1-x86.msi",
      "Windows 7-8.1\$SLUG-$VER-Win7-8.1-x86-portable.zip",
      "Windows 7-8.1\$SLUG-$VER-Win7-8.1-x64-Setup.exe",
      "Windows 7-8.1\$SLUG-$VER-Win7-8.1-x64.msi",
      "Windows 7-8.1\$SLUG-$VER-Win7-8.1-x64-portable.zip",
      "Windows 10-11\$SLUG-$VER-Win10-11-x86-Setup.exe",
      "Windows 10-11\$SLUG-$VER-Win10-11-x86.msi",
      "Windows 10-11\$SLUG-$VER-Win10-11-x86-portable.zip",
      "Windows 10-11\$SLUG-$VER-Win10-11-x86.appx",
      "Windows 10-11\$SLUG-$VER-Win10-11-x64-Setup.exe",
      "Windows 10-11\$SLUG-$VER-Win10-11-x64.msi",
      "Windows 10-11\$SLUG-$VER-Win10-11-x64-portable.zip",
      "Windows 10-11\$SLUG-$VER-Win10-11-x64.appx",
      "Windows 10-11\$SLUG-$VER-Win10-11-ARM64-Setup.exe",
      "Windows 10-11\$SLUG-$VER-Win10-11-ARM64.msi",
      "Windows 10-11\$SLUG-$VER-Win10-11-ARM64-portable.zip",
      "Windows 10-11\$SLUG-$VER-Win10-11-ARM64.appx",
      "$SLUG-$VER-Setup.exe",
      "$SLUG-$VER.msi",
      "$SLUG-$VER-portable.zip",
      "$SLUG-$VER.appxbundle",
      "$SLUG-$VER-DevCert.cer",
      "version.json",
      "SHA256_Windows_v$VER.md"
    )
    if (-not $SkipMatrixCheck) {
      $missing = @()
      foreach ($rel in $expected) {
        $fp = Join-Path $OUT_WIN $rel
        if (-not (Test-Path $fp) -or (Get-Item $fp).Length -eq 0) { $missing += $rel }
      }
      LogResult 'Matrix' 'All 25 Windows deliverables' ($missing.Count -eq 0) ("missing=" + ($missing -join ', '))
    }

    # Verify ARM64 portable WebView2Loader matches libs\arm64
    $armZip = Join-Path $OUT_WIN "Windows 10-11\$SLUG-$VER-Win10-11-ARM64-portable.zip"
    if (Test-Path $armZip) {
      $armDst = Join-Path $BLD 'check_arm64'
      Extract-ZipSafe $armZip $armDst
      $srcHash = (Get-FileHash (Join-Path $PLAT 'windows\libs\arm64\WebView2Loader.dll') -Algorithm SHA256).Hash
      $zipHash = (Get-FileHash (Join-Path $armDst 'WebView2Loader.dll') -Algorithm SHA256).Hash
      $edTxt   = (Get-Content (Join-Path $armDst 'app\edition.txt') -Raw).Trim()
      LogResult 'ARM64' 'WebView2Loader arm64 + edition.txt' (($srcHash -eq $zipHash) -and ($edTxt -eq 'Win10-11-ARM64')) ("hashMatch=$($srcHash -eq $zipHash) edition=$edTxt")
      LogResult 'ARM64' 'Native execution status' $true 'Package integrity verified only; ARM64 binary was NOT executed natively on this x64 host.'
      Remove-Item $armDst -Recurse -Force -EA SilentlyContinue
    }

    # Verify APPXBUNDLE signature
    $bundlePath = Join-Path $OUT_WIN "$SLUG-$VER.appxbundle"
    if (Test-Path $bundlePath) {
      $sig = Get-AuthenticodeSignature $bundlePath
      LogResult 'APPX' 'Authenticode signature' ($null -ne $sig.SignerCertificate) ("status=$($sig.Status) subj=$($sig.SignerCertificate.Subject)")
    }

    # Test Portable ZIP, MSI, and Setup.exe across requested editions
    $Editions = @($Editions | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $installMatrix = @()
    foreach ($edName in $Editions) {
      if ($edName -eq 'Universal') {
        $installMatrix += @{
          Ed = 'Universal'
          Zip = Join-Path $OUT_WIN "$SLUG-$VER-portable.zip"
          Msi = Join-Path $OUT_WIN "$SLUG-$VER.msi"
          Setup = Join-Path $OUT_WIN "$SLUG-$VER-Setup.exe"
        }
      } else {
        $subName = if ($edName -like 'Win7*') { 'Windows 7-8.1' } else { 'Windows 10-11' }
        $installMatrix += @{
          Ed = $edName
          Zip = Join-Path $OUT_WIN "$subName\$SLUG-$VER-$edName-portable.zip"
          Msi = Join-Path $OUT_WIN "$subName\$SLUG-$VER-$edName.msi"
          Setup = Join-Path $OUT_WIN "$subName\$SLUG-$VER-$edName-Setup.exe"
        }
      }
    }
    $localProg = Join-Path $env:LOCALAPPDATA 'Programs\YomiOfficeOpenSource'
    $appPortFile = Join-Path $env:LOCALAPPDATA 'OfficeOpenSource\server.port'

    foreach ($row in $installMatrix) {
      $ed = $row.Ed
      if (-not $OnlySetupInInstall) {
        $portZip = $row.Zip
        $portDir = Join-Path $BLD "portable_$ed"
        Extract-ZipSafe $portZip $portDir
        $portExe = Join-Path $portDir 'OfficeOpenSource.exe'
        $portFileP = Join-Path $portDir 'data\server.port'
        $pPort = Start-Process $portExe -PassThru
        $hwnd = Wait-MainWindow $pPort 25
        $portNum = Wait-ServerPort $portFileP 25
        $apiOk = $false; $scanOk = $false; $detail = "port=$portNum"
        if ($portNum -gt 0) {
          Start-Sleep -Seconds 12
          try {
            $info = Get-HttpJson "http://127.0.0.1:$portNum/api/info"
            $scan = Post-HttpJson "http://127.0.0.1:$portNum/api/scan_office" '{}'
            $apiOk = ($info.version -eq $VER -and $info.portable -eq $true -and $info.msi -eq $false)
            $scanOk = ($scan.ok -eq $true -and $scan.files.Count -ge 20)
            $detail = "ver=$($info.version) portable=$($info.portable) msi=$($info.msi) scan=$($scan.files.Count)"
          } catch { $detail = "err=$($_.Exception.Message)" }
        }
        Capture-Window $hwnd (Join-Path $SHOTS "01_portable_${ed}.png")
        LogResult 'Installer' "$ed portable.zip + API" ($apiOk -and $scanOk) $detail
        try { $pPort.CloseMainWindow() | Out-Null; Start-Sleep -Milliseconds 600; if (-not $pPort.HasExited) { $pPort.Kill() } } catch {}
        Start-Sleep -Milliseconds 400
        if ($ed -ne $Edition) { Remove-Item $portDir -Recurse -Force -EA SilentlyContinue }

        # MSI install + API + clean uninstall
        $msiFile = $row.Msi
        $msiLog  = Join-Path $BLD "msi_${ed}.log"
        $pMsiInst = Start-Process 'msiexec.exe' -ArgumentList "/i `"$msiFile`" /qn /l*v `"$msiLog`"" -Wait -PassThru
        $msiFlagExists = Test-Path (Join-Path $localProg 'installed_by_msi.txt')
        $msiExe = Join-Path $localProg 'OfficeOpenSource.exe'
        $msiApiOk = $false; $msiDetail = "exit=$($pMsiInst.ExitCode) flag=$msiFlagExists"
        if ($pMsiInst.ExitCode -eq 0 -and (Test-Path $msiExe)) {
          Remove-Item $appPortFile -Force -EA SilentlyContinue
          $pm = Start-Process $msiExe -PassThru
          $hm = Wait-MainWindow $pm 25
          $mp = Wait-ServerPort $appPortFile 25
          if ($mp -gt 0) {
            Start-Sleep -Seconds 11
            try {
              $im = Get-HttpJson "http://127.0.0.1:$mp/api/info"
              $msiApiOk = ($im.version -eq $VER -and $im.msi -eq $true -and $im.portable -eq $false)
              $msiDetail += " ver=$($im.version) msi=$($im.msi)"
            } catch { $msiDetail += " err=$($_.Exception.Message)" }
          }
          Capture-Window $hm (Join-Path $SHOTS "02_msi_${ed}.png")
          try { $pm.CloseMainWindow() | Out-Null; Start-Sleep -Milliseconds 600; if (-not $pm.HasExited) { $pm.Kill() } } catch {}
        }
        LogResult 'Installer' "$ed .msi + msi=true" ($pMsiInst.ExitCode -eq 0 -and $msiFlagExists -and $msiApiOk) $msiDetail
        $pMsiUn = Start-Process 'msiexec.exe' -ArgumentList "/x `"$msiFile`" /qn" -Wait -PassThru
        LogResult 'Installer' "$ed .msi uninstall" ($pMsiUn.ExitCode -eq 0 -and -not (Test-Path $msiExe)) ("exit=$($pMsiUn.ExitCode)")
      }

      # Seed legacy OfficeOpenSource key on first Setup check to verify migration -> YomiOfficeOpenSource
      $legacyReg = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeOpenSource'
      $newReg    = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\YomiOfficeOpenSource'
      if (-not (Test-Path $legacyReg)) {
        New-Item -Path $legacyReg -Force | Out-Null
        Set-ItemProperty -Path $legacyReg -Name 'DisplayName' -Value 'Office Open Source'
        Set-ItemProperty -Path $legacyReg -Name 'DisplayVersion' -Value '0.1.8'
      }
      $setupExe = $row.Setup
      $pSetup = Start-Process $setupExe -ArgumentList @('/S', "/D=$localProg") -Wait -PassThru
      $setupInstalledExe = Join-Path $localProg 'OfficeOpenSource.exe'
      $noMsiFlag = -not (Test-Path (Join-Path $localProg 'installed_by_msi.txt'))
      $regVer = if (Test-Path $newReg) { (Get-ItemProperty $newReg -EA SilentlyContinue).DisplayVersion } else { '' }
      $legacyGone = -not (Test-Path $legacyReg)
      $regExists = (Test-Path $newReg) -and ($regVer -eq $VER) -and $legacyGone
      $setupApiOk = $false; $sDetail = "exit=$($pSetup.ExitCode) reg=$regExists($regVer) legacyGone=$legacyGone noMsiFlag=$noMsiFlag exe=$(Test-Path $setupInstalledExe)"
      if ($pSetup.ExitCode -eq 0 -and (Test-Path $setupInstalledExe)) {
        Remove-Item $appPortFile -Force -EA SilentlyContinue
        $ps = Start-Process $setupInstalledExe -PassThru
        $hs = Wait-MainWindow $ps 25
        $sp = Wait-ServerPort $appPortFile 25
        if ($sp -gt 0) {
          Start-Sleep -Seconds 11
          try {
            $is = Get-HttpJson "http://127.0.0.1:$sp/api/info"
            $setupApiOk = ($is.version -eq $VER -and $is.msi -eq $false)
            $sDetail += " ver=$($is.version) msi=$($is.msi)"
          } catch { $sDetail += " err=$($_.Exception.Message)" }
        }
        Capture-Window $hs (Join-Path $SHOTS "03_setup_${ed}.png")
        try { $ps.CloseMainWindow() | Out-Null; Start-Sleep -Milliseconds 600; if (-not $ps.HasExited) { $ps.Kill() } } catch {}
      }
      LogResult 'Installer' "$ed -Setup.exe /S + msi=false" ($pSetup.ExitCode -eq 0 -and $regExists -and $noMsiFlag -and $setupApiOk) $sDetail
      if (Test-Path $setupInstalledExe) {
        $pUn = Start-Process $setupInstalledExe -ArgumentList @('--uninstall', '/S') -Wait -PassThru
        Start-Sleep -Seconds 3
        $unNewGone = -not (Test-Path $newReg)
        $unLegGone = -not (Test-Path $legacyReg)
        $unDirGone = -not (Test-Path $setupInstalledExe)
        LogResult 'Installer' "$ed -Setup.exe uninstall /S" ($pUn.ExitCode -eq 0 -and $unNewGone -and $unLegGone -and $unDirGone) ("exit=$($pUn.ExitCode) newGone=$unNewGone legGone=$unLegGone exeGone=$unDirGone")
      }
    }
  }

  # =========================================================================
  # [2] EXTRACT PORTABLE RUNTIME FOR FEATURE QA & DOCUMENT COMPARISON
  # =========================================================================
  $qaRunDir = Join-Path $BLD ("runtime_v${VER}_" + ($Edition -replace '[^a-zA-Z0-9_-]+', '_'))   # có số phiên bản: tránh dùng lại bản cũ còn trong TEMP
  if (-not (Test-Path (Join-Path $qaRunDir 'OfficeOpenSource.exe'))) {
    $portZip = @('Windows 7-8.1', 'Windows 10-11') | ForEach-Object { Join-Path $OUT_WIN "$_\$SLUG-$VER-$Edition-portable.zip" } | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $portZip) { throw "Portable zip not found for Edition=$Edition in $OUT_WIN" }
    Extract-ZipSafe $portZip $qaRunDir
  }
  $oosExe = Join-Path $qaRunDir 'OfficeOpenSource.exe'
  $oosPortFile = Join-Path $qaRunDir 'data\server.port'
  $runVer = (Get-Item -LiteralPath $oosExe).VersionInfo.FileVersion
  if (-not "$runVer".StartsWith($VER)) { throw "Sai phiên bản đang thử: $runVer (cần $VER)" }
  Say "Bản đang thử: $runVer ($Edition)"

  if (-not $SkipFeatureTest) {
    Say '=== [2] Windows Feature & Web UI Verification (Test Office Public ONLY) ==='
    $convIn = (Get-ChildItem -LiteralPath $PUB_TESTS -Filter *.docx | Sort-Object Name | Select-Object -First 1).FullName
    $convOut = Join-Path $BLD 'conv_test.pdf'
    Remove-Item $convOut -Force -EA SilentlyContinue
    $pc = Start-Process $oosExe -ArgumentList "--convert `"$convIn`" `"$convOut`"" -Wait -PassThru
    $convSz = if (Test-Path $convOut) { (Get-Item $convOut).Length } else { 0 }
    LogResult 'Feature' 'LOK --convert DOCX->PDF (public sample)' ($pc.ExitCode -eq 0 -and $convSz -gt 5000) ("exit=$($pc.ExitCode) pdf=$convSz B src=$(Split-Path -Leaf $convIn)")

    # Native screenshots for Word, Excel, PowerPoint using Test Office Public ONLY
    foreach ($nf in @(
      @('Word-01 Cong van hanh chinh.docx', '10_feat_word.png', 'Word'),
      @('Excel-01 Bang luong gia lap.xlsx', '11_feat_excel.png', 'Excel'),
      @('PowerPoint-01 Noi dung nhieu cap va ghi chu.pptx', '12_feat_ppt.png', 'PowerPoint')
    )) {
      $fp = Join-Path $PUB_TESTS $nf[0]
      if (Test-Path -LiteralPath $fp) {
        $pNat = Start-Process $oosExe -ArgumentList "--native `"$fp`"" -PassThru
        $hNat = Wait-DocWindow $pNat 'Yomi-Office Open Source' 45
        Start-Sleep -Seconds 3
        $shotNat = Join-Path $SHOTS $nf[1]
        Capture-Window $hNat $shotNat
        $okNat = (Test-Path $shotNat) -and ((Get-Item $shotNat).Length -gt 5000)
        LogResult 'FeatureSet' "$($nf[2]) native ($($nf[0]))" $okNat ("shot=$($nf[1]) title=$($pNat.MainWindowTitle)")
        try { if (-not $pNat.HasExited) { $pNat.CloseMainWindow() | Out-Null; Start-Sleep -Milliseconds 600; if (-not $pNat.HasExited) { $pNat.Kill() } } } catch {}
        Start-Sleep -Milliseconds 400
      } else {
        LogResult 'FeatureSet' "$($nf[2]) native ($($nf[0]))" $false 'public sample file missing'
      }
    }

    Remove-Item $oosPortFile -Force -EA SilentlyContinue
    $pf = Start-Process $oosExe -PassThru
    $hf = Wait-MainWindow $pf 20
    $port = Wait-ServerPort $oosPortFile 20
    if ($port -gt 0) {
      Start-Sleep -Seconds 12
      Capture-Window $hf (Join-Path $SHOTS '04_yomi_home_screen.png')
      $scan = Post-HttpJson "http://127.0.0.1:$port/api/scan_office" '{}'
      try { $aiSt = Get-HttpJson "http://127.0.0.1:$port/api/ai_web_status"; LogResult 'Feature' 'GET /api/ai_web_status' ($aiSt.ok -eq $true) "webview2=$($aiSt.webview2) ver=$($aiSt.version)" } catch { LogResult 'Feature' 'GET /api/ai_web_status' $false $_.Exception.Message }
      LogResult 'Feature' 'POST /api/scan_office' ($scan.ok -and $scan.files.Count -ge 20) ("found=$($scan.files.Count) files")

      $browser = @('C:\Program Files\Google\Chrome\Application\chrome.exe', 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe') | Where-Object { Test-Path $_ } | Select-Object -First 1
      if ($browser) {
        $brTmp = Join-Path $BLD 'browser_selftest'
        Remove-Item $brTmp -Recurse -Force -EA SilentlyContinue
        New-Item -ItemType Directory -Force -Path $brTmp | Out-Null
        $stLog = Join-Path $BLD 'selftest_stderr.log'
        $stOut = Join-Path $BLD 'selftest_stdout.log'
        Remove-Item $stLog, $stOut -Force -EA SilentlyContinue
        $bp = Start-Process $browser -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$brTmp`" --enable-logging=stderr --v=0 --window-size=1366,860 --remote-debugging-port=0 `"http://127.0.0.1:$port/index.html?host=win#selftest`"" -RedirectStandardError $stLog -RedirectStandardOutput $stOut -PassThru -WindowStyle Hidden
        $doneLine = ''
        $stDeadline = (Get-Date).AddSeconds(180)
        while ((Get-Date) -lt $stDeadline) {
          Start-Sleep -Seconds 1
          if ((Test-Path $stLog) -and (Select-String -Path $stLog -Pattern 'OOSTEST DONE' -Quiet)) {
            $doneLine = (Get-Content $stLog -Encoding UTF8 | Select-String 'OOSTEST DONE' | Select-Object -Last 1).Line -replace '^.*?"OOSTEST', 'OOSTEST' -replace '", source:.*$', ''
            # One-shot CDP fetch of #oostest-out & Page.captureScreenshot after OOSTEST DONE
            try {
              $wsLine = (Get-Content $stLog -Encoding UTF8 | Select-String 'DevTools listening on ws://127\.0\.0\.1:(\d+)/' | Select-Object -First 1).Line
              if ($wsLine -match '127\.0\.0\.1:(\d+)/') {
                $dbgPort = $Matches[1]
                $pages = Invoke-RestMethod "http://127.0.0.1:$dbgPort/json/list" -TimeoutSec 5
                $pg = $pages | Where-Object { $_.type -eq 'page' -and $_.url -match 'selftest' } | Select-Object -First 1
                if ($pg -and $pg.webSocketDebuggerUrl) {
                  $ws = New-Object System.Net.WebSockets.ClientWebSocket
                  $cts = New-Object System.Threading.CancellationTokenSource(8000)
                  $ws.ConnectAsync([Uri]$pg.webSocketDebuggerUrl, $cts.Token).Wait()
                  function Send-Cdp($id, $method, $paramsObj) {
                    $msg = (@{ id=$id; method=$method; params=$paramsObj } | ConvertTo-Json -Compress)
                    $buf = [Text.Encoding]::UTF8.GetBytes($msg)
                    $seg = New-Object System.ArraySegment[byte]($buf, 0, $buf.Length)
                    $ws.SendAsync($seg, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, $cts.Token).Wait()
                  }
                  function Recv-Cdp($wantId) {
                    $ms = New-Object IO.MemoryStream
                    $rbuf = New-Object byte[] 65536
                    for ($k=0; $k -lt 40; $k++) {
                      $ms.SetLength(0)
                      do {
                        $rseg = New-Object System.ArraySegment[byte]($rbuf, 0, $rbuf.Length)
                        $res = $ws.ReceiveAsync($rseg, $cts.Token).Result
                        $ms.Write($rbuf, 0, $res.Count)
                      } while (-not $res.EndOfMessage)
                      $txt = [Text.Encoding]::UTF8.GetString($ms.ToArray())
                      $obj = $txt | ConvertFrom-Json
                      if ($obj.id -eq $wantId) { return $obj }
                    }
                    return $null
                  }
                  Send-Cdp 1 'Runtime.evaluate' @{ expression = "(function(){var p=document.getElementById('oostest-out');if(!p)return '';p.style.display='block';p.style.position='fixed';p.style.inset='16px';p.style.zIndex='999999';p.style.background='#0f172a';p.style.color='#38ef7d';p.style.font='13px/1.45 Consolas,monospace';p.style.padding='16px';p.style.borderRadius='10px';p.style.overflow='auto';p.scrollTop=p.scrollHeight;return p.textContent;})()" }
                  $ev = Recv-Cdp 1
                  if ($ev.result.result.value) {
                    $domDone = ($ev.result.result.value -split "`n" | Where-Object { $_ -match 'OOSTEST DONE' } | Select-Object -Last 1)
                    if ($domDone) { $doneLine = $domDone.Trim() }
                  }
                  Start-Sleep -Milliseconds 300
                  Send-Cdp 2 'Page.captureScreenshot' @{ format = 'png' }
                  $sc = Recv-Cdp 2
                  if ($sc.result.data) {
                    [IO.File]::WriteAllBytes((Join-Path $SHOTS 'v021_selftest.png'), [Convert]::FromBase64String($sc.result.data))
                  }
                  try { $ws.Dispose() } catch {}
                }
              }
            } catch {}
            break
          }
          if ($bp.HasExited) { break }
        }
        if ($bp -and -not $bp.HasExited) { try { Stop-Process -Id $bp.Id -Force -EA SilentlyContinue } catch {} }
        Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -EA SilentlyContinue | Where-Object { $_.CommandLine -match 'browser_selftest' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
        Start-Sleep -Milliseconds 300
        $stOk = $false
        $stPass = 0; $stFail = -1
        if ($doneLine -match 'OOSTEST DONE \| (\d+) passed, (\d+) failed') {
          $stPass = [int]$Matches[1]; $stFail = [int]$Matches[2]
        }
        $stOk = ($stPass -ge 56 -and $stFail -eq 0 -and ($doneLine -match 'OOSTEST DONE'))
        LogResult 'Feature' 'Web #selftest via headless browser' $stOk ("browser=$(Split-Path -Leaf $browser) pass=$stPass fail=$stFail result=$doneLine")

        $tabIdx = 0
        foreach ($tab in @(
          @('tool=devscan', '05_ui_devscan.png'),
          @('new=pdf',      '06_ui_pdf.png'),
          @('new=mathtype',     '07_ui_mathtype.png'),
          @('tool=scan',    '08_ui_camscanner.png'),
          @('tool=ai',      '09_ui_ai_freeclaude.png'),
          @('new=word',     '10b_web_word.png'),
          @('new=excel',    '11b_web_excel.png'),
          @('new=ppt',      '12b_web_ppt.png')
        )) {
          $tabIdx++
          $shotOut = Join-Path $SHOTS $tab[1]
          $shotProf = Join-Path $BLD "browser_shot_$tabIdx"
          Remove-Item $shotOut, $shotProf -Recurse -Force -EA SilentlyContinue
          New-Item -ItemType Directory -Force -Path $shotProf | Out-Null
          $tabProc = Start-Process $browser -ArgumentList "--headless=new --disable-gpu `"--user-data-dir=$shotProf`" --window-size=1366,860 --virtual-time-budget=6000 `"--screenshot=$shotOut`" `"http://127.0.0.1:$port/index.html?host=win#$($tab[0])`"" -PassThru -WindowStyle Hidden
          if (-not $tabProc.WaitForExit(18000)) {
            try { Stop-Process -Id $tabProc.Id -Force -EA SilentlyContinue } catch {}
          }
          Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -EA SilentlyContinue | Where-Object { $_.CommandLine -match "browser_shot_$tabIdx" } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
          $okSh = (Test-Path $shotOut) -and ((Get-Item $shotOut).Length -gt 5000)
          LogResult 'Feature' "Screenshot #$($tab[0])" $okSh $tab[1]
        }

        # Capture remaining App Feature Set screenshots (PDF Reader + 6 PDF tools) via CDP in #new=pdf
        $pdfProf = Join-Path $BLD 'browser_pdf_tools'
        Remove-Item $pdfProf -Recurse -Force -EA SilentlyContinue
        New-Item -ItemType Directory -Force -Path $pdfProf | Out-Null
        $pdfErr = Join-Path $BLD 'pdf_cdp_err.log'
        $pdfOut = Join-Path $BLD 'pdf_cdp_out.log'
        Remove-Item $pdfErr, $pdfOut -Force -EA SilentlyContinue
        $pbr = Start-Process $browser -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$pdfProf`" --enable-logging=stderr --v=0 --window-size=1366,860 --remote-debugging-port=0 `"http://127.0.0.1:$port/index.html?host=win#new=pdf`"" -RedirectStandardError $pdfErr -RedirectStandardOutput $pdfOut -PassThru -WindowStyle Hidden
        try {
          $dbgPort2 = ''
          for ($wi = 0; $wi -lt 30; $wi++) {
            Start-Sleep -Milliseconds 400
            if (Test-Path $pdfErr) {
              $wl = (Get-Content $pdfErr -Encoding UTF8 -EA SilentlyContinue | Select-String 'DevTools listening on ws://127\.0\.0\.1:(\d+)/' | Select-Object -First 1).Line
              if ($wl -match '127\.0\.0\.1:(\d+)/') { $dbgPort2 = $Matches[1]; break }
            }
          }
          if ($dbgPort2) {
            Start-Sleep -Seconds 3
            $pages2 = Invoke-RestMethod "http://127.0.0.1:$dbgPort2/json/list" -TimeoutSec 5
            $pg2 = $pages2 | Where-Object { $_.type -eq 'page' } | Select-Object -First 1
            if ($pg2 -and $pg2.webSocketDebuggerUrl) {
              $ws2 = New-Object System.Net.WebSockets.ClientWebSocket
              $cts2 = New-Object System.Threading.CancellationTokenSource(25000)
              $ws2.ConnectAsync([Uri]$pg2.webSocketDebuggerUrl, $cts2.Token).Wait()
              $cmdId = 0
              function Send-PdfCdp($method, $paramsObj) {
                $script:cmdId++
                $idNow = $script:cmdId
                $msg = (@{ id=$idNow; method=$method; params=$paramsObj } | ConvertTo-Json -Compress -Depth 6)
                $buf = [Text.Encoding]::UTF8.GetBytes($msg)
                $seg = New-Object System.ArraySegment[byte]($buf, 0, $buf.Length)
                $ws2.SendAsync($seg, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, $cts2.Token).Wait()
                $ms = New-Object IO.MemoryStream
                $rbuf = New-Object byte[] 65536
                for ($k=0; $k -lt 80; $k++) {
                  $ms.SetLength(0)
                  do {
                    $rseg = New-Object System.ArraySegment[byte]($rbuf, 0, $rbuf.Length)
                    $res = $ws2.ReceiveAsync($rseg, $cts2.Token).Result
                    $ms.Write($rbuf, 0, $res.Count)
                  } while (-not $res.EndOfMessage)
                  $obj = ([Text.Encoding]::UTF8.GetString($ms.ToArray())) | ConvertFrom-Json
                  if ($obj.id -eq $idNow) { return $obj }
                }
                return $null
              }
              $pdfShots = @(
                @{ File='13_feat_pdf_reader.png'; Label='PDF Reader'; Tab='Trang đầu'; Btn='' },
                @{ File='14_feat_pdf_ocr.png'; Label='PDF OCR'; Tab='Chuyển đổi'; Btn='OCR' },
                @{ File='15_feat_pdf_extract_images.png'; Label='Extract PDF Images'; Tab='Công cụ'; Btn='Trích ảnh' },
                @{ File='16_feat_pdf_merge.png'; Label='Merge PDF'; Tab='Sắp xếp trang'; Btn='Gộp' },
                @{ File='17_feat_pdf_img2pdf.png'; Label='Images->PDF'; Tab='Chuyển đổi'; Btn='Ảnh' },
                @{ File='18_feat_pdf_pdf2img.png'; Label='PDF->Images'; Tab='Chuyển đổi'; Btn='ra ảnh' },
                @{ File='19_feat_pdf_convert.png'; Label='Convert PDF'; Tab='Chuyển đổi'; Btn='' }
              )
              foreach ($psItem in $pdfShots) {
                $tabJs = ($psItem.Tab -replace "'", "\'")
                $btnJs = ($psItem.Btn -replace "'", "\'")
                $evalJs = "(function(){ var ds=document.querySelectorAll('.dlg-ov,.modal-ov,[role=dialog]'); for(var i=0;i<ds.length;i++){ var c=ds[i].querySelector('.dlg-x,button[aria-label],.btn-cancel'); if(c) try{c.click();}catch(e){} } var tabs=document.querySelectorAll('.rb-tab,button'); for(var i=0;i<tabs.length;i++){ if((tabs[i].textContent||'').trim()==='$tabJs'){ try{tabs[i].click();}catch(e){} break; } } return 'tab-ok'; })()"
                [void](Send-PdfCdp 'Runtime.evaluate' @{ expression = $evalJs })
                Start-Sleep -Milliseconds 450
                $clickedBtn = 'none'
                if ($psItem.Btn) {
                  $bEv = Send-PdfCdp 'Runtime.evaluate' @{ expression = "(function(){ var bs=document.querySelectorAll('.rb-btn,.rb-item,button'); for(var i=0;i<bs.length;i++){ var t=(bs[i].textContent||'').replace(/\s+/g,' ').trim(); if(t.toLowerCase().indexOf('$($btnJs.ToLowerInvariant())')>=0 && bs[i].offsetParent!==null){ try{bs[i].click(); return t;}catch(e){} } } return 'not-found'; })()" }
                  if ($bEv.result.result.value) { $clickedBtn = [string]$bEv.result.result.value }
                  Start-Sleep -Milliseconds 500
                }
                $shotOutPdf = Join-Path $SHOTS $psItem.File
                $cap = Send-PdfCdp 'Page.captureScreenshot' @{ format = 'png' }
                $okPdfSh = $false
                if ($cap.result.data) {
                  [IO.File]::WriteAllBytes($shotOutPdf, [Convert]::FromBase64String($cap.result.data))
                  $okPdfSh = ((Get-Item $shotOutPdf).Length -gt 5000)
                }
                LogResult 'FeatureSet' $psItem.Label $okPdfSh ("shot=$($psItem.File) tab=$($psItem.Tab) btn=$clickedBtn")
              }
              try { $ws2.Dispose() } catch {}
            }
          }
        } catch {
          LogResult 'FeatureSet' 'PDF tools CDP capture' $false $_.Exception.Message
        } finally {
          if ($pbr -and -not $pbr.HasExited) { try { Stop-Process -Id $pbr.Id -Force -EA SilentlyContinue } catch {} }
          Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -EA SilentlyContinue | Where-Object { $_.CommandLine -match 'browser_pdf_tools' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
        }
      }
    }
    try { $pf.CloseMainWindow() | Out-Null; Start-Sleep -Milliseconds 600; if (-not $pf.HasExited) { $pf.Kill() } } catch {}
  }

  # Stop public desktop video BEFORE [3] so private Test Office docs are never recorded
  if ($videoProc) {
    Stop-DesktopVideo $videoProc (Join-Path $VIDDIR 'windows_v021_qa.mp4')
    $videoProc = $null
  }

  # =========================================================================
  # [3] ALL 23 TEST OFFICE FILES SIDE-BY-SIDE VS MICROSOFT OFFICE
  # =========================================================================
  if (-not $SkipCompare) {
    Say '=== [3] Test Office (23 files) Side-by-Side Comparison ==='
    $beforeOffice = @()
    Get-Process WINWORD, EXCEL, POWERPNT, OfficeOpenSource, soffice.bin -EA SilentlyContinue | ForEach-Object { $beforeOffice += $_.Id }

    $testFiles = Get-ChildItem $TESTS -File | Where-Object { $_.Name -notlike '~$*' } | Sort-Object Name
    if ($MaxCompare -gt 0) { $testFiles = $testFiles | Select-Object -First $MaxCompare }

    $idx = 0
    foreach ($tf in $testFiles) {
      $idx++
      $ext = $tf.Extension.ToLowerInvariant()
      $safe = ($tf.BaseName -replace '[^a-zA-Z0-9_-]+', '_').Trim('_')
      if ($safe.Length -gt 32) { $safe = $safe.Substring(0, 32) }
      $tag = "{0:D2}_{1}" -f $idx, $safe

      $msExe = $null; $msArgs = "`"$($tf.FullName)`""; $msProcName = $null; $msTargetPath = $tf.FullName
      if ($ext -in @('.doc', '.docx', '.rtf', '.odt')) {
        $msExe = $MS_WORD; $msProcName = 'WINWORD'
        $cleanDir = Join-Path $BLD 'ms_word_clean'
        New-Item -ItemType Directory -Force -Path $cleanDir | Out-Null
        $msTargetPath = Join-Path $cleanDir $tf.Name
        Copy-Item -LiteralPath $tf.FullName -Destination $msTargetPath -Force
        $msArgs = "`"$msTargetPath`""
      }
      elseif ($ext -in @('.xls', '.xlsx', '.xlsm', '.ods', '.csv')) { $msExe = $MS_EXCEL; $msProcName = 'EXCEL' }
      elseif ($ext -in @('.ppt', '.pptx', '.ppsx', '.odp')) { $msExe = $MS_PPT; $msProcName = 'POWERPNT' }
      if ($msExe) {   # luôn mở bản sao, không mở tệp gốc
        $cleanDir = Join-Path $BLD 'ms_clean'; New-Item -ItemType Directory -Force -Path $cleanDir | Out-Null
        $msTargetPath = Join-Path $cleanDir $tf.Name; Copy-Item -LiteralPath $tf.FullName -Destination $msTargetPath -Force
        $msArgs = $(if ($msProcName -eq 'EXCEL') { "/x `"$msTargetPath`"" } else { "`"$msTargetPath`"" })
      }

      Say ("[{0:D2}/{1:D2}] Testing {2} ({3:N0} KB)" -f $idx, $testFiles.Count, $tf.Name, ($tf.Length / 1KB))

      # Wait for actual NativeDocForm window (or --web fallback window), not Splash "Đang mở ..."
      $maxWait = 90
      $env:OOS_LOK_LOAD_TIMEOUT = '70'
      $py = Start-Process $oosExe -ArgumentList "--native `"$($tf.FullName)`"" -PassThru
      $hy = Wait-DocWindow $py 'Yomi-Office Open Source' $maxWait
      $py.Refresh()
      if ($py.HasExited) {
        Start-Sleep -Seconds 2
        $fbProc = Get-Process -Name OfficeOpenSource -EA SilentlyContinue | Where-Object { $beforeOffice -notcontains $_.Id -and $_.MainWindowHandle -ne [IntPtr]::Zero } | Select-Object -First 1
        if ($fbProc) { $py = $fbProc; $hy = $fbProc.MainWindowHandle }
      }
      $yAlive = ($hy -ne [IntPtr]::Zero) -and (-not $py.HasExited) -and ($py.MainWindowTitle -match 'Yomi-Office Open Source')
      $yShot = Join-Path $INTERNAL "cmp_${tag}_yomi.png"
      if ($yAlive) {
        [WinQaNative]::MoveWindow($hy, 0, 0, 960, 1020, $true) | Out-Null
        Start-Sleep -Milliseconds 1500
        Capture-Window $hy $yShot
      }

      # Launch MS Office on right half and wait for loaded document window
      $mOk = $false
      $mShot = Join-Path $INTERNAL "cmp_${tag}_msoffice.png"
      if ($msExe -and (Test-Path $msExe)) {
        Start-Process $msExe -ArgumentList $msArgs | Out-Null
        $mp = $null; $hm = [IntPtr]::Zero
        $mDeadline = (Get-Date).AddSeconds($maxWait)
        while ((Get-Date) -lt $mDeadline) {
          $cand = Get-Process -Name $msProcName -EA SilentlyContinue | Where-Object { $beforeOffice -notcontains $_.Id -and $_.MainWindowHandle -ne [IntPtr]::Zero -and $_.MainWindowTitle.Contains($tf.BaseName) } | Select-Object -First 1
          if ($cand) {
            $mp = $cand; $hm = $cand.MainWindowHandle
            if ($cand.MainWindowTitle -notmatch '^(Word|Excel|PowerPoint|Document\d+)$') { break }
          }
          Start-Sleep -Milliseconds 400
        }
        if ($hm -ne [IntPtr]::Zero) {
          Start-Sleep -Milliseconds 1800
          [WinQaNative]::MoveWindow($hm, 960, 0, 960, 1020, $true) | Out-Null
          if ($yAlive) { [WinQaNative]::ShowWindow($hy, 9) | Out-Null; [WinQaNative]::MoveWindow($hy, 0, 0, 960, 1020, $true) | Out-Null }
          Start-Sleep -Milliseconds 600
          Capture-Window $hm $mShot
          $mOk = (Test-Path $mShot) -and ((Get-Item $mShot).Length -gt 5000)
        }
      }

      if ($yAlive -and $mOk) {
        $pairShot = Join-Path $INTERNAL "cmp_${tag}_pair.png"
        Make-SideBySide $yShot $mShot $pairShot "Yomi-Office ${VER}: $($tf.Name)" "Microsoft Office 16: $($tf.Name)"
      }

      LogResult 'Compare' $tf.Name ($yAlive -and (Test-Path $yShot)) ("yomi=$yAlive title=$($py.MainWindowTitle) msOffice=$mOk size=$($tf.Length)")
      Stop-Spawned $beforeOffice @('OfficeOpenSource', 'soffice.bin', 'WINWORD', 'EXCEL', 'POWERPNT') $tf.BaseName
      Start-Sleep -Milliseconds 600
    }
  }
}
finally {
  Stop-DesktopVideo $videoProc (Join-Path $VIDDIR 'windows_v021_qa.mp4')
}

# Write markdown report
$md = New-Object System.Collections.Generic.List[string]
$md.Add("# Báo cáo kiểm thử Windows v$VER")
$md.Add("")
$md.Add("- Thời gian: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
$md.Add("- Kết quả tổng: **$script:pass PASS / $script:fail FAIL**")
$md.Add("")
$md.Add("| KQ | Nhóm | Hạng mục | Chi tiết | Giờ |")
$md.Add("|---|---|---|---|---|")
foreach ($r in $script:results) {
  $md.Add("| $($r.Status) | $($r.Category) | $($r.Item) | $($r.Detail.Replace('|','/')) | $($r.Time) |")
}
[IO.File]::WriteAllText($REPORT, ($md -join "`r`n"), (New-Object Text.UTF8Encoding($false)))
Say "DONE: $script:pass PASS, $script:fail FAIL -> $REPORT"
