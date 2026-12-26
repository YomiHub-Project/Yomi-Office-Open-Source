# B2 (Feature Check #29): Side-by-Side Comparison of 23 Test Office files vs Microsoft Office 16
param(
  [int]$MaxCompare = 0,
  [int]$StartIndex = 1,
  [int[]]$OnlyIndices = @()
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$VER         = '0.2.0'
$SLUG        = 'Yomi-Office-Open-Source'
$TEST_DIR    = $PSScriptRoot
$VDIR        = Split-Path -Parent $TEST_DIR
$PROJ        = Split-Path -Parent $VDIR
$OUT_WIN     = Join-Path (Split-Path -Parent $PROJ) "output\v$VER\Windows"
$PORT_ZIP    = Join-Path $OUT_WIN "Windows 10-11\$SLUG-$VER-Win10-11-x64-portable.zip"
$WEB_DONE    = Join-Path $VDIR 'coord\WEB_DONE.txt'
$TESTS       = Join-Path $PROJ 'Test Office'
$PORT_DIR    = Join-Path $env:TEMP 'yomi_v020_b2_portable'
$WORD_TMPDIR = Join-Path $env:TEMP 'yomi_b2_word_ref'
$INTERNAL    = Join-Path $VDIR 'shots\internal'
$RES_JSON    = Join-Path $INTERNAL 'b2_results.json'

$MS_WORD  = 'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE'
$MS_EXCEL = 'C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE'
$MS_PPT   = 'C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE'

New-Item -ItemType Directory -Force -Path $INTERNAL, $WORD_TMPDIR | Out-Null

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem

Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class B2WinNative {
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

function Say([string]$m) {
  Write-Output ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m)
}

function Remove-LongDir([string]$dirPath) {
  if (-not (Test-Path -LiteralPath $dirPath)) { return }
  $empty = Join-Path $env:TEMP 'yomi_empty_dir_b2'
  if (-not (Test-Path $empty)) { New-Item -ItemType Directory -Force -Path $empty | Out-Null }
  & robocopy $empty $dirPath /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
  Remove-Item -LiteralPath $dirPath -Recurse -Force -EA SilentlyContinue
  Remove-Item -LiteralPath $empty -Recurse -Force -EA SilentlyContinue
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

function Stop-AllOffice([int[]]$ignorePids, [int]$graceMs = 6000) {
  $names = @('OfficeOpenSource', 'soffice.bin', 'WINWORD', 'EXCEL', 'POWERPNT')
  foreach ($n in $names) {
    Get-Process -Name $n -EA SilentlyContinue | Where-Object { $ignorePids -notcontains $_.Id } | ForEach-Object {
      try { $_.CloseMainWindow() | Out-Null } catch {}
    }
  }
  $waitEnd = (Get-Date).AddMilliseconds($graceMs)
  while ((Get-Date) -lt $waitEnd) {
    $alive = $false
    foreach ($n in $names) {
      if (Get-Process -Name $n -EA SilentlyContinue | Where-Object { $ignorePids -notcontains $_.Id }) {
        $alive = $true; break
      }
    }
    if (-not $alive) { break }
    Start-Sleep -Milliseconds 250
  }
  foreach ($n in $names) {
    Get-Process -Name $n -EA SilentlyContinue | Where-Object { $ignorePids -notcontains $_.Id } | ForEach-Object {
      try { Stop-Process -Id $_.Id -Force -EA SilentlyContinue } catch {}
    }
  }
  foreach ($exeImg in @('OfficeOpenSource.exe', 'soffice.bin', 'WINWORD.EXE', 'EXCEL.EXE', 'POWERPNT.EXE')) {
    & taskkill.exe /F /T /IM $exeImg 2>$null | Out-Null
  }
  Start-Sleep -Milliseconds 600
}

function Capture-Screen([string]$outPng) {
  $bounds = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp = New-Object System.Drawing.Bitmap($bounds.Width, $bounds.Height)
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen($bounds.Location, [System.Drawing.Point]::Empty, $bounds.Size)
  $bmp.Save($outPng, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
}

function Capture-Window([IntPtr]$hwnd, [string]$outPng) {
  if ($hwnd -eq [IntPtr]::Zero) { Capture-Screen $outPng; return }
  [B2WinNative]::ShowWindow($hwnd, 9) | Out-Null
  [B2WinNative]::SetForegroundWindow($hwnd) | Out-Null
  Start-Sleep -Milliseconds 400
  $r = New-Object B2WinNative+RECT
  if ([B2WinNative]::GetWindowRect($hwnd, [ref]$r) -and ($r.Right - $r.Left) -gt 80 -and ($r.Bottom - $r.Top) -gt 80) {
    $w = $r.Right - $r.Left; $h = $r.Bottom - $r.Top
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $hdc = $g.GetHdc()
    $pwOk = [B2WinNative]::PrintWindow($hwnd, $hdc, 2)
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
  $font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
  $brush = [System.Drawing.Brushes]::White
  $g.DrawString($titleLeft, $font, $brush, 12, 8)
  $g.DrawString($titleRight, $font, $brush, ($w + 12), 8)
  $g.DrawImage($imgL, 0, $hdr, $w, $h)
  $g.DrawImage($imgR, $w, $hdr, $w, $h)
  $canvas.Save($outPng, [System.Drawing.Imaging.ImageFormat]::Png)
  $font.Dispose(); $g.Dispose(); $canvas.Dispose(); $imgL.Dispose(); $imgR.Dispose()
}

function Wait-YomiDocWindow([System.Diagnostics.Process]$proc, [int[]]$beforePids, [int]$timeoutSec = 130) {
  $sw = [System.Diagnostics.Stopwatch]::StartNew()
  $deadline = (Get-Date).AddSeconds($timeoutSec)
  $fallbackSeenAt = $null
  while ((Get-Date) -lt $deadline) {
    $cands = Get-Process -Name 'OfficeOpenSource' -EA SilentlyContinue | Where-Object { $beforePids -notcontains $_.Id }
    foreach ($c in $cands) {
      $c.Refresh()
      $h = $c.MainWindowHandle
      $t = $c.MainWindowTitle
      if ($h -ne [IntPtr]::Zero -and $t -match 'Yomi-Office Open Source') {
        $r = New-Object B2WinNative+RECT
        if ([B2WinNative]::GetWindowRect($h, [ref]$r)) {
          $ww = $r.Right - $r.Left; $hh = $r.Bottom - $r.Top
          if ($ww -ge 700 -and $hh -ge 450) {
            return @{ Proc = $c; Hwnd = $h; Title = $t; Elapsed = [Math]::Round($sw.Elapsed.TotalSeconds, 2) }
          }
        }
      }
    }
    if ($proc.HasExited) {
      if ($null -eq $fallbackSeenAt) { $fallbackSeenAt = Get-Date }
      if (((Get-Date) - $fallbackSeenAt).TotalSeconds -ge 6 -and -not $cands) {
        break
      }
    }
    Start-Sleep -Milliseconds 350
  }
  return $null
}

# 1. Verify round-2 portable zip timestamp
if (-not (Test-Path -LiteralPath $PORT_ZIP)) { throw "Missing portable zip: $PORT_ZIP" }
$zipItem = Get-Item -LiteralPath $PORT_ZIP
if (Test-Path -LiteralPath $WEB_DONE) {
  $webItem = Get-Item -LiteralPath $WEB_DONE
  if ($zipItem.LastWriteTime -le $webItem.LastWriteTime) {
    throw "Portable zip $($zipItem.LastWriteTime) is NOT newer than WEB_DONE.txt $($webItem.LastWriteTime)"
  }
}
Say ("Portable zip OK: {0} ({1:N0} B, mtime={2})" -f $zipItem.Name, $zipItem.Length, $zipItem.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'))

# 2. Clean leftovers and extract portable zip to %TEMP%
Stop-AllOffice @() 3000
Say "Extracting portable zip to $PORT_DIR ..."
Extract-ZipSafe $PORT_ZIP $PORT_DIR
$oosExe = Join-Path $PORT_DIR 'OfficeOpenSource.exe'
if (-not (Test-Path -LiteralPath $oosExe)) { throw "Missing OfficeOpenSource.exe in $PORT_DIR" }

# 3. Enumerate 23 real Test Office files
$testFiles = Get-ChildItem -LiteralPath $TESTS -File |
  Where-Object { $_.Name -notlike '~$*' -and $_.Name -notlike '.~lock*' -and $_.Name -notlike '.*' } |
  Sort-Object Name
Say ("Found {0} real files in Test Office" -f $testFiles.Count)
if ($testFiles.Count -ne 23 -and $MaxCompare -eq 0) {
  throw "Expected 23 real files in Test Office, got $($testFiles.Count)"
}
if ($MaxCompare -gt 0) { $testFiles = $testFiles | Select-Object -First $MaxCompare }

# Load existing results when running OnlyIndices so untouched files stay preserved
$resultsByIdx = @{}
if ($OnlyIndices.Count -gt 0 -and (Test-Path -LiteralPath $RES_JSON)) {
  try {
    $prev = Get-Content -LiteralPath $RES_JSON -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($prev) {
      foreach ($item in @($prev)) {
        if ($null -ne $item.index) { $resultsByIdx[[int]$item.index] = $item }
      }
      Say ("Loaded {0} existing records from b2_results.json; OnlyIndices={1}" -f $resultsByIdx.Count, ($OnlyIndices -join ','))
    }
  } catch {
    Say ("Warn: could not load existing b2_results.json: {0}" -f $_.Exception.Message)
  }
}

$wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$halfW = [Math]::Max(760, [int]($wa.Width / 2))
$winH  = [Math]::Max(680, $wa.Height)
$sheetExts = @('.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.xlt', '.xlsb', '.ods', '.ots', '.csv')

$idx = 0
foreach ($tf in $testFiles) {
  $idx++
  if ($idx -lt $StartIndex) { continue }
  if ($OnlyIndices.Count -gt 0 -and ($OnlyIndices -notcontains $idx)) { continue }

  $ext = $tf.Extension.ToLowerInvariant()
  $safe = ($tf.BaseName -replace '[^a-zA-Z0-9_-]+', '_').Trim('_')
  if ($safe.Length -gt 32) { $safe = $safe.Substring(0, 32) }
  if (-not $safe) { $safe = "doc_$idx" }
  $tag = "{0:D2}_{1}" -f $idx, $safe

  $isLargeSheet = ($sheetExts -contains $ext) -and ($tf.Length -gt 6291456)
  $isBigWord    = ($tf.Length -gt 52428800)

  $msExe = $null; $msProcName = $null; $msArgs = "`"$($tf.FullName)`""
  if ($ext -in @('.doc', '.docx', '.docm', '.rtf', '.odt')) {
    $msExe = $MS_WORD; $msProcName = 'WINWORD'
    # Copy to temp dir so Word Resiliency\DisabledItems on original path or LOK lock is bypassed cleanly
    $msWordCopy = Join-Path $WORD_TMPDIR $tf.Name
    Copy-Item -LiteralPath $tf.FullName -Destination $msWordCopy -Force
    $msArgs = "`"$msWordCopy`""
  } elseif ($ext -in @('.xls', '.xlsx', '.xlsm', '.xlsb', '.ods', '.csv')) {
    $msExe = $MS_EXCEL; $msProcName = 'EXCEL'; $msArgs = "/e `"$($tf.FullName)`""
  } elseif ($ext -in @('.ppt', '.pptx', '.pptm', '.ppsx', '.odp')) {
    $msExe = $MS_PPT; $msProcName = 'POWERPNT'; $msArgs = "`"$($tf.FullName)`""
  }

  Say ("[{0:D2}/23] {1} ({2:N2} MB, largeSheet={3})" -f $idx, $tf.Name, ($tf.Length / 1MB), $isLargeSheet)

  $yShot = Join-Path $INTERNAL "cmp_${tag}_yomi.png"
  $mShot = Join-Path $INTERNAL "cmp_${tag}_msoffice.png"
  $pShot = Join-Path $INTERNAL "cmp_${tag}_pair.png"

  # --- Launch Yomi-Office portable ---
  $yEngine = ''; $yTitle = ''; $ySec = 0; $yOk = $false; $hy = [IntPtr]::Zero
  if ($isLargeSheet) {
    $yEngine = 'WebView (C7 >6MB)'
    $py = Start-Process $oosExe -ArgumentList "`"$($tf.FullName)`"" -PassThru
    $resY = Wait-YomiDocWindow $py @() 45
    if ($resY) {
      $hy = $resY.Hwnd
      $yTitle = $resY.Title
      $settleSec = 65
      [B2WinNative]::MoveWindow($hy, $wa.Left, $wa.Top, $halfW, $winH, $true) | Out-Null
      Start-Sleep -Seconds $settleSec
      $ySec = [Math]::Round($resY.Elapsed + $settleSec, 2)
      Capture-Window $hy $yShot
      $yOk = (Test-Path $yShot) -and ((Get-Item $yShot).Length -gt 5000)
    }
  } else {
    $env:OOS_LOK_LOAD_TIMEOUT = '120'
    $py = Start-Process $oosExe -ArgumentList "--native `"$($tf.FullName)`"" -PassThru
    $resY = Wait-YomiDocWindow $py @() 130
    if ($resY) {
      $hy = $resY.Hwnd
      $yTitle = $resY.Title
      $yEngine = if ($yTitle -match 'v0\.2\.0') { 'WebView fallback' } else { 'Native LOK' }
      [B2WinNative]::MoveWindow($hy, $wa.Left, $wa.Top, $halfW, $winH, $true) | Out-Null
      $settleMs = if ($isBigWord) { 5000 } else { 2500 }
      Start-Sleep -Milliseconds $settleMs
      $ySec = [Math]::Round($resY.Elapsed + ($settleMs / 1000.0), 2)
      Capture-Window $hy $yShot
      $yOk = (Test-Path $yShot) -and ((Get-Item $yShot).Length -gt 5000)
    }
  }

  # --- Launch MS Office 16 on right half ---
  $mOk = $false; $mTitle = ''; $mSec = 0; $hm = [IntPtr]::Zero
  if ($msExe -and (Test-Path $msExe)) {
    $msWait = if ($isBigWord) { 90 } else { 60 }
    $msSw = [System.Diagnostics.Stopwatch]::StartNew()
    Start-Process $msExe -ArgumentList $msArgs | Out-Null
    $mDeadline = (Get-Date).AddSeconds($msWait)
    while ((Get-Date) -lt $mDeadline) {
      $cand = Get-Process -Name $msProcName -EA SilentlyContinue |
        Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero -and $_.MainWindowTitle.Length -gt 0 } |
        Select-Object -First 1
      if ($cand) {
        $mr = New-Object B2WinNative+RECT
        if ([B2WinNative]::GetWindowRect($cand.MainWindowHandle, [ref]$mr)) {
          $mw = $mr.Right - $mr.Left; $mh = $mr.Bottom - $mr.Top
          $candTitle = $cand.MainWindowTitle
          if ($mw -ge 700 -and $mh -ge 450 -and $candTitle -notmatch '^(Word|Microsoft Word|Excel|PowerPoint|Document\d+|Opening)') {
            $hm = $cand.MainWindowHandle
            $mTitle = $candTitle
            break
          }
        }
      }
      Start-Sleep -Milliseconds 350
    }
    if ($hm -ne [IntPtr]::Zero) {
      $msSettleMs = if ($isBigWord) { 5000 } else { 3000 }
      [B2WinNative]::MoveWindow($hm, ($wa.Left + $halfW), $wa.Top, $halfW, $winH, $true) | Out-Null
      Start-Sleep -Milliseconds $msSettleMs
      $mSec = [Math]::Round($msSw.Elapsed.TotalSeconds, 2)
      if ($yOk -and $hy -ne [IntPtr]::Zero) {
        [B2WinNative]::ShowWindow($hy, 9) | Out-Null
        [B2WinNative]::MoveWindow($hy, $wa.Left, $wa.Top, $halfW, $winH, $true) | Out-Null
      }
      Start-Sleep -Milliseconds 500
      Capture-Window $hm $mShot
      $mOk = (Test-Path $mShot) -and ((Get-Item $mShot).Length -gt 5000)
    }
  }

  $pairOk = $false
  if ($yOk -and $mOk) {
    Make-SideBySide $yShot $mShot $pShot "Yomi-Office ${VER} [$yEngine]: $($tf.Name)" "Microsoft Office 16: $($tf.Name)"
    $pairOk = (Test-Path $pShot) -and ((Get-Item $pShot).Length -gt 10000)
  }

  Say ("  -> yomi={0} ({1}, {2}s) | ms={3} ({4}, {5}s) | pair={6}" -f $yOk, $yEngine, $ySec, $mOk, $mTitle, $mSec, $pairOk)
  $resultsByIdx[$idx] = [PSCustomObject]@{
    index      = $idx
    tag        = $tag
    file       = $tf.Name
    sizeBytes  = $tf.Length
    sizeMB     = [Math]::Round($tf.Length / 1MB, 2)
    yomiOk     = $yOk
    yomiEngine = $yEngine
    yomiTitle  = $yTitle
    yomiSec    = $ySec
    msOk       = $mOk
    msTitle    = $mTitle
    msSec      = $mSec
    pairOk     = $pairOk
    pairPng    = (Split-Path -Leaf $pShot)
  }

  # Incremental JSON save sorted by index
  $ordered = @($resultsByIdx.Keys | Sort-Object | ForEach-Object { $resultsByIdx[$_] })
  $ordered | ConvertTo-Json -Depth 4 | Set-Content -Path $RES_JSON -Encoding UTF8

  Stop-AllOffice @() 6000
  Start-Sleep -Milliseconds 400
}

# Final cleanup
Stop-AllOffice @() 6000
Remove-LongDir $PORT_DIR
Remove-LongDir $WORD_TMPDIR
Start-Sleep -Seconds 1
$orderedFinal = @($resultsByIdx.Keys | Sort-Object | ForEach-Object { $resultsByIdx[$_] })
$leftover = Get-Process -Name @('OfficeOpenSource', 'soffice.bin', 'WINWORD', 'EXCEL', 'POWERPNT') -EA SilentlyContinue
if ($leftover) {
  $leftover | Select-Object Name, Id, Path | ForEach-Object { Say ("LEFTOVER_PROC: Name=$($_.Name) Id=$($_.Id) Path=$($_.Path)") }
}
Say ("B2 DONE: total={0}, yomiOk={1}, msOk={2}, pairOk={3}, leftoverProcs={4}" -f `
  $orderedFinal.Count, `
  @($orderedFinal | Where-Object { $_.yomiOk }).Count, `
  @($orderedFinal | Where-Object { $_.msOk }).Count, `
  @($orderedFinal | Where-Object { $_.pairOk }).Count, `
  @($leftover).Count)
