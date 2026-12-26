# Office Open Source v0.1.6 - full build matrix (engine: LibreOffice 24.8.7 LTS core on every Windows edition - 26.8 LOK hangs Calc/Impress on Windows) (+ embedded LibreOffice core: native document engine, no WebView)
#   Windows 7 / 8 / 8.1 : x86 + x64      -> Setup.exe + portable.zip   (universal web bundle: ES5 + WASM/asm.js)
#   Windows 10 / 11     : x86 + x64 + ARM64 -> Setup.exe + portable.zip (modern web bundle: ES2017 + WASM)
#                         + appx (x86/x64/arm64) + signed .appxbundle
#   Android             : legacy (6.0-7.1) / universal (6.0+) / modern (10+) APKs
#   Root of output\     : OfficeOpenSource-0.1.5-Setup.exe / -portable.zip / .appxbundle / .apk (= universal builds)
param([switch]$SkipAndroid, [switch]$SkipWindows, [switch]$SkipWeb)
$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$VER = '0.1.6'; $VERQ = '0.1.6.0'
$PROJ = 'D:\A.I Project\Office Open Source Project'
$SRC = Split-Path -Parent $PSScriptRoot; $PLAT = "$SRC\platform"
$DISTS = @{ universal = "$SRC\dist"; modern = "$SRC\dist-modern"; legacy = "$SRC\dist-legacy" }
$OUT = "$PROJ\output"; $REL = "$OUT\v$VER"; $BLD = "$PROJ\v016\build"; $LO = "$PROJ\v016\lo"
$KIT = 'C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64'
$CSC = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
New-Item -ItemType Directory -Force -Path $OUT, $REL, $BLD, "$REL\Windows", "$REL\Android" | Out-Null

$w10 = "$REL\Windows\Windows 10-11"
$lay=@{ x86="$BLD\layout_Win10-11-x86"; x64="$BLD\layout_Win10-11-x64"; arm64="$BLD\layout_Win10-11-ARM64" }
  Say '== [5] APPX x86/x64/arm64 + APPXBUNDLE (Windows 10 1809+ / 11)'
  Add-Type -AssemblyName System.Drawing
  $pfx = "$PROJ\scripts\dev_cert\OfficeOpenSourceDev.pfx"; $pfxPass = 'OOS-dev-0.0.4'
  $logo = "$PROJ\desktop_client\assets\office-logo-icon.png"
  $bdir = "$BLD\appx_bundle"; if (Test-Path $bdir) { Remove-Item $bdir -Recurse -Force }; New-Item -ItemType Directory -Force -Path $bdir | Out-Null
  function Asset($w, $h, $dest) { $bmp = New-Object Drawing.Bitmap($w, $h); $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::Transparent); $g.InterpolationMode = 'HighQualityBicubic'; $img = [Drawing.Image]::FromFile($logo); $s = [math]::Min($w, $h) * 0.8; $g.DrawImage($img, [float](($w - $s) / 2), [float](($h - $s) / 2), [float]$s, [float]$s); $img.Dispose(); $bmp.Save($dest, [Drawing.Imaging.ImageFormat]::Png); $g.Dispose(); $bmp.Dispose() }
  $types = '.docx .docm .dotx .xlsx .xlsm .xltx .pptx .pptm .ppsx .potx .pdf .csv .md .odt .ods .odp .rtf .epub .fb2 .tex .latex .mml .eqx .mathtype' -split ' '
  foreach ($arch in 'x86', 'x64', 'arm64') {
    $l = "$BLD\appx_$arch"; if (Test-Path $l) { Remove-Item $l -Recurse -Force }
    New-Item -ItemType Directory -Force -Path "$l\Assets" | Out-Null
    Copy-Item "$($lay[$arch])\*" $l -Recurse
    Asset 50 50 "$l\Assets\StoreLogo.png"; Asset 150 150 "$l\Assets\Square150x150Logo.png"; Asset 44 44 "$l\Assets\Square44x44Logo.png"; Asset 310 150 "$l\Assets\Wide310x150Logo.png"; Asset 620 300 "$l\Assets\SplashScreen.png"
    $ft = ($types | ForEach-Object { "<uap:FileType>$_</uap:FileType>" }) -join ''
    $m = @"
<?xml version="1.0" encoding="utf-8"?>
<Package xmlns="http://schemas.microsoft.com/appx/manifest/foundation/windows10" xmlns:uap="http://schemas.microsoft.com/appx/manifest/uap/windows10" xmlns:rescap="http://schemas.microsoft.com/appx/manifest/foundation/windows10/restrictedcapabilities" IgnorableNamespaces="uap rescap">
  <Identity Name="OfficeOpenSource" Publisher="CN=OfficeOpenSourceDev" Version="$VERQ" ProcessorArchitecture="$arch" />
  <Properties><DisplayName>Office Open Source</DisplayName><PublisherDisplayName>Office Open Source Project</PublisherDisplayName><Logo>Assets\StoreLogo.png</Logo><Description>Bộ ứng dụng văn phòng mã nguồn mở: Word, Excel, PowerPoint, PDF, MathType, A.I — hoạt động ngoại tuyến</Description></Properties>
  <Resources><Resource Language="vi-VN" /></Resources>
  <Dependencies><TargetDeviceFamily Name="Windows.Desktop" MinVersion="10.0.17763.0" MaxVersionTested="10.0.26100.0" /></Dependencies>
  <Capabilities><rescap:Capability Name="runFullTrust" /><Capability Name="internetClient" /><DeviceCapability Name="microphone" /><DeviceCapability Name="webcam" /></Capabilities>
  <Applications><Application Id="OfficeOpenSource" Executable="OfficeOpenSource.exe" EntryPoint="Windows.FullTrustApplication">
    <uap:VisualElements DisplayName="Office Open Source" Description="Office Open Source $VER" BackgroundColor="transparent" Square150x150Logo="Assets\Square150x150Logo.png" Square44x44Logo="Assets\Square44x44Logo.png">
      <uap:DefaultTile Wide310x150Logo="Assets\Wide310x150Logo.png" ShortName="Office" /><uap:SplashScreen Image="Assets\SplashScreen.png" BackgroundColor="#185ABD" />
    </uap:VisualElements>
    <Extensions><uap:Extension Category="windows.fileTypeAssociation"><uap:FileTypeAssociation Name="officedocs"><uap:DisplayName>Tài liệu Office</uap:DisplayName><uap:SupportedFileTypes>$ft</uap:SupportedFileTypes></uap:FileTypeAssociation></uap:Extension></Extensions>
  </Application></Applications>
</Package>
"@
    [IO.File]::WriteAllText("$l\AppxManifest.xml", $m, (New-Object Text.UTF8Encoding($true)))
    $ax = "$bdir\OfficeOpenSource-$VER-$arch.appx"
    & "$KIT\makeappx.exe" pack /o /h SHA256 /d $l /p $ax 2>&1 | Where-Object { $_ -match 'error|Succeeded' } | Select-Object -Last 3
    & "$KIT\signtool.exe" sign /fd SHA256 /f $pfx /p $pfxPass $ax | Select-Object -Last 1
    Copy-Item $ax "$w10\" -Force
    Say ("appx $arch ok=" + (Test-Path $ax) + " bytes=" + (Get-Item $ax -EA SilentlyContinue).Length)
  }
  Copy-Item "$bdir\OfficeOpenSource-$VER-x64.appx" "$OUT\OfficeOpenSource-$VER.appx" -Force
  $bundle = "$OUT\OfficeOpenSource-$VER.appxbundle"; if (Test-Path $bundle) { Remove-Item $bundle -Force }
  & "$KIT\makeappx.exe" bundle /o /d $bdir /p $bundle /bv $VERQ | Select-Object -Last 1
  & "$KIT\signtool.exe" sign /fd SHA256 /f $pfx /p $pfxPass $bundle | Select-Object -Last 1
  Copy-Item $bundle "$w10\" -Force
  Say "bundle bytes=$((Get-Item $bundle -EA SilentlyContinue).Length)"
  $cert = New-Object Security.Cryptography.X509Certificates.X509Certificate2($pfx, $pfxPass)
  [IO.File]::WriteAllBytes("$OUT\OfficeOpenSource-$VER-DevCert.cer", $cert.Export('Cert'))
  Copy-Item "$OUT\OfficeOpenSource-$VER-DevCert.cer" "$w10\" -Force

