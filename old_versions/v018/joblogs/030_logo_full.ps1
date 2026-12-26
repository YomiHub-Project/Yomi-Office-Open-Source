Add-Type -AssemblyName System.Drawing
$V = Split-Path -Parent $PSScriptRoot; $A = "$V\src\static\assets"
$icon = [Drawing.Image]::FromFile("$A\office-logo-icon.png")
$bmp = New-Object Drawing.Bitmap 840, 240; $g = [Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'; $g.InterpolationMode = 'HighQualityBicubic'; $g.Clear([Drawing.Color]::Transparent)
$g.DrawImage($icon, 20, 20, 200, 200)
$f1 = New-Object Drawing.Font('Segoe UI Semibold', 50, [Drawing.FontStyle]::Regular, [Drawing.GraphicsUnit]::Pixel)
$f2 = New-Object Drawing.Font('Segoe UI', 34, [Drawing.FontStyle]::Regular, [Drawing.GraphicsUnit]::Pixel)
$g.DrawString('Yomi-Office', $f1, (New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(30, 64, 175))), 240, 52)
$g.DrawString('Open Source', $f2, (New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(55, 65, 81))), 244, 128)
$icon.Dispose(); $g.Dispose()
$bmp.Save("$A\office-logo-full.png", [Drawing.Imaging.ImageFormat]::Png); $bmp.Save("$V\shots\android\logo_full_preview.png", [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
"ok " + (Get-Item "$A\office-logo-full.png").Length
