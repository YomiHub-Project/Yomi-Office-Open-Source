# Khóa Windows dùng -exe/-zip/-msi (không dùng -setup/-portable) để update.js chọn bộ cài theo TÊN TỆP (đã kiểm thử 7/7, phân biệt đúng .msi)
# Tạo output\v0.1.9\version.json + SHA256_v0.1.8.md từ các bộ cài thật
$VER = '0.1.9'; $V = Split-Path -Parent $PSScriptRoot; if ((Split-Path -Leaf $PSScriptRoot) -eq 'joblogs') { $V = Split-Path -Parent $PSScriptRoot }
$PROJ = Split-Path -Parent $V; $OUT = Join-Path (Split-Path -Parent $PROJ) "output\v$VER"
$fs = @(Get-ChildItem "$OUT\Android" -Filter *.apk -File) + @(Get-ChildItem "$OUT\Windows" -Recurse -File | Where-Object { $_.Extension -in '.exe', '.msi', '.zip', '.appxbundle' }) | Sort-Object Name
$fs = @($fs | Group-Object Name | ForEach-Object { $_.Group | Sort-Object { $_.FullName.Length } | Select-Object -First 1 }) | Sort-Object Name
$files = [ordered]@{}
foreach ($f in $fs) { if ($f.Name -match "^Yomi-Office-Open-Source-$([regex]::Escape($VER))-(.+?)(-Setup\.exe|-portable\.zip|\.msi|\.apk)$") { $ed = $Matches[1]; $k = switch ($Matches[2]) { '-Setup.exe' { "$ed-exe" } '-portable.zip' { "$ed-zip" } '.msi' { "$ed-msi" } default { $ed } }; $files[$k] = $f.Name } elseif ($f.Extension -eq '.appxbundle') { $files['appxbundle'] = $f.Name } }
$notes = "Yomi-Office Open Source $VER — Excel: IMPORTTEXT/IMPORTCSV, ENTITY/FORMATNUMBER + hàm dấu chấm, Bảng Excel (Table) đọc/ghi .xlsx, sửa công thức dùng chung/[#This Row]/vùng cố định/sheet nạp chậm; menu ứng dụng ẩn dưới nút ☰; Android 6+ (9 APK) và Windows 7+"
$j = [ordered]@{ app = 'Yomi-Office Open Source'; version = $VER; date = (Get-Date -Format 'yyyy-MM-dd'); notes = $notes; github = 'https://github.com/YomiHub-Project/Yomi-Office-Open-Source/releases/tag/v' + $VER; files = $files }
[IO.File]::WriteAllText("$OUT\version.json", ($j | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($false)))
$L = @("# SHA-256 — Yomi-Office Open Source v$VER", '', '| Tệp | Dung lượng | SHA-256 |', '|---|---|---|')
foreach ($f in $fs) { $h = (Get-FileHash $f.FullName -Algorithm SHA256).Hash.ToLower(); $L += ("| {0} | {1:n1} MB | ``{2}`` |" -f $f.Name, ($f.Length / 1MB), $h) }
[IO.File]::WriteAllLines("$OUT\SHA256_v$VER.md", [string[]]$L, (New-Object Text.UTF8Encoding($false)))
"version.json: $($files.Count) mục · SHA256: $($fs.Count) tệp"; $files.Keys | ForEach-Object { "  $_ = $($files[$_])" }
