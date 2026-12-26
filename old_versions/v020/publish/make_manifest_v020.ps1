# Khóa Windows dùng -exe/-zip/-msi (và exe/zip/msi cho bản Universal) để update.js chọn bộ cài theo TÊN TỆP
# Tạo output\v0.2.0\version.json + SHA256_v0.2.0.md từ các bộ cài thật
$VER = '0.2.0'; $V = Split-Path -Parent $PSScriptRoot; if ((Split-Path -Leaf $PSScriptRoot) -eq 'joblogs') { $V = Split-Path -Parent $PSScriptRoot }
$PROJ = Split-Path -Parent $V; $OUT = Join-Path (Split-Path -Parent $PROJ) "output\v$VER"
$fs = @(Get-ChildItem "$OUT\Android" -Filter *.apk -File -EA SilentlyContinue) + @(Get-ChildItem "$OUT\Windows" -Recurse -File -EA SilentlyContinue | Where-Object { $_.Extension -in '.exe', '.msi', '.zip', '.appxbundle' }) | Sort-Object Name
$fs = @($fs | Group-Object Name | ForEach-Object { $_.Group | Sort-Object { $_.FullName.Length } | Select-Object -First 1 }) | Sort-Object Name
$files = [ordered]@{}
$escVer = [regex]::Escape($VER)
foreach ($f in $fs) {
  if ($f.Name -match "^Yomi-Office-Open-Source-$escVer-(.+?)(-Setup\.exe|-portable\.zip|\.msi|\.apk)$") {
    $ed = $Matches[1]
    $k = switch ($Matches[2]) {
      '-Setup.exe'    { "$ed-exe" }
      '-portable.zip' { "$ed-zip" }
      '.msi'          { "$ed-msi" }
      default         { $ed }
    }
    $files[$k] = $f.Name
  } elseif ($f.Name -match "^Yomi-Office-Open-Source-$escVer(-Setup\.exe|-portable\.zip|\.msi)$") {
    $k = switch ($Matches[1]) {
      '-Setup.exe'    { 'exe' }
      '-portable.zip' { 'zip' }
      '.msi'          { 'msi' }
    }
    if ($k) { $files[$k] = $f.Name }
  } elseif ($f.Extension -eq '.appxbundle') {
    $files['appxbundle'] = $f.Name
  }
}
$notes = "Yomi-Office Open Source $VER — A.I chế độ web tự gửi câu hỏi & nhận câu trả lời; Excel: nút nhóm outline (+/-), broadcast IF/mảng khác kích thước (#N/A), thẻ chi tiết ENTITY; PowerPoint: hoạt hình nhấn mạnh/thoát/đường chuyển động & sửa nền roundRect; bộ cài Windows tự đóng tiến trình trước khi cài/gỡ; Android 6+ (9 APK) và Windows 7+"
$j = [ordered]@{ app = 'Yomi-Office Open Source'; version = $VER; date = (Get-Date -Format 'yyyy-MM-dd'); notes = $notes; github = 'https://github.com/YomiHub-Project/Yomi-Office-Open-Source/releases/tag/v' + $VER; files = $files }
New-Item -ItemType Directory -Force -Path $OUT | Out-Null
[IO.File]::WriteAllText("$OUT\version.json", ($j | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($false)))
$L = @("# SHA-256 — Yomi-Office Open Source v$VER", '', '| Tệp | Dung lượng | SHA-256 |', '|---|---|---|')
foreach ($f in $fs) { $h = (Get-FileHash $f.FullName -Algorithm SHA256).Hash.ToLower(); $L += ("| {0} | {1:n1} MB | ``{2}`` |" -f $f.Name, ($f.Length / 1MB), $h) }
[IO.File]::WriteAllLines("$OUT\SHA256_v$VER.md", [string[]]$L, (New-Object Text.UTF8Encoding($false)))
"version.json: $($files.Count) mục · SHA256: $($fs.Count) tệp"; $files.Keys | ForEach-Object { "  $_ = $($files[$_])" }
