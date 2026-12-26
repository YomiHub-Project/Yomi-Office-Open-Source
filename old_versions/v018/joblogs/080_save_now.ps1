# LƯU TIẾN ĐỘ NGAY (1 lần, theo yêu cầu chủ dự án) — bản 1 lần của checkpoint_loop.ps1 (chủ dự án yêu cầu 25/11/2026 16:20)
# Dừng: tạo tệp v018\coord\STOP_CHECKPOINT. Giữ 36 bản gần nhất (3 giờ).
$ErrorActionPreference = 'Continue'
$V = Split-Path -Parent $PSScriptRoot; if ((Split-Path -Leaf $PSScriptRoot) -ne 'joblogs') { $V = $PSScriptRoot }
$PROJ = Split-Path -Parent $V; $OUT = Join-Path (Split-Path -Parent $PROJ) 'output\v0.1.8'
$C = "$V\coord"; $CP = "$V\checkpoints"; New-Item -ItemType Directory -Force -Path $CP | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object Text.UTF8Encoding($true)
$once = 0
while ($once -lt 1) { $once++
  try {
    $now = Get-Date; $stamp = $now.ToString('yyyyMMdd_HHmm'); $d = "$CP\$stamp"; New-Item -ItemType Directory -Force -Path $d | Out-Null
    # 1) sao lưu tệp tiến độ + ghi chú + Brain + mã nguồn giao diện
    Get-ChildItem $C -File -Filter '*.md' | Copy-Item -Destination $d -Force
    Copy-Item "$PROJ\TECHNICAL_UPDATE_NOTES.md", "$PROJ\RELEASE_NOTES_v0.1.8.md" $d -Force -EA SilentlyContinue
    Copy-Item "$PROJ\A.I Brain - Second Brain" "$d\A.I Brain" -Recurse -Force -EA SilentlyContinue
    $zip = "$d\src_src.zip"; if (Test-Path $zip) { Remove-Item $zip -Force }
    [IO.Compression.ZipFile]::CreateFromDirectory("$V\src\src", $zip, [IO.Compression.CompressionLevel]::Fastest, $false)
    # 2) tóm tắt trạng thái
    $L = @("# Tiến độ hiện tại — Yomi-Office Open Source v0.1.8", "", "*Lưu tự động lúc $($now.ToString('dd/MM/yyyy HH:mm:ss')) — 5 phút/lần · bản sao: ``v018\checkpoints\$stamp``*", "")
    $L += "## Job runner (Claude)"; $L += "| Job | Trạng thái | Đạt | Lỗi | Dòng cuối |"; $L += "|---|---|---|---|---|"
    foreach ($j in Get-ChildItem "$V\joblogs" -Filter '*.log' | Sort-Object Name) {
      $t = Get-Content $j.FullName -Encoding UTF8 -EA SilentlyContinue
      $st = if (Test-Path ($j.FullName -replace '\.log$', '.done')) { 'xong' } else { 'đang chạy' }
      $p = @($t | Select-String '^\[\d\d:\d\d:\d\d\] PASS ').Count; $f = @($t | Select-String '^\[\d\d:\d\d:\d\d\] FAIL ').Count
      $last = (($t | Where-Object { $_.Trim() } | Select-Object -Last 1) -replace '\|', '/'); if ($last.Length -gt 90) { $last = $last.Substring(0, 90) + '…' }
      $L += "| $($j.BaseName) | $st | $p | $f | $last |" }
    $L += ""; $L += "## Bộ cài trong output\v0.1.8"
    foreach ($sub in 'Android', 'Windows') { $fs = Get-ChildItem "$OUT\$sub" -Recurse -File -EA SilentlyContinue | Where-Object { $_.Extension -in '.apk', '.exe', '.msi', '.zip', '.appxbundle' }
      $L += ("- **{0}**: {1} tệp, {2:n2} GB" -f $sub, @($fs).Count, (($fs | Measure-Object Length -Sum).Sum / 1GB))
      $fs | Sort-Object Name | ForEach-Object { $L += ("  - {0} ({1:n1} MB, {2:HH:mm})" -f $_.Name, ($_.Length / 1MB), $_.LastWriteTime) } }
    $L += ""; $L += "## Ảnh / video kiểm thử"
    $L += ("- Ảnh Android: {0} · Ảnh Windows: {1} · Video: {2}" -f @(Get-ChildItem "$V\shots\android" -Filter *.png -EA SilentlyContinue).Count, @(Get-ChildItem "$V\shots\windows" -Recurse -Filter *.png -EA SilentlyContinue).Count, @(Get-ChildItem "$V\video" -Recurse -Include *.mp4, *.mkv -EA SilentlyContinue).Count)
    foreach ($who in 'claude', 'antigravity') { $L += ""; $L += "## Ghi chú mới nhất — $who"; $L += (Get-Content "$C\TIEN_DO_$who.md" -Encoding UTF8 -EA SilentlyContinue | Select-Object -Last 6) }
    [IO.File]::WriteAllLines("$C\TIEN_DO_HIEN_TAI.md", [string[]]$L, $utf8)
    Copy-Item "$C\TIEN_DO_HIEN_TAI.md" $d -Force
    $line = "| $($now.ToString('dd/MM HH:mm')) | checkpoints\$stamp | APK: $(@(Get-ChildItem "$OUT\Android" -Filter *.apk -EA SilentlyContinue).Count) · Windows: $(@(Get-ChildItem "$OUT\Windows" -Recurse -File -EA SilentlyContinue | Where-Object { $_.Extension -in '.exe','.msi','.zip','.appxbundle' }).Count) · ảnh: $(@(Get-ChildItem "$V\shots" -Recurse -Filter *.png -EA SilentlyContinue).Count) |"
    if (-not (Test-Path "$C\CHECKPOINT_LOG.md")) { [IO.File]::WriteAllLines("$C\CHECKPOINT_LOG.md", [string[]]@('# Nhật ký lưu tiến độ (5 phút/lần)', '', '| Thời gian | Bản sao | Tóm tắt |', '|---|---|---|'), $utf8) }
    [IO.File]::AppendAllText("$C\CHECKPOINT_LOG.md", $line + "`r`n", $utf8)
    # 3) giữ 36 bản gần nhất
    Get-ChildItem $CP -Directory | Where-Object { $_.Name -like 'dbg_*' } | Remove-Item -Recurse -Force -EA SilentlyContinue
    Get-ChildItem $CP -Directory | Sort-Object Name -Descending | Select-Object -Skip 36 | Remove-Item -Recurse -Force -EA SilentlyContinue
    Write-Output "[$($now.ToString('HH:mm:ss'))] đã lưu $stamp"
  } catch { Write-Output "[$(Get-Date -Format HH:mm:ss)] LỖI lưu: $_" }
  Write-Output "   chờ 5 phút…"
  for ($i = 0; $i -lt 0 -and -not (Test-Path "$C\STOP_CHECKPOINT"); $i++) { Start-Sleep 1 }
}
Write-Output ("[{0}] thoát vòng lặp: STOP_CHECKPOINT={1}" -f (Get-Date -Format HH:mm:ss), (Test-Path "$C\STOP_CHECKPOINT"))
