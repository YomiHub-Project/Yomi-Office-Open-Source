# Yomi-Office Open Source v0.2.0 — đẩy mã nguồn + tạo GitHub Release + tải bộ cài + bật GitHub Pages + kiểm tra.
# Xác thực: Git Credential Manager của GitHub Desktop (đã đăng nhập sẵn). Token chỉ nằm trong bộ nhớ và một tệp header tạm
# trong %TEMP% (xóa ngay sau khi dùng), KHÔNG in ra log.
param([switch]$SkipSource, [switch]$SkipAssets, [switch]$DryRun, [int]$MinAgeSec = 0)
$ErrorActionPreference = 'Continue'
$VER = '0.2.0'; $TAG = "v$VER"; $OWNER = 'YomiHub-Project'; $REPO = 'Yomi-Office-Open-Source'
$PUB = $PSScriptRoot; $V = Split-Path -Parent $PUB; $PROJ = Split-Path -Parent $V; $SRC = "$V\src"
$gd = Get-ChildItem "$env:LOCALAPPDATA\GitHubDesktop" -Directory -Filter 'app-*' | Sort-Object Name -Descending | Select-Object -First 1
$git = "$($gd.FullName)\resources\app\git\cmd\git.exe"; $curl = "$env:SystemRoot\System32\curl.exe"
$OUT = Join-Path (Split-Path -Parent $PROJ) "output\v$VER"
$R = "$PUB\$REPO"
if (-not (Test-Path "$R\.git")) {
  foreach ($cand in @("$PROJ\v019\publish\$REPO", "$PROJ\v018\publish\$REPO")) {
    if (Test-Path "$cand\.git") { $R = $cand; break }
  }
}
if ($DryRun) {
  $dryR = Join-Path $env:TEMP "yomi_dryrun_$REPO"
  if (Test-Path $dryR) { Remove-Item $dryR -Recurse -Force -EA SilentlyContinue }
  if (Test-Path "$R\.git") { & $git clone --local -q $R $dryR 2>&1 | Out-Null }
  $R = $dryR
}
$STG = "$PUB\staging"
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }

# ---------- danh sách tệp phát hành (mục Output)
$assets = @()
$assets += Get-ChildItem "$OUT\Android" -Filter '*.apk' -File -EA SilentlyContinue
$assets += Get-ChildItem "$OUT\Windows" -Recurse -File -EA SilentlyContinue | Where-Object { $_.Extension -in '.exe', '.msi', '.zip', '.appxbundle', '.cer' }
$assets += Get-ChildItem $OUT -File -EA SilentlyContinue | Where-Object { $_.Name -match '^(version\.json|SHA256_v.*\.md)$' }
if ($MinAgeSec -gt 0) { $cut = (Get-Date).AddSeconds(-$MinAgeSec); $fresh = $assets | Where-Object { $_.LastWriteTime -gt $cut }; if ($fresh) { Say ("bỏ qua tệp mới ghi (< {0}s, có thể đang build): {1}" -f $MinAgeSec, (($fresh | ForEach-Object Name) -join ', ')) }; $assets = @($assets | Where-Object { $_.LastWriteTime -le $cut }) }
Say ("tệp phát hành: {0} tệp, {1:n2} GB" -f $assets.Count, (($assets | Measure-Object Length -Sum).Sum / 1GB))
$__g = @($assets | Sort-Object { $_.FullName.Length } | Group-Object Name); $__bad = @($__g | Where-Object { @($_.Group | Select-Object -ExpandProperty Length -Unique).Count -gt 1 }); if ($__bad.Count) { Write-Output ("DỪNG: cùng tên nhưng khác nội dung: " + (($__bad | ForEach-Object Name) -join ', ')); exit 2 }; $assets = @($__g | ForEach-Object { $_.Group[0] })
$dup = $assets | Group-Object Name | Where-Object Count -gt 1; if ($dup) { Say "DỪNG: trùng tên tệp: $($dup.Name -join ', ')"; exit 2 }

if (-not $SkipSource) {
  if (-not (Test-Path "$R\.git")) { & $git clone "https://github.com/$OWNER/$REPO.git" $R 2>&1 | Out-Null }
  if (-not $DryRun) { & $git -C $R pull --ff-only 2>&1 | Out-Null }
  $X = @('/NFL', '/NDL', '/NJH', '/NJS', '/NP', '/R:1', '/W:1')
  robocopy "$SRC\src" "$R\src" /MIR @X | Out-Null
  foreach ($d in 'static', 'styles', 'tools', 'test', 'tessdata', 'vendor_extra') { if (Test-Path "$SRC\$d") { robocopy "$SRC\$d" "$R\$d" /MIR @X | Out-Null } }
  robocopy "$SRC\platform\android" "$R\platform\android" /MIR /XD build .gradle www .idea /XF local.properties *.apk *.jks @X | Out-Null
  robocopy "$SRC\platform\windows" "$R\platform\windows" /MIR /XD bin obj @X | Out-Null
  Get-ChildItem "$SRC\platform" -File -Filter '*v020*.ps1' | ForEach-Object { Copy-Item $_.FullName "$R\platform\" -Force }
  robocopy "$STG\docs" "$R\docs" /MIR @X | Out-Null
  if (Test-Path "$PROJ\Test Office Public") { robocopy "$PROJ\Test Office Public" "$R\test\Test Office Public" /MIR /XF '.~lock*' '~$*' @X | Out-Null }   # bộ tài liệu thử công khai (dữ liệu giả lập)
  if (-not (Test-Path "$STG\README.md")) { Say 'DỪNG: không thấy staging\README.md'; exit 2 }
  # README: điền bảng tải Windows từ các tệp thật
  $rows = @('| Windows | Setup .exe | .msi | Portable .zip |', '|---|---|---|---|')
  foreach ($e in 'Win10-11-x64', 'Win10-11-x86', 'Win10-11-ARM64', 'Win7-8.1-x64', 'Win7-8.1-x86', 'Universal') {
    $c = @(); foreach ($n in $(if ($e -eq 'Universal') { "Yomi-Office-Open-Source-$VER-Setup.exe", "Yomi-Office-Open-Source-$VER.msi", "Yomi-Office-Open-Source-$VER-portable.zip" } else { "Yomi-Office-Open-Source-$VER-$e-Setup.exe", "Yomi-Office-Open-Source-$VER-$e.msi", "Yomi-Office-Open-Source-$VER-$e-portable.zip" })) { $c += $(if ($assets | Where-Object { $_.Name -eq $n }) { "[tải](https://github.com/$OWNER/$REPO/releases/download/$TAG/$n)" } else { '—' }) }
    $label = if ($e -eq 'Universal') { 'Windows 7–11 (Universal)' } else { ($e -replace '^Win10-11-', 'Windows 10/11 ') -replace '^Win7-8\.1-', 'Windows 7/8.1 ' }
    $rows += "| $label | $($c[0]) | $($c[1]) | $($c[2]) |"
  }
  $utf8 = New-Object Text.UTF8Encoding($false)
  $readme = [IO.File]::ReadAllText("$STG\README.md", [Text.Encoding]::UTF8).Replace('<!-- WINDOWS_TABLE -->', ($rows -join "`n"))
  [IO.File]::WriteAllText("$R\README.md", $readme, $utf8)
  foreach ($nf in "$PROJ\RELEASE_NOTES_v$VER.md", "$PROJ\TECHNICAL_UPDATE_NOTES.md") { if (Test-Path $nf) { Copy-Item $nf $R -Force } else { Say "ghi chú chưa có (sẽ bổ sung ở C9): $(Split-Path -Leaf $nf)" } }
  # A.I Brain - Second Brain (tài liệu kinh nghiệm dự án) — che serial adb của thiết bị thật trước khi đưa lên repo công khai
  $BR = 'A.I Brain - Second Brain'
  if (Test-Path "$PROJ\$BR") {
    robocopy "$PROJ\$BR" "$R\$BR" /MIR @X | Out-Null
    Get-ChildItem "$R\$BR" -Filter *.md -File | ForEach-Object { $s = [IO.File]::ReadAllText($_.FullName, [Text.Encoding]::UTF8); $n = $s -replace '<adb-serial>', '<adb-serial>'; if ($n -ne $s) { [IO.File]::WriteAllText($_.FullName, $n, $utf8) } }
  }
  [IO.File]::WriteAllText("$R\.gitignore", "platform/android/app/build/`nplatform/android/.gradle/`nplatform/android/local.properties`n**/assets/www/`ndist/`ndist-modern/`ndist-legacy/`n.babelcache/`nnode_modules/`n*.apk`n*.msi`n*.appx`n*.appxbundle`n*.pfx`n*.jks`nbin/`nobj/`n.~lock*`n~`$*`n", $utf8)
  $big = Get-ChildItem $R -Recurse -File -Force | Where-Object { $_.FullName -notmatch '\\\.git\\' -and $_.Length -gt 95MB }
  if ($big) { Say "DỪNG: tệp > 95 MB không đưa lên git được:"; $big | ForEach-Object { "  $($_.FullName) $($_.Length)" }; exit 2 }
  Get-ChildItem $R -Recurse -File -Force -Include '.~lock*', '~$*' | Where-Object { $_.FullName -notmatch '\\\.git\\' } | Remove-Item -Force -EA SilentlyContinue   # tệp khóa của Office/LibreOffice
  & $git -C $R add -A 2>&1 | Out-Null
  $st = @(& $git -C $R status --porcelain); Say ("mã nguồn: {0} tệp thay đổi" -f $st.Count)
  $mf = "$env:TEMP\yomi_commit_msg.txt"
  [IO.File]::WriteAllText($mf, "Yomi-Office Open Source v$VER`n`nA.I web tự gửi câu hỏi; Excel outline (+/-), broadcast mảng #N/A, thẻ ENTITY; PowerPoint hoạt hình nhấn mạnh/thoát/chuyển động & roundRect; sửa lỗi bộ cài 1603; Android 9 APK + Windows (Win7-8.1/Win10-11/Universal × Setup/.msi/portable, .appxbundle)`n`nCo-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`nClaude-Session: https://claude.ai/code/session_01PnzRAt79PNs1gDLqPUTpeo", $utf8)
  if ($DryRun) { Say 'DryRun: không commit/push'; $st | Select-Object -First 20; if ($dryR -and (Test-Path $dryR)) { Remove-Item $dryR -Recurse -Force -EA SilentlyContinue } }
  else {
    if ($st.Count) { & $git -C $R commit -q -F $mf 2>&1 | Out-String | Write-Output }
    $p = (& $git -C $R push origin HEAD 2>&1) -join ' '; Say "push: $p"
    Say ("HEAD: " + (& $git -C $R log --oneline -1))
  }
  Remove-Item $mf -EA SilentlyContinue
}
if ($DryRun -or $SkipAssets) { Say 'XONG (không tải bộ cài)'; exit 0 }

# ---------- token từ Git Credential Manager (không in ra)
$cred = "protocol=https`nhost=github.com`n`n" | & $git credential fill 2>$null
$tok = (($cred | Where-Object { $_ -like 'password=*' }) -replace '^password=', '')
if (-not $tok) { Say 'DỪNG: không lấy được thông tin đăng nhập GitHub từ Git Credential Manager'; exit 3 }
$hdr = "$env:TEMP\yomi_gh_hdr_$PID.txt"
[IO.File]::WriteAllText($hdr, "Authorization: Bearer $tok`r`nAccept: application/vnd.github+json`r`nX-GitHub-Api-Version: 2022-11-28`r`nUser-Agent: YomiOfficePublisher`r`n", (New-Object Text.UTF8Encoding($false)))
$H = @{ Authorization = "Bearer $tok"; Accept = 'application/vnd.github+json'; 'User-Agent' = 'YomiOfficePublisher' }
$API = "https://api.github.com/repos/$OWNER/$REPO"
try {
  $me = Invoke-RestMethod "https://api.github.com/user" -Headers $H; Say "đăng nhập GitHub: $($me.login)"
  $rel = $null; try { $rel = Invoke-RestMethod "$API/releases/tags/$TAG" -Headers $H } catch {}
  $body = [IO.File]::ReadAllText("$PROJ\RELEASE_NOTES_v$VER.md", [Text.Encoding]::UTF8)
  if (-not $rel) {
    $req = @{ tag_name = $TAG; target_commitish = 'main'; name = "Yomi-Office Open Source $TAG"; body = $body; draft = $false; prerelease = $false; make_latest = 'true' } | ConvertTo-Json -Depth 4
    $rel = Invoke-RestMethod "$API/releases" -Method Post -Headers $H -Body ([Text.Encoding]::UTF8.GetBytes($req)) -ContentType 'application/json; charset=utf-8'
    Say "đã tạo Release $TAG (id $($rel.id))"
  } else { Say "Release $TAG đã có (id $($rel.id)) — tải bổ sung tệp còn thiếu"
    try { $up = @{ body = $body } | ConvertTo-Json -Depth 3; Invoke-RestMethod "$API/releases/$($rel.id)" -Method Patch -Headers $H -Body ([Text.Encoding]::UTF8.GetBytes($up)) -ContentType 'application/json; charset=utf-8' | Out-Null; Say 'đã cập nhật nội dung Release theo RELEASE_NOTES' } catch { Say "không cập nhật được nội dung Release: $($_.Exception.Message)" } }
  $have = @{}; (Invoke-RestMethod "$API/releases/$($rel.id)/assets?per_page=100" -Headers $H) | ForEach-Object { $have[$_.name] = $_ }
  $i = 0
  foreach ($a in $assets) {
    $i++
    $same = $have[$a.Name] -and $have[$a.Name].size -eq $a.Length -and $have[$a.Name].state -eq 'uploaded'
    if ($same -and $have[$a.Name].digest) { $same = ($have[$a.Name].digest -eq ('sha256:' + (Get-FileHash $a.FullName -Algorithm SHA256).Hash.ToLower())) }
    if ($same) { Say ("[{0}/{1}] đã có  {2}" -f $i, $assets.Count, $a.Name); continue }
    if ($have[$a.Name]) { Invoke-RestMethod "$API/releases/assets/$($have[$a.Name].id)" -Method Delete -Headers $H | Out-Null }
    $t0 = Get-Date
    $url = "https://uploads.github.com/repos/$OWNER/$REPO/releases/$($rel.id)/assets?name=" + [uri]::EscapeDataString($a.Name)
    $res = & $curl -sS --retry 3 --retry-delay 5 -X POST -H "@$hdr" -H 'Content-Type: application/octet-stream' --data-binary "@$($a.FullName)" $url 2>&1
    $ok = ($res -join '') -match '"state"\s*:\s*"uploaded"'
    Say ("[{0}/{1}] {2} {3}  {4:n1} MB  {5:n0}s" -f $i, $assets.Count, $(if ($ok) { 'ĐÃ TẢI LÊN' } else { 'LỖI' }), $a.Name, ($a.Length / 1MB), ((Get-Date) - $t0).TotalSeconds)
    if (-not $ok) { Say ("   " + (($res -join ' ') -replace 'gh[pousr]_[A-Za-z0-9]+', '***').Substring(0, [math]::Min(300, ($res -join ' ').Length))) }
  }
  # ---------- GitHub Pages (Trang chủ + Chính sách quyền riêng tư từ /docs)
  try { Invoke-RestMethod "$API/pages" -Headers $H | Out-Null; Say 'GitHub Pages: đã bật' }
  catch { try { $pg = @{ source = @{ branch = 'main'; path = '/docs' } } | ConvertTo-Json; Invoke-RestMethod "$API/pages" -Method Post -Headers $H -Body $pg -ContentType 'application/json' | Out-Null; Say 'GitHub Pages: vừa bật (main /docs)' } catch { Say "GitHub Pages: không bật được — $($_.Exception.Message)" } }
  # ---------- kiểm tra lại: so sánh tên + dung lượng
  $online = Invoke-RestMethod "$API/releases/$($rel.id)/assets?per_page=100" -Headers $H
  $miss = 0; Say '--- KIỂM TRA RELEASE ---'
  foreach ($a in $assets) { $o = $online | Where-Object { $_.name -eq $a.Name }
    $okk = $o -and $o.size -eq $a.Length -and $o.state -eq 'uploaded'; if (-not $okk) { $miss++ }
    Say ("{0}  {1,-70} {2,8:n1} MB" -f $(if ($okk) { 'OK  ' } else { 'THIẾU' }), $a.Name, ($a.Length / 1MB)) }
  Say ("Release {0}: {1}/{2} tệp đầy đủ — {3}" -f $TAG, ($assets.Count - $miss), $assets.Count, $rel.html_url)
  $lt = Invoke-RestMethod "$API/releases/latest" -Headers $H; Say "releases/latest = $($lt.tag_name)"
} finally { Remove-Item $hdr -Force -EA SilentlyContinue; $tok = $null; $H = $null }
Say 'XONG'
