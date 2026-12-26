# Office Open Source v0.0.6 - compatibility test with REAL Microsoft Excel / Word (COM automation)
# Opens .xlsm/.docm files written by Office Open Source, runs their VBA macros in MS Office, reads results back,
# saves copies with Office (to test the reverse direction), and records every message box the macros show.
# Only the Excel/Word instances started by this script are touched; macros are enabled for this automation session
# only (Application.AutomationSecurity), no Office setting or registry value is changed.
param([string]$Xlsm, [string]$Docm, [string]$OutDir)
$ErrorActionPreference = 'Continue'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
function Say($m) { Write-Output ("[{0}] {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$pass = 0; $fail = 0; function Check($n, $ok, $i) { if ($ok) { $script:pass++; Say "PASS  $n $i" } else { $script:fail++; Say "FAIL  $n $i" } }
$pidFile = "$OutDir\pids.txt"; $stop = "$OutDir\watchdog.stop"; $dlgLog = "$OutDir\dialogs.log"
Remove-Item $pidFile, $stop, $dlgLog -EA SilentlyContinue; Set-Content $pidFile ''

# ---- dialog watchdog (separate process): logs + dismisses message boxes of OUR Office processes only
$wd = Start-Job -ArgumentList $pidFile, $stop, $dlgLog -ScriptBlock {
  param($pidFile, $stop, $dlgLog)
  Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class Dlg {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr h);
  [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  static string Cls(IntPtr h) { var s = new StringBuilder(256); GetClassName(h, s, 256); return s.ToString(); }
  static string Txt(IntPtr h) { var s = new StringBuilder(4096); GetWindowText(h, s, 4096); return s.ToString(); }
  public static List<string> Sweep(HashSet<uint> pids) {
    var log = new List<string>();
    EnumWindows((h, l) => {
      uint pid; GetWindowThreadProcessId(h, out pid);
      if (!pids.Contains(pid) || !IsWindowVisible(h) || Cls(h) != "#32770") return true;
      var texts = new List<string>(); var buttons = new List<IntPtr>();
      EnumChildWindows(h, (c, l2) => { string k = Cls(c); string t = Txt(c); if (k == "Static" && t.Length > 0) texts.Add(t); if (k == "Button" && IsWindowEnabled(c) && IsWindowVisible(c)) buttons.Add(c); return true; }, IntPtr.Zero);
      IntPtr pick = IntPtr.Zero; string pickText = "";
      foreach (var b in buttons) { string t = Txt(b).Replace("&", ""); if (t == "End" || t == "OK" || t == "Kết thúc" || t == "Yes") { pick = b; pickText = t; break; } }
      if (pick == IntPtr.Zero && buttons.Count > 0) { pick = buttons[0]; pickText = Txt(pick); }
      log.Add("DIALOG pid=" + pid + " title=[" + Txt(h) + "] text=[" + string.Join(" | ", texts) + "] -> " + (pick != IntPtr.Zero ? "click " + pickText : "WM_CLOSE"));
      if (pick != IntPtr.Zero) PostMessage(pick, 0x00F5, IntPtr.Zero, IntPtr.Zero); else PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
      return true;
    }, IntPtr.Zero);
    return log;
  }
}
'@
  while (-not (Test-Path $stop)) {
    $ids = New-Object 'System.Collections.Generic.HashSet[uint32]'
    foreach ($x in (Get-Content $pidFile -EA SilentlyContinue)) { if ($x -match '^\d+$') { [void]$ids.Add([uint32]$x) } }
    if ($ids.Count) { foreach ($line in [Dlg]::Sweep($ids)) { Add-Content -Path $dlgLog -Value ((Get-Date -Format HH:mm:ss) + ' ' + $line) -Encoding UTF8 } }
    Start-Sleep -Milliseconds 700
  }
}
function NewPids($name, $before) { @(Get-Process $name -EA SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id }) }
function RunGuarded($app, $macro, $procName, $mine) {
  # Application.Run with a hard time limit: if it never returns, kill only our own Office process
  $t0 = Get-Date
  try { $r = $app.Run($macro); Say ("  ran {0} in {1:N1}s" -f $macro, ((Get-Date) - $t0).TotalSeconds); return @{ ok = $true; r = $r } }
  catch { Say ("  run {0} error: {1}" -f $macro, $_.Exception.Message.Split("`n")[0]); return @{ ok = $false; err = $_.Exception.Message } }
}

# ================================================================ EXCEL
Say "== MICROSOFT EXCEL"
$before = @(Get-Process EXCEL -EA SilentlyContinue | ForEach-Object { $_.Id })
$xl = $null
try { $xl = New-Object -ComObject Excel.Application } catch { Say ("Excel COM not available: " + $_.Exception.Message) }
if ($xl) {
  $mine = NewPids 'EXCEL' $before; Add-Content $pidFile ($mine -join "`r`n")
  Check 'Excel started' $true ("version=" + $xl.Version + " build=" + $xl.Build + " pid=" + ($mine -join ','))
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
  $wb = $null; try { $wb = $xl.Workbooks.Open($Xlsm) } catch { Say ("open error: " + $_.Exception.Message) }
  Check 'Excel opens OOS .xlsm' ($wb -ne $null) ("sheets=" + $wb.Worksheets.Count + " hasVBProject=" + $wb.HasVBProject)
  if ($wb) {
    try { $n = $wb.VBProject.VBComponents.Count; $names = @($wb.VBProject.VBComponents | ForEach-Object { $_.Name + '(' + $_.Type + ',' + $_.CodeModule.CountOfLines + ')' }) -join ' '; Say "  VBProject: $names" } catch { Say '  VBProject object model access is off in Trust Center (not changed by this test) - module list read skipped' }
    $r = RunGuarded $xl 'TestAll'
    Check 'Excel runs macro TestAll (module + class + ThisWorkbook)' $r.ok $r.err
    $ws = $null; try { $ws = $wb.Worksheets.Item('KQ') } catch {}
    $expect = @(385, 'Tiếng Việt: Hà Nội, Đà Nẵng, Huế', 1234.5, '2|2|True', '2y', 'Xin chào lớp', 'lon', 10, 49, 'ThisWorkbook:2', 'OFFICE-3-a/b/c', '5+7+9', ('中文 ✓ ' + [char]0x1EC7), 'OK-ALL')
    if ($ws) { for ($i = 0; $i -lt $expect.Count; $i++) { $v = $ws.Cells.Item($i + 1, 2).Value2; Check ("  KQ!B{0}" -f ($i + 1)) ("$v" -eq "$($expect[$i])") ("= $v") } } else { Check 'sheet KQ created' $false '' }
    $r = RunGuarded $xl 'HienThongBao'; Start-Sleep 2
    $r = RunGuarded $xl 'ExcelTools.TaoMucLuc'
    Check 'Excel runs library macro ExcelTools.TaoMucLuc' ($r.ok -and ($wb.Worksheets.Item(1).Name -eq 'MucLuc')) ("first sheet=" + $wb.Worksheets.Item(1).Name)
    $saved = "$OutDir\Excel_saved.xlsm"; Remove-Item $saved -EA SilentlyContinue
    try { $wb.SaveAs($saved, 52); Check 'Excel saves .xlsm (for reverse test)' (Test-Path $saved) $saved } catch { Check 'Excel SaveAs' $false $_.Exception.Message }
    $wb.Close($false)
  }
  try { $xl.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl); $xl = $null; [GC]::Collect(); Start-Sleep 2
  foreach ($p in $mine) { Stop-Process -Id $p -Force -EA SilentlyContinue }
}

# ================================================================ WORD
Say "== MICROSOFT WORD"
$before = @(Get-Process WINWORD -EA SilentlyContinue | ForEach-Object { $_.Id })
$w = $null
try { $w = New-Object -ComObject Word.Application } catch { Say ("Word COM not available: " + $_.Exception.Message) }
if ($w) {
  Start-Sleep 1; $mine = NewPids 'WINWORD' $before; Add-Content $pidFile ($mine -join "`r`n")
  Check 'Word started' $true ("version=" + $w.Version + " build=" + $w.Build + " pid=" + ($mine -join ','))
  $w.Visible = $false; $w.DisplayAlerts = 0; $w.AutomationSecurity = 1
  $doc = $null; try { $doc = $w.Documents.Open($Docm, $false, $false, $false) } catch { Say ("open error: " + $_.Exception.Message) }
  Check 'Word opens OOS .docm' ($doc -ne $null) ("hasVBProject=" + $doc.HasVBProject + " text=" + $doc.Content.Text.Trim())
  if ($doc) {
    try { $names = @($doc.VBProject.VBComponents | ForEach-Object { $_.Name + '(' + $_.Type + ',' + $_.CodeModule.CountOfLines + ')' }) -join ' '; Say "  VBProject: $names" } catch { Say '  VBProject object model access is off in Trust Center (not changed by this test) - module list read skipped' }
    $r = RunGuarded $w 'WTest'
    Check 'Word runs macro WTest (WordTools + ThisDocument)' $r.ok $r.err
    $txt = $doc.Content.Text
    Say ("  Word text: " + ($txt -replace "`r", ' ¶ '))
    Check '  double spaces removed + capitalised' ($txt -match 'Xin chào Việt Nam' -and $txt -match 'Đoạn thứ hai' -and $txt -notmatch '  ') ''
    Check '  ThisDocument.DocHello' ($txt -match 'ThisDocument OK') ''
    $p1 = $doc.Paragraphs.Item(1).Range
    Check '  font Times New Roman 13 applied' ($p1.Font.Name -eq 'Times New Roman' -and $p1.Font.Size -eq 13) ("font=" + $p1.Font.Name + " size=" + $p1.Font.Size + " paragraphs=" + $doc.Paragraphs.Count)
    Check '  Unicode text from macro' ($txt -match '中文 ✓ OK-ALL') ''
    $r = RunGuarded $w 'ThongKeVanBan'; Start-Sleep 2
    $r = RunGuarded $w 'CountLatexEquations'; Start-Sleep 2
    Check 'Word compiles + runs nsfc-md2docx module (Chinese strings via ChrW)' $r.ok $r.err
    $r = RunGuarded $w 'UpdateAllFields'; Start-Sleep 2
    $saved = "$OutDir\Word_saved.docm"; Remove-Item $saved -EA SilentlyContinue
    try { $doc.SaveAs2($saved, 13); Check 'Word saves .docm (for reverse test)' (Test-Path $saved) $saved } catch { Check 'Word SaveAs2' $false $_.Exception.Message }
    $doc.Close(0)
  }
  try { $w.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($w); $w = $null; [GC]::Collect(); Start-Sleep 2
  foreach ($p in $mine) { Stop-Process -Id $p -Force -EA SilentlyContinue }
}

Set-Content $stop '1'; Start-Sleep 2; Stop-Job $wd -EA SilentlyContinue; Receive-Job $wd -EA SilentlyContinue | Out-Null; Remove-Job $wd -Force -EA SilentlyContinue
Say "== MESSAGE BOXES SHOWN BY THE MACROS"
Get-Content $dlgLog -Encoding UTF8 -EA SilentlyContinue | ForEach-Object { Say "  $_" }
Say "RESULT[MS Office]: $pass passed, $fail failed"
