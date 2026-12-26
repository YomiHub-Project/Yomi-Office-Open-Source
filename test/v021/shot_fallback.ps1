param([string]$Exe,[string]$File,[string]$Out,[int]$Max=110,[int]$Wait=22)
Add-Type -AssemblyName System.Drawing
Add-Type 'using System;using System.Runtime.InteropServices;public class W{[DllImport("user32.dll")]public static extern bool PrintWindow(IntPtr h,IntPtr d,uint f);[DllImport("user32.dll")]public static extern bool GetWindowRect(IntPtr h,out R r);public struct R{public int l,t,r,b;}}'
$env:OOS_LOK_LOAD_TIMEOUT=$null; $t=Get-Date; $before=@(Get-Process OfficeOpenSource -EA SilentlyContinue | % Id)
Start-Process $Exe -ArgumentList "`"$File`"" | Out-Null; $w=$null
while(((Get-Date)-$t).TotalSeconds -lt $Max){ $w=Get-Process OfficeOpenSource -EA SilentlyContinue | ? { $before -notcontains $_.Id -and $_.MainWindowTitle -match 'Yomi-Office Open Source' -and $_.MainWindowTitle -notmatch 'Đang mở' } | select -First 1; if($w){break}; Start-Sleep 1 }
"cua so sau {0:N0}s: {1}" -f ((Get-Date)-$t).TotalSeconds,$(if($w){'co'}else{'khong'})
if($w){ Start-Sleep $Wait; $w.Refresh(); $r=New-Object W+R; [void][W]::GetWindowRect($w.MainWindowHandle,[ref]$r); $b=New-Object Drawing.Bitmap ($r.r-$r.l),($r.b-$r.t); $g=[Drawing.Graphics]::FromImage($b); $h=$g.GetHdc(); [void][W]::PrintWindow($w.MainWindowHandle,$h,2); $g.ReleaseHdc($h); $b.Save($Out) }
Get-Process OfficeOpenSource -EA SilentlyContinue | ? { $before -notcontains $_.Id } | Stop-Process -Force
