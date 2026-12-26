$f = "$(Split-Path -Parent $PSScriptRoot)\src\platform\build_v018_android.ps1"; $t = $null; $e = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$t, [ref]$e); "lỗi cú pháp: " + $e.Count; $e | ForEach-Object { "dòng $($_.Extent.StartLineNumber): $($_.Message)" }
