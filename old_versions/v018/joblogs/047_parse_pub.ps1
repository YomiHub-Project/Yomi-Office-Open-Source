$f = "$(Split-Path -Parent $PSScriptRoot)\publish\publish_v018.ps1"; $t = $null; $e = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$t, [ref]$e); "lỗi cú pháp: " + $e.Count; $e | ForEach-Object { "dòng $($_.Extent.StartLineNumber): $($_.Message)" }
