$V = Split-Path -Parent $PSScriptRoot
$e=$null;$t=$null;[void][System.Management.Automation.Language.Parser]::ParseFile("$V\publish\publish_v019.ps1",[ref]$t,[ref]$e)
"parse errors: " + $e.Count; $e | % { $_.Message + " @" + $_.Extent.StartLineNumber }
