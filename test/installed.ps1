# Is the add-in installed for this Windows user, and does its assistant answer? -Not: is it gone? Used by .github/workflows/test.yml
param([string]$root = (Split-Path $PSScriptRoot), [switch]$Not)
function Is($what, $ok) { if ([bool]$ok -eq $Not) { $script:bad = $true; "FAIL $what" } else { "ok   $what" } }
$link = Join-Path ([Environment]::GetFolderPath('Programs')) 'Claude x Databricks.lnk'
Is 'Start menu' (Test-Path $link)
Is 'folder in the registry' ((Get-ItemProperty 'HKCU:\Software\Claude x Databricks' -ErrorAction SilentlyContinue).Folder -eq $root)
$page = try { (Invoke-WebRequest 'http://localhost:47831/' -UseBasicParsing -TimeoutSec 5).Content } catch { '' }
Is 'the assistant answers' $page.Contains('Claude x Databricks')
if (-not $Not) {
    $to = (New-Object -ComObject WScript.Shell).CreateShortcut($link)
    Is 'the shortcut starts the assistant' ((Test-Path $to.TargetPath) -and $to.Arguments.Contains((Join-Path $root 'server\main.py')))
}
exit [int]($bad -eq $true)
