# Is the add-in installed for this Windows user, and does its assistant answer? -Not: is it gone? Used by .github/workflows/test.yml
param([string]$root = (Split-Path $PSScriptRoot), [switch]$Not)
function Is($what, $ok) { if ([bool]$ok -eq $Not) { $script:bad = $true; "FAIL $what" } else { "ok   $what" } }
$link = Join-Path ([Environment]::GetFolderPath('Programs')) 'Claude x Databricks.lnk'
Is 'Start menu' (Test-Path $link)
Is 'folder in the registry' ((Get-ItemProperty 'HKCU:\Software\Claude x Databricks' -ErrorAction SilentlyContinue).Folder -eq $root)
$list = (Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options' -ErrorAction SilentlyContinue).OPEN
Is 'in the list of Excel' ($list -eq "/R `"$(Join-Path $root 'Claude x Databricks.xll')`"")
$page = try { (Invoke-WebRequest 'http://localhost:47831/' -UseBasicParsing -TimeoutSec 5).Content } catch { '' }
Is 'the assistant answers' $page.Contains('Claude x Databricks')
$who = Get-NetTCPConnection -LocalPort 47831 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1 | ForEach-Object { (Get-CimInstance Win32_Process -Filter "ProcessId = $($_.OwningProcess)").CommandLine }
Is 'it is the assistant of this folder' "$who".Contains((Join-Path $root 'server\main.py'))
if (-not $Not) {
    $to = (New-Object -ComObject Shell.Application).NameSpace((Split-Path $link)).ParseName((Split-Path $link -Leaf)).GetLink
    Is 'the shortcut starts the assistant' ((Test-Path $to.Path) -and $to.Arguments.Contains((Join-Path $root 'server\main.py')))
}
exit [int]($bad -eq $true)
