# Takes Claude x Databricks out of Windows for the current user. Uninstall.cmd starts it.
& (Join-Path $PSScriptRoot 'stop.ps1')
foreach ($place in 'Programs', 'Startup') { Remove-Item (Join-Path ([Environment]::GetFolderPath($place)) 'Claude x Databricks.lnk') -ErrorAction SilentlyContinue }
Remove-Item 'HKCU:\Software\Claude x Databricks', (Join-Path $env:LOCALAPPDATA 'Claude x Databricks') -Recurse -Force -ErrorAction SilentlyContinue  # where it is, and the browser data and log of the pane
Write-Host 'Removed from Windows. Two steps are left for you:' -ForegroundColor Green
Write-Host '  1. In Excel: File > Options > Add-ins, click Go..., and untick Claude x Databricks.'
Write-Host '  2. Close Excel and delete this folder. It holds your settings and your Databricks sign-in:'
Write-Host "     $(Split-Path $PSScriptRoot)" -ForegroundColor Cyan
Write-Host 'Your workbooks stay as they are. Your chats stay in Claude Code.'
