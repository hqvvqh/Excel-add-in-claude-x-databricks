# Takes Claude x Databricks out of Windows for the current user. Uninstall.cmd starts it.
. (Join-Path $PSScriptRoot 'excel.ps1')
if (Get-OpenExcel) { Write-Host 'Save your work and close Excel. Then this goes on by itself.' -ForegroundColor Yellow }
while ($open = Get-OpenExcel) { $open | Wait-Process -Timeout 30 -ErrorAction SilentlyContinue }  # Excel would write the add-in into its list again
Set-ExcelList
& (Join-Path $PSScriptRoot 'stop.ps1')
foreach ($place in 'Programs', 'Startup') { Remove-Item (Join-Path ([Environment]::GetFolderPath($place)) 'Claude x Databricks.lnk') -ErrorAction SilentlyContinue }
Remove-Item 'HKCU:\Software\Claude x Databricks', (Join-Path $env:LOCALAPPDATA 'Claude x Databricks') -Recurse -Force -ErrorAction SilentlyContinue  # where it is, and the browser data and log of the pane
Write-Host 'Removed from Excel and Windows. One step is left for you:' -ForegroundColor Green
Write-Host '  Delete this folder. It holds your settings and your Databricks sign-in:'
Write-Host "  $(Split-Path $PSScriptRoot)" -ForegroundColor Cyan
Write-Host 'Your workbooks stay as they are. Your chats stay in Claude Code.'
