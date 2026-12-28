# Stops the assistant of Claude x Databricks, the local program that the pane in Excel talks to. Excel starts it again when needed.
# One that waits until an update is over stays: hold() in server\update.py.
$main = Join-Path (Split-Path $PSScriptRoot) 'server\main.py'
$waits = @(Get-ChildItem -LiteralPath (Join-Path (Split-Path $PSScriptRoot) '.update\hold') -ErrorAction SilentlyContinue | ForEach-Object Name)
$found = @(Get-CimInstance Win32_Process -Filter "Name like 'python%'" | Where-Object { $_.CommandLine -and $_.CommandLine.Contains($main) -and "$($_.ProcessId)" -notin $waits })
$found | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
if ($found) { Start-Sleep -Seconds 1 }  # until its port is free
