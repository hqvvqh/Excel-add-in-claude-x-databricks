# Stops the assistant of Claude x Databricks, the local program that the pane in Excel talks to. Excel starts it again when needed.
$main = Join-Path (Split-Path $PSScriptRoot) 'server\main.py'
$found = @(Get-CimInstance Win32_Process -Filter "Name like 'python%'" | Where-Object { $_.CommandLine -and $_.CommandLine.Contains($main) })
$found | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
if ($found) { Start-Sleep -Seconds 1 }  # until its port is free
