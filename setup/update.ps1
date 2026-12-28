# Puts a new version of Claude x Databricks in place. The assistant has downloaded it into .update\new, and starts the script in there
# (server\update.py). .update\state.json tells the pane how far it is. When that file is gone, the user has cancelled the update.
# It can start again when the computer was switched off halfway: what is still in .update\new has not been put in place yet.
# The old version is kept in .update\old until the new one has answered. If it does not, the old one comes back.
param([Parameter(Mandatory)][string]$Root)
$ErrorActionPreference = 'Stop'
$new = (Get-ChildItem -LiteralPath (Join-Path $Root '.update\new') -Directory | Select-Object -First 1).FullName
$old = Join-Path $Root '.update\old'
$state = Join-Path $Root '.update\state.json'
$log = Join-Path $Root 'update.log'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false  # what install.ps1 -Window writes

$mutex = New-Object Threading.Mutex $false, 'Claude x Databricks update'
try { if (-not $mutex.WaitOne(0)) { exit } } catch [Threading.AbandonedMutexException] { }

function Write-Log($lines) { [IO.File]::AppendAllLines($log, [string[]]@($lines)) }
function Set-State($name, $why) {
    # Not in two steps with a second file: Windows refuses to replace this one while the assistant reads it. saved() in server\update.py reads again when it gets half of it
    [IO.File]::WriteAllText($state, (@{ state = $name; to = $now.to; excel = $now.excel; error = $why } | ConvertTo-Json))
}
function Test-Held {  # Excel locks the .xll and its files as long as it is open, and the assistant one of them as long as a pane is open
    foreach ($f in Get-ChildItem -LiteralPath $Root -Filter *.xll -File) { if (Test-Locked $f.FullName) { return $true } }
    foreach ($f in Get-ChildItem -LiteralPath (Join-Path $Root 'addin') -Recurse -File -ErrorAction SilentlyContinue) { if (Test-Locked $f.FullName) { return $true } }
    $false
}
function Test-Locked($file) { try { [IO.File]::Open($file, 'Open', 'ReadWrite', 'None').Close(); $false } catch { $true } }
function Move-Part($from, $to) {
    if (-not (Test-Path -LiteralPath $from)) { return }
    foreach ($i in 1..20) {  # a virus scanner can hold a file for a moment
        try { Move-Item -LiteralPath $from -Destination $to; return } catch { $why = $_; Start-Sleep -Milliseconds 500 }
    }
    throw $why
}
function Stop-Assistant { & (Join-Path $Root 'setup\stop.ps1') }
function Start-Setup {  # packages and assistant of the version that is in place now. Returns what went wrong
    $ErrorActionPreference = 'Continue'
    $env:CLAUDE_X_DATABRICKS_UPDATE = '1'  # this assistant may start: hold() in server\update.py
    $said = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Root 'setup\install.ps1') -Window 2>&1 | ForEach-Object { "$_" })
    Write-Log $said
    if ($said -match '^@done') { return '' }
    $why = @($said -match '^@error ')
    if ($why) { $why[-1].Substring(7) } else { 'The setup stopped without a reason.' }
}

$now = Get-Content -LiteralPath $state -Raw | ConvertFrom-Json
[IO.File]::WriteAllText($log, "$(Get-Date -Format s)  Update to $($now.to)`r`n")
while ($now.state -eq 'waiting' -and (Test-Held)) {
    Start-Sleep -Seconds 1
    if (-not (Test-Path -LiteralPath $state)) { exit }
    if (Test-Path -LiteralPath (Join-Path $Root '.update\now')) { break }  # "Update now" in the pane, which has that button only when Excel holds none of the new files
}
Set-State 'installing'
New-Item $old -ItemType Directory -Force | Out-Null
$list = Join-Path $Root '.update\parts.txt'
if (-not (Test-Path -LiteralPath $list)) {
    [IO.File]::WriteAllLines($list, [string[]]@(Get-ChildItem -LiteralPath $new -Force | Where-Object { $now.excel -or ($_.Name -ne 'addin' -and $_.Extension -ne '.xll') } | ForEach-Object Name))
}
$parts = [IO.File]::ReadAllLines($list)
try {
    Stop-Assistant
    foreach ($p in $parts) {
        if (-not (Test-Path -LiteralPath (Join-Path $new $p))) { continue }
        if (-not (Test-Path -LiteralPath (Join-Path $old $p))) { Move-Part (Join-Path $Root $p) (Join-Path $old $p) }
        Move-Part (Join-Path $new $p) (Join-Path $Root $p)
    }
    $why = Start-Setup
} catch { $why = "$_" }

if ($why) {
    Write-Log "Failed: $why", 'Going back to the old version'
    try {
        if (Test-Path -LiteralPath (Join-Path $Root 'setup\stop.ps1')) { Stop-Assistant }
        foreach ($p in $parts) {
            if (-not (Test-Path -LiteralPath (Join-Path $new $p))) { Move-Part (Join-Path $Root $p) (Join-Path $new $p) }
            Move-Part (Join-Path $old $p) (Join-Path $Root $p)
        }
        $again = Start-Setup
    } catch { $again = "$_" }
    if ($again) { Write-Log "Failed: $again"; $why = "$why The old version did not start either. Close Excel and double-click Install in the folder $Root." }
    Set-State 'failed' $why
} else {
    Set-State 'done'
    Remove-Item -LiteralPath $old, $list, (Join-Path $Root '.update\new') -Recurse -Force -ErrorAction SilentlyContinue
}
$mutex.ReleaseMutex()
