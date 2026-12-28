# Sets up Claude x Databricks for the current Windows user. No admin rights. Run it again after every update.
# Install.cmd starts it, in the window of window.ps1 or, with -Text, as plain text.
#   -StartWithWindows   also start the assistant at sign-in, so that the pane opens faster
#   -Window             window.ps1 reads the output: a line that starts with @ is meant for it
#   -InstallPython      the user has agreed to that in the window
param([switch]$StartWithWindows, [switch]$Text, [switch]$Window, [switch]$InstallPython)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$python = Join-Path $root '.venv\Scripts\python.exe'
$pythonw = Join-Path $root '.venv\Scripts\pythonw.exe'
$main = Join-Path $root 'server\main.py'
$url = 'http://localhost:47831/'

if ($Window) {
    [Console]::OutputEncoding = New-Object Text.UTF8Encoding $false  # for a folder with letters such as Vietnamese ones
    $env:PYTHONIOENCODING = 'utf-8'
}
$again = if ($Window) { 'click Try again' } else { 'double-click Install again' }

function Stop-Setup($text) {
    if ($Window) { Write-Host "@error $($text -replace '\r?\n', ' ')" } else { Write-Host "`n$text" -ForegroundColor Red }
    exit 1
}
trap { Stop-Setup "The setup stopped: $_" }

function Test-Python($exe) {
    # 3.11 to 3.15, 64-bit: for these all packages are ready to download
    $ErrorActionPreference = 'SilentlyContinue'  # the "python" that only opens the Microsoft Store complains here
    if (-not $exe -or -not (Test-Path $exe)) { return $false }
    & $exe -c 'import sys; sys.exit(not ((3, 11) <= sys.version_info[:2] <= (3, 15) and sys.maxsize > 2**32))' *> $null
    $LASTEXITCODE -eq 0
}
function Find-Python {
    $known = foreach ($hive in 'HKCU:', 'HKLM:') {
        Get-ChildItem "$hive\Software\Python\PythonCore" -ErrorAction SilentlyContinue |
          ForEach-Object { (Get-ItemProperty "$($_.PSPath)\InstallPath" -ErrorAction SilentlyContinue).ExecutablePath }
    }
    @($known) + @((Get-Command python.exe -All -ErrorAction SilentlyContinue).Source) | Where-Object { Test-Python $_ } | Select-Object -First 1
}

function Invoke-Program {  # in the window also its errors have to be in the output, line by line
    $ErrorActionPreference = 'Continue'
    $exe, $rest = $args
    try { if ($Window) { & $exe @rest 2>&1 | ForEach-Object { Write-Host "$_" } } else { & $exe @rest } }
    catch { Write-Host "$_"; $global:LASTEXITCODE = 1 }  # a policy of the company can forbid the program
}

function Get-Listener {  # the program that answers on the port of the assistant
    Get-NetTCPConnection -LocalPort 47831 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1 |
      ForEach-Object { Get-CimInstance Win32_Process -Filter "ProcessId = $($_.OwningProcess)" }
}

Write-Host '1/4  Python'
& (Join-Path $PSScriptRoot 'stop.ps1')  # an assistant that runs keeps its files locked
if (-not (Test-Python $python) -or -not (Test-Path (Join-Path $root '.venv\Scripts\pip.exe'))) {  # without pip: the setup was closed halfway
    $base = Find-Python
    if (-not $base) {
        Write-Host '     The assistant needs Python, a free program that is not on this computer yet.'
        $winget = Get-Command winget -ErrorAction SilentlyContinue
        if ($winget -and $Window -and -not $InstallPython) { Write-Host '@python'; exit 1 }  # the window asks, and starts this script again
        if ($winget -and ($InstallPython -or (Read-Host '     Install Python 3.13 now, for you only? Type Y and press Enter') -like 'y*')) {
            Write-Host '     Installing Python 3.13'
            winget install --id Python.Python.3.13 --exact --source winget --scope user --silent --accept-package-agreements --accept-source-agreements
            $base = Find-Python
        }
    }
    if (-not $base) {
        Start-Process 'https://www.python.org/downloads/windows/'
        Stop-Setup "Install Python 3.13 (64-bit) from the page that opens now, or from the app store of your company. Then $again."
    }
    if (Test-Path (Join-Path $root '.venv')) { Remove-Item (Join-Path $root '.venv') -Recurse -Force }  # from a Python that is gone
    & $base -m venv (Join-Path $root '.venv')
    if ($LASTEXITCODE) { Stop-Setup "Python could not make its folder in $root. Move the add-in to a folder of your own, for example $HOME\Claude x Databricks, then double-click Install there." }
}

Write-Host '2/4  Packages (the first time this takes 1 to 3 minutes)'
$needs = Join-Path $root 'server\requirements.txt'
$uv = Join-Path $root '.venv\Scripts\uv.exe'  # downloads the packages side by side: about 3 times as fast as pip
Invoke-Program $python -m pip install --disable-pip-version-check --retries 2 uv==0.14.0
if (-not $LASTEXITCODE) { Invoke-Program $uv pip install --no-cache --system-certs --python $python -r $needs }
if ($LASTEXITCODE) { Invoke-Program $python -m pip install --disable-pip-version-check --retries 2 -r $needs }  # pip knows the proxy and the package index that a company has set
if ($LASTEXITCODE) { Stop-Setup "The packages could not be installed. Check the internet connection, then $again." }

Write-Host '3/4  Excel and the Start menu'
$bits = 'x64'
$excel = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe' -ErrorAction SilentlyContinue).'(default)'
if ($excel -and (Test-Path $excel)) {
    $head = New-Object byte[] 1024
    $file = [IO.File]::OpenRead($excel); [void]$file.Read($head, 0, 1024); $file.Close()
    if ([BitConverter]::ToUInt16($head, [BitConverter]::ToInt32($head, 60) + 4) -eq 0x14c) { $bits = 'x86' }
} else { Write-Host "$(if ($Window) { '@note' } else { '    ' }) Excel for Windows was not found. The add-in does not work in Excel on the web." -ForegroundColor Yellow }
$xll = Join-Path $root $(if ($bits -eq 'x86') { 'addin\x86\Claude x Databricks.xll' } else { 'Claude x Databricks.xll' })
Get-ChildItem $root, (Join-Path $root 'addin\x64'), (Join-Path $root 'addin\x86') -File | Where-Object Extension -in '.xll', '.dll' | Unblock-File  # Excel refuses files that came from the internet
$key = 'HKCU:\Software\Claude x Databricks'
if (-not (Test-Path $key)) { New-Item $key | Out-Null }
Set-ItemProperty $key -Name Folder -Value $root  # for when Excel copied the .xll to its own folder
$shell = New-Object -ComObject Shell.Application  # WScript.Shell refuses a folder with letters that are not in the code page of Windows, e.g. Vietnamese
# Start menu: the assistant and Excel. Startup folder: only the assistant, without a window
$links = @(, @([Environment]::GetFolderPath('Programs'), "`"$main`" --open", 'Starts the assistant of Claude x Databricks and opens Excel'))
if ($StartWithWindows) { $links += , @([Environment]::GetFolderPath('Startup'), "`"$main`"", 'Keeps the assistant of Claude x Databricks ready') }
foreach ($l in $links) {
    $file = Join-Path $l[0] 'Claude x Databricks.lnk'
    [IO.File]::WriteAllBytes($file, [byte[]]@())  # it can only change a shortcut that is there
    $link = $shell.NameSpace($l[0]).ParseName('Claude x Databricks.lnk').GetLink
    $link.Path = $pythonw; $link.Arguments = $l[1]; $link.WorkingDirectory = $root; $link.Description = $l[2]
    $link.SetIconLocation((Join-Path $root 'pane\icons\app.ico'), 0)
    $link.Save($file)
}

Write-Host '4/4  Starting the assistant'
$other = Get-Listener  # stop.ps1 only stops the assistant of this folder. One of another folder would go on answering, with its old version
if ($other) {
    if ("$($other.CommandLine)" -notlike '*server\main.py*') { Stop-Setup "Another program uses port 47831, which the assistant needs: $($other.Name). Close it, then $again." }
    Stop-Process -Id $other.ProcessId -Force
    Start-Sleep -Seconds 1  # until its port is free
}
Start-Process $pythonw -ArgumentList "`"$main`"" -WorkingDirectory $root
$ok = $false
foreach ($i in 1..60) {
    Start-Sleep -Milliseconds 700
    try { $ok = (Invoke-WebRequest $url -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200 } catch { $why = $_.Exception.Message }
    if ($ok) { break }
}
if (-not $ok) { Stop-Setup "The assistant did not answer. $why`nThe reason may be in $(Join-Path $root 'server.log')." }

$now = Get-Listener
if ($now -and -not "$($now.CommandLine)".Contains($main)) { Stop-Setup "The assistant of another folder started again and answers instead of this one. Close Excel, then $again." }

$added = @((Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options' -ErrorAction SilentlyContinue).PSObject.Properties | Where-Object { $_.Name -like 'OPEN*' -and "$($_.Value)" -like '*Claude x Databricks.xll*' })
$others = @($added | Where-Object { -not "$($_.Value)".Contains($xll) })
if ($Window) { Write-Host "@done $(if ($others) { 'other' } elseif ($added) { 'added' } else { 'new' }) $xll"; return }
Write-Host ''
if ($added -and -not $others) { Write-Host 'Done. Close Excel if it is open, and open it again: "Claude x Databricks" is on the Home tab.' -ForegroundColor Green; return }
Write-Host 'Done. Now add it to Excel. You do this only once:' -ForegroundColor Green
if ($others) { Write-Host '  0. Excel still has this add-in from another folder. Untick that one in the list of step 1 first. If Excel asks to replace it or to delete it from the list, click Yes.' -ForegroundColor Yellow }
Write-Host '  1. In Excel: File > Options > Add-ins. At the bottom, next to "Excel Add-ins", click Go...'
Write-Host '  2. Click Browse..., paste this path and press Enter:'
Write-Host "     $xll" -ForegroundColor Cyan
Write-Host '  3. Click OK. "Claude x Databricks" is now on the Home tab, and stays there.'
try { Set-Clipboard $xll; Write-Host '     (The path is already copied: press Ctrl+V.)' } catch { }
