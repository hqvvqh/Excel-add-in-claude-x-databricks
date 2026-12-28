# The window that Install.cmd opens. It runs install.ps1 -Window, reads its output and shows how far it is.
param([switch]$StartWithWindows)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
trap {  # no window possible on this computer: the plain text does the same
    if ($run.process) { taskkill /T /F /PID $run.process.Id | Out-Null }
    Start-Process (Join-Path $root 'Install.cmd') "-Text $(if ($StartWithWindows) { '-StartWithWindows' })"
    exit 1
}
Add-Type -AssemblyName PresentationFramework
$Host.UI.RawUI.WindowTitle = 'Works for the setup window'  # the minimized console in the taskbar

$one = New-Object Threading.Mutex $false, 'Claude x Databricks setup'
$first = try { $one.WaitOne(0) } catch { $true }  # an error: the other window was ended by force
if (-not $first) { [void][Windows.MessageBox]::Show('The setup is already open. Look for its window in the taskbar.', 'Excel Add-in: Claude x Databricks'); exit }

$window = [Windows.Markup.XamlReader]::Parse(@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Excel Add-in: Claude x Databricks" Width="540" SizeToContent="Height" ResizeMode="CanMinimize" WindowStartupLocation="CenterScreen"
        Background="#FAF9F5" Foreground="#141413" FontFamily="Segoe UI" FontSize="14" UseLayoutRounding="True">
  <Window.TaskbarItemInfo><TaskbarItemInfo/></Window.TaskbarItemInfo>
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#DEDBD0"/><Setter Property="Foreground" Value="#141413"/>
      <Setter Property="Padding" Value="16,7"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="Face" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="8" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Face" Property="Opacity" Value="0.85"/></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Face" Property="BorderBrush" Value="#141413"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
  </Window.Resources>
  <StackPanel Margin="28,22,28,24">
    <TextBlock x:Name="Head" FontFamily="Georgia" FontSize="22" TextWrapping="Wrap"/>
    <TextBlock x:Name="Text" Foreground="#4A4945" Margin="0,8,0,0" TextWrapping="Wrap" LineHeight="21"/>
    <StackPanel x:Name="Work" Margin="0,18,0,0">
      <StackPanel x:Name="Steps"/>
      <ProgressBar x:Name="Bar" Height="8" Margin="0,16,0,8" Maximum="100" AutomationProperties.Name="Progress of the setup">
        <ProgressBar.Template><ControlTemplate TargetType="ProgressBar">
          <Grid><Border x:Name="PART_Track" Background="#E8E5DA" CornerRadius="4"/><Border x:Name="PART_Indicator" Background="#C6613F" CornerRadius="4" HorizontalAlignment="Left"/></Grid>
        </ControlTemplate></ProgressBar.Template>
      </ProgressBar>
      <DockPanel><TextBlock x:Name="Clock" DockPanel.Dock="Right" Foreground="#6E6C65"/><TextBlock x:Name="Note" Foreground="#6E6C65" TextTrimming="CharacterEllipsis"/></DockPanel>
    </StackPanel>
    <Border x:Name="Trouble" Background="#F9E8E4" CornerRadius="8" Padding="14,11" Margin="0,16,0,0"><TextBlock x:Name="Reason" Foreground="#A33A2C" TextWrapping="Wrap" LineHeight="21"/></Border>
    <StackPanel x:Name="Todo" Margin="0,14,0,0">
      <TextBlock x:Name="Old" TextWrapping="Wrap" LineHeight="21" Margin="0,0,0,10" Foreground="#A84B2B">Excel still has this add-in from another folder. Untick that one first, in the list of step 1. If Excel asks to replace it or to delete it from the list, click Yes.</TextBlock>
      <TextBlock TextWrapping="Wrap" LineHeight="21" Margin="0,0,0,10">1.  In Excel: <Bold>File &gt; Options &gt; Add-ins</Bold>. At the bottom, next to Excel Add-ins, click <Bold>Go...</Bold></TextBlock>
      <TextBlock TextWrapping="Wrap" LineHeight="21">2.  Click <Bold>Browse...</Bold>, press <Bold>Ctrl+V</Bold> and then <Bold>Enter</Bold>. This path is already copied:</TextBlock>
      <DockPanel Margin="20,6,0,10"><Button x:Name="Copy" DockPanel.Dock="Right" Padding="12,5">Copy again</Button>
        <TextBox x:Name="Path" IsReadOnly="True" Background="#F0EEE6" BorderThickness="0" Padding="8,6" FontSize="12.5" VerticalContentAlignment="Center"/></DockPanel>
      <TextBlock TextWrapping="Wrap" LineHeight="21">3.  Click <Bold>OK</Bold>. Claude x Databricks is now on the <Bold>Home</Bold> tab, and stays there.</TextBlock>
    </StackPanel>
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,20,0,0">
      <Button x:Name="Other"/><Button x:Name="Main" Background="#C6613F" BorderBrush="#C6613F" Foreground="#FFFFFF"/>
    </StackPanel>
  </StackPanel>
</Window>
'@)
$ui = @{}
foreach ($name in 'Head', 'Text', 'Work', 'Steps', 'Bar', 'Clock', 'Note', 'Trouble', 'Reason', 'Todo', 'Old', 'Copy', 'Path', 'Other', 'Main') { $ui[$name] = $window.FindName($name) }
$window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $root 'pane\icons\app.ico'))

# The steps of install.ps1. from: where the step starts on the bar. usual: how many seconds it takes
$steps = @(
    @{ name = 'Check this computer'; from = 0; usual = 12 }
    @{ name = 'Download the parts it needs'; from = 10; usual = 60 }
    @{ name = 'Set it up for Excel'; from = 78; usual = 3 }
    @{ name = 'Start the assistant'; from = 82; usual = 20 }
)
foreach ($s in $steps) {
    $s.line = New-Object Windows.Controls.TextBlock -Property @{ Margin = '0,3,0,3' }
    [void]$ui.Steps.Children.Add($s.line)
}
$log = Join-Path $env:LOCALAPPDATA 'Claude x Databricks\setup.log'
[void](New-Item (Split-Path $log) -ItemType Directory -Force)
$run = @{}      # the setup that runs now
$button = @{}   # what the two buttons do

function Set-Step($n, $mark) {  # $mark: the sign of step $n itself; the steps before it are done
    $run.step = $n
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $sign, $color = if ($i -lt $n) { [string][char]0x2713, '#4F6B3A' } elseif ($i -gt $n) { [string][char]0x25CB, '#8B897F' } elseif ($mark) { $mark, '#A33A2C' } else { [string][char]0x25CF, '#A84B2B' }
        $steps[$i].line.Text = "$sign   $($steps[$i].name)"
        $steps[$i].line.Foreground = if ($i -lt $n -and -not $mark) { '#4F6B3A' } else { $color }
        $steps[$i].line.FontWeight = if ($i -eq $n) { 'SemiBold' } else { 'Normal' }
    }
}

function Show-Page($head, $text, $parts, $main, $doMain, $other, $doOther) {
    $ui.Head.Text = $head; $ui.Text.Text = $text
    foreach ($p in 'Work', 'Trouble', 'Todo', 'Old') { $ui[$p].Visibility = if ($p -in $parts) { 'Visible' } else { 'Collapsed' } }
    $ui.Main.Content = $main; $ui.Main.Visibility = if ($main) { 'Visible' } else { 'Collapsed' }
    $ui.Other.Content = $other
    $button.main = $doMain; $button.other = $doOther
}

function Start-Setup([switch]$InstallPython) {
    $what = "-NoProfile -ExecutionPolicy Bypass -File `"$PSScriptRoot\install.ps1`" -Window"
    if ($StartWithWindows) { $what += ' -StartWithWindows' }
    if ($InstallPython) { $what += ' -InstallPython' }
    if ($run.reader) { $run.reader.Close() }
    $run.Clear()
    $run.at = 0.0; $run.mb = 0.0; $run.rest = ''; $run.clock = [Diagnostics.Stopwatch]::StartNew()
    $run.process = Start-Process powershell -ArgumentList $what -NoNewWindow -PassThru -RedirectStandardOutput $log
    $run.reader = New-Object IO.StreamReader (New-Object IO.FileStream $log, 'Open', 'Read', 'ReadWrite')
    Set-Step 0
    $ui.Note.Text = ''
    Show-Page 'Setting up Excel Add-in: Claude x Databricks' 'This usually takes 1 to 3 minutes. You can go on working: this window tells you when it is ready.' 'Work' $null $null 'Cancel' { $window.Close() }
    $window.TaskbarItemInfo.ProgressState = 'Normal'
}

function Show-Error($text) {
    Set-Step $run.step '!'
    $ui.Reason.Text = $text; $ui.Note.Text = ''
    $window.TaskbarItemInfo.ProgressState = 'Error'
    Show-Page 'The setup is not finished' 'Nothing in Excel has changed. You can try again as often as you like.' 'Work', 'Trouble' 'Try again' { Start-Setup } 'Show details' { Start-Process notepad "`"$log`"" }
}

function Copy-Path { try { [Windows.Clipboard]::SetText($ui.Path.Text) } catch { } }  # another program can hold the clipboard

function Open-Excel {
    try { Start-Process excel } catch { return }
    # the steps stay in sight, next to Excel
    $window.Topmost = $true
    $window.Left = [Windows.SystemParameters]::WorkArea.Right - $window.ActualWidth - 12
    $window.Top = [Windows.SystemParameters]::WorkArea.Bottom - $window.ActualHeight - 12
}

function Show-Done($kind, $xll) {
    $window.TaskbarItemInfo.ProgressState = 'None'
    $excel = if (-not $run.note) { 'Open Excel' }
    if ($kind -eq 'added') {
        Show-Page 'Excel Add-in: Claude x Databricks is ready' 'Close Excel if it is open, and open it again. Claude x Databricks is on the Home tab.' @() $excel { Open-Excel; $window.Close() } 'Close' { $window.Close() }
    } else {
        $ui.Path.Text = $xll; Copy-Path
        Show-Page 'Almost ready: add it to Excel' "You do this only once. $($run.note)" $(if ($kind -eq 'other') { 'Todo', 'Old' } else { 'Todo' }) $excel { Open-Excel } 'Close' { $window.Close() }
    }
    $window.WindowState = 'Normal'; [void]$window.Activate()
}

function Read-Line($line) {
    switch -Regex ($line) {
        '^([1-4])/4' { Set-Step ([int]$matches[1] - 1); $run.at = [Math]::Max($run.at, $steps[$run.step].from); $ui.Note.Text = '' }
        'Installing Python' { $ui.Note.Text = 'Installing Python. This can take 2 minutes.' }
        '^1/4' { $ui.Note.Text = 'Looking for Python' }
        '^2/4' { $ui.Note.Text = 'Getting ready to download' }
        '^Collecting (?!uv=)' { $run.part++; $ui.Note.Text = "Downloading part $($run.part) of about 50" }  # pip, when uv does not work here
        '^Installing collected packages: (?!uv$)' { $ui.Note.Text = 'Unpacking. This can take 2 minutes.' }
        '^\s*Downloading \S+ \(([\d.]+)MiB\)' { $run.mb += [double]::Parse($matches[1], [cultureinfo]::InvariantCulture); $run.base = $run.at }  # uv
        '^Prepared (\d+)' { $run.mb = 0; $ui.Note.Text = "Unpacking $($matches[1]) parts" }
        '^4/4' { $ui.Note.Text = 'The first start takes up to half a minute' }
        '^@note (.+)' { $run.note = $matches[1].Trim() }
        '^@error (.+)' { $run.end = $true; Show-Error $matches[1] }
        '^@done (\w+) (.+)' { $run.end = $true; Show-Done $matches[1] $matches[2] }
        '^@python' {
            $run.end = $true; $ui.Reason.Text = ''
            Show-Page 'One thing is missing: Python' 'The assistant runs on Python, a free program from python.org. Shall the setup install Python 3.13 now? It is only for you and needs no admin rights.' @() 'Install Python' { Start-Setup -InstallPython } 'Cancel' { $window.Close() }
        }
    }
}

# uv does not say how much it has downloaded, but Windows knows how much it has written. The answer takes a moment, so it is asked for in the background
$uv = [hashtable]::Synchronized(@{ written = 0.0 })
$watcher = [powershell]::Create().AddScript({
    param($uv, $of)
    while ($true) {
        $uv.written = (Get-CimInstance Win32_Process -Filter "Name = 'uv.exe'" | Where-Object { "$($_.ExecutablePath)".StartsWith($of) } | Measure-Object WriteTransferCount -Maximum).Maximum / 1MB
        Start-Sleep -Milliseconds 700
    }
}).AddArgument($uv).AddArgument($root)

function Update-Window {
    if (-not $run.process -or $run.end) { return }
    $ended = $run.process.HasExited  # before the last read, so that no line gets lost
    $lines = ($run.rest + $run.reader.ReadToEnd()) -split '\r?\n'
    $run.rest = $lines[-1]
    foreach ($line in $lines | Select-Object -SkipLast 1) { Read-Line $line; if ($run.end) { return } }
    if ($ended) { $run.end = $true; Show-Error 'The setup stopped before it was ready.'; return }

    $s = $steps[$run.step]
    $to = if ($run.step -lt 3) { $steps[$run.step + 1].from } else { 100 }
    if ($run.mb -and $uv.written) {
        $part = [Math]::Min($uv.written / ($run.mb * 3.7), 1)  # unpacked, the parts are 3.7 times as large
        $ui.Note.Text = 'Downloading: {0:n0} of {1:n0} MB' -f ($run.mb * $part), $run.mb
        $run.at += [Math]::Max($run.base + ($to - $run.base) * 0.85 * $part - $run.at, 0) * 0.15
    } else { $run.at += ($to - $run.at) * 0.1 / $s.usual }  # nothing to measure: slower and slower towards the next step
    $ui.Bar.Value = $run.at
    $window.TaskbarItemInfo.ProgressValue = $run.at / 100
    $ui.Clock.Text = '{0:n0}%   {1:m\:ss}' -f [Math]::Floor($run.at), $run.clock.Elapsed
}

$ui.Main.Add_Click({ & $button.main })
$ui.Other.Add_Click({ & $button.other })
$ui.Copy.Add_Click({ Copy-Path })
$timer = New-Object Windows.Threading.DispatcherTimer -Property @{ Interval = [TimeSpan]::FromMilliseconds(100) }
$timer.Add_Tick({ Update-Window })
$window.Add_ContentRendered({ $window.WindowState = 'Normal'; [void]$window.Activate(); [void]$watcher.BeginInvoke(); Start-Setup; $timer.Start() })
$window.Add_Closing({
    if ($run.end -or $run.process.HasExited) { return }
    $answer = [Windows.MessageBox]::Show($window, 'Stop the setup? You can start it again at any time.', $window.Title, 'YesNo', 'Question')
    if ($answer -ne 'Yes') { $_.Cancel = $true }
    elseif (-not $run.process.HasExited) { taskkill /T /F /PID $run.process.Id | Out-Null }
})
[void]$window.ShowDialog()
[Environment]::Exit(0)  # at once: $watcher would keep this program open
