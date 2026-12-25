# Press a ribbon button (or any named button) of a real Excel window without mouse or screen: works while the PC is locked. Tests only.
#   powershell -File test/press.ps1 "Book1" "Claude"      the name of a button, or of a group: then its first button
param([string]$Window, [string]$Button, [int]$Wait = 20)
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$A = [System.Windows.Automation.AutomationElement]; $T = [System.Windows.Automation.TreeScope]
$named = New-Object System.Windows.Automation.PropertyCondition($A::NameProperty, $Button)
$works = New-Object System.Windows.Automation.PropertyCondition($A::IsInvokePatternAvailableProperty, $true)
$end = (Get-Date).AddSeconds($Wait)
while ((Get-Date) -lt $end) {
  $wins = $A::RootElement.FindAll($T::Children, (New-Object System.Windows.Automation.PropertyCondition($A::ClassNameProperty, 'XLMAIN')))
  foreach ($w in $wins) {
    if ($w.Current.Name -notlike "*$Window*") { continue }
    foreach ($b in $w.FindAll($T::Descendants, $named)) {
      $part = $b.FindFirst($T::Subtree, $works)
      if ($part) { $part.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke(); "pressed '$Button' in $($w.Current.Name)"; exit 0 }
      $seen = "found '$Button' ($($b.Current.ControlType.ProgrammaticName)) but it cannot be pressed"
    }
    if ($seen) { $seen; exit 2 }
  }
  Start-Sleep -Milliseconds 500
}
"not found: '$Button'. Windows: " + (($wins | ForEach-Object { $_.Current.Name }) -join ' | '); exit 1
