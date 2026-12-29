# The add-in in Excel's own list (File > Options > Add-ins), for the setup and the uninstall. Excel keeps what has a tick there in the values
# OPEN, OPEN1, OPEN2 and so on, and loads it when it starts. It stops at the first number that is missing.
# Excel writes the list again when it closes, so a change that is made here while Excel is open gets lost.
$excelKey = 'HKCU:\Software\Microsoft\Office\16.0\Excel'

function Get-ExcelList {
    $options = Get-ItemProperty "$excelKey\Options" -ErrorAction SilentlyContinue
    for ($i = 0; $null -ne ($value = $options."OPEN$(if ($i) { $i })"); $i++) { "$value" }
}

function Set-ExcelList($xll) {  # puts it in the list, in place of the same add-in from another folder. Without $xll it takes the add-in out
    $old = @(Get-ExcelList)
    $new = @($old | Where-Object { $_ -notlike '*\Claude x Databricks.xll*' }) + @(if ($xll) { "/R `"$xll`"" })
    if (-not (Test-Path "$excelKey\Options")) { New-Item "$excelKey\Options" -Force | Out-Null }
    for ($i = 0; $i -lt [Math]::Max($old.Count, $new.Count); $i++) {
        $name = "OPEN$(if ($i) { $i })"
        if ($i -lt $new.Count) { Set-ItemProperty "$excelKey\Options" $name $new[$i] } else { Remove-ItemProperty "$excelKey\Options" $name }
    }
    foreach ($file in @((Get-Item "$excelKey\Add-in Manager" -ErrorAction SilentlyContinue).Property) -like '*\Claude x Databricks.xll') { Remove-ItemProperty "$excelKey\Add-in Manager" ([WildcardPattern]::Escape($file)) }  # the ones without a tick
}

function Get-OpenExcel {  # not the hidden ones that other programs use: nobody could close those
    $here = (Get-Process -Id $PID).SessionId
    Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $here -and $_.MainWindowHandle -ne 0 }
}

function Add-ToOpenExcel($xll) {  # the button appears at once. $false when Excel does not let us: a cell is being edited, a dialog is open, there is no workbook
    if (@(Get-Process EXCEL -ErrorAction SilentlyContinue).Count -ne 1) { return $false }  # we would reach only one of them, and the one that closes last writes the list
    $job = [powershell]::Create().AddScript({
        param($xll)
        $addin = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application').AddIns.Add($xll, $false)
        $addin.Installed = $true
        $addin.Installed
    }).AddArgument($xll)
    $wait = $job.BeginInvoke()
    try { $wait.AsyncWaitHandle.WaitOne(60000) -and [bool]$job.EndInvoke($wait)[0] } catch { $false }  # an Excel that calculates answers when it is ready
}
