<#
.SYNOPSIS
    Message boxes of the window, the save dialog and the clipboard.
.NOTES
    Version: 0.11.3
#>

function Show-Message {
    <#
    .SYNOPSIS
        A message box with OK. It is posted: the caller goes on at once, and jobs are
        still polled while the box is open. Opened straight from a callback it would
        hold up the polling until the operator closes it (docs/gui-wpf.md, 4.3).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Text,
        [Parameter(Mandatory)][string]$Title,
        [ValidateSet('Information', 'Warning', 'Error')][string]$Icon = 'Information'
    )

    $box = [System.Action[object]] {
        param($m)
        if ($script:App.Closing) { return }
        [void][System.Windows.MessageBox]::Show($script:App.Window, $m.Text, $m.Title, 'OK', $m.Icon)
    }
    [void]$script:App.Window.Dispatcher.BeginInvoke($box, [object[]]@(@{ Text = $Text; Title = $Title; Icon = $Icon }))
}

function Confirm-Action {
    <#
    .SYNOPSIS
        Ask before an action. Returns whether the answer was Yes; Enter means No.
    .DESCRIPTION
        Only from the handler of a click: jobs are polled on while the box is open.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [switch]$Danger)

    $icon = if ($Danger) { 'Warning' } else { 'Question' }
    $answer = [System.Windows.MessageBox]::Show($script:App.Window, $Text, 'Confirm', 'YesNo', $icon, 'No')
    # Closed meanwhile (Ctrl+C in the console): nobody would see what became of it
    "$answer" -eq 'Yes' -and -not $script:App.Closing
}

function Get-SavePath {
    # File the operator chose, or nothing
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$DefaultName, [switch]$CsvOnly, [switch]$AsText)
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Filter = if ($AsText) { 'Text Files (*.txt)|*.txt|All Files (*.*)|*.*' } elseif ($CsvOnly) { 'CSV Files (*.csv)|*.csv' } else { 'CSV Files (*.csv)|*.csv|JSON Files (*.json)|*.json' }
    $dialog.FileName = "$DefaultName-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    if ($dialog.ShowDialog($script:App.Window)) { $dialog.FileName }
}

function Export-ShownData {
    <#
    .SYNOPSIS
        Ask for a file and write the data.
    .PARAMETER Columns
        Only these, in this order, as CSV.
    #>
    [CmdletBinding()]
    param([array]$Data = @(), [Parameter(Mandatory)][string]$DefaultName, [string[]]$Columns = @())
    if ($Data.Count -eq 0) {
        Show-Message -Text 'No data to export.' -Title 'Export'
        return
    }
    try {
        $path = Get-SavePath -DefaultName $DefaultName -CsvOnly:($Columns.Count -gt 0)
        if (-not $path) { return }
        $null = Export-ResultsToFile -Data $Data -FilePath $path -Format $(if ($path -match '\.json$' -and $Columns.Count -eq 0) { 'JSON' } else { 'CSV' }) -Columns $Columns
        Set-ShellStatus "Exported to $path"
    } catch { Set-ShellStatus "Export error: $_" }
}

function Save-ShownText {
    # Ask for a file and write a text
    [CmdletBinding()]
    param([string]$Text, [Parameter(Mandatory)][string]$DefaultName)
    if (-not $Text) {
        Show-Message -Text 'No report to save.' -Title 'Save'
        return
    }
    try {
        $path = Get-SavePath -DefaultName $DefaultName -AsText
        if (-not $path) { return }
        Set-Content -LiteralPath $path -Value $Text -Encoding UTF8 -ErrorAction Stop
        Set-ShellStatus "Report saved to $path"
    } catch { Set-ShellStatus "Save error: $_" }
}

function Get-OpenPath {
    # Text file the operator chose, or nothing
    [CmdletBinding()]
    param()
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Filter = 'Text Files (*.txt)|*.txt|All Files (*.*)|*.*'
    if ($dialog.ShowDialog($script:App.Window)) { $dialog.FileName }
}

function Get-FolderPath {
    # Folder the operator chose, or nothing. WPF of .NET Framework has no such dialog
    [CmdletBinding()]
    param([string]$Start)
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    # Without a start a share can only be reached by hand, folder by folder
    if ($Start) { $dialog.SelectedPath = $Start }
    # Without an owner it may open behind the window
    $owner = New-Object System.Windows.Forms.NativeWindow
    $owner.AssignHandle((New-Object System.Windows.Interop.WindowInteropHelper $script:App.Window).Handle)
    try { if ("$($dialog.ShowDialog($owner))" -eq 'OK') { $dialog.SelectedPath } }
    finally { $owner.ReleaseHandle(); $dialog.Dispose() }
}

function Set-ClipboardText {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    # SetText fails while another program holds the clipboard, this one tries again
    [System.Windows.Clipboard]::SetDataObject($Text, $true)
}

function Copy-GridValue {
    # One column of the selected rows, a line each
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid, [Parameter(Mandatory)][string]$Column)
    $values = @(foreach ($row in Get-SelectedRow -Grid $Grid) { if ("$($row[$Column])") { "$($row[$Column])" } })
    if ($values.Count -eq 0) { Set-ShellStatus "Nothing to copy: no $Column"; return }
    try {
        Set-ClipboardText -Text ($values -join "`r`n")
        Set-ShellStatus "Copied: $($values[0])$(if ($values.Count -gt 1) { " and $($values.Count - 1) more" })"
    } catch { Set-ShellStatus "Copy error: $_" }
}
