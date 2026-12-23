<#
.SYNOPSIS
    A window of its own for a text or a table: message path, cross-server trace.
.NOTES
    Version: 0.10.0
#>

function Show-ResultWindow {
    <#
    .SYNOPSIS
        Open the window and go on: several of them may stay open beside the main window,
        which goes on working. Escape closes one, the main window takes all with it.
    .PARAMETER Text
        Shown unless -Table is given, also when that is empty.
    .PARAMETER State
        Text and Level of a line over the text or the table.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Title, [string]$Text, $Table, $State)

    if ($script:App.Closing) { return }
    $path = Join-Path $script:App.XamlRoot 'ResultWindow.xaml'
    $window = Import-Xaml -Path $path
    # The theme of the main window, not a second copy of it
    foreach ($theme in $script:App.Window.Resources.MergedDictionaries) { $window.Resources.MergedDictionaries.Add($theme) }
    $ui = Get-XamlElement -Root $window -Path $path
    Add-CellTip -Style $window.FindResource('CellText')
    $window.Title = $Title
    $window.Owner = $script:App.Window
    if ($State) {
        $ui.LblResult.Text = $State.Text
        $ui.LblResult.Tag = $State.Level
    } else { $ui.BoxResult.Visibility = 'Collapsed' }
    if ($PSBoundParameters.ContainsKey('Table')) {
        if ($null -ne $Table) { $ui.GridResult.ItemsSource = $Table.DefaultView }
        $ui.TxtResult.Visibility = 'Collapsed'
    } else {
        $ui.TxtResult.Text = $Text
        $ui.GridResult.Visibility = 'Collapsed'
    }
    $window.Add_PreviewKeyDown({ param($s, $e) if ("$($e.Key)" -eq 'Escape') { $e.Handled = $true; $s.Close() } })
    $window.Show()
}
