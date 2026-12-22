<#
.SYNOPSIS
    Message boxes of the window.
.NOTES
    Version: 0.8.0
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
