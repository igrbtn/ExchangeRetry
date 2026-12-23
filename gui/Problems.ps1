<#
.SYNOPSIS
    The window with the problems of the open tab.
.NOTES
    Version: 0.11.0
#>

function Show-ProblemsWindow {
    <#
    .SYNOPSIS
        Open the window and wait until it is closed. Only from a click, on the badge or on the
        icon of a table: from there jobs are polled and tabs refreshed on (docs/gui-wpf.md, 4.3), and the entries
        follow what the tab reports meanwhile.
    #>
    [CmdletBinding()]
    param()

    if ($script:App.Closing -or $script:App.Ui.Problems) { return }
    $path = Join-Path $script:App.XamlRoot 'Problems.xaml'
    $window = Import-Xaml -Path $path
    # The theme of the main window, not a second copy of it
    foreach ($theme in $script:App.Window.Resources.MergedDictionaries) { $window.Resources.MergedDictionaries.Add($theme) }
    $window.Owner = $script:App.Window
    $script:App.Ui.Problems = Get-XamlElement -Root $window -Path $path
    # Escape closes it as well (IsCancel)
    $script:App.Ui.Problems.BtnCopy.Add_Click({ Copy-ShownProblems })
    try {
        Show-ShellProblems
        [void]$window.ShowDialog()
    } finally { $script:App.Ui.Problems = $null }
}

function Show-ProblemsView {
    # A view of Get-ProblemsView
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View)
    $ui = $script:App.Ui.Problems
    # The same again: nothing moves under the eyes of who is reading
    if ($ui.Page.DataContext -and $ui.Page.DataContext.Text -ceq $View.Text) { return }
    $ui.Page.DataContext = $View
    $ui.BtnCopy.IsEnabled = $View.Count -gt 0
    $ui.LblCopied.Text = ''
}

function Copy-ShownProblems {
    # The outcome is said here: the status line is behind this window
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Problems
    try {
        Set-ClipboardText -Text $ui.Page.DataContext.Text
        $ui.LblCopied.Text = 'Copied'
    } catch { $ui.LblCopied.Text = "Copy error: $_" }
}
