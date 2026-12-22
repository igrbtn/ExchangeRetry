<#
.SYNOPSIS
    Dashboard tab: alerts, delivery, queues and connectors.
.DESCRIPTION
    Only subscriptions, the request and drawing. What the tab shows comes as one view
    from lib/Views.ps1 (Get-DashboardView, Get-DashboardEmptyView); Dashboard.xaml
    binds to its members, so drawing is one assignment.
.NOTES
    Version: 0.8.1
#>

function Initialize-DashboardTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Dashboard.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Dashboard = Get-XamlElement -Root $root -Path $path
    $script:App.Ui.Dashboard.BtnRefresh.Add_Click({ Update-DashboardTab })
    $script:App.Ui.Dashboard.GridRetry.Add_PreviewMouseWheel({ param($s, $e) Move-DashboardPage -Grid $s -Wheel $e })
    Show-DashboardView -View (Get-DashboardEmptyView -Text 'Not connected')
    # No Export: this tab has no table to save, neither had the old one
    Add-ShellTab -Title 'Dashboard' -Root $root -Actions @{
        Clear     = { param($text) Show-DashboardView -View (Get-DashboardEmptyView -Text $text) }
        Connected = { Update-DashboardTab }
        Auto      = { Update-DashboardTab }
        Refresh   = { Update-DashboardTab }
    }
}

function Show-DashboardView {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View)
    $ui = $script:App.Ui.Dashboard
    $ui.LblBusy.Visibility = 'Collapsed'
    $ui.Body.DataContext = $View
    if ($View.Status) { Set-ShellStatus $View.Status }
}

function Move-DashboardPage {
    # A table takes the wheel even when all its rows are visible, and the page under it would stand still
    [CmdletBinding()]
    param($Grid, $Wheel)
    if ($Grid.Template.FindName('DG_ScrollViewer', $Grid).ScrollableHeight -gt 0) { return }
    $page = $script:App.Ui.Dashboard.Page
    # 48 for a notch of 120, as WPF scrolls by default
    $page.ScrollToVerticalOffset($page.VerticalOffset - $Wheel.Delta * 0.4)
    $Wheel.Handled = $true
}

function Update-DashboardTab {
    # Read again. The figures on the screen stay until the answer is there: they carry their time
    [CmdletBinding()]
    param()

    if (-not $script:AppState.Connected) {
        Set-ShellStatus 'Dashboard: connect to a server first'
        return
    }
    Set-ShellStatus 'Refreshing dashboard...'
    $script:App.Ui.Dashboard.LblBusy.Visibility = 'Visible'
    $scope = Get-ShellScope
    try {
        $null = Start-Request -Request (New-DashboardRequest @scope) -OnComplete {
            param($result)
            try { Show-DashboardView -View (Get-DashboardView -Data (@($result) | Select-Object -First 1)) }
            catch { Show-DashboardFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-DashboardFailure -Reason "$err"
        }
    } catch {
        Show-DashboardFailure -Reason "$_"
    }
}

function Show-DashboardFailure {
    # Figures and alerts of an earlier refresh no longer describe the server (W2)
    [CmdletBinding()]
    param([string]$Reason)
    Show-DashboardView -View (Get-DashboardEmptyView -Text 'No data: the refresh failed' -Reason $Reason)
}
