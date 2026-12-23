<#
.SYNOPSIS
    Dashboard tab: alerts, delivery, queues and connectors.
.DESCRIPTION
    Only subscriptions, the request and drawing. What the tab shows comes as one view
    from lib/Views.ps1 (Get-DashboardView, Get-DashboardEmptyView); Dashboard.xaml
    binds to its members, so drawing is one assignment.
.NOTES
    Version: 0.11.1
#>

function Initialize-DashboardTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Dashboard.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Dashboard = Get-XamlElement -Root $root -Path $path
    $script:App.Ui.Dashboard.BtnRefresh.Add_Click({ Update-DashboardTab })
    $script:App.Ui.Dashboard.GridRetry.Add_PreviewMouseWheel({ param($s, $e) Move-ShellPage -Page $script:App.Ui.Dashboard.Page -Grid $s -Wheel $e })
    $ui = $script:App.Ui.Dashboard
    Add-ProblemMark -Button $ui.MarkAlerts -Tab 'Dashboard' -Table 'Alerts'
    Add-ProblemMark -Button $ui.MarkDelivery -Tab 'Dashboard' -Table 'Delivery'
    Add-ProblemMark -Button $ui.MarkQueues -Tab 'Dashboard' -Table 'Queues'
    Add-ProblemMark -Button $ui.MarkConnectors -Tab 'Dashboard' -Table 'Connectors'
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
    Set-ShellProblem -Tab 'Dashboard' -Table 'Alerts' -State $View.States.Alerts
    Set-ShellProblem -Tab 'Dashboard' -Table 'Delivery' -State $View.States.Delivery
    Set-ShellProblem -Tab 'Dashboard' -Table 'Queues' -State $View.States.Queues
    Set-ShellProblem -Tab 'Dashboard' -Table 'Connectors' -State $View.States.Connectors
    if ($View.Status) { Set-ShellReadStatus -Text $View.Status -Tab 'Dashboard' }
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
    $busy = $script:App.Ui.Dashboard.LblBusy
    # When this one cannot start, an earlier refresh still runs and its answer still comes
    $was = $busy.Visibility
    $busy.Visibility = 'Visible'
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
        $busy.Visibility = $was
    }
}

function Show-DashboardFailure {
    # Figures and alerts of an earlier refresh no longer describe the server (W2)
    [CmdletBinding()]
    param([string]$Reason)
    Show-DashboardView -View (Get-DashboardEmptyView -Reason $Reason)
}
