<#
.SYNOPSIS
    Reports tab: five slices of the statistics and nine reports, chosen on the left.
.DESCRIPTION
    One job brings all slices, so going from one to another asks no server. Every report
    keeps its own last result: another choice never shows or saves a text under the name
    of the wrong report. The head says what a result was asked for and when it came.
.NOTES
    Version: 0.11.3
#>

function Initialize-ReportsTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Reports.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Reports = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    Add-CellTip -Style $root.FindResource('CellNumber')

    $ui = $script:App.Ui.Reports
    $script:App.Reports = @{
        # Slices by the name Get-StatisticsData gives them
        Grids      = @{ Sender = $ui.GridSender; Recipient = $ui.GridRecipient; Domain = $ui.GridDomain; Hourly = $ui.GridHourly; Connector = $ui.GridConnector }
        # Data, Info and State of the last statistics, or nothing
        Statistics = $null
        Loading    = $false
        # Text, Info and State of the last result by type of report
        Results    = @{}
        # Type whose answer is awaited: a second report drops the answer of the first
        Running    = ''
        # Index of the open line
        Line       = 1
        # Shown where there is no result
        Idle       = ''
    }

    foreach ($name in Get-StatisticsPeriodName) { [void]$ui.CmbPeriod.Items.Add($name) }
    $ui.CmbPeriod.SelectedItem = 'Last 24h'
    # 0 is the heading
    $ui.LstReports.SelectedIndex = $script:App.Reports.Line
    $ui.LstReports.Add_SelectionChanged({
        $list = $script:App.Ui.Reports.LstReports
        # Ctrl+click on the chosen line takes the choice away
        if ($list.SelectedIndex -lt 0) { $list.SelectedIndex = $script:App.Reports.Line; return }
        $script:App.Reports.Line = $list.SelectedIndex
        Show-ReportPage
    })
    $ui.BtnRun.Add_Click({ Start-ShownReport })
    $ui.BtnSave.Add_Click({ Save-ShownReport })

    # Of the open line, as the head: the five tables of the statistics are one read
    Add-ProblemMark -Button $ui.MarkReport -Tab 'Reports' -Table { $s = Get-ShownReport; if ($s.IsSlice) { 'Statistics' } else { "Report $($s.Name)" } }

    Clear-ReportsTab -Text 'Not connected'
    Add-ShellTab -Title 'Reports' -Root $root -Actions @{
        Clear   = { param($text) Clear-ReportsTab -Text $text }
        Refresh = { Start-ShownReport }
        Export  = { Save-ShownReport }
    }
}

function Clear-ReportsTab {
    # Another server, or none
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    $r = $script:App.Reports
    $r.Results = @{}
    $r.Running = ''
    $r.Idle = $Text
    Set-Statistics
}

function Get-ShownReport {
    # Name and Title of the chosen line, and whether it is a slice of the statistics
    [CmdletBinding()]
    param()
    $item = $script:App.Ui.Reports.LstReports.Items[$script:App.Reports.Line]
    [PSCustomObject]@{ Name = "$($item.Tag)"; Title = "$($item.Content)"; IsSlice = $script:App.Reports.Grids.ContainsKey("$($item.Tag)") }
}

function Get-StatisticsRow {
    # Rows of one slice as they were read
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name)
    if ($script:App.Reports.Statistics.Data) { $script:App.Reports.Statistics.Data.$Name | Where-Object { $null -ne $_ } }
}

function Show-ReportPage {
    # The right side for the chosen line
    [CmdletBinding()]
    param()
    $r = $script:App.Reports
    $ui = $script:App.Ui.Reports
    $shown = Get-ShownReport
    foreach ($name in $r.Grids.Keys) { $r.Grids[$name].Visibility = if ($name -eq $shown.Name) { 'Visible' } else { 'Collapsed' } }
    $ui.TxtReport.Visibility = if ($shown.IsSlice) { 'Collapsed' } else { 'Visible' }
    $ui.BoxPeriod.Visibility = if ($shown.IsSlice) { 'Visible' } else { 'Collapsed' }
    $ui.BtnRun.Content = if ($shown.IsSlice) { 'Load Statistics' } else { 'Run Report' }
    $ui.BtnSave.Content = if ($shown.IsSlice) { 'Export...' } else { 'Save to File...' }
    $ui.LblHint.Text = if ($shown.IsSlice) { 'One load brings all five tables' } else { Get-ReportPeriodNote -ReportType $shown.Name }
    $busy = if ($shown.IsSlice) { $r.Loading } else { $r.Running -eq $shown.Name }
    $ui.LblBusy.Visibility = if ($busy) { 'Visible' } else { 'Collapsed' }

    $result = if ($shown.IsSlice) { $r.Statistics } else { $r.Results[$shown.Name] }
    $total = if ($shown.IsSlice -and $result.Data) { @(Get-StatisticsRow -Name $shown.Name).Count }
    $title = if ($shown.IsSlice) { $shown.Title } else { "Report: $($shown.Title)" }
    $state = if ($result) { $result.State } else { [PSCustomObject]@{ Text = $r.Idle; Level = '' } }
    $ui.HeadReport.DataContext = Get-TablePanelView -Title $title -Total $total -State $state -Info $result.Info
    Show-ShellProblems
    if ($shown.IsSlice) { return }
    $text = "$($result.Text)"
    if ($ui.TxtReport.Text -cne $text) {
        $ui.TxtReport.Text = $text
        $ui.TxtReport.ScrollToHome()
    }
}

function Start-ShownReport {
    [CmdletBinding()]
    param()
    if (-not $script:AppState.Connected) { Set-ShellStatus 'Reports: connect to a server first'; return }
    $shown = Get-ShownReport
    if ($shown.IsSlice) { Update-Statistics } else { Update-Report -Type $shown.Name }
}

function Save-ShownReport {
    [CmdletBinding()]
    param()
    $shown = Get-ShownReport
    if ($shown.IsSlice) { Export-ShownData -Data @(Get-StatisticsRow -Name $shown.Name) -DefaultName "stats-$($shown.Title -replace ' ', '-')" }
    else { Save-ShownText -Text "$($script:App.Reports.Results[$shown.Name].Text)" -DefaultName "report-$($shown.Name)" }
}

# --- Statistics --------------------------------------------------------------

function Set-Statistics {
    # All five tables: what the job brought, or no rows
    [CmdletBinding()]
    param([hashtable]$Result, [hashtable]$Tables = @{}, [switch]$NotStarted)
    $r = $script:App.Reports
    # A load that could not start leaves the one that runs
    if (-not $NotStarted) { $r.Loading = $false }
    $r.Statistics = $Result
    foreach ($name in $r.Grids.Keys) { Set-GridTable -Grid $r.Grids[$name] -Table $Tables[$name] }
    Set-ShellProblem -Tab 'Reports' -Table 'Statistics' -State $(if ($Result) { $Result.State } else { [PSCustomObject]@{} })
    Show-ReportPage
}

function Update-Statistics {
    [CmdletBinding()]
    param()
    $period = "$($script:App.Ui.Reports.CmbPeriod.SelectedItem)"
    Set-ShellStatus 'Loading statistics...'
    $asked = $period
    try {
        $scope = Get-ShellScope
        $request = New-StatisticsRequest -Period $period @scope
        $p = $request.Parameters.Params
        $asked = "$period ($($p.Start.ToString('yyyy-MM-dd HH:mm')) - $($p.End.ToString('yyyy-MM-dd HH:mm'))), $(Format-RequestScope -Scope $scope)"
        $null = Start-Request -Request $request -State @{ Period = $period; Asked = $asked } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read -or -not $read.Data) { throw 'the read returned no data' }
                Set-Statistics -Tables $read.Tables -Result @{
                    Data  = $read.Data
                    Info  = "$($state.Asked), as of $(Get-Date -Format 'HH:mm:ss')"
                    State = Get-StatisticsStateView -Data $read.Data
                }
                Set-ShellStatus (Format-StatisticsStatus -Data $read.Data -Period $state.Period)
            } catch { Show-StatisticsFailure -Asked $state.Asked -Reason "$_" }
        } -OnError {
            param($err, $state)
            Show-StatisticsFailure -Asked $state.Asked -Reason "$err"
        }
        $script:App.Reports.Loading = $true
        Show-ReportPage
    } catch { Show-StatisticsFailure -Asked $asked -Reason "$_" -NotStarted }
}

function Show-StatisticsFailure {
    [CmdletBinding()]
    param([string]$Asked, [string]$Reason, [switch]$NotStarted)
    Set-Statistics -NotStarted:$NotStarted -Result @{ Info = $Asked; State = Get-ReadFailureView -Label 'STATISTICS UNAVAILABLE' -Reason $Reason }
    Set-ShellStatus "Statistics error: $Reason"
}

# --- Reports -----------------------------------------------------------------

function Set-Report {
    # The answer for one type
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Type, [Parameter(Mandatory)][hashtable]$Result, [switch]$NotStarted)
    $r = $script:App.Reports
    # A report that could not start leaves the one that runs, of its own type too
    if (-not $NotStarted -and $r.Running -eq $Type) { $r.Running = '' }
    $r.Results[$Type] = $Result
    Set-ShellProblem -Tab 'Reports' -Table "Report $Type" -State $Result.State
    Show-ReportPage
}

function Update-Report {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Type)
    Set-ShellStatus "Generating $Type report..."
    $asked = ''
    try {
        $scope = Get-ShellScope
        # The jobs load a registered snap-in, and then the cmdlets run on this computer
        $session = if ($script:ExchangeSnapin) { $env:COMPUTERNAME } else { $script:AppState.Server }
        $asked = Format-ReportScope -ReportType $Type -Scope $scope -SessionServer $session
        $null = Start-Request -Request (New-ReportRequest -ReportType $Type @scope) -State @{ Type = $Type; Asked = $asked } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read -or -not "$($read.Text)".Trim()) { throw 'the report is empty' }
                $view = Get-ReportStateView -Failures $read.Failures
                Set-Report -Type $state.Type -Result @{ Text = $read.Text; Info = "$($state.Asked), as of $(Get-Date -Format 'HH:mm:ss')"; State = $view }
                Write-OperatorLog -Action 'RunReport' -Target $state.Type
                Set-ShellStatus "$($state.Type) report generated$(if ($view.Level) { ', INCOMPLETE' })"
            } catch { Show-ReportFailure -Type $state.Type -Asked $state.Asked -Reason "$_" }
        } -OnError {
            param($err, $state)
            Show-ReportFailure -Type $state.Type -Asked $state.Asked -Reason "$err"
        }
        $script:App.Reports.Running = $Type
        Show-ReportPage
    } catch { Show-ReportFailure -Type $Type -Asked $asked -Reason "$_" -NotStarted }
}

function Show-ReportFailure {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Type, [string]$Asked, [string]$Reason, [switch]$NotStarted)
    Set-Report -Type $Type -NotStarted:$NotStarted -Result @{ Text = ''; Info = $Asked; State = Get-ReadFailureView -Label 'REPORT FAILED' -Reason $Reason }
    Set-ShellStatus "Report error: $Reason"
}
