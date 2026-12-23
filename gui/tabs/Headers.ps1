<#
.SYNOPSIS
    Header Analyzer tab: summary, hops and headers of a pasted or loaded message.
.DESCRIPTION
    Asks no server, so it works without a connection and stays as it is over Connect and
    Disconnect. What is shown always belongs to the text in the field: another text
    empties it (B10).
.NOTES
    Version: 0.11.2
#>

function Initialize-HeadersTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Headers.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Headers = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    Add-CellTip -Style $root.FindResource('CellNumber')
    $script:App.Headers = @{ Hops = @(); Shown = $false }

    $ui = $script:App.Ui.Headers
    $ui.BtnAnalyze.Add_Click({ Start-HeaderAnalysis })
    $ui.BtnLoad.Add_Click({ Open-HeaderFile })
    $ui.BtnExport.Add_Click({ Export-HeaderHops })
    $ui.TxtInput.Add_TextChanged({ if ($script:App.Headers.Shown) { Clear-HeaderResult } })

    Add-ProblemMark -Button $ui.MarkResult -Tab 'Header Analyzer' -Table 'Header Analyzer'

    Clear-HeaderResult
    Add-ShellTab -Title 'Header Analyzer' -Root $root -Actions @{
        Refresh = { Start-HeaderAnalysis }
        Export  = { Export-HeaderHops }
        Find    = { [void]$script:App.Ui.Headers.TxtInput.Focus() }
    }
}

function Set-HeaderResult {
    # A view of Get-HeaderAnalysisView, or no rows and the reason
    [CmdletBinding()]
    param($View, [Parameter(Mandatory)]$State)
    $ui = $script:App.Ui.Headers
    $script:App.Headers.Hops = @(if ($View) { $View.Hops })
    $script:App.Headers.Shown = [bool]$View -or $State.Level -eq 'Error'
    $ui.TxtSummary.Text = "$($View.Summary)"
    Set-GridTable -Grid $ui.GridHops -Table $View.HopTable
    Set-GridTable -Grid $ui.GridHeaders -Table $View.HeaderTable
    $ui.LblHops.Text = "Hops$(if ($View) { " ($($script:App.Headers.Hops.Count))" })"
    $ui.LblHeaders.Text = "X-Headers and authentication$(if ($View) { " ($($View.HeaderCount))" })"
    $ui.HeadResult.DataContext = Get-TablePanelView -Title 'Header Analyzer' -State $State
    Set-ShellProblem -Tab 'Header Analyzer' -Table 'Header Analyzer' -State $State -AnyConnection
}

function Clear-HeaderResult {
    [CmdletBinding()]
    param()
    Set-HeaderResult -State ([PSCustomObject]@{ Text = 'Paste the headers of a message or load a file, then Analyze'; Level = '' })
}

function Show-HeaderFailure {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Label, [string]$Reason)
    Set-HeaderResult -State (Get-ReadFailureView -Label $Label -Reason $Reason -Server 'This computer')
    Set-ShellStatus "Header Analyzer: $Reason"
}

function Start-HeaderAnalysis {
    [CmdletBinding()]
    param()
    $text = "$($script:App.Ui.Headers.TxtInput.Text)"
    if (-not $text.Trim()) {
        Clear-HeaderResult
        Set-ShellStatus 'Header Analyzer: no headers to analyze'
        return
    }
    try {
        $view = Get-HeaderAnalysisView -Result (Parse-EmailHeaders -HeaderText $text)
        Set-HeaderResult -View $view -State $view.State
        Set-ShellStatus 'Header analysis complete'
    } catch { Show-HeaderFailure -Label 'ANALYSIS FAILED' -Reason "$_" }
}

function Open-HeaderFile {
    [CmdletBinding()]
    param()
    try {
        $path = Get-OpenPath
        if (-not $path) { return }
        $text = [System.IO.File]::ReadAllText($path)
        # The same text again changes nothing in the field
        Clear-HeaderResult
        $script:App.Ui.Headers.TxtInput.Text = $text
        Set-ShellStatus "Loaded $path"
    } catch { Show-HeaderFailure -Label 'FILE NOT LOADED' -Reason "$_" }
}

function Export-HeaderHops {
    [CmdletBinding()]
    param()
    Export-ShownData -Data $script:App.Headers.Hops -DefaultName 'header-hops'
}
