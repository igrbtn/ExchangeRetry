<#
.SYNOPSIS
    Diagnostics tab: mail DNS of a domain, transport rules, certificates with the
    connectors that use them.
.DESCRIPTION
    Three pages, each with its own request, head and failure. DNS needs no connection:
    its result and the domain stay over Connect and Disconnect. Rules and certificates
    are those of the connected server.
.NOTES
    Version: 0.11.1
#>

function Initialize-DiagnosticsTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Diagnostics.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Diagnostics = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    Add-CellTip -Style $root.FindResource('CellNumber')
    # Rules as they were read, for the card; RowIndex of the table is the place in them
    $script:App.Diagnostics = @{ Rules = @(); RulesInfo = '' }

    $ui = $script:App.Ui.Diagnostics
    $ui.BtnCheck.Add_Click({ Start-DnsCheck })
    foreach ($field in $ui.CmbDomain, $ui.TxtExternal) {
        $field.Add_KeyDown({
            param($s, $e)
            if ("$($e.Key)" -ne 'Return') { return }
            $e.Handled = $true
            # A key that is held down would start one check after the other
            if (-not $e.IsRepeat) { Start-DnsCheck }
        })
    }
    $ui.BtnRules.Add_Click({ Update-Rules })
    $ui.BtnCerts.Add_Click({ Update-Certificates })
    $ui.GridRules.Add_MouseDoubleClick({
        param($s, $e)
        if ("$($e.ChangedButton)" -ne 'Left') { return }
        # Not the selected row: a double click on a header or below the rows means none
        $container = Get-GridRowAt -Grid $s -Source $e.OriginalSource
        if (-not $container) { return }
        $card = @{ Rule = $script:App.Diagnostics.Rules[[int]$container.Item['RowIndex']]; Info = $script:App.Diagnostics.RulesInfo }
        # Not yet: the click goes on to focus the cell, and the main window would cover the card
        Invoke-ShellLater -Argument $card -Code { param($card) Show-RuleCard -Rule $card.Rule -Info $card.Info }
    })

    foreach ($m in @{ Button = $ui.MarkDomains; Table = 'Accepted domains' }, @{ Button = $ui.MarkDns; Table = 'DNS' }, @{ Button = $ui.MarkRules; Table = 'Transport rules' },
        @{ Button = $ui.MarkCerts; Table = 'Certificates' }, @{ Button = $ui.MarkBindings; Table = 'Connector bindings' }) { Add-ProblemMark -Tab 'Diagnostics' @m }

    Set-DnsResult -Title 'Result' -State ([PSCustomObject]@{ Text = 'Enter a domain, then Check. Needs no connection'; Level = '' })
    Clear-DiagnosticsTab -Text 'Not connected'
    Add-ShellTab -Title 'Diagnostics' -Root $root -Actions @{
        Clear   = { param($text) Clear-DiagnosticsTab -Text $text }
        Domains = { param($reason) Set-DnsDomains -Reason $reason }
        Refresh = { Update-DiagnosticsPage }
    }
}

function Clear-DiagnosticsTab {
    # Another server, or none
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    $state = [PSCustomObject]@{ Text = $Text; Level = '' }
    Set-DnsDomains
    Set-Rules -State $state
    Set-Certificates -State $state
}

function Update-DiagnosticsPage {
    # F5: the open page
    [CmdletBinding()]
    param()
    switch ($script:App.Ui.Diagnostics.Pages.SelectedIndex) {
        1       { Update-Rules }
        2       { Update-Certificates }
        default { Start-DnsCheck }
    }
}

# --- DNS ---------------------------------------------------------------------

function Set-DnsDomains {
    # Offer the accepted domains, and the default one when nothing was typed
    [CmdletBinding()]
    param([string]$Reason)
    $ui = $script:App.Ui.Diagnostics
    # Clearing the list also clears the text of a chosen item
    $text = "$($ui.CmbDomain.Text)"
    $ui.CmbDomain.Items.Clear()
    foreach ($domain in $script:App.AcceptedDomains) {
        $name = "$($domain.DomainName)"
        if (-not $name) { continue }
        [void]$ui.CmbDomain.Items.Add($name)
        if ($domain.Default -and -not $text) { $text = $name }
    }
    $ui.CmbDomain.Text = $text
    $ui.LblDomains.Text = if ($Reason) { 'Accepted domains not read, see Problems' } else { '' }
    Set-ShellProblem -Tab 'Diagnostics' -Table 'Accepted domains' -State $(if ($Reason) { Get-ReadFailureView -Label 'ACCEPTED DOMAINS UNAVAILABLE' -Reason $Reason } else { [PSCustomObject]@{} })
}

function Set-DnsResult {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Title, [string]$Text, [string]$Info, [Parameter(Mandatory)]$State)
    $ui = $script:App.Ui.Diagnostics
    $ui.LblDnsBusy.Visibility = 'Collapsed'
    $ui.TxtDns.Text = $Text
    $ui.HeadDns.DataContext = Get-TablePanelView -Title $Title -State $State -Info $Info
    Set-ShellProblem -Tab 'Diagnostics' -Table 'DNS' -State $State -AnyConnection
}

function Start-DnsCheck {
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Diagnostics
    $domain = "$($ui.CmbDomain.Text)".Trim()
    if (-not $domain) { Set-ShellStatus 'DNS: enter a domain first'; return }
    Set-ShellStatus "DNS check: $domain..."
    # When this one cannot start, an earlier check still runs and its answer still comes
    $was = @{ Text = $ui.LblDnsBusy.Text; Visibility = $ui.LblDnsBusy.Visibility }
    $ui.LblDnsBusy.Text = "Checking $domain..."
    $ui.LblDnsBusy.Visibility = 'Visible'
    try {
        $request = New-DnsHealthRequest -Domain $domain -ExternalDns "$($ui.TxtExternal.Text)".Trim()
        $null = Start-Request -Request $request -State @{ Domain = $domain } -OnComplete {
            param($result, $state)
            try {
                $data = @($result) | Select-Object -First 1
                if (-not $data) { throw 'the check returned no data' }
                $view = Get-DnsPageView -Domain $state.Domain -Data $data
                Set-DnsResult -Title "DNS of $($state.Domain)" -Text $view.Text -Info $view.Info -State $view.State
                Set-ShellStatus $view.Status
            } catch { Show-DnsFailure -Domain $state.Domain -Reason "$_" }
        } -OnError {
            param($err, $state)
            Show-DnsFailure -Domain $state.Domain -Reason "$err"
        }
    } catch {
        Show-DnsFailure -Domain $domain -Reason "$_"
        foreach ($name in $was.Keys) { $ui.LblDnsBusy.$name = $was[$name] }
    }
}

function Show-DnsFailure {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Domain, [string]$Reason)
    Set-DnsResult -Title "DNS of $Domain" -State (Get-ReadFailureView -Label 'DNS CHECK FAILED' -Reason $Reason -Server 'DNS check')
    Set-ShellStatus "DNS error: $Reason"
}

# --- Transport rules ---------------------------------------------------------

function Set-Rules {
    [CmdletBinding()]
    param([array]$Rules = @(), $Table, $Total, [string]$Info, [Parameter(Mandatory)]$State)
    $ui = $script:App.Ui.Diagnostics
    $script:App.Diagnostics.Rules = $Rules
    $script:App.Diagnostics.RulesInfo = $Info
    $ui.LblRulesBusy.Visibility = 'Collapsed'
    Set-GridTable -Grid $ui.GridRules -Table $Table
    $ui.HeadRules.DataContext = Get-TablePanelView -Title 'Transport rules' -Total $Total -State $State -Info $Info
    Set-ShellProblem -Tab 'Diagnostics' -Table 'Transport rules' -State $State
}

function Update-Rules {
    [CmdletBinding()]
    param()
    if (-not $script:AppState.Connected) { Set-ShellStatus 'Transport rules: connect to a server first'; return }
    Set-ShellStatus 'Loading transport rules...'
    $busy = $script:App.Ui.Diagnostics.LblRulesBusy
    $was = $busy.Visibility
    $busy.Visibility = 'Visible'
    try {
        $null = Start-Request -Request (New-TransportRulesRequest) -State @{ Server = $script:AppState.Server } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the read returned no data' }
                $rules = @($read.Rules | Where-Object { $_ })
                $view = Get-ServerReadView -Server $state.Server
                Set-Rules -Rules $rules -Table $read.Table -Total $rules.Count -Info $view.Info -State $view
                Set-ShellStatus "Transport rules: $($rules.Count) loaded"
            } catch { Show-RulesFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-RulesFailure -Reason "$err"
        }
    } catch {
        Show-RulesFailure -Reason "$_"
        $busy.Visibility = $was
    }
}

function Show-RulesFailure {
    [CmdletBinding()]
    param([string]$Reason)
    Set-Rules -State (Get-ReadFailureView -Label 'RULES UNAVAILABLE' -Reason $Reason)
    Set-ShellStatus "Rules error: $Reason"
}

function Show-RuleCard {
    # The card stays open when the table is read again: it says itself where it is from
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Rule, [string]$Info)
    try { Show-ResultWindow -Title "Rule: $($Rule.Name)" -Text (Format-RuleCard -Rule $Rule) -State ([PSCustomObject]@{ Text = "Transport rule $Info"; Level = '' }) }
    catch { Set-ShellStatus "Rule card: $_" }
}

# --- Certificates ------------------------------------------------------------

function Set-Certificates {
    [CmdletBinding()]
    param($Table, $Total, [string]$Bindings, [string]$Info, [Parameter(Mandatory)]$State)
    $ui = $script:App.Ui.Diagnostics
    $ui.LblCertsBusy.Visibility = 'Collapsed'
    Set-GridTable -Grid $ui.GridCerts -Table $Table
    $ui.TxtBindings.Text = $Bindings
    # Bindings that are missing leave the table of the certificates whole
    $own = [PSCustomObject]@{ At = $State.At; Text = $State.Text; Level = ''; Problems = @($State.Problems | Where-Object { $_.Kind -eq 'Failed' }) }
    $ui.HeadCerts.DataContext = Get-TablePanelView -Title 'Certificates' -Total $Total -State $own -Info $Info
    Set-ShellProblem -Tab 'Diagnostics' -Table 'Certificates' -State $own
    Set-ShellProblem -Tab 'Diagnostics' -Table 'Connector bindings' -State $State
}

function Update-Certificates {
    [CmdletBinding()]
    param()
    if (-not $script:AppState.Connected) { Set-ShellStatus 'Certificates: connect to a server first'; return }
    Set-ShellStatus 'Loading certificates...'
    $busy = $script:App.Ui.Diagnostics.LblCertsBusy
    $was = $busy.Visibility
    $busy.Visibility = 'Visible'
    try {
        $null = Start-Request -Request (New-CertificatesRequest -Server $script:AppState.Server) -State @{ Server = $script:AppState.Server } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the read returned no data' }
                $count = @($read.Certs | Where-Object { $_ }).Count
                $failed = @($read.Failures | Where-Object { $_ })
                $view = Get-ServerReadView -Server $state.Server -Missing $(if ($failed) { "connector bindings not read: $(Format-MissingPart -Errors $failed)" }) -Failures $failed
                $bindings = Format-CertificateBindings -Bindings $read.Bindings -Failures $read.Failures
                Set-Certificates -Table $read.Table -Total $count -Bindings $bindings -Info $view.Info -State $view
                Set-ShellStatus "Certificates: $count loaded$(if ($failed) { ', connector bindings INCOMPLETE' })"
            } catch { Show-CertificatesFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-CertificatesFailure -Reason "$err"
        }
    } catch {
        Show-CertificatesFailure -Reason "$_"
        $busy.Visibility = $was
    }
}

function Show-CertificatesFailure {
    [CmdletBinding()]
    param([string]$Reason)
    Set-Certificates -State (Get-ReadFailureView -Label 'CERTIFICATES UNAVAILABLE' -Reason $Reason)
    Set-ShellStatus "Cert error: $Reason"
}
