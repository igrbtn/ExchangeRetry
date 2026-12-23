# Diagnostics tab of the WPF window (docs/gui-wpf.md, step 11): its real handlers on
# stand-ins of the controls, its tables and requests, the bindings of its XAML, and on
# Windows the real tab.

BeforeDiscovery { $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows }

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'ResultWindow', 'Shell', 'Follow', 'tabs/Diagnostics') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'diagnostics'

    $script:NewHealth = {
        param([string]$Domain = 'x.test', [string]$Health = 'Good')
        [PSCustomObject]@{
            Domain = $Domain; DnsServer = ''; Health = $Health; Issues = @()
            MX = @([PSCustomObject]@{ Domain = $Domain; Priority = 10; MailServer = "mx.$Domain"; IP = '192.0.2.1' })
            SPF = [PSCustomObject]@{ Record = 'v=spf1 -all'; Qualifier = '-' }; DKIM = [PSCustomObject]@{ Record = $null }; DMARC = [PSCustomObject]@{ Record = $null }
            Autodiscover = [PSCustomObject]@{ Found = $false; HostName = "autodiscover.$Domain"; CName = $null; IPAddresses = @(); SRV = $null }
        }
    }
    $script:NewDns = { param($Internal, $External, [string]$ExternalDns = '8.8.8.8', [string]$InternalError, [string]$ExternalError) @{ Internal = $Internal; External = $External; ExternalDns = $ExternalDns; InternalError = $InternalError; ExternalError = $ExternalError } }
    $script:NewRules = {
        param([string[]]$Name)
        $n = 0
        $rules = @(foreach ($x in $Name) { [PSCustomObject]@{ Name = $x; State = 'Enabled'; Priority = $n++; Mode = 'Enforce'; Conditions = "if $x"; Actions = "do $x"; Comments = "note $x" } })
        [PSCustomObject]@{ Rules = $rules; Table = ConvertTo-RuleTable $rules }
    }
    $script:NewCerts = {
        param([int[]]$Days = @(400, 5), [array]$Failures = @())
        $certs = @(foreach ($d in $Days) { [PSCustomObject]@{ Thumbprint = "T$d"; Subject = "CN=c$d"; Issuer = 'CN=ca'; NotAfter = ([datetime]'2026-12-22').AddDays($d); DaysUntilExpiry = $d; Status = $(if ($d -lt 30) { 'Expiring Soon' } else { 'Valid' }); Services = 'SMTP' } })
        $bindings = @([PSCustomObject]@{ ConnectorType = 'Send'; ConnectorName = 'Out'; CertSubject = 'CN=c400'; CertStatus = 'Valid'; CertExpiry = '2028' })
        @{ Certs = $certs; Bindings = $bindings; Failures = $Failures; Table = ConvertTo-CertificateTable $certs }
    }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncUi
}

Describe 'Handlers of the Diagnostics tab' {
    BeforeEach {
        & $script:Reset
        $script:Windows = @(); $script:Later = @()
        Mock Import-Xaml { [PSCustomObject]@{} | Add-Member ScriptMethod FindResource { param($k) $k } -PassThru }
        Mock Add-CellTip {}
        Mock Get-XamlElement { & $script:XamlUi 'Diagnostics' }
        Mock Add-ShellTab { & $script:AddTab $Title $Actions }
        Mock Set-GridTable { & $script:FillGrid $Grid $Table }
        Mock Show-ResultWindow { $script:Windows += "$Title|$($State.Text)|$Text" }
        Mock Get-GridRowAt { $Source }
        Mock Invoke-ShellLater { $script:Later += , @($Code, $Argument) }
        Initialize-DiagnosticsTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Diagnostics
        $script:Dns = { & $script:HeadText $script:Tab.HeadDns 'Diagnostics' 'DNS' }
        $script:RulesHead = { & $script:HeadText $script:Tab.HeadRules 'Diagnostics' 'Transport rules' }
        $script:CertsHead = { & $script:HeadText $script:Tab.HeadCerts 'Diagnostics' 'Certificates' }
        $script:Key = { param($Field, [string]$Key = 'Return', [bool]$Repeat) $e = [PSCustomObject]@{ Key = $Key; IsRepeat = $Repeat; Handled = $false }; & $script:Handlers["$Field.KeyDown"] $null $e; $e.Handled }
    }

    Context 'DNS' {
        It '<Way> checks without a connection, with the fields' -TestCases @(@{ Way = 'Check' }, @{ Way = 'F5' }, @{ Way = 'CmbDomain' }, @{ Way = 'TxtExternal' }) {
            $script:Tab.TxtExternal.Text | Should -Be '8.8.8.8'
            $script:Tab.CmbDomain.Text = ' x.test '; $script:Tab.TxtExternal.Text = ' 1.1.1.1 '
            switch ($Way) { 'Check' { & $script:Click 'BtnCheck' } 'F5' { $null = & $script:Press 'F5' } default { & $script:Key $Way | Should -BeTrue } }
            $p = (& $script:LastJob 'Dns').Request.Parameters
            "$($p.Domain)|$($p.ExternalDns)" | Should -Be 'x.test|1.1.1.1'
            "$($script:Tab.LblDnsBusy.Visibility) $($script:Tab.LblDnsBusy.Text)" | Should -Be 'Visible Checking x.test...'
            $data = & $script:NewDns (& $script:NewHealth) (& $script:NewHealth 'x.test' 'Bad') '1.1.1.1'
            & $script:Bring 'Dns' $data
            $old = Get-DnsHealthView -Domain 'x.test' -Data $data
            $script:Tab.TxtDns.Text | Should -Be $old.Text
            $script:Ui.LblStatus.Text | Should -Be $old.Status
            & $script:Dns | Should -Match '^DNS of x\.test\|.*external DNS: 1\.1\.1\.1, as of HH:mm:ss\|\|$'
            $script:Tab.LblDnsBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'a held key starts nothing more, another key nothing, no domain nothing' {
            & $script:Click 'BtnCheck'
            $script:Ui.LblStatus.Text | Should -Be 'DNS: enter a domain first'
            $script:Tab.CmbDomain.Text = 'x.test'
            & $script:Key 'CmbDomain' 'Return' $true | Should -BeTrue
            & $script:Key 'CmbDomain' 'A' | Should -BeFalse
            & $script:JobCount 'Dns' | Should -Be 0
        }

        It 'a silent <Side> resolver is told beside the other view' -TestCases @(@{ Side = 'internal' }, @{ Side = 'external' }) {
            $script:Tab.CmbDomain.Text = 'x.test'
            & $script:Click 'BtnCheck'
            $ok = & $script:NewHealth
            & $script:Bring 'Dns' $(if ($Side -eq 'internal') { & $script:NewDns $null $ok -InternalError 'timed out' } else { & $script:NewDns $ok $null -ExternalError 'timed out' })
            $where = if ($Side -eq 'internal') { 'internal (system DNS)' } else { 'external (8.8.8.8)' }
            & $script:Dns | Should -Match "\|\|Incomplete $([regex]::Escape($where)): timed out$"
            $script:Tab.TxtDns.Text | Should -Match 'Query failed: timed out'
            $script:Tab.TxtDns.Text | Should -Match 'mx\.x\.test'
        }

        It 'its problem stays with the result over Disconnect, those of the server go' {
            Set-AppConnected -Server 'EX1'
            Set-AppProblem -Tab 'Diagnostics' -Table 'Transport rules' -Problem @(New-Problem -Kind Failed -Text 'boom')
            $script:Tab.CmbDomain.Text = 'x.test'
            & $script:Click 'BtnCheck'
            & $script:Bring 'Dns' (& $script:NewDns (& $script:NewHealth) $null -ExternalError 'timed out')
            Set-AppDisconnected
            @(Get-AppProblem -Tab 'Diagnostics' | ForEach-Object { "$($_.Server) $($_.Reason)" }) | Should -Be 'external (8.8.8.8) timed out'
        }

        It 'a failure (<Way>) removes the result before it' -TestCases @(@{ Way = 'job' }, @{ Way = 'both silent' }, @{ Way = 'no data' }, @{ Way = 'start' }) {
            $script:Tab.CmbDomain.Text = 'x.test'
            & $script:Click 'BtnCheck'
            & $script:Bring 'Dns' (& $script:NewDns (& $script:NewHealth) $null '')
            $script:Tab.CmbDomain.Text = 'y.test'
            if ($Way -eq 'start') { $script:StartFails = 'no runspace' }
            & $script:Click 'BtnCheck'
            $reason = switch ($Way) {
                'job'         { & $script:Fail 'Dns' 'boom'; 'DNS check: boom' }
                'both silent' { & $script:Bring 'Dns' (& $script:NewDns $null $null -InternalError 'a' -ExternalError 'b'); 'internal \(system DNS\): a; Failed external \(8\.8\.8\.8\): b' }
                'no data'     { & $script:Bring 'Dns' $null; 'DNS check: the check returned no data' }
                'start'       { 'DNS check: no runspace' }
            }
            & $script:Dns | Should -Match "^DNS of y\.test\|\|\|!Failed $reason$"
            "$($script:Tab.TxtDns.Text)$($script:Tab.LblDnsBusy.Visibility)" | Should -Be 'Collapsed'
        }

        It 'the accepted domains are offered; a typed domain and the result stay over Connect and Disconnect' {
            & $script:Connected
            $domains = @([PSCustomObject]@{ DomainName = 'a.test'; Default = $false }, [PSCustomObject]@{ DomainName = 'b.test'; Default = $true })
            & $script:Bring 'AcceptedDomains' $domains
            "$($script:Tab.CmbDomain.Items.List)|$($script:Tab.CmbDomain.Text)" | Should -Be 'a.test b.test|b.test'
            $script:Tab.CmbDomain.Text = 'my.test'
            & $script:Click 'BtnCheck'
            & $script:Bring 'Dns' (& $script:NewDns (& $script:NewHealth 'my.test') $null '')
            & $script:Bring 'AcceptedDomains' $domains
            $script:Tab.CmbDomain.Text | Should -Be 'my.test'
            & $script:Click 'BtnDisconnect'
            "$($script:Tab.CmbDomain.Items.List.Count)|$($script:Tab.CmbDomain.Text)" | Should -Be '0|my.test'
            & $script:Dns | Should -Match '^DNS of my\.test\|'
            $script:Tab.TxtDns.Text | Should -Match 'mx\.my\.test'
        }

        It 'accepted domains that were not read are named on the page until the next server' {
            & $script:Connected
            & $script:Fail 'AcceptedDomains' "denied`r`nhere"
            "$($script:Tab.LblDomains.Text)|$(& $script:Told 'Diagnostics' 'Accepted domains')" | Should -Be 'Accepted domains not read, see Problems|Failed EX1: denied here'
            & $script:Click 'BtnDisconnect'
            "$($script:Tab.LblDomains.Text)$(& $script:Told 'Diagnostics' 'Accepted domains')" | Should -Be ''
        }
    }

    Context 'Transport rules' {
        It '<Way> loads the rules of the server' -TestCases @(@{ Way = 'Load' }, @{ Way = 'F5' }) {
            $do = { if ($Way -eq 'Load') { & $script:Click 'BtnRules' } else { $script:Tab.Pages.SelectedIndex = 1; $null = & $script:Press 'F5' } }
            & $script:RulesHead | Should -Be 'Transport rules|Not connected||'
            & $do
            & $script:JobCount 'TransportRules' | Should -Be 0
            & $script:Connected
            & $script:RulesHead | Should -Be 'Transport rules|No data from EX1 yet||'
            & $do
            $script:Tab.LblRulesBusy.Visibility | Should -Be 'Visible'
            & $script:Bring 'TransportRules' (& $script:NewRules 'one', 'two')
            & $script:RulesHead | Should -Be 'Transport rules (2)|from EX1, as of HH:mm:ss||'
            $script:Tab.GridRules.Items.Count | Should -Be 2
            "$($script:Ui.LblStatus.Text)|$($script:Tab.LblRulesBusy.Visibility)" | Should -Be 'Transport rules: 2 loaded|Collapsed'
        }

        It 'no rules is an answer, a failure is not: <Way>' -TestCases @(@{ Way = 'job' }, @{ Way = 'no data' }, @{ Way = 'start' }) {
            & $script:Connected
            & $script:Click 'BtnRules'
            & $script:Bring 'TransportRules' (& $script:NewRules 'one')
            & $script:Click 'BtnRules'
            & $script:Bring 'TransportRules' (& $script:NewRules @())
            & $script:RulesHead | Should -Be 'Transport rules (0)|from EX1, as of HH:mm:ss||'
            & $script:Click 'BtnRules'
            & $script:Bring 'TransportRules' (& $script:NewRules 'one')
            if ($Way -eq 'start') { $script:StartFails = 'boom' }
            & $script:Click 'BtnRules'
            if ($Way -eq 'job') { & $script:Fail 'TransportRules' 'boom' } elseif ($Way -eq 'no data') { & $script:Bring 'TransportRules' $null }
            & $script:RulesHead | Should -Match '^Transport rules\|\|\|!Failed EX1: (boom|the read returned no data)$'
            "$($script:Tab.GridRules.Items.Count)$($script:App.Diagnostics.Rules.Count)$($script:Tab.LblRulesBusy.Visibility)" | Should -Be '00Collapsed'
        }

        It 'a double click opens the card of that row also in a sorted table; it says where it is from' {
            & $script:Connected
            & $script:Click 'BtnRules'
            & $script:Bring 'TransportRules' (& $script:NewRules 'b', 'a', 'c')
            $view = $script:Tab.GridRules.Items[0].DataView
            $view.Sort = 'Name'
            $click = { param($Row, $Button = 'Left') & $script:Handlers['GridRules.MouseDoubleClick'] $script:Tab.GridRules ([PSCustomObject]@{ ChangedButton = $Button; OriginalSource = $Row }) }
            & $click ([PSCustomObject]@{ Item = $view[0] })
            & $click $null
            & $click ([PSCustomObject]@{ Item = $view[1] }) 'Right'
            $script:Later.Count | Should -Be 1
            # Read again meanwhile: the card is still that of the clicked rule
            & $script:Bring 'TransportRules' (& $script:NewRules 'z')
            & $script:Later[0][0] $script:Later[0][1]
            $script:Windows.Count | Should -Be 1
            $script:Windows[0] | Should -Match '^Rule: a\|Transport rule from EX1, as of \d\d:\d\d:\d\d\|'
            $script:Windows[0] | Should -Match 'note a'
        }
    }

    Context 'Certificates' {
        It '<Way> loads certificates and bindings' -TestCases @(@{ Way = 'Load' }, @{ Way = 'F5' }) {
            $do = { if ($Way -eq 'Load') { & $script:Click 'BtnCerts' } else { $script:Tab.Pages.SelectedIndex = 2; $null = & $script:Press 'F5' } }
            & $do
            & $script:JobCount 'Certificates' | Should -Be 0
            & $script:Connected
            & $do
            $script:Tab.LblCertsBusy.Visibility | Should -Be 'Visible'
            (& $script:LastJob 'Certificates').Request.Parameters.Server | Should -Be 'EX1'
            $read = & $script:NewCerts
            & $script:Bring 'Certificates' $read
            & $script:CertsHead | Should -Be 'Certificates (2)|from EX1, as of HH:mm:ss||'
            @($script:Tab.GridCerts.Items | ForEach-Object { "$($_['Subject']) $($_['RowLevel'])" }) | Should -Be "CN=c400 $(Get-RowLevel -Kind Certificate -Value 'Valid')", "CN=c5 $(Get-RowLevel -Kind Certificate -Value 'Expiring Soon')"
            $script:Tab.TxtBindings.Text | Should -Be (Format-CertificateBindings -Bindings $read.Bindings)
            "$($script:Ui.LblStatus.Text)|$($script:Tab.LblCertsBusy.Visibility)" | Should -Be 'Certificates: 2 loaded|Collapsed'
        }

        It 'bindings that were not read are told, the certificates stay' {
            & $script:Connected
            & $script:Click 'BtnCerts'
            & $script:Bring 'Certificates' (& $script:NewCerts @(400) @('Send connectors: denied', 'Receive connectors: silent'))
            & $script:CertsHead | Should -Be 'Certificates (1)|from EX1, as of HH:mm:ss||'
            & $script:Told 'Diagnostics' 'Connector bindings' | Should -Be 'Incomplete EX1: Send connectors: denied; Incomplete EX1: Receive connectors: silent'
            # The table of the certificates is whole: the icon is that of the bindings
            "$($script:Tab.MarkCerts.Visibility) $($script:Tab.MarkBindings.Visibility) $($script:Tab.MarkBindings.Tag)" | Should -Be 'Hidden Visible Connector bindings: 2 problems, open the list'
            $script:Tab.GridCerts.Items.Count | Should -Be 1
            $script:Tab.TxtBindings.Text | Should -Match 'ERROR: Send connectors: denied'
        }

        It 'a failure removes rows and bindings: <Way>' -TestCases @(@{ Way = 'job' }, @{ Way = 'no data' }, @{ Way = 'start' }) {
            & $script:Connected
            & $script:Click 'BtnCerts'
            & $script:Bring 'Certificates' (& $script:NewCerts)
            if ($Way -eq 'start') { $script:StartFails = 'boom' }
            & $script:Click 'BtnCerts'
            if ($Way -eq 'job') { & $script:Fail 'Certificates' 'boom' } elseif ($Way -eq 'no data') { & $script:Bring 'Certificates' $null }
            & $script:CertsHead | Should -Match '^Certificates\|\|\|!Failed EX1: (boom|the read returned no data)$'
            & $script:Told 'Diagnostics' 'Connector bindings' | Should -Match '^Failed EX1: '
            "$($script:Tab.MarkCerts.Visibility) $($script:Tab.MarkBindings.Visibility)" | Should -Be 'Visible Visible'
            "$($script:Tab.GridCerts.Items.Count)$($script:Tab.TxtBindings.Text)$($script:Tab.LblCertsBusy.Visibility)" | Should -Be '0Collapsed'
        }
    }

    Context 'A second click that cannot start' {
        It '<Page>: the first one keeps its mark, and its answer is shown' -TestCases @(
            @{ Page = 'DNS'; Button = 'BtnCheck'; Mark = 'LblDnsBusy'; Slot = 'Dns' }
            @{ Page = 'Rules'; Button = 'BtnRules'; Mark = 'LblRulesBusy'; Slot = 'TransportRules' }
            @{ Page = 'Certificates'; Button = 'BtnCerts'; Mark = 'LblCertsBusy'; Slot = 'Certificates' }
        ) {
            & $script:Connected
            $script:Tab.CmbDomain.Text = 'x.test'
            & $script:Click $Button
            $script:Tab.CmbDomain.Text = 'y.test'
            $script:StartFails = 'boom'
            & $script:Click $Button
            $script:Ui.LblStatus.Text | Should -Match 'error: boom$'
            $script:Tab.$Mark.Visibility | Should -Be 'Visible'
            if ($Page -eq 'DNS') { $script:Tab.LblDnsBusy.Text | Should -Be 'Checking x.test...' }
            $script:StartFails = $null
            $answer = switch ($Page) { 'DNS' { & $script:NewDns (& $script:NewHealth) $null '' } 'Rules' { & $script:NewRules 'one' } 'Certificates' { & $script:NewCerts } }
            & $script:Bring $Slot $answer
            $script:Tab.$Mark.Visibility | Should -Be 'Collapsed'
            $head = switch ($Page) { 'DNS' { & $script:Dns } 'Rules' { & $script:RulesHead } 'Certificates' { & $script:CertsHead } }
            $head | Should -Match '^(DNS of x\.test|Transport rules \(1\)|Certificates \(2\))\|'
        }
    }

    Context 'Another server' {
        It 'Disconnect empties rules and certificates and hides what was running' {
            & $script:Connected
            & $script:Click 'BtnRules'; & $script:Bring 'TransportRules' (& $script:NewRules 'one')
            & $script:Click 'BtnCerts'; & $script:Bring 'Certificates' (& $script:NewCerts)
            & $script:Click 'BtnRules'; & $script:Click 'BtnCerts'
            & $script:Click 'BtnDisconnect'
            "$(& $script:RulesHead) $(& $script:CertsHead)" | Should -Be 'Transport rules|Disconnected|| Certificates|Disconnected||'
            "$($script:Tab.GridRules.Items.Count)$($script:Tab.GridCerts.Items.Count)$($script:Tab.TxtBindings.Text)" | Should -Be '00'
            "$($script:Tab.LblRulesBusy.Visibility) $($script:Tab.LblCertsBusy.Visibility)" | Should -Be 'Collapsed Collapsed'
        }

        It 'a late answer after a reconnect is dropped, that of the DNS check is shown' {
            & $script:Connected
            $script:Jobs = @()
            Mock Start-Request { & $script:RealRequest $Request $State $OnComplete $OnError }
            Mock Start-AsyncJob { $script:Jobs += [PSCustomObject]@{ State = $State; OnComplete = $OnComplete; StaleReason = $StaleReason } }
            $script:Tab.CmbDomain.Text = 'x.test'
            & $script:Click 'BtnRules'; & $script:Click 'BtnCerts'; & $script:Click 'BtnCheck'
            Set-AppConnected -Server 'EX9' -TransportServers @('EX9')
            Clear-ShellServer -Text 'No data from EX9 yet'
            & $script:Deliver $script:Jobs[0] (& $script:NewRules 'one') | Should -Be 'dropped'
            & $script:Deliver $script:Jobs[1] (& $script:NewCerts) | Should -Be 'dropped'
            & $script:Deliver $script:Jobs[2] (& $script:NewDns (& $script:NewHealth) $null '') | Should -Be 'shown'
            "$(& $script:RulesHead) $($script:Tab.GridRules.Items.Count)" | Should -Be 'Transport rules|No data from EX9 yet|| 0'
            # A second check: the answer of the first is not wanted any more
            & $script:Click 'BtnCheck'; & $script:Click 'BtnCheck'
            & $script:Deliver $script:Jobs[3] (& $script:NewDns (& $script:NewHealth) $null '') | Should -Be 'dropped'
        }
    }
}

Describe 'Functions behind the Diagnostics tab' {
    BeforeAll {
        function script:Invoke-Job {
            param([hashtable]$Request, [string]$Fake)
            $ps = [powershell]::Create()
            try {
                foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow') { $null = $ps.AddScript(". '$(Join-Path $script:RepoRoot "lib/$f.ps1")'").Invoke(); $ps.Commands.Clear() }
                $null = $ps.AddScript("`$script:AppDataPath = '$(Join-Path $TestDrive 'appdata')'").Invoke(); $ps.Commands.Clear()
                $null = $ps.AddScript($Fake).Invoke(); $ps.Commands.Clear()
                $null = $ps.AddScript($Request.ScriptBlock)
                foreach ($k in $Request.Parameters.Keys) { $null = $ps.AddParameter($k, $Request.Parameters[$k]) }
                @($ps.Invoke())[0]
            } finally { $ps.Dispose() }
        }
        # Resolver by address: what it does with a query. Without a server the system DNS, that knows no such name
        $script:Refuse = 'function Refuse($id, $code) { throw (New-Object System.Management.Automation.ErrorRecord (New-Object System.ComponentModel.Win32Exception $code, "$Name : $id"), "$id,X", "NotSpecified", $null) }'
        $script:PartDns = $script:Refuse + '; function Resolve-DnsName { [CmdletBinding()] param($Name, $Type, $Server)
            if ($Type -eq "MX") { return [PSCustomObject]@{ QueryType = "MX"; Preference = 10; NameExchange = "mx.x.test" } }
            if ($Name -like $global:Silent) { Refuse "DNS_ERROR_RCODE_SERVER_FAILURE" 9002 }
            if ($Type -eq "TXT" -and $Name -eq "x.test") { return [PSCustomObject]@{ QueryType = "TXT"; Strings = @("v=spf1 -all") } }
            if ($Type -eq "TXT" -and $Name -eq "_dmarc.x.test") { return [PSCustomObject]@{ QueryType = "TXT"; Strings = @("v=DMARC1; p=reject") } }
            Refuse "DNS_INFO_NO_RECORDS" 9501 }'
        # Server 9.9.9.9 is silent, every other one knows no such name
        $script:FakeDns = 'function Resolve-DnsName { [CmdletBinding()] param($Name, $Type, $Server) $id = if ($Server -eq "9.9.9.9") { "ERROR_TIMEOUT,X" } else { "DNS_ERROR_RCODE_NAME_ERROR,X" }; throw (New-Object System.Management.Automation.ErrorRecord ([Exception]"$Name : $id"), $id, "NotSpecified", $null) }'
    }

    It 'DNS: a silent resolver is an error, an unknown name is an answer' {
        $r = Invoke-Job (New-DnsHealthRequest -Domain 'x.test' -ExternalDns '9.9.9.9') $script:FakeDns
        "$($r.Internal.Health)|$($r.InternalError)|$($null -eq $r.External)" | Should -Be 'No such name||True'
        $r.ExternalError | Should -Match 'TIMEOUT'
    }

    It 'DNS: <Id> is <Kind>, by the number as well as by the name' -TestCases @(
        @{ Id = 'DNS_ERROR_RCODE_NAME_ERROR'; Code = 9003; Kind = 'NoName' }, @{ Id = 'DNS_INFO_NO_RECORDS'; Code = 9501; Kind = 'NoRecord' }
        @{ Id = 'DNS_ERROR_RCODE_SERVER_FAILURE'; Code = 9002; Kind = 'Unread' }, @{ Id = 'DNS_ERROR_RCODE_REFUSED'; Code = 9005; Kind = 'Unread' }, @{ Id = 'ERROR_TIMEOUT'; Code = 1460; Kind = 'Unread' }
    ) {
        $make = { param($e, $id) New-Object System.Management.Automation.ErrorRecord $e, $id, 'NotSpecified', $null }
        Get-DnsErrorKind -ErrorRecord (& $make ([Exception]'x') "$Id,X") | Should -Be $Kind
        Get-DnsErrorKind -ErrorRecord (& $make (New-Object System.ComponentModel.Win32Exception $Code) 'other') | Should -Be $Kind
    }

    It 'DNS: a resolver that fails on <Part> gives an incomplete check, not a missing record' -TestCases @(
        @{ Part = 'SPF'; Silent = 'x.test' }, @{ Part = 'DMARC'; Silent = '_dmarc.*' }, @{ Part = 'DKIM'; Silent = 'selector2._domainkey.*' }
        @{ Part = 'Autodiscover'; Silent = 'autodiscover.*' }, @{ Part = 'Autodiscover'; Silent = '_autodiscover.*' }, @{ Part = 'address of mx.x.test'; Silent = 'mx.*' }
    ) {
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Silent = '$Silent'; $script:PartDns"
        $view = Get-DnsPageView -Domain 'x.test' -Data $data
        "$($data.Internal.Health) $($view.State.Level)" | Should -Be 'Incomplete Error'
        $view.State.Text | Should -Match "^INCOMPLETE, not read: internal $([regex]::Escape($Part)): .*SERVER_FAILURE$"
        "$($view.State.Problems[0].Kind) $($view.State.Problems[0].Server) $($view.State.Problems[0].Part)" | Should -Be "Incomplete internal (system DNS) $Part"
        $view.Status | Should -Match 'internal=INCOMPLETE'
        if ($Part -notlike 'address*') {
            "$($data.Internal.Issues)" | Should -Match "$Part not read"
            "$($data.Internal.Issues)" | Should -Not -Match "No $Part"
            $view.Text | Should -Match 'NOT READ: .*SERVER_FAILURE'
        } else { $view.Text | Should -Match 'Server: mx\.x\.test  IP: not read' }
    }

    It 'DNS: Autodiscover read by half shows what was found and what was not read' {
        $half = $script:PartDns -replace 'if \(\$Name -like', 'if ($Name -like "autodiscover.*") { return [PSCustomObject]@{ QueryType = "A"; IPAddress = "192.0.2.5" } }; if ($Name -like'
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Silent = '_autodiscover.*'; $half"
        (Get-DnsPageView -Domain 'x.test' -Data $data).Text | Should -Match 'autodiscover\.x\.test A: 192\.0\.2\.5\r?\n  NOT READ: _autodiscover\._tcp\.x\.test.*SERVER_FAILURE'
    }

    It 'DNS: a part only the external resolver does not answer about is named in the head' {
        $fake = $script:PartDns -replace 'if \(\$Name -like', 'if ($Server -and $Name -like'
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test' -ExternalDns '9.9.9.9') "`$global:Silent = '_dmarc.*'; $fake"
        $view = Get-DnsPageView -Domain 'x.test' -Data $data
        "$($view.State.Level) $($view.State.Text)" | Should -Match '^Error INCOMPLETE, not read: external DMARC: .*SERVER_FAILURE$'
        "$($data.Internal.Health) $($data.External.Health)" | Should -Be 'Warning Incomplete'
    }

    It 'DNS: an MX query that fails after the first one was answered is not a domain without MX' {
        $fake = $script:PartDns -replace 'if \(\$Type -eq "MX"\) \{', '$global:Mx += [int]($Type -eq "MX"); if ($Type -eq "MX" -and $global:Mx -gt 1) { Refuse "DNS_ERROR_RCODE_SERVER_FAILURE" 9002 }; if ($Type -eq "MX") {'
        $view = Get-DnsPageView -Domain 'x.test' -Data (Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Mx = 0; `$global:Silent = 'none'; $fake")
        $view.State.Text | Should -Match '^INCOMPLETE, not read: internal MX: .*SERVER_FAILURE$'
        $view.Text | Should -Not -Match 'No MX records'
    }

    It 'DNS: a silent DKIM selector is nothing to tell when another one has the record' {
        $fake = $script:PartDns -replace 'Refuse "DNS_INFO_NO_RECORDS" 9501', 'if ($Name -like "google._domainkey.*") { return [PSCustomObject]@{ QueryType = "TXT"; Strings = @("v=DKIM1; k=rsa; p=abc") } }; Refuse "DNS_INFO_NO_RECORDS" 9501'
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Silent = 'selector1.*'; $fake"
        "$($data.Internal.DKIM.Selector) $($data.Internal.Health) $((Get-DnsPageView -Domain 'x.test' -Data $data).State.Text)" | Should -Be 'google Warning '
    }

    It 'DNS: a DMARC record with a percentage that is no number was read' {
        $fake = $script:PartDns -replace 'v=DMARC1; p=reject', 'v=DMARC1; p=reject; pct=50%'
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Silent = 'none'; $fake"
        $view = Get-DnsPageView -Domain 'x.test' -Data $data
        "$($view.State.Text)|$($data.Internal.Health)|$($data.Internal.DMARC.Policy)" | Should -Be '|Warning|reject'
        $view.Text | Should -Match 'Percentage: 50% \(not a number\)'
        $good = Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Silent = 'none'; $($fake -replace '50%', '50')"
        $good.Internal.DMARC.Percentage | Should -Be 50
    }

    It 'DNS: a silent internal resolver is an error, the external view stays' {
        $fake = 'function Resolve-DnsName { [CmdletBinding()] param($Name, $Type, $Server) $id = if ($Server) { "DNS_INFO_NO_RECORDS,X" } else { "ERROR_TIMEOUT,X" }; throw (New-Object System.Management.Automation.ErrorRecord ([Exception]"$Name : $id"), $id, "NotSpecified", $null) }'
        $r = Invoke-Job (New-DnsHealthRequest -Domain 'x.test' -ExternalDns '9.9.9.9') $fake
        "$($null -eq $r.Internal)|$($r.InternalError)|$($r.External.Health)|$($r.ExternalError)" | Should -Be 'True|x.test : ERROR_TIMEOUT,X|Bad|'
    }

    It 'DNS: the firewall is a hint for a resolver that says nothing (<Id>), not for one that refuses' -TestCases @(
        @{ Id = 'ERROR_TIMEOUT'; Code = 1460; Hint = $true }, @{ Id = 'DNS_ERROR_RCODE_REFUSED'; Code = 9005; Hint = $false }, @{ Id = 'DNS_ERROR_RCODE_SERVER_FAILURE'; Code = 9002; Hint = $false }
    ) {
        $fake = "$script:Refuse; function Resolve-DnsName { [CmdletBinding()] param(`$Name, `$Type, `$Server) if (`$Server) { Refuse '$Id' $Code } }"
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test' -ExternalDns '9.9.9.9') $fake
        $data.ExternalError | Should -Match $Id
        (Get-DnsHealthView -Domain 'x.test' -Data $data).Text -match 'check firewall' | Should -Be $Hint
        # Without a word on whether it was reached
        (Get-DnsHealthView -Domain 'x.test' -Data @{ Internal = $data.Internal; External = $null; ExternalDns = '9.9.9.9'; ExternalError = 'x' }).Text | Should -Match 'check firewall'
    }

    It 'services that a remote session does not bring are not shown as none' {
        $row = { param($Services) (ConvertTo-CertificateTable @([PSCustomObject]@{ Subject = 'CN=a'; NotAfter = [datetime]'2027-01-02'; Status = 'Valid'; Services = $Services })).Rows[0].Services }
        "$(& $row 'IIS, SMTP')|$(& $row 'None')|$(& $row $null)" | Should -Be 'IIS, SMTP|None|not sent by the server'
    }

    It 'the table of certificates keeps every one of three, in the order of the server' {
        $table = (& $script:NewCerts @(400, 5, -3)).Table
        @($table.Rows | ForEach-Object { "$($_.Subject) $($_.DaysUntilExpiry)" }) | Should -Be 'CN=c400 400', 'CN=c5 5', 'CN=c-3 -3'
        @($table.Rows | ForEach-Object { $_.RowKey } | Select-Object -Unique).Count | Should -Be 3
    }

    It 'DNS: a domain whose records are only absent is a complete check' {
        $data = Invoke-Job (New-DnsHealthRequest -Domain 'x.test') "`$global:Silent = 'none'; $script:PartDns"
        $view = Get-DnsPageView -Domain 'x.test' -Data $data
        "$($data.Internal.Health)|$($view.State.Level)|$($data.Internal.Issues -join ', ')" | Should -Be 'Warning||No DKIM record found, No Autodiscover record (A/CNAME or SRV)'
    }

    It 'DNS: a name the resolver does not know is a result, no problem: it stands in the text, beside a silent resolver too' {
        $no = & $script:NewHealth 'x.test' 'No such name'
        $view = Get-DnsPageView -Domain 'x.test' -Data (& $script:NewDns $no (& $script:NewHealth))
        "$($view.State.Level)|$($view.State.Text)" | Should -Be '|NO SUCH NAME: x.test is unknown to the internal DNS'
        "$($view.State.Problems.Count) $(($view.Text -split "`r?`n")[0])" | Should -Be '0 NO SUCH NAME: x.test is unknown to the internal DNS'
        $view.Info | Should -Match '^internal=NO SUCH NAME'
        (Get-DnsPageView -Domain 'x.test' -Data (& $script:NewDns $no $no)).State.Text | Should -Be 'NO SUCH NAME: x.test is unknown to the internal and the external DNS'
        (Get-DnsPageView -Domain 'x.test' -Data (& $script:NewDns $no $null -ExternalError 'timed out')).State.Text | Should -Be 'INCOMPLETE, not read: external (8.8.8.8): timed out. NO SUCH NAME: x.test is unknown to the internal DNS'
        (Get-DnsPageView -Domain 'x.test' -Data (& $script:NewDns $no $null -ExternalError 'timed out')).Text | Should -Match '^NO SUCH NAME: x\.test is unknown to the internal DNS\r?\n='
    }

    It 'certificates and bindings are asked of the named server; without a name of that of the session' {
        $fake = 'function Get-ExchangeCertificate { [CmdletBinding()] param($Server) [PSCustomObject]@{ Thumbprint = "T"; Subject = "CN=$Server"; Issuer = "CN=ca"; NotAfter = [datetime]"2030-01-02" } }
            function Get-SendConnector { [PSCustomObject]@{ Name = "Out"; TlsCertificateName = "<I>CN=ca<S>CN=EX1" } }; function Get-ReceiveConnector {}'
        $new = Invoke-Job (New-CertificatesRequest -Server 'EX1') $fake
        "$($new.Certs.Subject) $($new.Bindings.CertSubject)" | Should -Be 'CN=EX1 CN=EX1'
        $old = Invoke-Job (New-CertificatesRequest) $fake
        "$($old.Certs.Subject) $($old.Bindings.CertSubject)" | Should -Be 'CN= '
    }

    It 'rules and certificates come with their tables; a refused read is an error' {
        $r = Invoke-Job (New-TransportRulesRequest) 'function Get-ExchangeTransportRules { [PSCustomObject]@{ Name = "one"; Priority = 3 } }'
        "$($r.Rules.Count) $($r.Table.Rows[0].Name) $($r.Table.Columns['Priority'].DataType)" | Should -Be '1 one int'
        $c = Invoke-Job (New-CertificatesRequest) 'function Get-ExchangeCertificates { [PSCustomObject]@{ Subject = "CN=a"; NotAfter = [datetime]"2027-01-02"; Status = "Valid" } }; function Get-ConnectorCertificateBindings { param($Failures) [void]$Failures.Add("Send: x") }'
        "$($c.Table.Rows[0].Subject) $($c.Failures)" | Should -Be 'CN=a Send: x'
        { Invoke-Job (New-TransportRulesRequest) 'function Get-ExchangeTransportRules { throw "denied" }' } | Should -Throw '*denied*'
        { Invoke-Job (New-CertificatesRequest) 'function Get-ExchangeCertificates { throw "denied" }' } | Should -Throw '*denied*'
    }

    It 'the shell tells the tabs of the accepted domains, and of a failure to read them' {
        & $script:Reset
        $script:Told = @()
        $script:App.Tabs.Add(@{ Domains = { param($reason) $script:Told += "$($script:App.AcceptedDomains.Count) $reason" } })
        & $script:Connected
        & $script:Bring 'AcceptedDomains' @([PSCustomObject]@{ DomainName = 'a.test' })
        & $script:Fail 'AcceptedDomains' 'denied'
        $script:Told | Should -Be '1 ', '1 denied'
    }

    It 'the columns of Diagnostics.xaml are in the tables; NotAfter sorts as a date' {
        $xml = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Diagnostics.xaml') -Raw)
        $certs = (& $script:NewCerts).Table
        $certs.Columns['SortNotAfter'].DataType | Should -Be ([datetime])
        foreach ($pair in @('GridRules', (& $script:NewRules 'one').Table), @('GridCerts', $certs)) {
            $columns = @($xml.SelectNodes("//*[@*[local-name()='Name']='$($pair[0])']//*[local-name()='DataGridTextColumn']"))
            $columns.Count | Should -Be 6
            foreach ($c in $columns) {
                $c.GetAttribute('Binding') | Should -Match "^\{Binding $($c.GetAttribute('Header'))[,}]"
                $pair[1].Columns.Contains($c.GetAttribute('Header')) | Should -BeTrue
            }
        }
        $xml.SelectSingleNode("//*[@Header='NotAfter']").GetAttribute('SortMemberPath') | Should -Be 'SortNotAfter'
    }
}

Describe 'The real Diagnostics tab' -Skip:(-not $script:OnWindows) {
    It 'keeps the domain when the list is filled and emptied' {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        & $script:Reset
        Initialize-Shell -Settings @{ WpfWindow = @{ Width = 1280; Height = 720 } }
        New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        Initialize-DiagnosticsTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        $tab = $script:App.Ui.Diagnostics
        $script:App.AcceptedDomains = @([PSCustomObject]@{ DomainName = 'a.test'; Default = $true })
        Set-DnsDomains
        "$($tab.CmbDomain.Items.Count) $($tab.CmbDomain.Text)" | Should -Be '1 a.test'
        Clear-ShellServer -Text 'Disconnected'
        "$($tab.CmbDomain.Items.Count) $($tab.CmbDomain.Text)" | Should -Be '0 a.test'
        $read = & $script:NewRules 'one', 'two'
        Set-Rules -Rules $read.Rules -Table $read.Table -Total 2 -State ([PSCustomObject]@{ Text = ''; Level = '' })
        "$($tab.GridRules.Items.Count) $($tab.GridRules.Columns[0].SortMemberPath)" | Should -Be '2 Name'
    }
}
