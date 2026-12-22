# lib/Views.ps1: texts, rows and levels a window shows (T-38, step 1 of docs/gui-wpf.md)

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    . (Join-Path $script:RepoRoot 'lib/Views.ps1')

    # Line ends differ between Windows and macOS, the lines do not
    function script:Get-Lines { param([string]$Text) @(($Text -replace "`r", '').TrimEnd("`n") -split "`n") }
    $script:At = [datetime]'2026-12-22T10:20:30'
}

Describe 'Views.ps1 does not know the window' {
    It 'uses no control, color or Exchange cmdlet' {
        $code = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Views.ps1'))
        $code | Should -Not -Match 'System\.(Windows|Drawing)'
        $code | Should -Not -Match '\$script:'
        $code | Should -Not -Match 'Get-(Queue|MessageTrackingLog|TransportService|SendConnector|ReceiveConnector)\s'
    }

    It 'is loaded by the window and by every job runspace' {
        [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'ExchangeRetry.ps1')) | Should -Match "foreach \(\`$libName in @\([^)]*'Views\.ps1'"
        [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1')) | Should -Match "foreach \(\`$ExchangeRetryLib in [^)]*'Views\.ps1'"
    }
}

Describe 'Get-RowLevel' {
    It '<Kind> <Value> is <Level>' -TestCases @(
        @{ Kind = 'Queue'; Value = 'Retry'; Level = 'Error' }
        @{ Kind = 'Queue'; Value = 'Suspended'; Level = 'Warning' }
        @{ Kind = 'Queue'; Value = 'Active'; Level = 'Ok' }
        @{ Kind = 'Queue'; Value = 'Ready'; Level = 'Ok' }
        @{ Kind = 'Queue'; Value = 'Connecting'; Level = '' }
        @{ Kind = 'Message'; Value = 'Retry'; Level = 'Error' }
        @{ Kind = 'Message'; Value = 'Suspended'; Level = 'Error' }
        @{ Kind = 'Message'; Value = 'Ready'; Level = '' }
        @{ Kind = 'Event'; Value = 'FAIL'; Level = 'Error' }
        @{ Kind = 'Event'; Value = 'POISONMESSAGE'; Level = 'Error' }
        @{ Kind = 'Event'; Value = 'DEFER'; Level = 'Warning' }
        @{ Kind = 'Event'; Value = 'DSN'; Level = 'Notice' }
        @{ Kind = 'Event'; Value = 'DELIVER'; Level = 'Ok' }
        @{ Kind = 'Event'; Value = 'RECEIVE'; Level = '' }
        @{ Kind = 'Certificate'; Value = 'Expired'; Level = 'Error' }
        @{ Kind = 'Certificate'; Value = 'Expiring'; Level = 'Warning' }
        @{ Kind = 'Certificate'; Value = 'Valid'; Level = 'Ok' }
        @{ Kind = 'Certificate'; Value = ''; Level = '' }
        @{ Kind = 'Hop'; Value = '00:00:10'; Level = 'Error' }
        @{ Kind = 'Hop'; Value = '00:00:03'; Level = 'Warning' }
        @{ Kind = 'Hop'; Value = '00:00:00'; Level = 'Ok' }
    ) {
        param($Kind, $Value, $Level)
        Get-RowLevel -Kind $Kind -Value $Value | Should -Be $Level
    }
}

Describe 'Dashboard views' {
    It 'the label follows the worst alert' {
        $w = @{ Level = 'Warning'; Message = 'a queue'; Timestamp = $script:At }
        $c = @{ Level = 'Critical'; Message = 'the rate'; Timestamp = $script:At }
        $v = Get-AlertsView -Alerts @($w, $c)
        $v.Label | Should -Be 'ALERTS: CRITICAL'
        $v.Level | Should -Be 'Error'
        $v.Text | Should -Be "[!!] 10:20:30 - Warning: a queue`r`n[!!!] 10:20:30 - Critical: the rate"
        $v = Get-AlertsView -Alerts @($w)
        "$($v.Label) $($v.Level)" | Should -Be 'ALERTS: Warning Warning'
    }

    It 'no alerts read as All clear' {
        $v = Get-AlertsView -Alerts @()
        "$($v.Label)|$($v.Level)|$($v.Text)" | Should -Be 'ALERTS: All clear|Ok|No active alerts.'
    }

    Context 'Get-DashboardData fields for the panels' {
        BeforeEach {
            function script:Get-Queue { param([string]$Server, $ErrorAction) [PSCustomObject]@{ Identity = 'EX01\1'; Status = 'Ready'; MessageCount = 0 } }
            function script:Get-MessageTrackingLog {
                param([string]$Server, $Start, $End, $ResultSize, $ErrorAction, $EventId)
                foreach ($m in @{ Id = '<old@x>'; At = (Get-Date).AddHours(-5) }, @{ Id = '<new@x>'; At = (Get-Date).AddMinutes(-5) }) {
                    if ($m.At -lt $Start) { continue }
                    foreach ($e in 'RECEIVE', 'DELIVER') {
                        [PSCustomObject]@{ Timestamp = $m.At; EventId = $e; Source = 'SMTP'; MessageId = $m.Id; InternalMessageId = 1; Recipients = @('a@x'); Sender = 's@x'; ServerHostname = 'EX01' }
                    }
                }
            }
            function script:Get-SendConnector { param($ErrorAction) [PSCustomObject]@{ Name = 'one'; Enabled = $false } }
            function script:Get-ReceiveConnector { param([string]$Server, $ErrorAction) 1..3 | ForEach-Object { [PSCustomObject]@{ Name = "r$_"; Enabled = $_ -ne 3 } } }
        }

        It 'returns the figures of 1 hour, of 24 hours and the connectors' {
            $d = Get-DashboardData -Server 'EX01'
            $d.DeliveryStats1h.Messages | Should -Be 1
            $d.DeliveryStats.Messages | Should -Be 2
            "$($d.SendConnectors.Total) $($d.SendConnectors.Enabled) $($d.SendConnectors.Disabled)" | Should -Be '1 0 1'
            "$($d.ReceiveConnectors.Total) $($d.ReceiveConnectors.Enabled) $($d.ReceiveConnectors.Disabled)" | Should -Be '3 2 1'
            $d.SendConnectors.Error | Should -BeNullOrEmpty
        }

        It 'the fields say the same as the text' {
            $d = Get-DashboardData -Server 'EX01'
            $d.Text | Should -Match 'Send Connectors: 1\r?\n    Enabled  : 0\r?\n    Disabled : 1'
            $d.Text | Should -Match 'Receive Connectors: 3\r?\n    Enabled  : 2\r?\n    Disabled : 1'
            $d.Text | Should -Match 'last 1 hour\)\r?\n  Messages  : 1'
        }

        It 'connectors that were not read have an error and no numbers' {
            function script:Get-SendConnector { param($ErrorAction) throw 'access denied' }
            $d = Get-DashboardData -Server 'EX01'
            $d.SendConnectors.Error | Should -Be 'access denied'
            $d.SendConnectors.Total | Should -BeNullOrEmpty
            $d.ReceiveConnectors.Total | Should -Be 3
            $d.Text | Should -Match 'Send Connectors: ERROR - access denied'
        }
    }
}

Describe 'Queue views' {
    It 'a complete read' {
        $v = Get-QueueStateView -Errors @() -Count 3 -At $script:At
        "$($v.Text)|$($v.Level)|$($v.Status)" | Should -Be 'As of 10:20:30||Queues: 3 loaded'
    }

    It 'a read without some servers' {
        $v = Get-QueueStateView -Errors @('EX02: no answer', 'EX03: no answer') -Count 3 -At $script:At
        $v.Text | Should -Be 'INCOMPLETE at 10:20:30, servers not read: EX02: no answer; EX03: no answer'
        $v.Level | Should -Be 'Error'
        $v.Status | Should -Be 'Queues: 3 loaded, INCOMPLETE, servers not read: EX02: no answer; EX03: no answer'
    }

    It 'a failed read names the last good one' {
        (Get-QueuesUnavailableView -Reason 'no answer' -At $script:At).Text | Should -Be 'QUEUES UNAVAILABLE at 10:20:30 (no good read yet): no answer'
        $v = Get-QueuesUnavailableView -Reason 'no answer' -LastRead $script:At.AddMinutes(-1) -At $script:At
        $v.Text | Should -Be 'QUEUES UNAVAILABLE at 10:20:30 (last good read 10:19:30): no answer'
        $v.Status | Should -Be 'Queue error: no answer'
    }

    It 'queue action: <Outcome>' -TestCases @(
        @{ Result = @{ Success = $true }; Outcome = 'Done'; Log = 'OK'; Label = ''; Status = "RetryQueue 'EX01\7': done" }
        @{ Result = @{ Success = $false; Skipped = $true; Error = 'it is Suspended' }; Outcome = 'Skipped'; Log = 'SKIPPED: it is Suspended'; Label = 'RetryQueue not done: it is Suspended'; Status = "RetryQueue 'EX01\7' not done: it is Suspended" }
        @{ Result = @{ Success = $false; Skipped = $false; Error = 'denied' }; Outcome = 'Failed'; Log = 'FAILED: denied'; Label = ''; Status = "RetryQueue 'EX01\7' failed: denied" }
        @{ Result = $null; Outcome = 'Failed'; Log = 'FAILED: no result returned'; Label = ''; Status = "RetryQueue 'EX01\7' failed: no result returned" }
    ) {
        param($Result, $Outcome, $Log, $Label, $Status)
        $r = if ($Result) { @([PSCustomObject]$Result) } else { @() }
        $v = Get-QueueActionView -Action 'RetryQueue' -Identity 'EX01\7' -Result $r
        "$($v.Outcome)|$($v.LogDetails)|$($v.Label)|$($v.Status)" | Should -Be "$Outcome|$Log|$Label|$Status"
    }

    It 'message action: one log entry per message, the first error in the status' {
        $r = @(
            [PSCustomObject]@{ Identity = 'EX01\7\1'; Success = $true; Error = $null }
            [PSCustomObject]@{ Identity = 'EX01\7\2'; Success = $false; Error = 'gone' }
        )
        $v = Get-MessageActionView -Action 'RetryMessage' -Results $r
        $v.Status | Should -Be 'RetryMessage: 1 ok, 1 failed - gone'
        @($v.LogEntries | ForEach-Object { "$($_.Target)=$($_.Details)" }) | Should -Be @('EX01\7\1=OK', 'EX01\7\2=FAILED: gone')
        (Get-MessageActionView -Action 'RetryMessage' -Results @($r[0])).Status | Should -Be 'RetryMessage: 1 message(s) processed'
    }
}

Describe 'Message Tracking views' {
    It 'a complete result has no level' {
        $v = Get-TrackingResultView -Read ([PSCustomObject]@{ Events = @(1, 2); Errors = @(); LimitedServers = @(); ResultSize = 1000 })
        "$($v.Text)|$($v.Level)" | Should -Be '2 results|'
    }

    It 'names the servers not read and the limit' {
        $v = Get-TrackingResultView -Read ([PSCustomObject]@{ Events = @(1); Errors = @('EX02: down'); LimitedServers = @('EX01'); ResultSize = 1000 })
        $v.Text | Should -BeLike '1 results | INCOMPLETE, servers not read: EX02: down | LIMIT REACHED: only 1000 events were read from EX01*'
        $v.Level | Should -Be 'Error'
    }

    It 'the message path lists the events of that message in time order' {
        $e = @(
            [PSCustomObject]@{ MessageId = '<a@x>'; Timestamp = '2026-12-22 10:00:02'; EventId = 'DELIVER'; ServerHostname = 'EX01'; Source = 'STOREDRIVER'; Sender = 's@x'; Recipients = 'r@x'; ConnectorId = '' }
            [PSCustomObject]@{ MessageId = '<b@x>'; Timestamp = '2026-12-22 10:00:01'; EventId = 'RECEIVE'; ServerHostname = 'EX01'; Source = 'SMTP'; Sender = 's@x'; Recipients = 'r@x'; ConnectorId = 'C1' }
            [PSCustomObject]@{ MessageId = '<a@x>'; Timestamp = '2026-12-22 10:00:01'; EventId = 'RECEIVE'; ServerHostname = 'EX01'; Source = 'SMTP'; Sender = 's@x'; Recipients = 'r@x'; ConnectorId = 'C1' }
        )
        Get-Lines (Format-MessagePath -MessageId '<a@x>' -Events $e) | Should -Be @(
            'Message Path for: <a@x>'
            '=' * 70
            'Step 1: [RECEIVE] 2026-12-22 10:00:01'
            '  Server: EX01  Source: SMTP'
            '  Sender: s@x  Recipients: r@x'
            '  Connector: C1'
            ''
            'Step 2: [DELIVER] 2026-12-22 10:00:02'
            '  Server: EX01  Source: STOREDRIVER'
            '  Sender: s@x  Recipients: r@x'
        )
    }
}

Describe 'Log views' {
    BeforeAll {
        $script:Paths = ConvertTo-LogPathTable -Paths ([PSCustomObject]@{
            SendProtocolLog = 'send'; ReceiveProtocolLog = 'recv'; MessageTrackingLog = 'track'; ConnectivityLog = 'conn'
            RoutingTableLog = 'route'; PipelineTracingPath = $null; ServerName = 'EX01' })
    }

    It '<Type> has the path <Path>' -TestCases @(
        @{ Type = 'Send Protocol'; Path = 'send' }
        @{ Type = 'Receive Protocol'; Path = 'recv' }
        @{ Type = 'Message Tracking'; Path = 'track' }
        @{ Type = 'Connectivity'; Path = 'conn' }
        @{ Type = 'Routing Table'; Path = 'route' }
        @{ Type = 'Pipeline Tracing'; Path = '' }
        @{ Type = 'Custom...'; Path = '' }
    ) {
        param($Type, $Path)
        Get-LogTypePath -Paths $script:Paths -LogType $Type | Should -Be $Path
    }

    It 'every type offered by the window is known' {
        $gui = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'ExchangeRetry.ps1'))
        foreach ($combo in 'cmbProtoType', 'cmbLogType') {
            $m = [regex]::Match($gui, "\`$$combo\.Items\.AddRange\(@\(([^)]+)\)\)")
            $m.Success | Should -BeTrue
            foreach ($type in ($m.Groups[1].Value -split ',' | ForEach-Object { $_.Trim().Trim("'") } | Where-Object { $_ -notin 'Custom...', 'Pipeline Tracing' })) {
                Get-LogTypePath -Paths $script:Paths -LogType $type | Should -Not -BeNullOrEmpty -Because $type
            }
        }
    }

    It 'without paths there is no path' {
        Get-LogTypePath -Paths $null -LogType 'Send Protocol' | Should -Be ''
    }

    It 'the logging line shows connectors that log out of all, and ? when they were not read' {
        $status = [PSCustomObject]@{
            SendConnectors = @([PSCustomObject]@{ Name = 's1'; ProtocolLoggingLevel = 'Verbose' }, [PSCustomObject]@{ Name = 's2'; ProtocolLoggingLevel = 'None' })
            ReceiveConnectors = @(); ConnectivityLogEnabled = $true; MessageTrackingLogEnabled = $true; PipelineTracingEnabled = $false
        }
        $known = { param($t) $v = Get-ProtocolLoggingView -Status $status -LogType $t; if ($v.Known) { "$($v.On)/$($v.Total)" } else { '?' } }
        Format-LoggingState -Status $status | Should -Be "Send: $(& $known 'SendProtocol') | Recv: $(& $known 'ReceiveProtocol') | Conn:ON | Track:ON | Pipe:OFF"
    }
}

Describe 'Header Analyzer views' {
    # Expected lines: what the v0.7.10 window showed for the same headers in the lab
    BeforeAll {
        $script:Headers = Parse-EmailHeaders -HeaderText ([System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures/t38-headers.txt')))
    }

    It 'the summary' {
        Get-Lines (Format-HeaderSummary -Result $script:Headers) | Should -Be @(
            'Message-ID : <t38-header@example.org>'
            'From       : Sender <sender@example.org>'
            'To         : t29user1@modauth.lab'
            'Subject    : T38 header sample'
            'Date       : Mon, 21 Dec 2026 10:00:00 +0500'
            'Return-Path: sender@example.org'
            ''
            'SPF        : pass'
            'DKIM       : pass'
            'DMARC      : pass'
            'DKIM-Sig   : d=example.org s=sel1 a=rsa-sha256'
            ''
            'ARC        : i=1 d=example.net cv=none'
            'ARC-Auth   : i=1; edge.example.net; spf=pass; dkim=pass'
            ''
            'Total Hops : 3'
        )
    }

    It 'the hops, numbered from the sender, with their levels' {
        $rows = @(Get-HopRows -Hops $script:Headers.Hops)
        @($rows | ForEach-Object { "$($_.'#') $($_.From) $($_.By) $($_.TLS) $($_.Delay) $(Get-RowLevel -Kind Hop -Value $_.Delay)" }) | Should -Be @(
            '1 sender.example.org edge.example.net True 00:00:00 Ok'
            '2 edge.example.net MA-EXCH01.modauth.lab False 00:00:10 Error'
            '3 MA-EXCH01.modauth.lab MA-EXCH01.modauth.lab True 00:00:03 Warning'
        )
        ($rows[0].PSObject.Properties.Name -join ',') | Should -Be '#,From,By,With,TLS,Timestamp,Delay'
    }

    It 'the header table: X- headers first, a repeated one gives a row per value' {
        @(Get-HeaderRows -Result $script:Headers | ForEach-Object { $_.Header }) | Should -Be @(
            'X-MS-Exchange-Organization-SCL', 'X-Test-Header', 'X-Test-Header', 'Arc-Seal', 'Arc-Authentication-Results',
            'Dkim-Signature', 'DKIM-Signature', 'Content-Type', 'Mime-Version')
        @(Get-HeaderRows -Result $script:Headers | Where-Object { $_.Header -eq 'X-Test-Header' } | ForEach-Object { $_.Value }) | Should -Be @('one', 'two')
    }

    It 'no hops, no rows' {
        @(Get-HopRows -Hops $null).Count | Should -Be 0
    }
}

Describe 'Diagnostics views' {
    BeforeAll {
        $script:Empty = [PSCustomObject]@{
            Health = 'Bad'; Issues = @('No MX records', 'No SPF record'); MX = @(); SPF = @{ Record = $null }; DKIM = @{ Record = $null }
            DMARC = @{ Record = $null }; Autodiscover = [PSCustomObject]@{ Found = $true; HostName = 'autodiscover.x'; CName = $null; IPAddresses = @('10.0.0.1'); SRV = $null }
        }
        $script:Full = [PSCustomObject]@{
            Health = 'Good'; Issues = @(); MX = @([PSCustomObject]@{ Priority = 10; MailServer = 'mx.x'; IP = '192.0.2.1' })
            SPF = @{ Record = 'v=spf1 -all'; Qualifier = '-all' }; DKIM = @{ Record = 'k=rsa'; Selector = 's1'; KeyType = 'rsa' }
            DMARC = @{ Record = 'v=DMARC1'; Policy = 'reject'; SubdomainPolicy = 'none'; Percentage = 100; ReportUri = 'mailto:d@x' }
            Autodiscover = [PSCustomObject]@{ Found = $true; HostName = 'autodiscover.x'; CName = 'mail.x'; IPAddresses = @(); SRV = [PSCustomObject]@{ Target = 'mail.x'; Port = 443; Priority = 0 } }
        }
    }

    It 'a DNS report with both views' {
        $v = Get-DnsHealthView -Domain 'x' -Data @{ Internal = $script:Empty; External = $script:Full; ExternalDns = '8.8.8.8'; ExternalError = $null }
        $v.Status | Should -Be 'DNS check: internal=BAD, external=GOOD'
        Get-Lines $v.Text | Should -Be @(
            '=' * 60; 'DOMAIN MAIL HEALTH: x'; '=' * 60
            ''; '---------- INTERNAL VIEW (system DNS) ----------'; 'Health: BAD'; 'Issues: No MX records; No SPF record'
            ''; '--- MX RECORDS ---'; '  No MX records found'
            ''; '--- SPF ---'; '  No SPF record'
            ''; '--- DKIM ---'; '  No DKIM record found'
            ''; '--- DMARC ---'; '  No DMARC record'
            ''; '--- AUTODISCOVER ---'; '  autodiscover.x A: 10.0.0.1'
            ''; '---------- EXTERNAL VIEW (8.8.8.8) ----------'; 'Health: GOOD'
            ''; '--- MX RECORDS ---'; '  Priority: 10  Server: mx.x  IP: 192.0.2.1'
            ''; '--- SPF ---'; '  Record: v=spf1 -all'; '  Qualifier: -all'
            ''; '--- DKIM ---'; '  Selector: s1'; '  Key Type: rsa'; '  Record: k=rsa'
            ''; '--- DMARC ---'; '  Record: v=DMARC1'; '  Policy: reject'; '  Subdomain Policy: none'; '  Percentage: 100'; '  Report URI: mailto:d@x'
            ''; '--- AUTODISCOVER ---'; '  autodiscover.x CNAME -> mail.x'; '  SRV _autodiscover._tcp -> mail.x:443 (priority 0)'
        )
    }

    It 'an external view that failed, and one that was not asked for' {
        $v = Get-DnsHealthView -Domain 'x' -Data @{ Internal = $script:Full; External = $null; ExternalDns = '8.8.8.8'; ExternalError = 'timeout' }
        $v.Status | Should -Be 'DNS check: internal=GOOD, external=N/A'
        (Get-Lines $v.Text)[-2] | Should -Be '  Query failed: timeout'
        (Get-DnsHealthView -Domain 'x' -Data @{ Internal = $script:Full; External = $null; ExternalDns = '' }).Text | Should -Not -Match 'EXTERNAL'
    }

    It 'rules: six columns, and a card with every property' {
        $rule = [PSCustomObject]@{ Name = 'r1'; State = 'Enabled'; Priority = 0; Mode = 'Enforce'; Conditions = 'c'; Actions = 'a'; Comments = 'why' }
        $rows = @(Get-RuleRows -Rules @($rule))
        $rows.Count | Should -Be 1
        ($rows[0].PSObject.Properties.Name -join ',') | Should -Be 'Name,State,Priority,Mode,Conditions,Actions'
        @(Get-RuleRows -Rules @()).Count | Should -Be 0
        Get-Lines (Format-RuleCard -Rule $rule) | Should -Be @('Name: r1', 'State: Enabled', 'Priority: 0', 'Mode: Enforce', 'Conditions: c', 'Actions: a', 'Comments: why')
    }

    It 'certificate rows' {
        $c = [PSCustomObject]@{ Subject = 'CN=a'; Issuer = 'CN=ca'; NotAfter = 'soon'; DaysUntilExpiry = 5; Status = 'Expiring'; Services = 'SMTP'; Thumbprint = 'AA' }
        $rows = @(Get-CertificateRows -Certificates @($c))
        ($rows[0].PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ';' | Should -Be 'Subject=CN=a;Issuer=CN=ca;NotAfter=soon;DaysUntilExpiry=5;Status=Expiring;Services=SMTP'
        @(Get-CertificateRows -Certificates $null).Count | Should -Be 0
    }

    It 'certificate bindings: failures first, and no ERROR line without a failure' {
        $b = @(
            [PSCustomObject]@{ ConnectorType = 'Send'; ConnectorName = 's1'; CertSubject = 'CN=a'; CertStatus = 'Valid'; CertExpiry = '2027' }
            [PSCustomObject]@{ ConnectorType = 'Receive'; ConnectorName = 'r1'; CertSubject = $null }
        )
        Get-Lines (Format-CertificateBindings -Bindings $b -Failures @('Send: denied')) | Should -Be @(
            'CONNECTOR CERTIFICATE BINDINGS'; '=' * 60; 'ERROR: Send: denied'
            '[Send] s1'; '  Cert: CN=a  Status: Valid  Expires: 2027'; ''
            '[Receive] r1'; '  No certificate bound'
        )
        Format-CertificateBindings -Bindings $b -Failures @() | Should -Not -Match 'ERROR'
    }
}
