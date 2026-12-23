# Findings of the v0.7.7 and v0.7.8 review (T-33). Event sequences of R2, R6 and R8
# are the ones Exchange logged in the lab, with other addresses.
BeforeDiscovery {
    $script:HasWinForms = $PSVersionTable.PSEdition -eq 'Desktop'
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')

    $script:T0 = Get-Date '2026-12-22 03:00'
    $script:Expanded = '[{LED=250 2.1.5 RESOLVER.GRP.Expanded; distribution list expanded};{MSG=};{FQDN=};{IP=};{LRT=}]'
    $script:Forwarded = '[{LED=250 2.1.5 RESOLVER.FWD.Forwarded; recipient forwarded};{MSG=};{FQDN=};{IP=};{LRT=}]'
    function script:New-Ev {
        param([int]$Sec, [string]$EventId, [string]$MessageId, [string[]]$Recipients = @(), [string]$Related, [string[]]$Status = @(), [string]$ConnectorId = '')
        [PSCustomObject]@{
            Timestamp = $script:T0.AddSeconds($Sec); EventId = $EventId; MessageId = $MessageId; InternalMessageId = '1'
            Sender = 's@x.test'; Recipients = $Recipients; RecipientStatus = $Status; RelatedRecipientAddress = $Related
            TotalBytes = 1000; ConnectorId = $ConnectorId; ServerHostname = 'EX01'
        }
    }
    function script:Get-One { param($Events) $m = @(Get-MessageSummary -TrackingData $Events); $m.Count | Should -Be 1; $m[0] }

    # Two servers, EX02 does not answer
    function script:Get-Queue {
        [CmdletBinding()] param($Server, $Filter)
        if ("$Server" -eq 'EX02') { throw 'EX02 is not reachable' }
        [PSCustomObject]@{ Identity = "$Server\Submission"; DeliveryType = 'Undefined'; Status = 'Ready'; MessageCount = 0; NextHopDomain = 'Submission'; NextHopConnector = ''; LastError = ''; Velocity = 0 }
    }
    function script:Get-SendConnector { [CmdletBinding()] param() [PSCustomObject]@{ Name = 'Out'; Enabled = $true; ProtocolLoggingLevel = 'None'; TlsCertificateName = $null } }
    function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) [PSCustomObject]@{ Name = 'In'; Enabled = $true; ProtocolLoggingLevel = 'None' } }
    function script:Get-MessageTrackingLog { [CmdletBinding()] param($Server, $Start, $End, $ResultSize, $EventId, $MessageId, $Sender, $Recipients, $MessageSubject) }

    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'ExchangeRetry.WinForms.ps1'), [ref]$null, [ref]$null)
    $script:Job = {
        param([string]$Name)
        @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and
            $a.GetCommandName() -eq 'Start-Request' -and $a.Extent.Text -match "New-${Name}Request" }, $true))
    }
    $script:Assigned = {
        param([string]$Variable)
        $script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($a.Left)" -eq "`$$Variable" }, $true).Extent.Text
    }
}

Describe 'R1: Statistics fold the events once' {
    BeforeAll {
        $script:Load = @(for ($i = 0; $i -lt 200; $i++) {
            $c = "EX01\C$($i % 4)"
            New-Ev $i 'RECEIVE' "<m$i>" "r$($i % 7)@x.test" -ConnectorId $c
            New-Ev $i 'AGENTINFO' "<m$i>" "r$($i % 7)@x.test"
            New-Ev $i 'DELIVER' "<m$i>" "r$($i % 7)@x.test" -ConnectorId $c
        })
        function script:Get-MessageTrackingLog { [CmdletBinding()] param($Server, $Start, $End, $ResultSize) $script:Load }
    }

    It 'Get-StatisticsData calls Get-MessageSummary one time' {
        Mock Get-MessageSummary { [PSCustomObject]@{ Sender = 'a@x.test'; RecipientStatus = [ordered]@{ 'r@x.test' = 'Delivered' }; Status = 'Delivered'; RecipientsDelivered = 1; RecipientsFailed = 0; RecipientsPending = 0; Deferred = $false; TotalBytes = 1; FirstSeen = $script:T0; Received = $script:T0 } }
        $null = Get-StatisticsData -Server 'EX01' -Start $script:T0 -End $script:T0.AddHours(1)
        Should -Invoke Get-MessageSummary -Times 1 -Exactly
    }

    It 'gives the same figures as each function on its own' {
        $d = Get-StatisticsData -Server 'EX01' -Start $script:T0 -End $script:T0.AddHours(1)
        foreach ($p in @{ N = 'Sender'; F = 'Get-SenderStatistics' }, @{ N = 'Recipient'; F = 'Get-RecipientStatistics' }, @{ N = 'Domain'; F = 'Get-DomainStatistics' }, @{ N = 'Hourly'; F = 'Get-HourlyStatistics' }) {
            $own = @(& $p.F -TrackingData $script:Load)
            ($d.($p.N) | ConvertTo-Json -Depth 4) | Should -Be ($own | ConvertTo-Json -Depth 4) -Because $p.N
        }
    }

    It 'counts the unique messages of every connector' {
        $c = @(Get-ConnectorStatistics -TrackingData $script:Load)
        $c.Count | Should -Be 4
        $c | ForEach-Object { $_.UniqueMessages | Should -Be 50 }
    }
}

Describe 'R2, R6: replaced recipient addresses' {
    It 'a forward without a local copy is Delivered, the forwarding mailbox is no recipient (lab)' {
        $m = Get-One @(
            New-Ev 0 'RECEIVE'  '<a>' 'user2@x.test'
            New-Ev 1 'REDIRECT' '<a>' 'user3@x.test' -Related 'user2@x.test'
            New-Ev 1 'DROP'     '<a>' 'user2@x.test' -Status $script:Forwarded
            New-Ev 2 'DELIVER'  '<a>' 'user3@x.test'
        )
        $m.Status | Should -Be 'Delivered'
        @($m.RecipientStatus.Keys) | Should -Be @('user3@x.test')
    }

    It 'a forward with a local copy needs both mailboxes (lab)' {
        $ev = @(
            New-Ev 0 'RECEIVE'  '<a>' 'user1@x.test'
            New-Ev 1 'REDIRECT' '<a>' 'user3@x.test' -Related 'user1@x.test'
            New-Ev 1 'REDIRECT' '<a>' 'user1@x.test' -Related 'user1@x.test'
            New-Ev 2 'DELIVER'  '<a>' 'user3@x.test'
        )
        (Get-One $ev).Status | Should -Be 'Pending'
        $m = Get-One ($ev + (New-Ev 3 'DELIVER' '<a>' 'user1@x.test'))
        $m.Status | Should -Be 'Delivered'
        $m.RecipientsDelivered | Should -Be 2
    }

    It 'a nested group reached from two parents is not left Pending (lab)' {
        $m = Get-One @(
            New-Ev 0 'RECEIVE' '<a>' 'alias@x.test', 'parentb@x.test'
            New-Ev 1 'RESOLVE' '<a>' 'parenta@x.test' -Related 'alias@x.test'
            New-Ev 1 'EXPAND'  '<a>' 'inner@x.test' -Related 'parentb@x.test'
            New-Ev 1 'EXPAND'  '<a>' @() -Related 'parenta@x.test'
            New-Ev 1 'DUPLICATEEXPAND' '<a>' 'inner@x.test' -Related 'parenta@x.test'
            New-Ev 1 'EXPAND'  '<a>' 'user1@x.test', 'user2@x.test' -Related 'inner@x.test'
            New-Ev 2 'DROP'    '<a>' 'parenta@x.test', 'parentb@x.test', 'inner@x.test' -Status $script:Expanded, $script:Expanded, $script:Expanded
            New-Ev 3 'DELIVER' '<a>' 'user1@x.test', 'user2@x.test'
        )
        $m.Status | Should -Be 'Delivered'
        @($m.RecipientStatus.Keys | Sort-Object) | Should -Be @('user1@x.test', 'user2@x.test')
    }

    It 'the order of EXPAND events with one timestamp does not matter' {
        $m = Get-One @(
            New-Ev 0 'RECEIVE' '<a>' 'parent@x.test'
            New-Ev 1 'EXPAND'  '<a>' 'user1@x.test' -Related 'inner@x.test'
            New-Ev 1 'EXPAND'  '<a>' 'inner@x.test' -Related 'parent@x.test'
            New-Ev 2 'DELIVER' '<a>' 'user1@x.test'
        )
        $m.Status | Should -Be 'Delivered'
        @($m.RecipientStatus.Keys) | Should -Be @('user1@x.test')
    }

    It 'any order of the input gives the same result, also with one timestamp for all events' {
        $ev = @(
            New-Ev 1 'RECEIVE' '<a>' 'parent@x.test'
            New-Ev 1 'EXPAND'  '<a>' 'inner@x.test' -Related 'parent@x.test'
            New-Ev 1 'EXPAND'  '<a>' 'user1@x.test' -Related 'inner@x.test'
            New-Ev 1 'DROP'    '<a>' 'parent@x.test', 'inner@x.test' -Status $script:Expanded, $script:Expanded
            New-Ev 1 'DELIVER' '<a>' 'user1@x.test'
        )
        for ($i = 0; $i -lt $ev.Count; $i++) {
            $turned = @($ev[$i..($ev.Count - 1)]) + @($ev | Select-Object -First $i)
            foreach ($list in $turned, @($turned[($turned.Count - 1)..0])) {
                $m = Get-One $list
                $m.Status | Should -Be 'Delivered'
                @($m.RecipientStatus.Keys) | Should -Be @('user1@x.test')
            }
        }
    }

    It 'a DROP for another reason, or mixed reasons, stays a failure' {
        $other = '[{LED=550 5.7.1 RESOLVER.RST.Dropped; dropped}]'
        (Get-One @((New-Ev 0 'RECEIVE' '<a>' 'r@x.test'), (New-Ev 1 'DROP' '<a>' 'r@x.test' -Status $other))).Status | Should -Be 'Failed'
        (Get-One @((New-Ev 0 'RECEIVE' '<a>' 'r@x.test', 'g@x.test'), (New-Ev 1 'DROP' '<a>' 'r@x.test', 'g@x.test' -Status $other, $script:Expanded))).Status | Should -Be 'Failed'
    }

    It 'a FAIL of a group address counts, and an empty group is finished' {
        (Get-One @((New-Ev 0 'RECEIVE' '<a>' 'g@x.test'), (New-Ev 1 'FAIL' '<a>' 'g@x.test'))).Status | Should -Be 'Failed'
        (Get-One @((New-Ev 0 'RECEIVE' '<a>' 'g@x.test'), (New-Ev 1 'EXPAND' '<a>' @() -Related 'g@x.test'), (New-Ev 1 'DROP' '<a>' 'g@x.test' -Status $script:Expanded))).Status | Should -Be 'Delivered'
    }

    It 'POISONMESSAGE is Failed until a later delivery' {
        $ev = @((New-Ev 0 'RECEIVE' '<a>' 'r@x.test'), (New-Ev 1 'POISONMESSAGE' '<a>' @()))
        (Get-One $ev).Status | Should -Be 'Failed'
        (Get-One ($ev + (New-Ev 9 'DELIVER' '<a>' 'r@x.test'))).Status | Should -Be 'Delivered'
    }
}

Describe 'R8: an NDR received by a second server is not a message' {
    It 'is left out of the messages and counted once as NDR' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<a>' 'r@x.test'
            New-Ev 1 'FAIL'    '<a>' 'r@x.test'
            New-Ev 2 'DSN'     '<ndr>' 's@x.test'
            New-Ev 3 'RECEIVE' '<ndr>' 's@x.test'
            New-Ev 4 'DELIVER' '<ndr>' 's@x.test'
        )
        $s = Get-DeliveryStats -TrackingData $ev
        $s.Messages | Should -Be 1
        $s.Failed | Should -Be 1
        $s.NDR | Should -Be 1
        $s.DeliveryRate | Should -Be 0
    }
}

Describe 'R3: a server that did not answer is named' {
    It 'Get-QueueRead returns the queues of the others and the failure' {
        $r = Get-QueueRead -Server 'EX01', 'EX02'
        @($r.Queues).Count | Should -Be 1
        $r.Errors | Should -Match '^EX02: .*not reachable'
        { Get-QueueRead -Server 'EX02' } | Should -Throw '*EX02*not reachable*'
    }

    It 'Dashboard text, its result and the alerts name EX02, no "All clear"' {
        $d = Get-DashboardData -Server 'EX01', 'EX02'
        $d.Text | Should -Match 'INCOMPLETE, servers not read: EX02'
        $d.QueueError | Should -BeNullOrEmpty
        $d.QueueIncomplete | Should -Match 'EX02'
        $alerts = @(Test-TransportAlerts -QueueData $d.QueueData -QueueIncomplete $d.QueueIncomplete)
        $text = Format-AlertText -Alerts $alerts
        $text | Should -Match 'EX02'
        $text | Should -Not -Match 'All clear'
    }

    It 'the Queues report names EX02' {
        Get-TransportReportData -ReportType Queues -Server 'EX01', 'EX02' | Out-String | Should -Match 'INCOMPLETE, servers not read: EX02'
    }

    It 'the GUI passes it on: Dashboard to the alerts, Queues tab to its label' {
        $dash = (& $script:Job 'Dashboard')[0].Extent.Text
        $dash | Should -Match '-QueueIncomplete \$qPart'
        $q = @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Start-Request' -and $a.Extent.Text -match 'New-QueuesRequest' }, $true))
        $q.Count | Should -Be 1
        # The text with INCOMPLETE itself is checked in Views.Tests.ps1
        $q[0].Extent.Text | Should -Match 'Get-QueueStateView -Errors \$read\.Errors'
        $q[0].Extent.Text | Should -Match 'lblQueueState\.Text = \$view\.Text'
    }
}

Describe 'R4, R5: the CLI session' {
    BeforeAll {
        # Stand-ins for the remoting cmdlets; the exported module is a real one on disk
        $script:Stubs = {
            function New-PSSession { [CmdletBinding()] param($ConfigurationName, $ConnectionUri, $Authentication) $Log.Add("open $ConnectionUri $Authentication $ConfigurationName"); 'SESSION' }
            function Remove-PSSession { [CmdletBinding()] param($Session) $Log.Add("close $Session") }
            function Test-ExchangeManagementShell { $false }
            function Export-PSSession {
                [CmdletBinding()] param($Session, $OutputModule, $CommandName, [switch]$AllowClobber, [switch]$Force)
                $Log.Add("folder $OutputModule")
                $null = New-Item -ItemType Directory -Path $OutputModule
                if ($Mode -eq 'fail') { throw 'access denied' }
                if ($Mode -eq 'hangExport') { $Log.Add('hanging'); Start-Sleep -Seconds 60 }
                $body = if ($Mode -eq 'hangImport') { "param(`$s)`n`$global:Hang.Add('hanging'); Start-Sleep -Seconds 60" } else { "param(`$s)`nfunction Get-Queue { `"proxy `$s`" }`nfunction Get-TransportConfig { 'proxy' }" }
                Set-Content -LiteralPath (Join-Path $OutputModule ((Split-Path $OutputModule -Leaf) + '.psm1')) -Value $body
            }
        }
    }
    BeforeEach {
        $Log = [System.Collections.Generic.List[string]]::new()
        $Mode = 'ok'
        . $script:Stubs
    }

    It 'opens Kerberos, runs the action with the proxies, removes session and folder, also when the action fails' {
        Invoke-WithExchangeSession -Server 'ex01.x.test' -ScriptBlock { Get-Queue } | Should -Be 'proxy SESSION'
        $Log[0] | Should -Be 'open http://ex01.x.test/PowerShell/ Kerberos Microsoft.Exchange'
        $Log[2] | Should -Be 'close SESSION'
        Test-Path -LiteralPath $Log[1].Substring(7) | Should -BeFalse
        $Log.Clear()
        { Invoke-WithExchangeSession -Server 'ex01.x.test' -ScriptBlock { throw 'query failed' } } | Should -Throw '*query failed*'
        $Log | Should -Contain 'close SESSION'
        @(Get-Module 'ExchangeRetryRemote-*').Count | Should -Be 0
    }

    It 'closes the session and names the server when the export fails' {
        $Mode = 'fail'
        { Invoke-WithExchangeSession -Server 'ex01' -ScriptBlock { 'x' } } | Should -Throw "*Failed to connect to Exchange server 'ex01'*access denied*"
        $Log | Should -Contain 'close SESSION'
        Test-Path -LiteralPath $Log[1].Substring(7) | Should -BeFalse
    }

    It 'commands of the same name in the console survive the run (R5)' {
        $keep = Get-Item function:global:Get-TransportConfig -ErrorAction SilentlyContinue
        try {
            function global:Get-TransportConfig { 'mine' }
            Invoke-WithExchangeSession -Server 'ex01' -ScriptBlock { Get-TransportConfig } | Should -Be 'proxy'
            Get-TransportConfig | Should -Be 'mine'
        } finally {
            Remove-Item function:global:Get-TransportConfig -ErrorAction SilentlyContinue
            if ($keep) { Set-Item function:global:Get-TransportConfig $keep.ScriptBlock }
        }
    }

    It 'exports only the commands the CLI uses' {
        Mock Export-PSSession { $script:Names = $CommandName }
        $c = @{ Session = $null; ModulePath = $null }
        Open-ExchangeCliSession -Server 'ex01' -Connection $c
        $c.Session | Should -Be 'SESSION'
        $script:Names | Should -Contain 'Get-MessageTrackingLog'
        @($script:Names | Where-Object { $_ -notmatch '^Get-' }).Count | Should -Be 0
    }

    It 'Ctrl+C during the <_> closes the session and removes the folder (R4)' -ForEach 'hangExport', 'hangImport' {
        $log = [System.Collections.Generic.List[string]]::new()
        $ps = [powershell]::Create()
        try {
            $null = $ps.AddScript({
                param($Core, $Stubs, $Log, $Mode)
                $global:Hang = $Log
                . $Core
                . ([scriptblock]::Create($Stubs))
                Invoke-WithExchangeSession -Server 'ex01' -ScriptBlock { $Log.Add('action ran') }
            }.ToString()).AddArgument((Join-Path $script:RepoRoot 'lib/Core.ps1')).AddArgument($script:Stubs.ToString()).AddArgument($log).AddArgument($_)
            $null = $ps.BeginInvoke()
            for ($i = 0; $i -lt 200 -and -not $log.Contains('hanging'); $i++) { Start-Sleep -Milliseconds 100 }
            $log | Should -Contain 'hanging'
            $ps.Stop()
        } finally { $ps.Dispose() }
        $log | Should -Contain 'close SESSION'
        $log | Should -Not -Contain 'action ran'
        $folder = @($log | Where-Object { $_ -like 'folder *' })[0].Substring(7)
        Test-Path -LiteralPath $folder | Should -BeFalse
    }
}

Describe 'R15, R16: connecting' {
    It 'accepts host names, refuses "<_>"' -ForEach 'http://ex01', 'ex01/x', 'ex01:8080', 'user@ex01', 'ex 01', '', "ex01`n", '-ex01', 'ex01-', 'ex01..x' {
        { Assert-ExchangeServerName -Server $_ } | Should -Throw '*is not a server name*'
        foreach ($ok in 'ex01', 'EX-01.contoso.com', '10.0.0.5', 'ex_01') { { Assert-ExchangeServerName -Server $ok } | Should -Not -Throw }
    }

    It 'both connect functions refuse a URL before opening a session' {
        Mock New-PSSession { throw 'must not connect' }
        { Connect-ExchangeRemote -Server 'evil.test/x?' } | Should -Throw '*is not a server name*'
        { Open-ExchangeCliSession -Server 'evil.test/x?' -Connection @{} } | Should -Throw '*is not a server name*'
    }
}

Describe 'R9, R10: tracking search' {
    BeforeAll {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($Server, $Start, $End, $ResultSize, $EventId, $MessageId, $Sender, $Recipients, $MessageSubject)
            $script:Asked = $PSBoundParameters
            1..5 | ForEach-Object { New-Ev $_ 'RECEIVE' "<m$_>" 'r@x.test' }
        }
    }

    It 'the Recipient field filters by recipient' {
        $p = New-TrackingSearchParams -Start $script:T0 -End $script:T0.AddHours(1) -Recipient ' r@x.test ' -EventId 'All' -Server @()
        $p.Keys | Sort-Object | Should -Be @('End', 'Recipient', 'Start')
        $null = Get-MessageTrackingRead @p
        $script:Asked['Recipients'] | Should -Be 'r@x.test'
    }

    It 'says when the limit was reached, per server, and is silent otherwise' {
        $r = Get-MessageTrackingRead -Server 'EX01' -ResultSize 5
        $r.LimitedServers | Should -Be @('EX01')
        Format-TrackingLimitNote -Servers $r.LimitedServers -ResultSize 5 | Should -Match 'LIMIT REACHED: only 5 events were read from EX01'
        $r = Get-MessageTrackingRead -Server 'EX01' -ResultSize 6
        Format-TrackingLimitNote -Servers $r.LimitedServers -ResultSize 6 | Should -BeNullOrEmpty
        @((Get-MessageTrackingRead -Server 'EX01' -ResultSize Unlimited).LimitedServers).Count | Should -Be 0
    }

    It 'the CLI and the Message Tracking tab show the note' {
        Get-Content -Raw (Join-Path $script:RepoRoot 'ExchangeTrace.ps1') | Should -Match 'Format-TrackingLimitNote'
        $jobs = @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Start-Request' -and $a.Extent.Text -match 'Get-TrackingResultView' }, $true))
        $jobs.Count | Should -Be 1
        # The view adds the note, checked in Views.Tests.ps1
        $jobs[0].Extent.Text | Should -Match 'Get-TrackingResultView -Read \$read'
        $jobs[0].Extent.Text | Should -Match 'lblTrackCount\.Text = \$view\.Text'
    }
}

Describe 'B4: failures are not shown as empty data' {
    It 'recent errors: all servers failed throws, some failed is named' {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($Server, $Start, $ResultSize, $EventId)
            if ("$Server" -eq 'EX02') { throw 'RPC server is unavailable' }
            if ($EventId -eq 'FAIL') { New-Ev 1 'FAIL' '<a>' 'r@x.test' }
        }
        { Get-RecentErrorRead -Server 'EX02' } | Should -Throw '*EX02*RPC server*'
        $v = Get-ErrorSummaryView -Read (Get-RecentErrorRead -Server 'EX01', 'EX02')
        $v.Text | Should -Match '^FAIL: 1 \| DEFER: 0 \| DSN: 0 \| INCOMPLETE, not read: EX02'
        $v.Warn | Should -BeTrue
        (Get-ErrorSummaryView -Read (Get-RecentErrorRead -Server 'EX01')).Warn | Should -BeFalse
    }

    It 'transport rules and certificates throw' {
        function script:Get-TransportRule { [CmdletBinding()] param() throw 'access denied' }
        function script:Get-ExchangeCertificate { [CmdletBinding()] param($Server) throw 'access denied' }
        { Get-ExchangeTransportRules } | Should -Throw '*access denied*'
        { Get-ExchangeCertificates } | Should -Throw '*access denied*'
        $f = New-Object System.Collections.ArrayList
        $null = Get-ConnectorCertificateBindings -Failures $f -WarningAction SilentlyContinue
        "$f" | Should -Match 'Failed to get certificates'
    }
}

Describe 'B6: protocol logging toggle' {
    BeforeAll {
        $script:NewStatus = {
            param($Send, $Receive, $SendErr, $RecvErr)
            [PSCustomObject]@{ SendConnectors = $Send; ReceiveConnectors = $Receive; ConnectorErrors = @{ Send = $SendErr; Receive = $RecvErr } }
        }
        $script:C = { param($n, $l) [PSCustomObject]@{ Name = $n; ProtocolLoggingLevel = $l } }
    }

    It 'judges the selected type only and lists what the action changes' {
        $st = & $script:NewStatus @() @((& $script:C 'A' 'Verbose'), (& $script:C 'B' 'None'))
        $v = Get-ProtocolLoggingView -Status $st -LogType ReceiveProtocol
        $v.Action | Should -Be 'Disable'
        $v.NewState | Should -BeFalse
        $v.Connectors | Should -Be @('A')
        $v = Get-ProtocolLoggingView -Status $st -LogType SendProtocol
        $v.Action | Should -Be 'Enable'
        $v.Total | Should -Be 0
    }

    It 'offers no action when the state is unknown' {
        (Get-ProtocolLoggingView -Status $null -LogType SendProtocol).Known | Should -BeFalse
        $v = Get-ProtocolLoggingView -Status (& $script:NewStatus @() @() 'denied') -LogType SendProtocol
        $v.Known | Should -BeFalse
        $v.Reason | Should -Match 'denied'
    }

    It 'the prompt names the server and connectors, or the organization for send connectors' {
        $st = & $script:NewStatus @((& $script:C 'Out' 'None')) @((& $script:C 'EX01\In' 'None'))
        $t = Format-ProtocolLoggingPrompt -View (Get-ProtocolLoggingView -Status $st -LogType ReceiveProtocol) -Server 'EX01'
        $t | Should -Match 'Enable protocol logging for 1 of 1 receive connector\(s\) on EX01\?'
        $t | Should -Match 'EX01\\In'
        Format-ProtocolLoggingPrompt -View (Get-ProtocolLoggingView -Status $st -LogType SendProtocol) -Server 'EX01' | Should -Match 'whole organization'
    }

    It 'the GUI reads the state again before asking, and logs the change' {
        $click = $script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($a.Expression)" -eq '$btnToggleLogging' -and "$($a.Member)" -eq 'Add_Click' }, $true).Extent.Text
        $click | Should -Match 'New-LoggingStatusRequest'
        $click | Should -Not -Match 'New-LoggingChangeRequest'
        $change = & $script:Assigned 'confirmLoggingChange'
        $change | Should -Match 'Format-ProtocolLoggingPrompt'
        @([regex]::Matches($change, 'Write-OperatorLog')).Count | Should -Be 2
        $change.IndexOf('Format-ProtocolLoggingPrompt') | Should -BeLessThan $change.IndexOf('New-LoggingChangeRequest')
    }
}

Describe 'B7, B8, B11, B12' {
    It 'B7: hop delays over a minute are High' {
        Get-HopDelayLevel '00:05:00' | Should -Be 'High'
        Get-HopDelayLevel '1.00:00:00' | Should -Be 'High'
        Get-HopDelayLevel ([TimeSpan]::FromSeconds(3)) | Should -Be 'Medium'
        Get-HopDelayLevel '00:00:01' | Should -Be 'Low'
        Get-HopDelayLevel '' | Should -Be 'Low'
    }

    It 'B8: one running job counts as one' {
        . (Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1')
        $keep = $script:AsyncJobs
        try {
            $script:AsyncJobs = [System.Collections.ArrayList]@(@{ Status = 'Running'; Name = 'a'; Id = 1 }, @{ Status = 'Completed'; Name = 'b'; Id = 2 })
            Get-RunningJobCount | Should -Be 1
        } finally { $script:AsyncJobs = $keep }
    }

    It 'B11: a single connector is counted' {
        $t = (Get-DashboardData -Server 'EX01').Text
        $t | Should -Match 'Send Connectors: 1\r?\n\s+Enabled  : 1\r?\n\s+Disabled : 0'
        $t | Should -Match 'Receive Connectors: 1\r?\n\s+Enabled  : 1\r?\n\s+Disabled : 0'
    }

    It 'B12: the filter looks at values, not at property names' {
        $rows = @([PSCustomObject]@{ Identity = 'EX01\1'; Status = 'Retry' }, [PSCustomObject]@{ Identity = 'EX01\2'; Status = 'Ready' })
        @(Select-RowByText -Data $rows -Text 'status').Count | Should -Be 0
        @(Select-RowByText -Data $rows -Text 'retry').Count | Should -Be 1
        @(Select-RowByText -Data $rows -Text '01\').Count | Should -Be 2
        @(Select-RowByText -Data $rows -Text '').Count | Should -Be 2
        @(Select-RowByText -Data @() -Text 'x').Count | Should -Be 0
    }
}

Describe 'R11, R12, R13: GUI' {
    It 'R11: Search stands before the End text, which changes its length' {
        $row = @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($a.Member)" -eq 'AddRange' -and $a.Extent.Text -match 'btnTrackSearch' }, $true))
        $row.Count | Should -Be 1
        $row[0].Extent.Text.IndexOf('btnTrackSearch') | Should -BeLessThan $row[0].Extent.Text.IndexOf('lblTrkEndMode')
    }

    It 'R13: a failed Statistics load clears the grids and says so' {
        $f = & $script:Assigned 'showStatsFailure'
        $f | Should -Match 'STATISTICS UNAVAILABLE'
        foreach ($g in 'dgvStatSender', 'dgvStatRecip', 'dgvStatDomain', 'dgvStatHourly', 'dgvStatConnector') { $f | Should -Match "\`$$g\b" }
        $job = @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Start-Request' -and $a.Extent.Text -match 'Format-StatisticsStatus' }, $true))[0].Extent.Text
        $job.Substring($job.IndexOf('-OnError')) | Should -Match '\$showStatsFailure'
    }

    It 'R12: a refresh keeps the selected queue, and selects nothing when it is gone' -Skip:(-not $HasWinForms) {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        foreach ($n in 'ConvertTo-DataTable', 'Set-DGVData') {
            $fn = $script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true)
            if ($fn) { . ([scriptblock]::Create($fn.Extent.Text)) }
        }
        function Update-StatusBar { param($m) throw $m }
        $rows = { param([string[]]$ids) @($ids | ForEach-Object { [PSCustomObject]@{ Identity = $_; Status = 'Retry' } }) }
        $form = New-Object System.Windows.Forms.Form
        $grid = New-Object System.Windows.Forms.DataGridView
        try {
            $grid.SelectionMode = 'FullRowSelect'
            $grid.AllowUserToAddRows = $false
            $form.Controls.Add($grid)
            $null = $form.Handle; $null = $grid.Handle
            Set-DGVData -DGV $grid -Data (& $rows 'q1', 'q2', 'q3') -KeyColumns 'Identity'
            $grid.Rows.Count | Should -Be 3
            $grid.SelectedRows.Count | Should -Be 0
            $grid.CurrentCell = $grid.Rows[1].Cells[0]
            Set-DGVData -DGV $grid -Data (& $rows 'q0', 'q1', 'q2', 'q3') -KeyColumns 'Identity'
            @($grid.SelectedRows | ForEach-Object { $_.Cells['Identity'].Value }) | Should -Be @('q2')
            $grid.CurrentRow.Cells['Identity'].Value | Should -Be 'q2'
            Set-DGVData -DGV $grid -Data (& $rows 'q0', 'q1', 'q3') -KeyColumns 'Identity'
            $grid.SelectedRows.Count | Should -Be 0
            # A failed read empties the grid: the next good one must not pick a queue
            Set-DGVData -DGV $grid -Data @() -KeyColumns 'Identity'
            Set-DGVData -DGV $grid -Data (& $rows 'q0', 'q1') -KeyColumns 'Identity'
            $grid.SelectedRows.Count | Should -Be 0
        } finally { $form.Dispose() }
    }
}
