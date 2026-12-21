BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')

    # Tracking events of the T-29 run, scenario S1 (MA-EXCH01, 2026-12-21 08:55-09:13:30):
    # 202 events, 35 messages accepted (25 delivered, 10 failed) and 10 NDRs
    $script:T29 = @(Import-Csv -Path (Join-Path $PSScriptRoot 'fixtures/t29-s1-tracking.csv'))

    # The same events as Get-MessageTrackingLog returns them: arrays, not joined text
    function script:ConvertTo-TrackingEvent {
        param([Parameter(ValueFromPipeline)]$Row)
        process {
            [PSCustomObject]@{
                Timestamp         = [datetime]$Row.Timestamp
                EventId           = $Row.EventId
                Source            = $Row.Source
                InternalMessageId = $Row.InternalMessageId
                MessageId         = $Row.MessageId
                Sender            = $Row.Sender
                Recipients        = @(Split-RecipientList $Row.Recipients)
                RecipientStatus   = @(if ($Row.RecipientStatus) { $Row.RecipientStatus })
                TotalBytes        = [long]$Row.TotalBytes
                MessageSubject    = "subject of $($Row.MessageId)"
                SourceContext     = ''
                ServerHostname    = 'MA-EXCH01'
            }
        }
    }
    $script:T29Events = @($script:T29 | ConvertTo-TrackingEvent)
    # T-32 recount (rate over recipients): every one of the 35 S1 messages had a
    # single recipient (5 nouser, 3 nodns, RecipSize, SendSize.Org each to one
    # address), so recipients = messages: 25 of 35 delivered, 10 failed, no
    # Partial message, and the rate stays 71.4% - only its text names recipients.
    $script:Expected = '71.4% of recipients (25 of 35 recipients with an outcome delivered, 0 pending)'
}

Describe 'Delivery figures per message (N4, N6)' {

    It 'the fixture holds the T-29 S1 events' {
        $script:T29.Count | Should -Be 202
    }

    It 'counts 25 of 35 messages delivered on the T-29 events' {
        $s = Get-DeliveryStats -TrackingData $script:T29
        $s.Messages | Should -Be 35
        $s.Delivered | Should -Be 25
        $s.Failed | Should -Be 10
        $s.Pending | Should -Be 0
        $s.NDR | Should -Be 10
        $s.Partial | Should -Be 0
        $s.Recipients | Should -Be 35
        $s.RecipientsDelivered | Should -Be 25
        $s.RecipientsFailed | Should -Be 10
        $s.DeliveryRate | Should -Be 71.4
        Format-DeliveryRate -Stats $s | Should -Be $script:Expected
    }

    It 'gives the same result for joined text and for arrays of recipients' {
        $a = Get-DeliveryStats -TrackingData $script:T29
        $b = Get-DeliveryStats -TrackingData $script:T29Events
        foreach ($k in 'Messages', 'Delivered', 'Failed', 'Pending', 'NDR', 'DeliveryRate') { $b[$k] | Should -Be $a[$k] }
    }

    It 'treats a message without a final event as pending, not as failed' {
        $t = Get-Date '2026-12-21 10:00'
        $ev = @(
            [PSCustomObject]@{ Timestamp = $t; EventId = 'RECEIVE'; MessageId = '<a>'; Sender = 's@x.test'; Recipients = 'r@y.test'; TotalBytes = 100 }
            [PSCustomObject]@{ Timestamp = $t; EventId = 'RECEIVE'; MessageId = '<b>'; Sender = 's@x.test'; Recipients = 'r@y.test'; TotalBytes = 100 }
            [PSCustomObject]@{ Timestamp = $t.AddSeconds(5); EventId = 'SEND'; MessageId = '<b>'; Sender = 's@x.test'; Recipients = 'r@y.test'; TotalBytes = 100 }
        )
        $s = Get-DeliveryStats -TrackingData $ev
        $s.Messages | Should -Be 2
        $s.Delivered | Should -Be 1
        $s.Pending | Should -Be 1
        $s.DeliveryRate | Should -Be 100
    }

    It 'has no rate when nothing has finished' {
        $s = Get-DeliveryStats -TrackingData @()
        $s.DeliveryRate | Should -BeNullOrEmpty
        Format-DeliveryRate -Stats $s | Should -Match '^N/A'
    }
}

Describe 'Statistics count messages, not events (N4, N5)' {

    It 'By Sender: t29user1 sent 15 messages, all senders add up to 35' {
        $rows = @(Get-SenderStatistics -TrackingData $script:T29)
        ($rows | Where-Object Sender -eq 't29user1@modauth.lab').Messages | Should -Be 15
        ($rows | Measure-Object -Property Messages -Sum).Sum | Should -Be 35
        ($rows | Measure-Object -Property Failed -Sum).Sum | Should -Be 10
    }

    It 'By Recipient: one message per recipient, not one per event' {
        $rows = @(Get-RecipientStatistics -TrackingData $script:T29)
        ($rows | Where-Object Recipient -eq 'nouser1@modauth.lab').Messages | Should -Be 1
        ($rows | Measure-Object -Property Messages -Sum).Sum | Should -Be 35
    }

    It 'By Domain: each message counts once per domain' {
        $rows = @(Get-DomainStatistics -TrackingData $script:T29)
        $ext = $rows | Where-Object Domain -eq 't29-nodns.test'
        $ext.MessagesTo | Should -Be 3
        $ext.FailedTo | Should -Be 3
        ($rows | Where-Object Domain -eq 'modauth.lab').MessagesFrom | Should -Be 35
    }

    It 'By Domain: a defer counts only for the domain of the deferred recipient' {
        $t = Get-Date '2026-12-21 10:00'
        $ev = @(
            [PSCustomObject]@{ Timestamp = $t; EventId = 'RECEIVE'; MessageId = '<d>'; Sender = 's@x.test'; Recipients = 'a@y.test;b@z.test'; TotalBytes = 100 }
            [PSCustomObject]@{ Timestamp = $t.AddSeconds(5); EventId = 'DEFER'; MessageId = '<d>'; Sender = 's@x.test'; Recipients = 'b@z.test'; TotalBytes = 100 }
            [PSCustomObject]@{ Timestamp = $t.AddSeconds(6); EventId = 'SEND'; MessageId = '<d>'; Sender = 's@x.test'; Recipients = 'a@y.test'; TotalBytes = 100 }
        )
        $rows = @(Get-DomainStatistics -TrackingData $ev)
        ($rows | Where-Object Domain -eq 'z.test').DeferredTo | Should -Be 1
        ($rows | Where-Object Domain -eq 'y.test').DeferredTo | Should -Be 0
    }

    It 'By Hour is filled and binds to a grid table (N5)' {
        $rows = @(Get-HourlyStatistics -TrackingData $script:T29)
        $rows.Count | Should -Be 1
        $rows[0].Hour | Should -Be 9
        $rows[0].Messages | Should -Be 35
        $rows[0].DeliveryRate | Should -Be 71.4
        $table = ConvertTo-DataTable -Data $rows
        $table.Rows.Count | Should -Be 1
        $table.Columns['Hour'].DataType | Should -Be ([int])
    }

    It 'ConvertTo-DataTable stores ints that arrive wrapped in PSObject (N5)' {
        $wrapped = @(9, 10 | Sort-Object)
        $data = @([PSCustomObject]@{ Hour = $wrapped[0]; Rate = $null }, [PSCustomObject]@{ Hour = $wrapped[1]; Rate = 2.5 })
        $table = ConvertTo-DataTable -Data $data
        $table.Rows.Count | Should -Be 2
        $table.Rows[1]['Hour'] | Should -Be 10
    }
}

Describe 'Alerts (N6, N7, N8, N14)' {

    It 'raises the delivery alert from the per-message rate' {
        $s = Get-DeliveryStats -TrackingData $script:T29
        $alerts = @(Test-TransportAlerts -DeliveryStats $s)
        @($alerts | Where-Object { $_.Level -eq 'Critical' -and $_.Message -match '71\.4%' }).Count | Should -Be 1
    }

    It 'when queues could not be read, says so and builds no queue alert from other data' {
        $old = @([PSCustomObject]@{ Identity = 'EX01\6'; Status = 'Retry'; MessageCount = 6 })
        $alerts = @(Test-TransportAlerts -QueueData $old -QueueError 'cannot connect to the Transport service')
        @($alerts | Where-Object { $_.Message -match 'Queue data unavailable' }).Count | Should -Be 1
        @($alerts | Where-Object { $_.Message -match 'Retry queue' }).Count | Should -Be 0
    }

    It 'calls a Suspended queue suspended, not a retry queue' {
        $q = @([PSCustomObject]@{ Identity = 'EX01\6'; Status = 'Suspended'; MessageCount = 6; DeliveryType = 'SmartHostConnectorDelivery' })
        $alerts = @(Test-TransportAlerts -QueueData $q)
        @($alerts | Where-Object { $_.Message -match 'Retry queue' }).Count | Should -Be 0
        @($alerts | Where-Object { $_.Message -match "'EX01\\6' is Suspended" }).Count | Should -Be 1
    }

    It 'puts each alert on its own line for a WinForms TextBox' {
        $a = @(
            @{ Level = 'Warning'; Message = 'one'; Timestamp = Get-Date }
            @{ Level = 'Critical'; Message = 'two'; Timestamp = Get-Date }
        )
        (Format-AlertText -Alerts $a) -split "`r`n" | Should -HaveCount 2
    }
}

Describe 'Dashboard and Summary report (N6, N7, N10)' {
    BeforeAll {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()]
            param($Server, $Start, $End, $ResultSize, $EventId)
            if ($EventId) { return @($script:T29Events | Where-Object EventId -eq $EventId) }
            $script:T29Events
        }
        function script:Get-SendConnector { [CmdletBinding()] param() }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) }
    }

    It 'Dashboard shows the per-message rate and returns its own queue read' {
        function script:Get-Queue {
            [CmdletBinding()] param($Server, $Filter)
            [PSCustomObject]@{ Identity = 'EX01\Submission'; DeliveryType = 'Undefined'; Status = 'Ready'; MessageCount = 0 }
        }
        $d = Get-DashboardData -Server 'EX01'
        $d.Text | Should -Match ([regex]::Escape("Delivery Rate : $script:Expected"))
        $d.DeliveryStats.DeliveryRate | Should -Be 71.4
        @($d.QueueData).Count | Should -Be 1
        $d.QueueError | Should -BeNullOrEmpty
    }

    It 'Dashboard reports a failed queue read instead of returning queue data' {
        function script:Get-Queue { [CmdletBinding()] param($Server, $Filter) throw "can't connect to the Microsoft Exchange Transport service" }
        $d = Get-DashboardData -Server 'EX01'
        $d.QueueError | Should -Match 'Transport service'
        @($d.QueueData).Count | Should -Be 0
    }

    It 'Summary report shows the same rate and the failure reason' {
        $text = Get-TransportReportData -ReportType Summary -Server 'EX01'
        $text | Should -Match ([regex]::Escape("Delivery Rate: $script:Expected"))
        $text | Should -Match 'FAIL \| t29user1@modauth.lab -> nouser1@modauth.lab \| 550 5\.1\.10 RESOLVER\.ADR\.RecipientNotFound; Recipient not found by SMTP address lookup\r?\n'
        $text | Should -Not -Match '\| \r?\n'
    }
}

Describe 'CLI ExchangeTrace.ps1 reports (N6, N10, N11)' {
    BeforeAll {
        $script:Cli = Join-Path $script:RepoRoot 'ExchangeTrace.ps1'
        $script:CliEvents = $script:T29Events
        # The CLI script runs in a child scope of the test and finds these stubs
        # by name (script scope: it also replaces stubs of earlier blocks).
        # Get-ExchangeServer makes the CLI see EMS, so it opens no session of its own.
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        function script:Get-MessageTrackingLog {
            [CmdletBinding()]
            param($Server, $Start, $End, $ResultSize, $EventId)
            # Unqualified: inside the CLI script, $script: is the CLI's own scope
            if ($EventId) { return @($CliEvents | Where-Object EventId -eq $EventId) }
            $CliEvents
        }
        function script:Get-Queue {
            [CmdletBinding()] param($Server)
            [PSCustomObject]@{ Identity = 'EX01\Submission'; Status = 'Ready'; MessageCount = 0 }
        }
        function script:Get-TransportConfig { [CmdletBinding()] param() [PSCustomObject]@{ GenerateCopyOfDSNFor = @() } }
        $script:RunCli = {
            param([string]$Report)
            (& $script:Cli -Report $Report -Server 'EX01' 6>&1 3>&1 | Out-String)
        }
    }

    It 'Summary shows the same rate as the GUI' {
        & $script:RunCli 'Summary' | Should -Match ([regex]::Escape("Delivery rate: $script:Expected"))
    }

    It 'Queues prints the count of a single queue' {
        & $script:RunCli 'Queues' | Should -Match 'Total queues: 1\r?\n'
    }

    It 'DSN prints the subject under each event and no empty lines' {
        $out = & $script:RunCli 'DSN'
        $out | Should -Match 'Subject: subject of <'
        $out | Should -Not -Match '\n {6}\r?\n'
    }
}

Describe 'Queue actions (N2)' {
    BeforeAll {
        $script:Calls = [System.Collections.Generic.List[string]]::new()
        function script:Get-Queue {
            [CmdletBinding()] param($Identity)
            [PSCustomObject]@{ Identity = $Identity; Status = $script:QueueStatus }
        }
        function script:Retry-Queue  { [CmdletBinding(SupportsShouldProcess)] param($Identity) $script:Calls.Add("Retry $Identity") }
        function script:Resume-Queue { [CmdletBinding(SupportsShouldProcess)] param($Identity) $script:Calls.Add("Resume $Identity") }
        function script:Suspend-Queue { [CmdletBinding(SupportsShouldProcess)] param($Identity) $script:Calls.Add("Suspend $Identity") }
    }
    BeforeEach { $script:Calls.Clear() }

    It 'Retry Queue on a Suspended queue does nothing and says so' {
        $script:QueueStatus = 'Suspended'
        $r = Invoke-QueueRetry -QueueIdentity 'EX01\6'
        $r.Success | Should -BeFalse
        $r.Skipped | Should -BeTrue
        $r.Error | Should -Match 'Resume Queue'
        $script:Calls.Count | Should -Be 0
    }

    It 'Retry Queue on a Retry queue calls Retry-Queue' {
        $script:QueueStatus = 'Retry'
        $r = Invoke-QueueRetry -QueueIdentity 'EX01\6'
        $r.Success | Should -BeTrue
        $script:Calls | Should -Be @('Retry EX01\6')
    }

    It 'Resume Queue and Suspend Queue call their cmdlets and report success' {
        (Invoke-QueueResume -QueueIdentity 'EX01\6').Success | Should -BeTrue
        (Invoke-QueueSuspend -QueueIdentity 'EX01\6').Success | Should -BeTrue
        $script:Calls | Should -Be @('Resume EX01\6', 'Suspend EX01\6')
    }

    It 'reports a cmdlet failure instead of throwing' {
        function script:Resume-Queue { [CmdletBinding(SupportsShouldProcess)] param($Identity) throw 'queue not found' }
        $r = Invoke-QueueResume -QueueIdentity 'EX01\99'
        $r.Success | Should -BeFalse
        $r.Error | Should -Match 'queue not found'
    }
}

Describe 'Message Tracking end time (N1)' {

    It 'uses now when the user did not pick an End' {
        $now = Get-Date '2026-12-21 10:30'
        Resolve-TrackingEnd -End (Get-Date '2026-12-21 09:19') -UserSet $false -Now $now | Should -Be $now
    }

    It 'keeps the End the user picked' {
        $picked = Get-Date '2026-12-21 09:19'
        Resolve-TrackingEnd -End $picked -UserSet $true -Now (Get-Date '2026-12-21 10:30') | Should -Be $picked
    }
}

Describe 'Operator log entries carry the values from -State (N3)' {
    BeforeAll {
        . (Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1')
        $script:AppDataPath = Join-Path ([System.IO.Path]::GetTempPath()) "ER-oplog-$([guid]::NewGuid().ToString('N'))"
        $script:JobConsole = $null
    }
    AfterAll {
        Remove-Item -LiteralPath $script:AppDataPath -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'writes RetryQueue, ResumeQueue and RemoveMessage(NDR=True/False) after the click handler has returned' {
        function script:Invoke-Clicks {
            foreach ($a in 'RetryQueue', 'ResumeQueue') {
                $identity = 'EX01\6'
                $null = Start-AsyncJob -Name $a -ScriptBlock { 'ok' } -State @{ Action = $a; Identity = $identity } -OnComplete {
                    param($r, $state)
                    Write-OperatorLog -Action $state.Action -Target $state.Identity -Details 'OK'
                }
            }
            foreach ($ndr in $true, $false) {
                $null = Start-AsyncJob -Name 'Remove' -ScriptBlock { 'ok' } -State @{ WithNDR = [bool]$ndr } -OnComplete {
                    param($r, $state)
                    Write-OperatorLog -Action ('RemoveMessage(NDR={0})' -f $state.WithNDR) -Target 'EX01\6\1' -Details 'OK'
                }
            }
        }
        Invoke-Clicks
        $deadline = (Get-Date).AddSeconds(60)
        do { Update-AsyncJobs; Start-Sleep -Milliseconds 100 } while (($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' }) -and (Get-Date) -lt $deadline)

        $log = @(Get-OperatorLog)
        $actions = @($log | ForEach-Object Action)
        $actions | Should -Contain 'RetryQueue'
        $actions | Should -Contain 'ResumeQueue'
        $actions | Should -Contain 'RemoveMessage(NDR=True)'
        $actions | Should -Contain 'RemoveMessage(NDR=False)'
        @($log | Where-Object { $_.Action -like '*Queue' } | ForEach-Object Target) | Should -Be @('EX01\6', 'EX01\6')
    }
}
