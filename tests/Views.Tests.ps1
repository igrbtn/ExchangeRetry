# lib/Views.ps1: texts, rows and levels a window shows (T-38, step 1 of docs/gui-wpf.md)

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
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
        [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'ExchangeRetry.ps1')) | Should -Match "'lib/Views\.ps1'"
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
        @{ Kind = 'Event'; Value = 'HAREDIRECTFAIL'; Level = '' }
        @{ Kind = 'Event'; Value = 'SUBMITFAIL'; Level = 'Error' }
        @{ Kind = 'Event'; Value = 'SUBMITDEFER'; Level = 'Warning' }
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
        $v = Get-AlertsView -Alerts @($w)
        "$($v.Label) $($v.Level)" | Should -Be 'ALERTS: Warning Warning'
    }

    It 'no alerts read as All clear' {
        $v = Get-AlertsView -Alerts @()
        "$($v.Label)|$($v.Level)" | Should -Be 'ALERTS: All clear|Ok'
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

        It 'connectors that were not read have an error and no numbers' {
            function script:Get-SendConnector { param($ErrorAction) throw 'access denied' }
            $d = Get-DashboardData -Server 'EX01'
            $d.SendConnectors.Error | Should -Be 'access denied'
            $d.SendConnectors.Total | Should -BeNullOrEmpty
            $d.ReceiveConnectors.Total | Should -Be 3
        }
    }
}

Describe 'Dashboard panels' {
    # Real Get-DashboardData on the tracking events of the lab (T-29); only the cmdlets are stand-ins
    BeforeAll {
        $script:KeepAppData = $script:AppDataPath
        $script:AppDataPath = Join-Path $TestDrive 'panels'
        $script:Events = @(Import-Csv (Join-Path $PSScriptRoot 'fixtures/t29-s1-tracking.csv'))
        $script:Retry = '[{LRT=12/21/2026 9:12:17 AM};{LED=451 4.4.397 Error communicating with target host.};{FQDN=t29.test};{IP=10.0.0.9}]'
        # What a panel reports to the Problems window
        $script:Told = { param($View, $Panel) @($View.States[$Panel].Problems | Where-Object { $_ } | ForEach-Object { "$($_.Kind)|$($_.Part)|$($_.Text)" }) }
        $script:Column = { param($View, $Column) ($View.Delivery.Rows | ForEach-Object { "$($_.$Column)" }) -join ' ' }
    }
    AfterAll { $script:AppDataPath = $script:KeepAppData }
    BeforeEach {
        $script:Down = @(); $script:TrackingDown = @()
        $script:Queues = @(
            [PSCustomObject]@{ Identity = 'EX01\5'; Status = 'Retry'; MessageCount = 3; LastError = $script:Retry; NextRetryTime = [datetime]'2026-12-22T12:34:35' }
            [PSCustomObject]@{ Identity = 'EX01\6'; Status = 'Retry'; MessageCount = 12; LastError = 'plain text'; NextRetryTime = $null }
            [PSCustomObject]@{ Identity = 'EX01\Submission'; Status = 'Ready'; MessageCount = 0; LastError = ''; NextRetryTime = $null }
        )
        function script:Get-Queue { param([string]$Server, $ErrorAction) if ($script:Down -contains $Server) { throw "$Server is silent" }; $script:Queues }
        function script:Get-MessageTrackingLog {
            param([string]$Server, $Start, $End, $ResultSize, $ErrorAction, $EventId)
            if (($script:Down + $script:TrackingDown) -contains $Server) { throw "$Server is silent" }
            # Of the last hour: the first 40 events
            if (((Get-Date) - $Start).TotalHours -lt 2) { $script:Events | Select-Object -First 40 } else { $script:Events }
        }
        function script:Get-SendConnector { param($ErrorAction) [PSCustomObject]@{ Name = 'one'; Enabled = $false } }
        function script:Get-ReceiveConnector { param([string]$Server, $ErrorAction) 1..5 | ForEach-Object { [PSCustomObject]@{ Name = "r$_"; Enabled = $_ -ne 3 } } }
    }

    It 'every figure of the read is in the panels' {
        $d = Get-DashboardData -Server 'EX01'
        $v = Get-DashboardView -Data $d
        foreach ($c in @{ Read = 'DeliveryStats1h'; Column = 'Hour' }, @{ Read = 'DeliveryStats'; Column = 'Day' }) {
            $s = $d.($c.Read)
            $s.Messages | Should -BeGreaterThan 0
            $want = foreach ($k in 'Messages', 'Delivered', 'Partial', 'Failed', 'Pending', 'Deferred', 'NDR', 'Recipients', 'RecipientsDelivered', 'RecipientsFailed', 'RecipientsPending') { $s[$k] }
            $rate = Format-DeliveryRate -Stats $s
            & $script:Column $v $c.Column | Should -Be "$want $(($rate -split ' ')[0])"
            $v.Delivery.Rows[-1]."$($c.Column)Tip" | Should -Be $rate
        }
        & $script:Column $v 'Hour' | Should -Not -Be (& $script:Column $v 'Day')
        ($v.Delivery.Rows | ForEach-Object Name) -join '|' | Should -Be 'Messages|Delivered|Partial|Failed|Pending|Deferred messages|NDR sent|Recipients|Delivered|Failed|Pending|Delivery rate, recipients'
        $v.AsOf | Should -Be "As of $($d.Generated.ToString('yyyy-MM-dd HH:mm:ss'))"
        $v.Scope | Should -Be 'Scope: EX01'
        ($v.Connectors.Rows | ForEach-Object { "$($_.Name) $($_.Text)" }) | Should -Be @('Send connectors 1: 0 enabled, 1 disabled', 'Receive connectors 5: 4 enabled, 1 disabled')
        "$($v.HasData) $($v.HasAlerts) $($v.Note)|$($v.Status)|$($v.Queues.Empty)" | Should -Be "True True |Dashboard updated at $($d.Generated.ToString('HH:mm:ss'))|"
        foreach ($panel in 'Alerts', 'Delivery', 'Queues', 'Connectors') { & $script:Told $v $panel | Should -BeNullOrEmpty -Because $panel; $v.States[$panel].At | Should -Be $d.Generated }
    }

    It 'queues: total, by status, the retry queues with a short error and the whole one' {
        $d = Get-DashboardData -Server 'EX01'
        $q = (Get-DashboardView -Data $d).Queues
        $q.Summary | Should -Be '3 queue(s), 15 message(s)'
        ($q.Statuses | ForEach-Object { "$($_.Status) $($_.Queues) $($_.Messages) $($_.Level)" } | Sort-Object) | Should -Be @('Ready 1 0 Ok', 'Retry 2 15 Error')
        "$($q.HasStatuses) $($q.HasRetry) $($q.RetryTitle)" | Should -Be 'True True Retry queues: 2'
        $row = $q.Retry.Rows[0]
        "$($row.Identity)|$($row.Messages)|$($row.NextRetry)|$($row.LastError)" | Should -Be 'EX01\5|3|2026-12-22 12:34:35|451 4.4.397 Error communicating with target host.'
        $row.FullError | Should -Be $script:Retry
        $q.Retry.Rows[1].LastError | Should -Be 'plain text'
        # 12 after 3, not before it
        $q.Retry.Columns['Messages'].DataType | Should -Be ([int])
    }

    It 'no queue in Retry and no queue at all' {
        $script:Queues = @($script:Queues[2])
        $q = (Get-DashboardView -Data (Get-DashboardData -Server 'EX01')).Queues
        "$($q.HasStatuses) $($q.HasRetry) $($q.Summary)" | Should -Be 'True False 1 queue(s), 0 message(s)'
        $script:Queues = @()
        $q = (Get-DashboardView -Data (Get-DashboardData -Server 'EX01')).Queues
        "$($q.HasStatuses) $($q.HasRetry) $($q.Statuses.Count) $($q.Summary)" | Should -Be 'False False 0 0 queue(s), 0 message(s)'
    }

    It 'a suspended queue is counted, but is no retry queue' {
        $script:Queues[1].Status = 'Suspended'
        $q = (Get-DashboardView -Data (Get-DashboardData -Server 'EX01')).Queues
        @($q.Retry.Rows | ForEach-Object { $_.Identity }) | Should -Be @('EX01\5')
        $q.RetryTitle | Should -Be 'Retry queues: 1'
        ($q.Statuses | Where-Object Status -EQ 'Suspended').Level | Should -Be 'Warning'
    }

    It 'the alerts are those of the rules, the worst first, with a count' {
        $d = Get-DashboardData -Server 'EX01'
        $alerts = @(Test-TransportAlerts -QueueData $d.QueueData -DeliveryStats $d.DeliveryStats)
        $rules = Get-AlertsView -Alerts $alerts
        $a = (Get-DashboardView -Data $d).Alerts
        "$($a.Label) $($a.Level) $($a.Summary)" | Should -Be "$($rules.Label) $($rules.Level) Critical: 1, Warning: 2, Check: 1"
        # The last hour of the fixture is below the threshold too, which the rules do not judge
        $a.Rows[3].Message | Should -Match '^Delivery rate of the last hour '
        ($a.Rows[0..2] | ForEach-Object { "$($_.Name): $($_.Message)" }) | Should -Be @($alerts | ForEach-Object { "$($_.Level): $($_.Message)" })[2, 0, 1]
        ($a.Rows | ForEach-Object Level) | Should -Be @('Error', 'Warning', 'Warning', 'Warning')
        $a.Rows[0].Time | Should -Match '^\d\d:\d\d:\d\d$'
    }

    It 'nothing to report is All clear, without rows' {
        $script:Queues = @($script:Queues[2])
        $script:Events = @()
        try { $v = Get-DashboardView -Data (Get-DashboardData -Server 'EX01') } finally { $script:Events = @(Import-Csv (Join-Path $PSScriptRoot 'fixtures/t29-s1-tracking.csv')) }
        "$($v.Alerts.Label) $($v.Alerts.Level) $($v.Alerts.Summary)|$($v.Alerts.Rows.Count)" | Should -Be 'ALERTS: All clear Ok |0'
        & $script:Column $v 'Day' | Should -Be '0 0 0 0 0 0 0 0 0 0 0 N/A'
    }

    It 'the rate is marked at the threshold of the alert' {
        $s = Get-AppSettings
        try {
            foreach ($c in @{ Limit = 99.9; Level = 'Error' }, @{ Limit = 1; Level = '' }) {
                $s.AlertThresholds.MinDeliveryRate = $c.Limit
                Save-AppSettings -Settings $s
                $v = Get-DashboardView -Data (Get-DashboardData -Server 'EX01')
                $v.Delivery.Rows[-1].DayLevel | Should -Be $c.Level
                [bool]($v.Alerts.Rows.Message -match 'Delivery rate') | Should -Be ($c.Level -eq 'Error')
            }
        } finally { Remove-Item (Join-Path $script:AppDataPath 'settings.json') }
    }

    It 'one silent server of two is a problem of both panels and of the alerts, and no text on the page' {
        $script:Down = @('EX02')
        $d = Get-DashboardData -Server 'EX01', 'EX02'
        $v = Get-DashboardView -Data $d
        & $script:Told $v 'Queues' | Should -Be 'Incomplete||EX02: EX02 is silent'
        & $script:Told $v 'Delivery' | Should -Be 'Incomplete|last 1 hour|EX02: EX02 is silent', 'Incomplete|last 24 hours|EX02: EX02 is silent'
        & $script:Told $v 'Connectors' | Should -BeNullOrEmpty
        @(& $script:Told $v 'Alerts' | Sort-Object -Unique) | Should -Be 'Incomplete||EX02: EX02 is silent'
        "$($v.Queues.HasStatuses) $($v.Scope) $($v.Queues.Empty)" | Should -Be 'True Scope: EX01, EX02 '
        $v.Status | Should -Be "Dashboard updated at $($d.Generated.ToString('HH:mm:ss'))"
        $v.Delivery.Rows[0].Day | Should -Be "$($d.DeliveryStats.Messages)"
        # A real alert keeps its label; the icon beside it comes from the problems above
        "$($v.Alerts.Label) $($v.Alerts.Level)" | Should -Be 'ALERTS: CRITICAL Error'
        $v.Alerts.Rows.Count | Should -BeGreaterThan 1
        ($v | Select-Object * -ExcludeProperty States | ConvertTo-Json -Depth 3 -WarningAction SilentlyContinue) | Should -Not -Match 'silent|INCOMPLETE'
    }

    It 'nobody answered: no numbers and no zero, the reasons in the problems of every panel, no alert' {
        $script:Down = @('EX01')
        function script:Get-SendConnector { param($ErrorAction) throw 'access denied' }
        $d = Get-DashboardData -Server 'EX01'
        $v = Get-DashboardView -Data $d
        $time = $d.Generated.ToString('HH:mm:ss')
        & $script:Told $v 'Queues' | Should -Be 'Failed||Failed to get queues: EX01: EX01 is silent'
        (& $script:Told $v 'Delivery')[1] | Should -Be 'Failed|last 24 hours|EX01: EX01 is silent'
        & $script:Told $v 'Connectors' | Should -Be 'Failed|send|access denied'
        "$($v.Queues.Summary)|$($v.Queues.HasStatuses) $($v.Queues.HasRetry)|$($v.Queues.Empty)" | Should -Be "|False False|Not read at $time, see Problems"
        & $script:Column $v 'Day' | Should -Be '- - - - - - - - - - - -'
        @($v.Delivery.Rows | ForEach-Object { $_.HourTip; $_.DayTip } | Sort-Object -Unique) | Should -Be 'Not read, see Problems'
        $v.Connectors.Rows[0].Text | Should -Be 'not read'
        "$($v.Alerts.Label) $($v.Alerts.Level) $($v.Alerts.Rows.Count)" | Should -Be 'ALERTS: UNAVAILABLE Error 0'
        (& $script:Told $v 'Alerts')[0] | Should -Match '^Failed\|'
        # The receive connectors were read
        $v.Status | Should -Be "Dashboard updated at $time"
        function script:Get-ReceiveConnector { throw 'gone' }
        (Get-DashboardView -Data (Get-DashboardData -Server 'EX01')).Status | Should -Match '^Dashboard not read at \d\d:\d\d:\d\d$'
    }

    It 'no queue on the servers that answered is not a server without queues' {
        $script:Queues = @()
        $d = Get-DashboardData -Server 'EX01'
        (Get-DashboardView -Data $d).Queues.Empty | Should -BeNullOrEmpty
        $d.QueueIncomplete = 'EX02: x'
        $q = (Get-DashboardView -Data $d).Queues
        "$($q.HasStatuses) $($q.Empty)" | Should -Be "False Nothing found at $($d.Generated.ToString('HH:mm:ss')), but not everything was read, see Problems"
    }

    It 'the last day alone was not read: no alert about that, and no All clear' {
        $script:Queues = @($script:Queues[2])
        $d = Get-DashboardData -Server 'EX01'
        $d.DeliveryStats1h.DeliveryRate = 99.0
        $d.DeliveryStats = @{ Error = 'timeout' }
        $a = (Get-DashboardView -Data $d).Alerts
        "$($a.Label)|$($a.Rows.Count)" | Should -Be 'ALERTS: none in what was read|0'
    }

    It 'a period that alone was not read is named in the problems' {
        $d = Get-DashboardData -Server 'EX01'
        $d.DeliveryStats1h = @{ Error = 'timeout' }
        $v = Get-DashboardView -Data $d
        & $script:Told $v 'Delivery' | Should -Be 'Failed|last 1 hour|timeout'
        "$($v.Delivery.Rows[0].Hour) $($v.Delivery.Rows[0].HourTip)|$($v.Delivery.Rows[0].Day) $($v.Delivery.Rows[0].DayTip)" | Should -Be "- Not read, see Problems|$($d.DeliveryStats.Messages) "
    }

    It 'no green All clear above red: the last hour is below the threshold' {
        $text = 'Delivery rate of the last hour (10% of recipients) is below threshold (95%)'
        $script:Queues = @($script:Queues[2])
        $d = Get-DashboardData -Server 'EX01'
        $d.DeliveryStats.RecipientsFailed = 0
        $d.DeliveryStats1h.DeliveryRate = 99.0
        (Get-DashboardView -Data $d).Alerts.Label | Should -Be 'ALERTS: All clear'
        $d.DeliveryStats1h.DeliveryRate = 10.0
        $v = Get-DashboardView -Data $d
        "$($v.Alerts.Label)|$($v.Alerts.Level)|$($v.Alerts.Summary)|$($v.Alerts.Rows[0].Name) $($v.Alerts.Rows[0].Message)" | Should -Be "ALERTS: none, but check|Warning|Check: 1|Check $text"
        $v.Delivery.Rows[-1].HourLevel | Should -Be 'Error'
        # With an alert its label stays, and the check is still listed
        $d.DeliveryStats.RecipientsFailed = 1000
        $a = (Get-DashboardView -Data $d).Alerts
        "$($a.Label)|$($a.Summary)|$($a.Rows[-1].Message)" | Should -Be "ALERTS: CRITICAL|Critical: 1, Check: 1|$text"
    }

    It 'no green All clear when <What>, and an alert found all the same keeps its label' -TestCases @(
        @{ What = 'the queues were read in part'; Break = { param($d) $d.QueueIncomplete = 'EX2: x' }; Text = 'EX2: x' }
        @{ What = 'the queues were not read'; Break = { param($d) $d.QueueError = 'x'; $d.QueueData = @() }; Text = 'x' }
        @{ What = 'the last hour was read in part'; Break = { param($d) $d.DeliveryStats1h.Incomplete = 'EX2: x' }; Text = 'EX2: x' }
        @{ What = 'the last hour was not read'; Break = { param($d) $d.DeliveryStats1h = @{ Error = 'timeout' } }; Text = 'timeout' }
        @{ What = 'the last day was read in part'; Break = { param($d) $d.DeliveryStats.Incomplete = 'EX2: x' }; Text = 'EX2: x' }
        @{ What = 'the send connectors were not read'; Break = { param($d) $d.SendConnectors.Error = 'denied' }; Text = 'denied' }
        @{ What = 'the receive connectors were not read'; Break = { param($d) $d.ReceiveConnectors.Error = 'denied' }; Text = 'denied' }
    ) {
        $script:Queues = @($script:Queues[2])
        $d = Get-DashboardData -Server 'EX01'
        $d.DeliveryStats.RecipientsFailed = 0
        $d.DeliveryStats1h.DeliveryRate = 99.0
        & $Break $d
        $v = Get-DashboardView -Data $d
        "$($v.Alerts.Label)|$($v.Alerts.Level)|$($v.Alerts.Rows.Count)" | Should -Be 'ALERTS: none in what was read|Warning|0'
        & $script:Told $v 'Alerts' | Should -Be "Incomplete||$Text"
        $d.DeliveryStats.RecipientsFailed = 1000
        $v = Get-DashboardView -Data $d
        "$($v.Alerts.Label)|$($v.Alerts.Summary)" | Should -Be 'ALERTS: CRITICAL|Critical: 1'
        & $script:Told $v 'Alerts' | Should -Be "Incomplete||$Text"
    }

    It 'the time shown is that of the read, not of the drawing' {
        $d = Get-DashboardData -Server 'EX01'
        $d.Generated = [datetime]'2026-01-02T03:04:05'
        (Get-DashboardView -Data $d).AsOf | Should -Be 'As of 2026-01-02 03:04:05'
    }

    It 'a threshold that is no number makes the alerts unavailable, the figures stay' {
        $s = Get-AppSettings
        try {
            $s.AlertThresholds.MinDeliveryRate = 'abc'
            Save-AppSettings -Settings $s
            $v = Get-DashboardView -Data (Get-DashboardData -Server 'EX01')
        } finally { Remove-Item (Join-Path $script:AppDataPath 'settings.json') }
        "$($v.Alerts.Label) $($v.HasData)" | Should -Be 'ALERTS: UNAVAILABLE True'
        [int]$v.Delivery.Rows[0].Day | Should -BeGreaterThan 0
    }

    It 'alerts that cannot be evaluated are unavailable, the figures stay' {
        Mock Test-TransportAlerts { throw 'Alerts not evaluated: bad settings' }
        $v = Get-DashboardView -Data (Get-DashboardData -Server 'EX01')
        "$($v.Alerts.Label) $($v.Alerts.Level)|$($v.Alerts.Rows.Count) $($v.HasData)" | Should -Be 'ALERTS: UNAVAILABLE Error|0 True'
        "$($v.States.Alerts.Problems[0].Server) $(& $script:Told $v 'Alerts')" | Should -Be 'This computer Failed||Alerts not evaluated: bad settings'
        & $script:Told $v 'Queues' | Should -BeNullOrEmpty
    }

    It 'without data: a text only, or a failure with unavailable alerts' {
        { Get-DashboardView -Data $null } | Should -Throw 'the refresh returned no data'
        $v = Get-DashboardEmptyView -Text 'Not connected'
        "$($v.Note) $($v.HasAlerts) $($v.HasData) $($v.AsOf)$($v.Scope)$($v.Status)" | Should -Be 'Not connected False False '
        & $script:Told $v 'Alerts' | Should -BeNullOrEmpty
        $v = Get-DashboardEmptyView -Reason 'no answer' -At $script:At
        "$($v.HasAlerts) $($v.HasData) $($v.Alerts.Label) $($v.Alerts.Level) $($v.Status)" | Should -Be 'True False ALERTS: UNAVAILABLE Error Dashboard not read at 10:20:30'
        $v.Note | Should -Be 'No data: not read at 10:20:30, see Problems'
        foreach ($panel in 'Alerts', 'Delivery', 'Queues', 'Connectors') { & $script:Told $v $panel | Should -Be 'Failed||no answer' }
        # One shape for the bindings
        ($v.PSObject.Properties.Name | Sort-Object) | Should -Be @((Get-DashboardView -Data (Get-DashboardData -Server 'EX01')).PSObject.Properties.Name | Sort-Object)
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
        $v.Status | Should -Be 'Queues: 3 loaded'
    }

    It 'a failed read names the last good one' {
        (Get-QueuesUnavailableView -Reason 'no answer' -At $script:At).Text | Should -Be 'QUEUES UNAVAILABLE at 10:20:30 (no good read yet): no answer'
        $v = Get-QueuesUnavailableView -Reason 'no answer' -LastRead $script:At.AddMinutes(-1) -At $script:At
        $v.Text | Should -Be 'QUEUES UNAVAILABLE at 10:20:30 (last good read 10:19:30): no answer'
        $v.Status | Should -Be 'Queues not read at 10:20:30'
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
        $v.Status | Should -Be 'RetryMessage: 1 resumed, 1 failed - gone'
        @($v.LogEntries | ForEach-Object { "$($_.Target)=$($_.Details)" }) | Should -Be @('EX01\7\1=OK', 'EX01\7\2=FAILED: gone')
        (Get-MessageActionView -Action 'RetryMessage' -Results @($r[0])).Status | Should -Be 'RetryMessage: 1 resumed'
        (Get-MessageActionView -Action 'SuspendMessage' -Results $r).Status | Should -Be 'SuspendMessage: 1 ok, 1 failed - gone'
        (Get-MessageActionView -Action 'SuspendMessage' -Results @($r[0])).Status | Should -Be 'SuspendMessage: 1 message(s) processed'
    }

    It 'Retry says what was resumed and what was left as it was: <Case>' -TestCases @(
        @{ Case = 'nothing was suspended'; Ids = 'Retry', 'Ready'; Level = 'Warning'; Status = 'RetryMessage: 0 resumed, 2 not suspended and left as they were. To try now what waits in the queue use Retry Queue' }
        @{ Case = 'a queue in Retry holds messages in status Ready'; Ids = 'Suspended', 'Ready'; Level = 'Warning'; Status = 'RetryMessage: 1 resumed, 1 not suspended and left as they were. To try now what waits in the queue use Retry Queue' }
        @{ Case = 'a part, none waits for a retry'; Ids = 'Suspended', 'Active'; Level = 'Warning'; Status = 'RetryMessage: 1 resumed, 1 not suspended and left as they were' }
        @{ Case = 'status not known'; Ids = 'Suspended', 'PendingSuspend'; Level = 'Warning'; Status = 'RetryMessage: 1 resumed, 1 sent to be resumed, not known whether suspended' }
        @{ Case = 'and a failure'; Ids = 'Suspended', 'Retry', 'bad'; Level = 'Error'; Status = 'RetryMessage: 1 resumed, 1 not suspended and left as they were, 1 failed - gone. To try now what waits in the queue use Retry Queue' }
    ) {
        $results = @(foreach ($s in $Ids) {
            [PSCustomObject]@{ Identity = $s; Status = $s; Success = $s -in 'Suspended', 'PendingSuspend'; Skipped = $s -in 'Retry', 'Ready', 'Active'; Unsure = $s -eq 'PendingSuspend'; Error = $(if ($s -eq 'bad') { 'gone' } else { 'why' }) }
        })
        $v = Get-MessageActionView -Action 'RetryMessage' -Results $results
        "$($v.Level)|$($v.Status)" | Should -Be "$Level|$Status"
        $want = @{ Suspended = 'OK'; PendingSuspend = 'SENT: why'; bad = 'FAILED: gone' }
        @($v.LogEntries | ForEach-Object { "$($_.Target)=$($_.Details)" }) | Should -Be @($Ids | ForEach-Object { "$_=$(if ($want[$_]) { $want[$_] } else { 'SKIPPED: why' })" })
    }
}

Describe 'Message Tracking views' {
    It 'a complete result has no level' {
        $v = Get-TrackingResultView -Read ([PSCustomObject]@{ Events = @(1, 2); Errors = @(); LimitedServers = @(); ResultSize = 1000 })
        "$($v.Missing)|$($v.Level)" | Should -Be '|'
    }

    It 'names the servers not read and the limit' {
        $v = Get-TrackingResultView -Read ([PSCustomObject]@{ Events = @(1); Errors = @('EX02: down'); LimitedServers = @('EX01'); ResultSize = 1000 })
        $v.Missing | Should -BeLike 'LIMIT REACHED: only 1000 events were read from EX01* | INCOMPLETE, servers not read: EX02. EX02: down'
        $v.Level | Should -Be 'Error'
    }

    It 'the message path lists the events of that message in time order' {
        $e = @(
            [PSCustomObject]@{ MessageId = '<a@x>'; Timestamp = '2026-12-22 10:00:02'; EventId = 'SEND'; LoggedBy = 'EX02'; ServerHostname = 'EX01.x'; Source = 'SMTP'; Sender = 's@x'; Recipients = 'r@x'; ConnectorId = '' }
            [PSCustomObject]@{ MessageId = '<b@x>'; Timestamp = '2026-12-22 10:00:01'; EventId = 'RECEIVE'; LoggedBy = 'EX02'; ServerHostname = 'EX02'; Source = 'SMTP'; Sender = 's@x'; Recipients = 'r@x'; ConnectorId = 'C1' }
            [PSCustomObject]@{ MessageId = '<a@x>'; Timestamp = '2026-12-22 10:00:01'; EventId = 'RECEIVE'; LoggedBy = 'EX02'; ServerHostname = 'EX02'; Source = 'SMTP'; Sender = 's@x'; Recipients = 'r@x'; ConnectorId = 'C1' }
        )
        Get-Lines (Format-MessagePath -MessageId '<a@x>' -Events $e) | Should -Be @(
            'Message Path for: <a@x>'
            '=' * 70
            'Step 1: [RECEIVE] 2026-12-22 10:00:01'
            '  Logged by: EX02  Source: SMTP  ServerHostname: EX02'
            '  Sender: s@x  Recipients: r@x'
            '  Connector: C1'
            ''
            'Step 2: [SEND] 2026-12-22 10:00:02'
            '  Logged by: EX02  Source: SMTP  ServerHostname: EX01.x'
            '  Sender: s@x  Recipients: r@x'
        )
    }
}

Describe 'Log views' {
    BeforeAll {
        $script:Paths = ConvertTo-LogPathTable -Paths ([PSCustomObject]@{
            SendProtocolLog = 'send'; ReceiveProtocolLog = 'recv'; MessageTrackingLog = 'track'; ConnectivityLog = 'conn'
            RoutingTableLog = 'route'; PipelineTracingPath = $null; ServerName = 'EX01'
            FrontendSendProtocolLog = 'fsend'; FrontendReceiveProtocolLog = 'frecv'; FrontendConnectivityLog = 'fconn' })
    }

    It '<Type> has the path <Path>' -TestCases @(
        @{ Type = 'Send Protocol'; Path = 'send' }
        @{ Type = 'Receive Protocol'; Path = 'recv' }
        @{ Type = 'Frontend Send Protocol'; Path = 'fsend' }
        @{ Type = 'Frontend Receive Protocol'; Path = 'frecv' }
        @{ Type = 'Frontend Connectivity'; Path = 'fconn' }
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
        foreach ($mode in 'Protocol', 'Connectivity', 'Search') {
            $types = @(Get-LogTypeName -Mode $mode)
            $types.Count | Should -BeGreaterThan 0
            foreach ($type in ($types | Where-Object { $_ -notin 'Custom...', 'Pipeline Tracing' })) {
                Get-LogTypePath -Paths $script:Paths -LogType $type | Should -Not -BeNullOrEmpty -Because $type
            }
        }
    }

    It 'the types of a mode, those of the Transport service first' {
        (Get-LogTypeName -Mode Protocol) -join ',' | Should -Be 'Send Protocol,Receive Protocol,Frontend Send Protocol,Frontend Receive Protocol'
        (Get-LogTypeName -Mode Connectivity) -join ',' | Should -Be 'Connectivity,Frontend Connectivity'
    }

    It 'without paths there is no path' {
        Get-LogTypePath -Paths $null -LogType 'Send Protocol' | Should -Be ''
    }

    It 'the logging line shows connectors that log out of all, and ? when they were not read' {
        $status = [PSCustomObject]@{
            SendConnectors = @([PSCustomObject]@{ Name = 's1'; ProtocolLoggingLevel = 'Verbose' }, [PSCustomObject]@{ Name = 's2'; ProtocolLoggingLevel = 'None' })
            ReceiveConnectors = @(foreach ($r in 'HubTransport=None', 'HubTransport=None', 'FrontendTransport=Verbose', 'FrontendTransport=None', 'FrontendTransport=Verbose') { $role, $level = $r -split '='; [PSCustomObject]@{ Name = 'r'; ProtocolLoggingLevel = $level; TransportRole = $role } })
            ConnectivityLogEnabled = $true; MessageTrackingLogEnabled = $true; PipelineTracingEnabled = $false
        }
        Format-LoggingState -Status $status | Should -Be 'Send: 1/2 | Recv: 0/2 | Frontend recv: 2/3 | Conn:ON | Track:ON | Pipe:OFF'
        $status.ReceiveConnectors[0].TransportRole = '16384'
        Format-LoggingState -Status $status | Should -Be 'Send: 1/2 | Recv: ? | Frontend recv: ? | Conn:ON | Track:ON | Pipe:OFF'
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
