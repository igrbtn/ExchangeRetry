BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'

    # Owner decision A (T-32): Partial status, delivery rate over recipients
    $script:T0 = (Get-Date).Date.AddHours(10)
    function script:New-Ev {
        param([int]$Sec, [string]$EventId, [string]$MessageId, [string[]]$Recipients, [string]$Related, [string]$Sender = 's@x.test', [string]$Status)
        [PSCustomObject]@{
            Timestamp               = $script:T0.AddSeconds($Sec)
            EventId                 = $EventId
            Source                  = 'SMTP'
            MessageId               = $MessageId
            InternalMessageId       = ''
            Sender                  = $Sender
            Recipients              = @($Recipients)
            RecipientStatus         = @(if ($Status) { $Status })
            RelatedRecipientAddress = $Related
            TotalBytes              = 1000
            MessageSubject          = "subject of $MessageId"
            SourceContext           = ''
            ConnectorId             = ''
            ServerHostname          = 'EX01'
        }
    }

    $script:Ten = @(1..10 | ForEach-Object { "u$_@x.test" })
    # One message to 10 recipients: 9 delivered, u10 does not exist
    $script:TenOneFail = @(
        New-Ev 0 'RECEIVE' '<ten@x.test>' $script:Ten
        New-Ev 1 'FAIL'    '<ten@x.test>' 'u10@x.test' -Status '550 5.1.10 RESOLVER.ADR.RecipientNotFound'
        New-Ev 2 'DELIVER' '<ten@x.test>' $script:Ten[0..8]
    )
}

Describe 'Message status and rate over recipients (T-32)' {

    It '10 recipients with 1 failure: Partial and 90%' {
        $m = @(Get-MessageSummary -TrackingData $script:TenOneFail)
        $m.Count | Should -Be 1
        $m[0].Status | Should -Be 'Partial'
        $m[0].RecipientsDelivered | Should -Be 9
        $m[0].RecipientsFailed | Should -Be 1
        $m[0].RecipientsPending | Should -Be 0

        $s = Get-DeliveryStats -TrackingData $script:TenOneFail
        $s.Messages | Should -Be 1
        $s.Partial | Should -Be 1
        $s.Failed | Should -Be 0
        $s.Delivered | Should -Be 0
        $s.Recipients | Should -Be 10
        $s.DeliveryRate | Should -Be 90
        Format-DeliveryRate -Stats $s | Should -Be '90.0% of recipients (9 of 10 recipients with an outcome delivered, 0 pending)'
    }

    It 'every recipient failed: Failed and 0%' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<f>' 'a@x.test', 'b@x.test'
            New-Ev 1 'FAIL'    '<f>' 'a@x.test', 'b@x.test' -Status '550 5.1.10'
        )
        (@(Get-MessageSummary -TrackingData $ev))[0].Status | Should -Be 'Failed'
        $s = Get-DeliveryStats -TrackingData $ev
        $s.Failed | Should -Be 1
        $s.Partial | Should -Be 0
        $s.DeliveryRate | Should -Be 0
    }

    It 'every recipient delivered: Delivered' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<d>' 'a@x.test', 'b@x.test'
            New-Ev 1 'DELIVER' '<d>' 'a@x.test'
            New-Ev 2 'SEND'    '<d>' 'b@x.test'
        )
        (@(Get-MessageSummary -TrackingData $ev))[0].Status | Should -Be 'Delivered'
        (Get-DeliveryStats -TrackingData $ev).DeliveryRate | Should -Be 100
    }

    It 'a recipient without an outcome keeps the message Pending; the rate counts only recipients with an outcome' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<p>' 'a@x.test', 'b@x.test', 'c@x.test'
            New-Ev 1 'FAIL'    '<p>' 'a@x.test' -Status '550 5.1.10'
            New-Ev 2 'DELIVER' '<p>' 'b@x.test'
            New-Ev 3 'DEFER'   '<p>' 'c@x.test'
        )
        $m = (@(Get-MessageSummary -TrackingData $ev))[0]
        $m.Status | Should -Be 'Pending'
        $s = Get-DeliveryStats -TrackingData $ev
        $s.Pending | Should -Be 1
        $s.RecipientsPending | Should -Be 1
        $s.DeliveryRate | Should -Be 50
        Format-DeliveryRate -Stats $s | Should -Be '50.0% of recipients (1 of 2 recipients with an outcome delivered, 1 pending)'
    }

    It 'a group expanded to 3 members gives 3 recipients, not 4 (EXPAND)' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<g>' 'staff@x.test'
            New-Ev 1 'EXPAND'  '<g>' 'm1@x.test', 'm2@x.test', 'm3@x.test' -Related 'staff@x.test'
            New-Ev 2 'DELIVER' '<g>' 'm1@x.test', 'm2@x.test'
            New-Ev 3 'FAIL'    '<g>' 'm3@x.test' -Status '550 5.2.2 mailbox full'
        )
        $s = Get-DeliveryStats -TrackingData $ev
        $s.Recipients | Should -Be 3
        $s.Partial | Should -Be 1
        $s.DeliveryRate | Should -Be 66.7
    }

    It 'an alias resolved to the primary address is one recipient (RESOLVE)' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<a>' 'alias@x.test', 'nobody@x.test'
            New-Ev 1 'RESOLVE' '<a>' 'user@x.test' -Related 'alias@x.test'
            New-Ev 2 'FAIL'    '<a>' 'nobody@x.test' -Status '550 5.1.10'
            New-Ev 3 'DELIVER' '<a>' 'user@x.test'
        )
        $m = (@(Get-MessageSummary -TrackingData $ev))[0]
        @($m.Recipients) | Should -Be @('nobody@x.test', 'user@x.test')
        $m.Status | Should -Be 'Partial'
        (Get-DeliveryStats -TrackingData $ev).Recipients | Should -Be 2
    }
}

Describe 'The 95% alert uses the rate over recipients (T-32)' {

    It '1 failure of 10 recipients (90%) raises the Critical alert' {
        $a = @(Test-TransportAlerts -DeliveryStats (Get-DeliveryStats -TrackingData $script:TenOneFail))
        @($a | Where-Object { $_.Level -eq 'Critical' -and $_.Message -match '90% of recipients' }).Count | Should -Be 1
    }

    It '1 failure of 100 recipients (99%) raises none, although the message is not Delivered' {
        $all = @(1..100 | ForEach-Object { "r$_@x.test" })
        $ev = @(
            New-Ev 0 'RECEIVE' '<h>' $all
            New-Ev 1 'FAIL'    '<h>' 'r100@x.test' -Status '550 5.1.10'
            New-Ev 2 'DELIVER' '<h>' $all[0..98]
        )
        $s = Get-DeliveryStats -TrackingData $ev
        $s.Delivered | Should -Be 0
        $s.DeliveryRate | Should -Be 99
        @(Test-TransportAlerts -DeliveryStats $s | Where-Object { $_.Level -eq 'Critical' }).Count | Should -Be 0
    }
}

Describe 'Dashboard, Summary, Statistics and CLI show the same figures (T-32)' {
    BeforeAll {
        # 10-recipient Partial message, one delivered and one failed message
        $script:Mixed = @($script:TenOneFail) + @(
            New-Ev 10 'RECEIVE' '<ok@x.test>' 'u1@x.test'
            New-Ev 11 'DELIVER' '<ok@x.test>' 'u1@x.test'
            New-Ev 20 'RECEIVE' '<bad@x.test>' 'nouser@x.test' -Sender 'other@x.test'
            New-Ev 21 'FAIL'    '<bad@x.test>' 'nouser@x.test' -Status '550 5.1.10 RESOLVER.ADR.RecipientNotFound'
        )
        # 12 recipients: 10 delivered, 2 failed
        $script:Rate = '83.3% of recipients (10 of 12 recipients with an outcome delivered, 0 pending)'
        $script:MixedEvents = $script:Mixed
        function script:Get-MessageTrackingLog {
            [CmdletBinding()]
            param($Server, $Start, $End, $ResultSize, $EventId)
            if ($EventId) { return @($MixedEvents | Where-Object EventId -eq $EventId) }
            $MixedEvents
        }
        function script:Get-SendConnector { [CmdletBinding()] param() }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) }
        function script:Get-Queue {
            [CmdletBinding()] param($Server, $Filter)
            [PSCustomObject]@{ Identity = 'EX01\Submission'; DeliveryType = 'Undefined'; Status = 'Ready'; MessageCount = 0 }
        }
    }

    It 'Get-DeliveryStats: 3 messages, 1 delivered, 1 partial, 1 failed' {
        $s = Get-DeliveryStats -TrackingData $script:Mixed
        $s.Messages | Should -Be 3
        $s.Delivered | Should -Be 1
        $s.Partial | Should -Be 1
        $s.Failed | Should -Be 1
        Format-DeliveryRate -Stats $s | Should -Be $script:Rate
    }

    It 'Dashboard shows Partial and the rate over recipients' {
        $d = Get-DashboardData -Server 'EX01'
        $d.DeliveryStats.Partial | Should -Be 1
        Format-DeliveryRate -Stats $d.DeliveryStats | Should -Be $script:Rate
        $d.DeliveryStats.DeliveryRate | Should -Be 83.3
    }

    It 'Summary report shows Partial and the same rate' {
        $text = Get-TransportReportData -ReportType Summary -Server 'EX01'
        $text | Should -Match 'Partial   : 1'
        $text | Should -Match 'Recipients: 12 \(10 delivered, 2 failed, 0 pending\)'
        $text | Should -Match ([regex]::Escape("Delivery Rate: $script:Rate"))
    }

    It 'Statistics: status bar names Partial and the same rate; By Sender and By Hour have Partial' {
        $data = Get-StatisticsData -Server 'EX01' -Start $script:T0.AddHours(-1) -End $script:T0.AddHours(1)
        $status = Format-StatisticsStatus -Data $data -Period 'Last 24h'
        $status | Should -Match '1 delivered, 1 partial, 1 failed, 0 pending'
        $status | Should -Match ([regex]::Escape("Delivery rate: $script:Rate"))
        ($data.Sender | Where-Object Sender -eq 's@x.test').Partial | Should -Be 1
        $data.Hourly[0].Partial | Should -Be 1
        $data.Hourly[0].DeliveryRate | Should -Be 83.3
        (ConvertTo-DataTable -Data $data.Hourly).Columns['Partial'] | Should -Not -BeNullOrEmpty
    }

    It 'CLI Summary shows Partial and the same rate' {
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        function script:Get-TransportConfig { [CmdletBinding()] param() [PSCustomObject]@{ GenerateCopyOfDSNFor = @() } }
        $cli = Join-Path $script:RepoRoot 'ExchangeTrace.ps1'
        $out = (& $cli -Report Summary -Server 'EX01' 6>&1 3>&1 | Out-String -Width 1000)
        $out | Should -Match '1 delivered, 1 partial, 1 failed, 0 pending'
        $out | Should -Match ([regex]::Escape("Delivery rate: $script:Rate"))
    }
}
