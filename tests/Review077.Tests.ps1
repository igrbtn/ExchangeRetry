BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')

    $script:T0 = Get-Date '2026-12-21 10:00'
    function script:New-Ev {
        param([int]$Sec, [string]$EventId, [string]$MessageId, [string]$Recipients, [string]$Related, [string]$InternalId, [string]$Sender = 's@x.test')
        [PSCustomObject]@{
            Timestamp               = $script:T0.AddSeconds($Sec)
            EventId                 = $EventId
            MessageId               = $MessageId
            InternalMessageId       = $InternalId
            Sender                  = $Sender
            Recipients              = $Recipients
            RelatedRecipientAddress = $Related
            TotalBytes              = 1000
            ConnectorId             = ''
            ServerHostname          = 'EX01'
        }
    }

    # n messages of 5 events each (RECEIVE, AGENTINFO, HAREDIRECTFAIL, SEND, DELIVER), as in the lab
    function script:New-Load {
        param([int]$Count)
        $list = [System.Collections.Generic.List[object]]::new()
        for ($i = 1; $i -le $Count; $i++) {
            $mid = "<load-$i@x.test>"
            $r = "u$($i % 3)@x.test"
            foreach ($e in 'RECEIVE', 'AGENTINFO', 'HAREDIRECTFAIL', 'SEND', 'DELIVER') {
                $list.Add((New-Ev -Sec ($i * 10) -EventId $e -MessageId $mid -Recipients $r -Sender "u$(($i + 1) % 3)@x.test"))
            }
        }
        $list.ToArray()
    }
}

Describe 'W1: Statistics read every event of the period' {
    BeforeAll {
        $script:Load = @(New-Load -Count 260)
        $script:TrackingCalls = [System.Collections.Generic.List[hashtable]]::new()
        # Behaves like the server: a numeric ResultSize cuts the answer
        function script:Get-MessageTrackingLog {
            [CmdletBinding()]
            param($Server, $Start, $End, $ResultSize, $EventId, $MessageId, $Sender, $Recipients)
            $script:TrackingCalls.Add(@{ Server = "$Server"; ResultSize = "$ResultSize"; HasEnd = $PSBoundParameters.ContainsKey('End'); Start = $Start; End = $End })
            $data = $script:Load
            if ($EventId) { $data = @($data | Where-Object EventId -eq $EventId) }
            if ("$ResultSize" -ne 'Unlimited') { $data = @($data | Select-Object -First ([int]$ResultSize)) }
            $data
        }
        function script:Get-Queue { [CmdletBinding()] param($Server, $Filter) }
        function script:Get-SendConnector { [CmdletBinding()] param() }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) }
    }
    BeforeEach { $script:TrackingCalls.Clear() }

    It 'the load is larger than the old 1000-event cap' {
        $script:Load.Count | Should -Be 1300
    }

    It 'Get-TrackingEventsForPeriod asks for Unlimited and passes End only when given' {
        $r = Get-TrackingEventsForPeriod -Server 'EX01', 'EX02' -Start $script:T0 -End $script:T0.AddHours(1)
        @($r.Events).Count | Should -Be 2600
        $r.Complete | Should -BeTrue
        @($script:TrackingCalls | ForEach-Object { $_.ResultSize }) | Should -Be @('Unlimited', 'Unlimited')
        @($script:TrackingCalls | ForEach-Object { $_.HasEnd }) | Should -Be @($true, $true)
        # Each server once, with the period asked for (the server filters by Start/End)
        @($script:TrackingCalls | ForEach-Object { $_.Server }) | Should -Be @('EX01', 'EX02')
        @($script:TrackingCalls | ForEach-Object { $_.Start }) | Should -Be @($script:T0, $script:T0)
        @($script:TrackingCalls | ForEach-Object { $_.End }) | Should -Be @($script:T0.AddHours(1), $script:T0.AddHours(1))
        $script:TrackingCalls.Clear()
        $null = Get-TrackingEventsForPeriod -Server 'EX01' -Start $script:T0
        $script:TrackingCalls[0].HasEnd | Should -BeFalse
    }

    It 'Statistics count all 260 messages, not the ~200 of the first 1000 events' {
        $d = Get-StatisticsData -Server 'EX01' -Start $script:T0 -End $script:T0.AddHours(2)
        $d.MessageCount | Should -Be 260
        $d.EventCount | Should -Be 1300
        $d.Complete | Should -BeTrue
        (@($d.Sender) | Measure-Object -Property Messages -Sum).Sum | Should -Be 260
        (@($d.Sender) | Measure-Object -Property Pending -Sum).Sum | Should -Be 0
        (@($d.Hourly) | Measure-Object -Property Messages -Sum).Sum | Should -Be 260
    }

    It 'Statistics, Dashboard and Summary report give the same figures for one period' {
        $stats = Get-StatisticsData -Server 'EX01' -Start $script:T0 -End $script:T0.AddHours(2)
        $dash = Get-DashboardData -Server 'EX01'
        $summary = Get-TransportReportData -ReportType Summary -Server 'EX01'

        $delivered = (@($stats.Sender) | Measure-Object -Property Delivered -Sum).Sum
        $dash.DeliveryStats.Messages | Should -Be $stats.MessageCount
        $dash.DeliveryStats.Delivered | Should -Be $delivered
        $summary | Should -Match "Accepted  : $($stats.MessageCount)\r?\n"
        $summary | Should -Match "Delivered : $delivered\r?\n"
    }

    It 'a server that cannot be read makes Statistics incomplete, and says so' {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($Server, $Start, $End, $ResultSize)
            if ($Server -eq 'EX02') { throw 'RPC server unavailable' }
            $script:Load
        }
        $d = Get-StatisticsData -Server 'EX01', 'EX02' -Start $script:T0 -End $script:T0.AddHours(2)
        $d.Complete | Should -BeFalse
        Format-StatisticsStatus -Data $d -Period 'Last 24h' | Should -Match 'INCOMPLETE, not read: EX02: RPC server unavailable'
    }

    It 'Statistics fail when no server could be read' {
        function script:Get-MessageTrackingLog { [CmdletBinding()] param($Server, $Start, $End, $ResultSize) throw 'access denied' }
        { Get-StatisticsData -Server 'EX01' -Start $script:T0 -End $script:T0.AddHours(1) } | Should -Throw '*access denied*'
    }
}

Describe 'W6: Statistics status text' {
    It 'prints 0 when the period has no messages' {
        $d = [PSCustomObject]@{ MessageCount = 0; EventCount = 0; Complete = $true; Errors = @() }
        Format-StatisticsStatus -Data $d -Period 'Last 1h' | Should -Be 'Statistics loaded (Last 1h): 0 message(s) from 0 tracking event(s)'
    }
}

Describe 'W2: Dashboard alerts when a refresh fails' {
    It 'a delivery read error is a Critical alert, not All clear' {
        $a = @(Test-TransportAlerts -QueueData @() -DeliveryStats @{ Error = 'EX01: access denied' })
        $a.Count | Should -Be 1
        $a[0].Level | Should -Be 'Critical'
        $a[0].Message | Should -Match 'Delivery data unavailable: EX01: access denied'
    }

    It 'a partial read keeps the figures but adds an incomplete-data warning' {
        $a = @(Test-TransportAlerts -QueueData @() -DeliveryStats @{ Delivered = 9; Failed = 1; Incomplete = 'EX02: access denied' })
        @($a | Where-Object { $_.Level -eq 'Warning' -and $_.Message -match 'incomplete.*EX02: access denied' }).Count | Should -Be 1
    }

    It 'Get-DashboardData marks figures from a partial multi-server read as incomplete' {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($Server, $Start, $End, $ResultSize)
            if ("$Server" -eq 'EX02') { throw 'access denied' }
            [pscustomobject]@{ Timestamp = (Get-Date); EventId = 'RECEIVE'; MessageId = '<p1@x>'; InternalMessageId = 1; Recipients = @('a@x.test'); RecipientStatus = @(); Sender = 's@x.test'; TotalBytes = 1; RelatedRecipientAddress = $null }
            [pscustomobject]@{ Timestamp = (Get-Date); EventId = 'DELIVER'; MessageId = '<p1@x>'; InternalMessageId = 1; Recipients = @('a@x.test'); RecipientStatus = @(); Sender = 's@x.test'; TotalBytes = 1; RelatedRecipientAddress = $null }
        }
        function script:Get-Queue { [CmdletBinding()] param($Server, $Filter) }
        function script:Get-SendConnector { [CmdletBinding()] param() }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) }
        $d = Get-DashboardData -Server 'EX01', 'EX02'
        $d.DeliveryStats.Delivered | Should -Be 1
        $d.DeliveryStats.Incomplete | Should -Match 'EX02'
        $d.Text | Should -Match 'INCOMPLETE'
    }

    It 'Get-DashboardData returns the error instead of empty figures when tracking cannot be read' {
        function script:Get-MessageTrackingLog { [CmdletBinding()] param($Server, $Start, $End, $ResultSize) throw 'access denied' }
        function script:Get-Queue { [CmdletBinding()] param($Server, $Filter) }
        function script:Get-SendConnector { [CmdletBinding()] param() }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) }
        $d = Get-DashboardData -Server 'EX01'
        $d.DeliveryStats.Error | Should -Match 'access denied'
        $d.Text | Should -Match 'Delivery figures unavailable'
    }

    It 'the unavailable view replaces the label and the alert text' {
        $v = Get-AlertsUnavailableView -Reason 'connection lost' -At (Get-Date '2026-12-21 12:34:56')
        $v.Label | Should -Be 'ALERTS: UNAVAILABLE'
        $v.Text | Should -Match '^\[!!!\] 12:34:56 - Alerts unavailable'
        $v.Text | Should -Match 'Reason: connection lost'
    }
}

Describe 'W3: confirmation names the messages' {
    It 'lists identity, sender and subject of each message' {
        $msgs = @(
            [PSCustomObject]@{ Identity = 'EX01\9\101'; FromAddress = 'a@x.test'; Subject = 'Invoice 1' }
            [PSCustomObject]@{ Identity = 'EX01\9\102'; FromAddress = 'b@x.test'; Subject = '' }
        )
        $t = Format-MessageActionPrompt -Verb 'Remove' -Messages $msgs -WithNDR
        $lines = $t -split "`r`n"
        $lines[0] | Should -Be 'Remove 2 message(s) (with NDR)?'
        $lines | Should -Contain 'EX01\9\101 | a@x.test | Invoice 1'
        $lines | Should -Contain 'EX01\9\102 | b@x.test | (no subject)'
    }

    It 'shows the first ten and how many more' {
        $msgs = 1..13 | ForEach-Object { [PSCustomObject]@{ Identity = "EX01\9\$_"; FromAddress = 'a@x.test'; Subject = "S$_" } }
        $lines = (Format-MessageActionPrompt -Verb 'Retry' -Messages $msgs) -split "`r`n"
        @($lines | Where-Object { $_ -like 'EX01*' }).Count | Should -Be 10
        $lines[-1] | Should -Be '... and 3 more'
    }
}

Describe 'W4: delivery formula at the edges' {

    It 'a group expanded to members is not left Pending (EXPAND)' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<g>' 'staff@x.test'
            New-Ev 1 'EXPAND'  '<g>' 'm1@x.test; m2@x.test' 'staff@x.test'
            New-Ev 2 'DELIVER' '<g>' 'm1@x.test; m2@x.test'
        )
        $m = @(Get-MessageSummary -TrackingData $ev)
        $m[0].Status | Should -Be 'Delivered'
        @($m[0].Recipients) | Should -Be @('m1@x.test', 'm2@x.test')
        $r = @(Get-RecipientStatistics -TrackingData $ev)
        @($r | Where-Object Recipient -eq 'staff@x.test').Count | Should -Be 0
        (@($r) | Measure-Object -Property Pending -Sum).Sum | Should -Be 0
    }

    It 'an alias resolved to the primary address is not left Pending (RESOLVE)' {
        $ev = @(
            New-Ev 0 'RECEIVE' '<a>' 'alias@x.test'
            New-Ev 1 'RESOLVE' '<a>' 'user@x.test' 'alias@x.test'
            New-Ev 2 'DELIVER' '<a>' 'user@x.test'
        )
        $m = @(Get-MessageSummary -TrackingData $ev)
        $m[0].Status | Should -Be 'Delivered'
        @($m[0].Recipients) | Should -Be @('user@x.test')
        (Get-DeliveryStats -TrackingData $ev).Pending | Should -Be 0
    }

    It 'DUPLICATEDELIVER and PROCESS finish a recipient as delivered' {
        foreach ($eid in 'DUPLICATEDELIVER', 'PROCESS') {
            $ev = @(
                New-Ev 0 'RECEIVE' '<d>' 'r@x.test'
                New-Ev 1 $eid      '<d>' 'r@x.test'
            )
            (@(Get-MessageSummary -TrackingData $ev))[0].Status | Should -Be 'Delivered' -Because $eid
        }
    }

    It 'DROP finishes a recipient as not delivered, also without recipients in the event' {
        $withRcpt = @(
            New-Ev 0 'RECEIVE' '<p>' 'r@x.test'
            New-Ev 1 'DROP'    '<p>' 'r@x.test'
        )
        (@(Get-MessageSummary -TrackingData $withRcpt))[0].Status | Should -Be 'Failed'
        $noRcpt = @(
            New-Ev 0 'RECEIVE' '<q>' 'r1@x.test; r2@x.test'
            New-Ev 1 'DROP'    '<q>' ''
        )
        $m = (@(Get-MessageSummary -TrackingData $noRcpt))[0]
        $m.Status | Should -Be 'Failed'
        @($m.RecipientStatus.Values) | Should -Be @('Failed', 'Failed')
        (Get-DeliveryStats -TrackingData $noRcpt).Pending | Should -Be 0
    }

    It 'events with neither MessageId nor InternalMessageId stay separate messages' {
        $ev = @(
            New-Ev 0 'RECEIVE' '' 'r1@x.test'
            New-Ev 1 'RECEIVE' '' 'r2@x.test'
            New-Ev 2 'RECEIVE' '' 'r3@x.test' -InternalId '77'
            New-Ev 3 'DELIVER' '' 'r3@x.test' -InternalId '77'
        )
        $m = @(Get-MessageSummary -TrackingData $ev)
        $m.Count | Should -Be 3
        @($m | Where-Object Status -eq 'Delivered').Count | Should -Be 1
    }

    It 'Trace-ExchangeMessage keeps RelatedRecipientAddress for the EXPAND/RESOLVE rule' {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($Server, $Start, $End, $ResultSize)
            [PSCustomObject]@{ Timestamp = $script:T0; EventId = 'RESOLVE'; MessageId = '<a>'; Recipients = @('user@x.test'); RecipientStatus = @(); RelatedRecipientAddress = 'alias@x.test' }
        }
        (@(Trace-ExchangeMessage -Server 'EX01'))[0].RelatedRecipientAddress | Should -Be 'alias@x.test'
    }
}

Describe 'W5: Message Tracking End indicator' {
    It 'says End follows the clock until the user picks one' {
        $v = Get-TrackingEndView -UserSet $false -End (Get-Date '2026-12-21 09:19')
        $v.Fixed | Should -BeFalse
        $v.Text | Should -Be 'End follows the current time'
    }

    It 'says End is fixed and how to follow the clock again' {
        $v = Get-TrackingEndView -UserSet $true -End (Get-Date '2026-12-21 09:19')
        $v.Fixed | Should -BeTrue
        $v.Text | Should -Match '^End fixed at 2026-12-21 09:19'
        $v.Text | Should -Match "'Now'"
    }
}

Describe 'W6: Retry Queue when the queue is suspended meanwhile' {
    It 'reports Skipped when the queue is Suspended after Retry-Queue' {
        $script:Reads = 0
        function script:Get-Queue {
            [CmdletBinding()] param($Identity)
            $script:Reads++
            $st = if ($script:Reads -eq 1) { 'Retry' } else { 'Suspended' }
            [PSCustomObject]@{ Identity = $Identity; Status = $st }
        }
        function script:Retry-Queue { [CmdletBinding(SupportsShouldProcess)] param($Identity) }
        $r = Invoke-QueueRetry -QueueIdentity 'EX01\6'
        $r.Success | Should -BeFalse
        $r.Skipped | Should -BeTrue
        $r.Error | Should -Match 'Resume Queue'
    }
}

Describe 'CLI: own Exchange session (D3)' {
    BeforeAll {
        $script:SessionLog = [System.Collections.Generic.List[string]]::new()
    }
    BeforeEach { $script:SessionLog.Clear() }

    It 'without EMS and without -Server it says what to do' {
        Mock Test-ExchangeManagementShell { $false }
        { Invoke-WithExchangeSession -ScriptBlock { 'x' } } | Should -Throw '*pass -Server*'
    }

    It 'opens a Kerberos session to -Server and closes it, also when the action fails' {
        Mock Test-ExchangeManagementShell { $false }
        Mock Open-ExchangeCliSession { $script:SessionLog.Add("open $Server"); [PSCustomObject]@{ Session = 'SESSION'; Module = 'MODULE' } }
        Mock Remove-PSSession -RemoveParameterType Session { $script:SessionLog.Add("close $Session") }
        Mock Remove-Module -RemoveParameterType ModuleInfo { $script:SessionLog.Add("unload $ModuleInfo") }
        Invoke-WithExchangeSession -Server 'ex01.x.test' -ScriptBlock { $script:SessionLog.Add('work') }
        { Invoke-WithExchangeSession -Server 'ex01.x.test' -ScriptBlock { throw 'query failed' } } | Should -Throw '*query failed*'
        $script:SessionLog | Should -Be @('open ex01.x.test', 'work', 'unload MODULE', 'close SESSION', 'open ex01.x.test', 'unload MODULE', 'close SESSION')
    }

    It 'inside EMS it opens no session' {
        Mock Test-ExchangeManagementShell { $true }
        Mock Open-ExchangeCliSession { throw 'must not connect' }
        Invoke-WithExchangeSession -Server 'ex01' -ScriptBlock { 'ran' } | Should -Be 'ran'
    }

    It 'Open-ExchangeCliSession uses Kerberos on /PowerShell/ and imports globally' {
        Mock New-PSSession { $script:SessionLog.Add("new $ConnectionUri $Authentication $ConfigurationName"); 'S' }
        Mock Import-PSSession -RemoveParameterType Session { 'MOD' }
        Mock Import-Module { $script:SessionLog.Add("import global=$Global") }
        $c = Open-ExchangeCliSession -Server 'ex01.x.test'
        $c.Session | Should -Be 'S'
        $c.Module | Should -Be 'MOD'
        $script:SessionLog | Should -Be @('new http://ex01.x.test/PowerShell/ Kerberos Microsoft.Exchange', 'import global=True')
    }

    It 'Open-ExchangeCliSession closes the session when the import fails' {
        Mock New-PSSession { 'S' }
        Mock Import-PSSession -RemoveParameterType Session { throw 'access denied' }
        Mock Remove-PSSession -RemoveParameterType Session { $script:SessionLog.Add('closed') }
        { Open-ExchangeCliSession -Server 'ex01' } | Should -Throw "*Failed to connect to Exchange server 'ex01'*access denied*"
        $script:SessionLog | Should -Be @('closed')
    }

    It 'Open-ExchangeCliSession unloads the proxy module when the global import fails' {
        Mock New-PSSession { 'S' }
        Mock Import-PSSession -RemoveParameterType Session { 'MOD' }
        Mock Import-Module { throw 'import failed' }
        Mock Remove-Module -RemoveParameterType ModuleInfo { $script:SessionLog.Add("unload $ModuleInfo") }
        Mock Remove-PSSession -RemoveParameterType Session { $script:SessionLog.Add("close $Session") }
        { Open-ExchangeCliSession -Server 'ex01' } | Should -Throw '*import failed*'
        $script:SessionLog | Should -Be @('unload MOD', 'close S')
    }
}

Describe 'CLI: search, exit codes, export (D4, D12, N12, N10)' {
    BeforeAll {
        $script:Cli = Join-Path $script:RepoRoot 'ExchangeTrace.ps1'
        $script:OutDir = Join-Path ([System.IO.Path]::GetTempPath()) "ER-cli-$([guid]::NewGuid().ToString('N'))"
        $null = New-Item -ItemType Directory -Path $script:OutDir
        # Stubs found by name from inside the CLI script (it runs in a child scope)
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        function script:Get-MessageTrackingLog {
            [CmdletBinding()]
            param($Server, $Start, $End, $ResultSize, $EventId, $Sender, $Recipients, $MessageId)
            if ($Sender -eq 'broken@x.test') { throw 'tracking log not reachable' }
            if ($Sender -eq 'nobody@x.test') { return }
            [PSCustomObject]@{ Timestamp = (Get-Date); EventId = 'FAIL'; Source = 'ROUTING'; ServerHostname = 'EX01'; ConnectorId = ''
                MessageId = '<m1@x.test>'; Sender = 'a@x.test'; Recipients = @('nouser@x.test')
                RecipientStatus = @('[{LED=550 5.1.10 RESOLVER.ADR.RecipientNotFound; not found};{MSG=}]'); MessageSubject = 'Hello'; TotalBytes = 10 }
        }
        $script:RunCli = {
            param([hashtable]$CliArgs)
            $global:LASTEXITCODE = $null
            # Wide: a console-less host wraps at 80 columns and splits long lines
            $out = (& $script:Cli @CliArgs *>&1 | Out-String -Width 1000)
            [PSCustomObject]@{ Out = $out; Exit = $global:LASTEXITCODE }
        }
    }
    AfterAll {
        Remove-Item -LiteralPath $script:OutDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    It '-Sender alone runs a search (no AmbiguousParameterSet) and shows the reason of a FAIL' {
        $r = & $script:RunCli @{ Sender = 'a@x.test'; Server = 'EX01' }
        $r.Out | Should -Not -Match 'AmbiguousParameterSet|Parameter set cannot be resolved'
        $r.Out | Should -Match '! 550 5\.1\.10 RESOLVER\.ADR\.RecipientNotFound; not found'
        $r.Exit | Should -Be 0
    }

    It '-Recipient alone runs a search' {
        $r = & $script:RunCli @{ Recipient = 'nouser@x.test'; Server = 'EX01' }
        $r.Out | Should -Match 'MESSAGE TRACKING TRACE \(1 events\)'
        $r.Exit | Should -Be 0
    }

    It 'a failed query exits with 1' {
        $r = & $script:RunCli @{ Sender = 'broken@x.test'; Server = 'EX01' }
        $r.Out | Should -Match 'tracking log not reachable'
        $r.Exit | Should -Be 1
    }

    It 'no results: no file and no "Results exported", exit 0' {
        $file = Join-Path $script:OutDir 'none.json'
        $r = & $script:RunCli @{ Sender = 'nobody@x.test'; Server = 'EX01'; OutputFile = $file; OutputFormat = 'JSON' }
        $r.Out | Should -Not -Match 'Results exported'
        $r.Out | Should -Match 'No results, nothing exported'
        Test-Path -LiteralPath $file | Should -BeFalse
        $r.Exit | Should -Be 0
    }

    It 'results are exported and the file exists' {
        $file = Join-Path $script:OutDir 'one.csv'
        $r = & $script:RunCli @{ Sender = 'a@x.test'; Server = 'EX01'; OutputFile = $file; OutputFormat = 'CSV' }
        $r.Out | Should -Match 'Results exported to: .*\(1 record\(s\)\)'
        @(Import-Csv -LiteralPath $file).Count | Should -Be 1
    }

    It 'a report with a failed section exits with 1' {
        function script:Get-Queue { [CmdletBinding()] param($Server) throw "can't connect to the Microsoft Exchange Transport service" }
        $r = & $script:RunCli @{ Report = 'Queues'; Server = 'EX01' }
        $r.Out | Should -Match 'Cannot get queues'
        $r.Exit | Should -Be 1
    }

    It 'a server without an agent log folder is not a failed AgentLog section' {
        function script:Get-AgentLog { [CmdletBinding()] param() throw 'The location "C:\X\AgentLog" does not exist. Please specify a valid file or directory to look for agent logs using the -Location parameter.' }
        $r = & $script:RunCli @{ Report = 'AgentLog'; Server = 'EX01' }
        $r.Out | Should -Match 'No transport agent log on this server'
        $r.Exit | Should -Be 0
        function script:Get-AgentLog { [CmdletBinding()] param() throw 'Access is denied' }
        (& $script:RunCli @{ Report = 'AgentLog'; Server = 'EX01' }).Exit | Should -Be 1
    }

    It 'RoutingTable asks Get-TransportService by -Identity, not -Server (D6)' {
        function script:Get-TransportConfig { [CmdletBinding()] param() [PSCustomObject]@{ MaxReceiveSize = '10 MB' } }
        function script:Get-TransportService {
            [CmdletBinding()] param($Identity)
            [PSCustomObject]@{ Name = "$Identity"; MessageTrackingLogEnabled = $true; MessageTrackingLogPath = 'C:\Logs\MT' }
        }
        $r = & $script:RunCli @{ Report = 'RoutingTable'; Server = 'EX01' }
        $r.Out | Should -Match 'Transport Service EX01:'
        $r.Out | Should -Match 'Log path\s+: C:\\Logs\\MT'
        $r.Exit | Should -Be 0
    }

    It 'Summary lists failures with their reason (N10)' {
        $r = & $script:RunCli @{ Report = 'Summary'; Server = 'EX01' }
        $r.Out | Should -Match 'Recent failures/defers'
        $r.Out | Should -Match 'FAIL \| a@x\.test -> nouser@x\.test \| 550 5\.1\.10'
    }
}

Describe 'GUI wiring of W2, W3, W5' {
    BeforeAll {
        $gui = Join-Path $script:RepoRoot 'ExchangeRetry.ps1'
        $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($gui, [ref]$null, [ref]$null)
        $script:Jobs = @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Start-AsyncJob' }, $true))
        # Scriptblock passed to <Control>.Add_<Event>(...)
        $script:Handler = {
            param([string]$Control, [string]$Event)
            $m = $script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                "$($a.Expression)" -eq "`$$Control" -and "$($a.Member)" -eq "Add_$Event" }, $true) | Select-Object -First 1
            if ($m) { $m.Arguments[0].ScriptBlock.Extent.Text }
        }
    }

    It 'a failed Dashboard job replaces the alerts with the unavailable view (W2)' {
        $job = @($script:Jobs | Where-Object { $_.Extent.Text -match "-Name 'Dashboard'" })
        $job.Count | Should -Be 1
        $els = $job[0].CommandElements
        $i = [array]::IndexOf(@($els | ForEach-Object { if ($_ -is [System.Management.Automation.Language.CommandParameterAst]) { $_.ParameterName } else { '' } }), 'OnError')
        $onError = $els[$i + 1].Extent.Text
        $onError | Should -Match 'Get-AlertsUnavailableView'
        $onError | Should -Match '\$txtAlerts\.Text = \$view\.Text'
        $onError | Should -Match '\$lblAlerts\.Text = \$view\.Label'
    }

    It 'a right click selects the row under the cursor in the queue grid (W3)' {
        $h = & $script:Handler 'dgvQueues' 'CellMouseDown'
        $h | Should -Match 'MouseButtons\]::Right'
        $h | Should -Match 'ClearSelection\(\)'
        $h | Should -Match 'Rows\[\$e\.RowIndex\]\.Selected = \$true'
        & $script:Handler 'dgvMessages' 'CellMouseDown' | Should -Match 'Rows\[\$e\.RowIndex\]\.Selected = \$true'
    }

    It 'every message action confirms with the list of messages (W3)' {
        foreach ($btn in 'btnMsgRetry', 'btnMsgSuspend', 'btnMsgRemove') {
            & $script:Handler $btn 'Click' | Should -Match 'Format-MessageActionPrompt' -Because $btn
        }
    }

    It "'Now' makes End follow the clock again and updates the indicator (W5)" {
        $h = & $script:Handler 'btnTrkEndNow' 'Click'
        $h | Should -Match '\$script:TrackEndUserSet = \$false'
        $h | Should -Match '\$updateTrackEndMode'
        & $script:Handler 'dtpEnd' 'ValueChanged' | Should -Match '\$updateTrackEndMode'
    }
}
