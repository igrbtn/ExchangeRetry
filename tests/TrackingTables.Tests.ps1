# What both windows share for Message Tracking (docs/gui-wpf.md, step 10): the table of
# events, the period of a search, the servers of a trace, the export of columns

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:Led = '[{LED=451 4.4.0 no contact};{MSG=};{FQDN=}]'
    $script:NewEvent = {
        param([string]$EventId = 'RECEIVE', [string]$MessageId = '<a@x>', [string]$Recipients = 'r@x', [string]$Status = '', [int]$Second = 0)
        [PSCustomObject]@{
            Timestamp = ([datetime]'2026-12-22T09:00:00').AddSeconds($Second); ServerHostname = 'EX1'; ConnectorId = 'C1'; Source = 'SMTP'; EventId = $EventId
            InternalMessageId = 7; MessageId = $MessageId; Recipients = $Recipients; RecipientStatus = $Status; Sender = 's@x'; Subject = 'Hello'; TotalBytes = 100
        }
    }
}

Describe 'Table of tracking events' {
    It 'keeps the columns of the events and adds its own' {
        $t = ConvertTo-TrackingTable @((& $script:NewEvent 'FAIL' -Status $script:Led), (& $script:NewEvent 'DELIVER'))
        @($t.Columns | ForEach-Object { $_.ColumnName }) -join ' ' | Should -Be 'Timestamp ServerHostname ConnectorId Source EventId InternalMessageId MessageId Recipients RecipientStatus Sender Subject TotalBytes RowKey RowLevel FullError SameMessage RowIndex'
        $t.Columns['Timestamp'].DataType | Should -Be ([datetime])
        $t.Columns['TotalBytes'].DataType | Should -Be ([int])
        $t.Columns['SameMessage'].DataType | Should -Be ([bool])
        @($t.Rows | ForEach-Object { "$($_.RowIndex) $($_.RowLevel) $($_.SameMessage)" }) | Should -Be @('0 Error False', '1 Ok False')
        $t.Rows[0].RecipientStatus | Should -Be '451 4.4.0 no contact'
        $t.Rows[0].FullError | Should -Be $script:Led
        "$($t.Rows[1].FullError)" | Should -Be ''
    }

    It 'every row has a key of its own, and the same one after the next search' {
        $same = & $script:NewEvent
        $events = @($same, (& $script:NewEvent), (& $script:NewEvent), (& $script:NewEvent -Recipients 'q@x'), (& $script:NewEvent -Status 'other'), (& $script:NewEvent -Second 1), (& $script:NewEvent -Recipients 'R@X'))
        $keys = @((ConvertTo-TrackingTable $events).Rows | ForEach-Object { $_.RowKey })
        # Set-GridTable finds rows without regard to case
        @($keys | ForEach-Object { $_.ToLowerInvariant() } | Select-Object -Unique).Count | Should -Be 7
        # A newer event before them changes none
        $next = @((ConvertTo-TrackingTable (@(& $script:NewEvent -Second 5) + $events)).Rows | ForEach-Object { $_.RowKey })
        $next[1..7] | Should -Be $keys
    }

    It 'events of one second that differ in <Column> have keys that differ in more than their number' -TestCases @(
        'EventId', 'Source', 'ServerHostname', 'InternalMessageId', 'MessageId', 'ConnectorId', 'Recipients', 'RecipientStatus' | ForEach-Object { @{ Column = $_ } }
    ) {
        $a = & $script:NewEvent
        $b = & $script:NewEvent
        $b.$Column = '8'
        # Alone, neither gets a number: equal keys here would swap when the order changes
        (ConvertTo-TrackingTable @($a)).Rows[0].RowKey | Should -Not -Be (ConvertTo-TrackingTable @($b)).Rows[0].RowKey
    }

    It 'takes events without a status, as a cross-server trace brings them' {
        $t = ConvertTo-TrackingTable @(& $script:NewEvent | Select-Object Timestamp, EventId, MessageId)
        $t.Columns.Contains('RecipientStatus') | Should -BeFalse
        $t.Rows[0].RowKey | Should -Not -BeNullOrEmpty
        ConvertTo-TrackingTable @() | Should -BeNullOrEmpty
    }

    It 'the table of recent errors names the message, for the jump to its tracking' {
        (ConvertTo-ErrorTable @(& $script:NewEvent 'FAIL')).Rows[0].MessageId | Should -Be '<a@x>'
    }
}

Describe 'Requests with a table' {
    It 'a search brings the events, what is missing, and their table' {
        Mock Get-MessageTrackingRead { [PSCustomObject]@{ Events = @((& $script:NewEvent), (& $script:NewEvent 'FAIL')); Errors = @('EX2: down'); LimitedServers = @('EX1'); ResultSize = 1000 } }
        $r = New-MessageTrackingRequest -Start '2026-12-21' -End '2026-12-22' -Sender 's@x' -WithTable
        $p = $r.Parameters
        $read = & $r.ScriptBlock @p
        "$(@($read.Events).Count) $($read.Table.Rows.Count) $($read.Errors) $($read.LimitedServers) $($read.ResultSize)" | Should -Be '2 2 EX2: down EX1 1000'
        Should -Invoke Get-MessageTrackingRead -ParameterFilter { $Sender -eq 's@x' } -Times 1 -Exactly
    }

    It 'RowIndex of the table is the place of the event in the answer' {
        Mock Get-MessageTrackingRead { [PSCustomObject]@{ Events = @(foreach ($n in 3, 1, 2) { & $script:NewEvent -MessageId "<$n>" -Second $n }); Errors = @(); LimitedServers = @(); ResultSize = 1000 } }
        $r = New-MessageTrackingRequest -Start '2026-12-21' -End '2026-12-22' -WithTable
        $p = $r.Parameters
        $read = & $r.ScriptBlock @p
        $read.Table.Rows.Count | Should -Be 3
        foreach ($row in $read.Table.Rows) { $read.Events[$row.RowIndex].MessageId | Should -Be $row.MessageId }
    }

    It 'a search that fails fails the job' {
        Mock Get-MessageTrackingRead { throw 'service stopped' }
        $r = New-MessageTrackingRequest -Start '2026-12-21' -End '2026-12-22' -WithTable
        $p = $r.Parameters
        { & $r.ScriptBlock @p } | Should -Throw '*service stopped*'
    }

    It 'a trace brings all rows, and a table without the servers that did not answer' {
        Mock Trace-CrossServerMessage { @((& $script:NewEvent), [PSCustomObject]@{ Timestamp = $null; EventId = 'QUERY_ERROR'; ServerHostname = 'EX2'; SourceContext = 'down' }) }
        $r = New-CrossTraceRequest -MessageId '<a@x>' -Server 'EX1', 'EX2' -WithTable
        $p = $r.Parameters
        $read = & $r.ScriptBlock @p
        "$($read.Rows.Count) $($read.Table.Rows.Count) $($read.Table.Rows[0].EventId)" | Should -Be '2 1 RECEIVE'
    }

    It 'without a table the old window gets what it got before' {
        Mock Trace-CrossServerMessage { @(1, 2) }
        Mock Get-MessageTrackingRead { 'read' }
        $r = New-CrossTraceRequest -MessageId '<a@x>' -Server 'EX1'
        $p = $r.Parameters
        & $r.ScriptBlock @p | Should -Be @(1, 2)
        $r = New-MessageTrackingRequest -Start '2026-12-21' -End '2026-12-22'
        $p = $r.Parameters
        & $r.ScriptBlock @p | Should -Be 'read'
    }
}

Describe 'Period of a search' {
    It '<Start> to <End>, fixed <Fixed>: <Error>' -TestCases @(
        @{ Start = '2026-12-21 09:30'; End = '2026-12-22 10:00'; Fixed = $true; Error = '' }
        @{ Start = ' 2026-12-21 9:30 '; End = 'anything'; Fixed = $false; Error = '' }
        @{ Start = '2026-12-21 09:30:15'; End = '2026-12-22 10:00'; Fixed = $true; Error = '' }
        @{ Start = '21.12.2026'; End = ''; Fixed = $false; Error = 'Start is not a time*' }
        @{ Start = ''; End = ''; Fixed = $false; Error = 'Start is not a time*' }
        @{ Start = '2026-12-21 09:30'; End = 'later'; Fixed = $true; Error = 'End is not a time*press Now' }
        @{ Start = '2026-12-22 10:00'; End = '2026-12-22 10:00'; Fixed = $true; Error = 'Start must be before End' }
        @{ Start = '2026-12-24 10:00'; End = ''; Fixed = $false; Error = 'Start must be before End' }
    ) {
        $p = Read-TrackingPeriod -Start $Start -End $End -EndFixed $Fixed -Now '2026-12-23T12:00:07'
        $p.Error | Should -BeLike $Error
        if (-not $Error) {
            $p.Start.ToString('yyyy-MM-dd HH:mm') | Should -Be '2026-12-21 09:30'
            $p.End | Should -Be $(if ($Fixed) { [datetime]'2026-12-22T10:00:00' } else { [datetime]'2026-12-23T12:00:07' })
        }
    }

    It 'a time reads back in a culture with another calendar and separators' {
        $keep = [cultureinfo]::CurrentCulture
        try {
            [cultureinfo]::CurrentCulture = 'ar-SA'
            $text = Format-TrackingTime ([datetime]'2026-12-22T09:05:00')
            $text | Should -Be '2026-12-22 09:05'
            ConvertTo-TrackingTime $text | Should -Be ([datetime]'2026-12-22T09:05:00')
        } finally { [cultureinfo]::CurrentCulture = $keep }
    }

    It 'the search for one message starts well before it' {
        Get-MessageSearchStart -Time ([datetime]'2026-12-22T09:00:00') | Should -Be ([datetime]'2026-12-19T09:00:00')
        foreach ($none in $null, '', [System.DBNull]::Value, [datetime]::MinValue) { Get-MessageSearchStart -Time $none -Now '2026-12-31' | Should -Be ([datetime]'2026-12-01') }
    }

    It 'the answer says which search it belongs to' {
        $s = New-TrackingSearchParams -Start '2026-12-21T09:30:00' -End '2026-12-22T10:00:00' -Sender 's@x' -EventId 'FAIL'
        Format-TrackingSearch -Search $s -At '2026-12-22T10:00:03' | Should -Be '2026-12-21 09:30 - 2026-12-22 10:00, as of 10:00:03 | Sender: s@x, EventId: FAIL'
        $s = New-TrackingSearchParams -Start '2026-12-21T09:30:00' -End '2026-12-22T10:00:00' -EventId 'All'
        Format-TrackingSearch -Search $s -At '2026-12-22T10:00:03' | Should -Be '2026-12-21 09:30 - 2026-12-22 10:00, as of 10:00:03'
    }

    It 'it names the servers, or how many of them' {
        $s = New-TrackingSearchParams -Start '2026-12-21T09:30:00' -End '2026-12-22T10:00:00' -Server 'EX1', 'EX2' -Sender 's@x'
        Format-TrackingSearch -Search $s -At '2026-12-22T10:00:03' | Should -Be '2026-12-21 09:30 - 2026-12-22 10:00, as of 10:00:03 | EX1, EX2 | Sender: s@x'
        $s = New-TrackingSearchParams -Start '2026-12-21T09:30:00' -End '2026-12-22T10:00:00' -Server 'EX1', 'EX2', 'EX3', 'EX4'
        Format-TrackingSearch -Search $s -At '2026-12-22T10:00:03' | Should -BeLike '* | 4 servers'
    }

    It 'a typed time is a local one, as the clock is' {
        (ConvertTo-TrackingTime '2026-12-22 09:05').Kind | Should -Be 'Local'
    }

    It 'what is missing from a result is also there without the count' {
        $read = [PSCustomObject]@{ Events = @(1); Errors = @('EX2: a | b'); LimitedServers = @(); ResultSize = 1000 }
        (Get-TrackingResultView -Read $read).Missing | Should -Be 'INCOMPLETE, servers not read: EX2. EX2: a | b'
        $read.Errors = @()
        (Get-TrackingResultView -Read $read).Missing | Should -BeNullOrEmpty
    }
}

Describe 'Trace and export' {
    BeforeEach { Reset-AppState }

    It 'a trace asks the servers of the scope, else the connected one, else none' {
        Get-TraceServer -Scope @{ Server = @('EX1', 'EX2') } | Should -Be @('EX1', 'EX2')
        Get-TraceServer -Scope @{ Server = @() } | Should -BeNullOrEmpty
        $script:AppState.Connected = $true
        $script:AppState.Server = 'EX9'
        Get-TraceServer -Scope @{ Server = @() } | Should -Be 'EX9'
    }

    It 'a trace keeps both recipients of one second, takes an event of two servers once, and says that a limit was reached' {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($MessageId, $Server, $ResultSize, $Start, $End)
            foreach ($what in 'SEND r1@x', 'FAIL r1@x', 'FAIL r2@x', 'DELIVER r3@x') {
                $id, $to = $what -split ' '
                [PSCustomObject]@{ Timestamp = [datetime]'2026-12-22T09:00:00'; EventId = $id; Source = 'SMTP'; ServerHostname = 'EX1'; MessageId = $MessageId; Recipients = @($to); MessageSubject = 'x' }
            }
        }
        $rows = @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'EX1', 'EX2')
        # The order of the server stays within one second
        @($rows | ForEach-Object { "$($_.EventId) $($_.Recipients)" }) | Should -Be @('SEND r1@x', 'FAIL r1@x', 'FAIL r2@x', 'DELIVER r3@x')
        (Get-CrossTraceView -Rows $rows).Level | Should -Be ''
        $v = Get-CrossTraceView -Rows @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'EX1', 'EX2' -ResultSize 4)
        "$($v.Level)|$(@($v.Events).Count)|$($v.Text)" | Should -Be 'Error|4|4 events | LIMIT REACHED, there are more events: EX1, EX2'
    }

    It 'only the chosen columns are exported, in their order' {
        $file = Join-Path $TestDrive 'columns.csv'
        $r = Export-ResultsToFile -Data @((& $script:NewEvent), (& $script:NewEvent 'FAIL')) -FilePath $file -Format CSV -Columns 'EventId', 'Sender'
        $r.Records | Should -Be 2
        @(Get-Content $file) | Should -Be @('"EventId","Sender"', '"RECEIVE","s@x"', '"FAIL","s@x"')
    }

    It 'the list of events begins with all of them' {
        (Get-TrackingEventName)[0] | Should -Be 'All'
        # The names of Exchange: a wrong one finds nothing and says nothing
        (Get-TrackingEventName) -join ' ' | Should -Be 'All RECEIVE SEND DELIVER SUBMIT FAIL DSN DEFER EXPAND REDIRECT RESOLVE TRANSFER POISONMESSAGE'
    }
}
