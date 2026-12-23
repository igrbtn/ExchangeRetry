# Queues tab without a window: tables, filter, questions, the end of an action (T-42)

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$f.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:Led = '[{LED=451 4.4.0 DNS query failed};{MSG=};{FQDN=};{IP=};{LRT=}]'
    function script:New-TestQueue {
        param($Identity = 'EX1\3', $Status = 'Retry', $Count = 5, $Hop = 'x.test', $Err = $script:Led, $Next = [datetime]'2026-12-22T10:00:00')
        [PSCustomObject]@{ Identity = $Identity; DeliveryType = 'SmartHost'; Status = $Status; MessageCount = $Count; NextHopDomain = $Hop; LastError = $Err; NextRetryTime = $Next }
    }
    function script:New-TestMessage {
        param($Id = 'EX1\3\1', $Status = 'Retry', $Size = '1.936 KB (1,982 bytes)')
        [PSCustomObject]@{
            Identity = $Id; InternetMessageId = '<a@x>'; Subject = 'Hello'; FromAddress = 's@x'; Status = $Status; Size = $Size
            DateReceived = [datetime]'2026-12-22T09:00:00'; RetryCount = 2; LastError = $script:Led; SourceIP = '10.0.0.1'; SCL = -1
        }
    }
}

Describe 'Tables' {
    It 'queues: typed count and time, the readable error, the level and the key' {
        $t = ConvertTo-QueueTable @((New-TestQueue), (New-TestQueue -Identity 'EX1\Submission' -Status 'Ready' -Count 12 -Err '' -Next $null))
        $t.Rows.Count | Should -Be 2
        $t.Columns['MessageCount'].DataType | Should -Be ([int])
        $t.Columns['NextRetryTime'].DataType | Should -Be ([datetime])
        $r = $t.Rows[0]
        "$($r.RowKey)|$($r.LastError)|$($r.FullError)|$($r.RowLevel)" | Should -Be "EX1\3|451 4.4.0 DNS query failed|$script:Led|Error"
        $t.Rows[1].RowLevel | Should -Be 'Ok'
        $t.Rows[1].NextRetryTime | Should -BeOfType ([System.DBNull])
    }

    It 'messages: the size sorts by bytes, also from a localized server' {
        $sizes = '1.936 KB (1,982 bytes)', '12.5 MB (13,107,200 bytes)', '900 B (900 bytes)', "2 KB (2$([char]0xA0)048 bytes)", ''
        $t = ConvertTo-MessageTable @($sizes | ForEach-Object { New-TestMessage -Size $_ })
        @($t.Rows | ForEach-Object { "$($_.SizeBytes)" }) | Should -Be '1982', '13107200', '900', '2048', ''
        $t.Columns['SizeBytes'].DataType | Should -Be ([long])
        "$($t.Rows[0].Size)|$($t.Rows[0].MessageId)|$($t.Rows[0].RowLevel)" | Should -Be '1.936 KB|<a@x>|Error'
        $t.Rows[0].RowTip | Should -Match 'Source IP: 10\.0\.0\.1'
    }

    It 'errors: two events of one moment keep different keys' {
        $e = foreach ($id in 'a', 'b') { [PSCustomObject]@{ Timestamp = [datetime]'2026-12-22T09:00:00'; EventId = 'FAIL'; Sender = 's@x'; Recipients = 'r@x'; MessageSubject = 'S'; RecipientStatus = $script:Led; MessageId = $id; ServerHostname = 'EX1' } }
        $t = ConvertTo-ErrorTable $e
        $t.Rows[0].RowKey | Should -Not -Be $t.Rows[1].RowKey
        "$($t.Rows[0].RecipientStatus)|$($t.Rows[0].RowLevel)" | Should -Be '451 4.4.0 DNS query failed|Error'
        $t.Rows[0].RowTip | Should -Match 'Server: EX1'
    }

    It 'errors: the reason of every recipient is shown, equal ones once' {
        $two = '[{LED=550 5.1.10 not found};{MSG=}]; [{LED=554 5.7.1 blocked};{MSG=}]; [{LED=550 5.1.10 not found};{MSG=}]'
        $t = ConvertTo-ErrorTable @([PSCustomObject]@{ EventId = 'FAIL'; RecipientStatus = $two })
        "$($t.Rows[0].RecipientStatus)" | Should -Be '550 5.1.10 not found / 554 5.7.1 blocked'
        "$($t.Rows[0].FullError)" | Should -Be $two
    }

    It 'the whole error of a message and the count of a queue are kept' {
        "$((ConvertTo-MessageTable @(New-TestMessage)).Rows[0].FullError)" | Should -Be $script:Led
        $view = New-Object System.Data.DataView (ConvertTo-QueueTable @((New-TestQueue -Count 777), (New-TestQueue -Identity 'EX1\4')))
        $view.RowFilter = ConvertTo-RowFilter -Text '777'
        $view.Count | Should -Be 1
    }

    It 'the errors are open by default' { (Get-DefaultSettings).WpfQueues.ErrorsShown | Should -BeTrue }

    It 'nothing read is no table' {
        ConvertTo-QueueTable @() | Should -BeNullOrEmpty
        ConvertTo-MessageTable @() | Should -BeNullOrEmpty
        ConvertTo-ErrorTable @() | Should -BeNullOrEmpty
    }
}

Describe 'The filter finds a part of any value, literally and without regard to case' {
    It "'<Text>': <Want>" -TestCases @(
        @{ Text = 'RETRY'; Want = 'EX1\3' }, @{ Text = '100%'; Want = 'EX1\5' }, @{ Text = '*'; Want = 'EX1\5' }, @{ Text = '[10'; Want = 'EX1\4' }
        @{ Text = ']'; Want = 'EX1\3', 'EX1\4' }, @{ Text = "o'k"; Want = 'EX1\5' }, @{ Text = 'dns query'; Want = 'EX1\3' }, @{ Text = 'LED='; Want = 'EX1\3' }
        @{ Text = 'nothing'; Want = @() }, @{ Text = ''; Want = 'EX1\3', 'EX1\4', 'EX1\5' }
        # B12: a name of a column is no value
        @{ Text = 'Status'; Want = @() }, @{ Text = 'Identity'; Want = @() }
    ) {
        $queues = @(
            New-TestQueue
            New-TestQueue -Identity 'EX1\4' -Hop '[10.66.66.1]' -Err '' -Status 'Ready' -Next $null
            New-TestQueue -Identity 'EX1\5' -Hop "100% o'k *" -Err '' -Status 'Active' -Next $null
        )
        $view = New-Object System.Data.DataView (ConvertTo-QueueTable $queues)
        $view.RowFilter = ConvertTo-RowFilter -Text $Text
        @($view | ForEach-Object { $_['Identity'] }) | Should -Be @($Want)
    }
}

Describe 'Head of a panel' {
    It 'counts, and leaves what is wrong to the window of Problems' {
        $v = Get-TablePanelView -Title 'Queues' -Total 5 -Shown 2 -State ([PSCustomObject]@{ Text = 'As of 1'; Level = '' })
        "$($v.Title)|$($v.Info)|$($v.Empty)" | Should -Be 'Queues (2 of 5)|As of 1|'
        $v = Get-TablePanelView -Title 'Queues' -Total $null -State (Get-ReadFailureView -Label 'UNAVAILABLE' -Reason 'x' -At ([datetime]'2026-12-22T10:20:30'))
        "$($v.Title)|$($v.Info)|$($v.Level)$($v.Empty)" | Should -Be 'Queues||Not read at 10:20:30, see Problems'
        (Get-TablePanelView -Title 'Recent errors' -Total 1 -State ([PSCustomObject]@{ Text = 'INCOMPLETE'; Level = 'Error' }) -Info 'FAIL: 1').Info | Should -Be 'FAIL: 1'
    }

    It 'a full page of messages is a limit, not a mark in the head' {
        $at = [datetime]'2026-12-22T10:20:30'
        $v = Get-MessageLimitView -Count 499 -ResultSize 500 -At $at
        "$($v.Level)|$($v.Text)" | Should -Be '|As of 10:20:30'
        $v = Get-MessageLimitView -Count 500 -ResultSize 500 -At $at
        "$($v.Level)|$($v.Text)|$($v.Problems[0].Kind) $($v.Problems[0].Text)" | Should -Be '|As of 10:20:30|Limit Only the first 500 messages of the queue were read, there may be more'
    }
}

Describe 'Questions name the target' {
    It 'a queue: server, queue, connection, next hop, state' {
        $text = Format-QueueActionPrompt -Verb 'Suspend' -Identity 'EX2\7' -NextHop 'x.test' -Status 'Retry' -MessageCount 5 -ConnectedTo 'EX1'
        ($text -replace "`r") | Should -Be "Suspend queue 'EX2\7'?`n`nServer: EX2`nQueue: EX2\7`nConnected to: EX1`nNext hop: x.test`nAt the last read: Retry, 5 message(s)"
    }

    It 'Remove says in words whether the senders are told' {
        $m = @(New-TestMessage)
        $yes = Format-MessageActionPrompt -Verb 'Remove' -Messages $m -WithNDR -Queue 'EX1\3' -ConnectedTo 'EX1'
        $no = Format-MessageActionPrompt -Verb 'Remove' -Messages $m -Queue 'EX1\3' -ConnectedTo 'EX1'
        $yes | Should -Match '^Remove 1 message\(s\) \(with NDR\)\?'
        $yes | Should -Match 'NDR: yes, the senders are told'
        $no | Should -Match '^Remove 1 message\(s\) \(without NDR\)\?'
        $no | Should -Match 'NDR: no, the senders are not told'
        foreach ($t in $yes, $no) { $t | Should -Match 'Server: EX1\r\nQueue: EX1\\3\r\nConnected to: EX1'; $t | Should -Match 'EX1\\3\\1' }
        Format-MessageActionPrompt -Verb 'Retry' -Messages $m -Queue 'EX1\3' | Should -Not -Match 'NDR'
    }

    It 'counts all messages, lists ten, and a line break in a subject adds no line' {
        $m = @(1..12 | ForEach-Object { [PSCustomObject]@{ Identity = "EX1\3\$_"; FromAddress = 's@x'; Subject = "a`r`nServer: SAFE" } })
        $t = Format-MessageActionPrompt -Verb 'Remove' -Messages $m -Queue 'EX1\3' -ConnectedTo 'EX1'
        $t | Should -Match '^Remove 12 message\(s\)'
        $t | Should -Match '\.\.\. and 2 more$'
        @([regex]::Matches($t, '(?m)^Server: ')).Count | Should -Be 1
    }

    It 'the question about a queue says when it was read' {
        Format-QueueActionPrompt -Verb 'Retry' -Identity 'EX1\3' -Status 'Ready' -MessageCount 4 -ReadAt ([datetime]'2026-12-22T10:20:30') | Should -Match 'At the last read at 10:20:30: Ready, 4 message\(s\)$'
    }
}

Describe 'The end of an action is in the operator log' {
    BeforeEach {
        $script:Log = @()
        Mock Write-OperatorLog { $script:Log += "$Action|$Target|$Details" }
    }

    It 'a queue: done, skipped, failed, job failed' {
        $state = (New-QueueActionRequest -Action 'RetryQueue' -Identity 'EX1\3').State
        (Complete-QueueAction -State $state -Result @([PSCustomObject]@{ Success = $true })).Level | Should -Be 'Ok'
        (Complete-QueueAction -State $state -Result @([PSCustomObject]@{ Success = $false; Skipped = $true; Error = 'Suspended' })).Level | Should -Be 'Warning'
        (Complete-QueueAction -State $state -Result @()).Level | Should -Be 'Error'
        $v = Complete-QueueAction -State $state -Failed -Reason 'denied'
        "$($v.Level)|$($v.Status)" | Should -Be 'Error|RetryQueue error: denied'
        $script:Log | Should -Be 'RetryQueue|EX1\3|OK', 'RetryQueue|EX1\3|SKIPPED: Suspended', 'RetryQueue|EX1\3|FAILED: no result returned', 'RetryQueue|EX1\3|FAILED: denied'
    }

    It 'messages: one entry each, with the choice about the NDR' {
        $state = (New-MessageActionRequest -Action 'RemoveMessage' -Identity 'EX1\3\1', 'EX1\3\2' -WithNDR $true).State
        $v = Complete-QueueAction -State $state -Result @([PSCustomObject]@{ Identity = 'EX1\3\1'; Success = $true }, [PSCustomObject]@{ Identity = 'EX1\3\2'; Success = $false; Error = 'gone' })
        $v.Level | Should -Be 'Error'
        $null = Complete-QueueAction -State (New-MessageActionRequest -Action 'RemoveMessage' -Identity 'EX1\3\3').State -Failed -Reason 'lost'
        $script:Log | Should -Be 'RemoveMessage(NDR=True)|EX1\3\1|OK', 'RemoveMessage(NDR=True)|EX1\3\2|FAILED: gone', 'RemoveMessage(NDR=False)|EX1\3\3|UNKNOWN, the job failed: lost'
    }

    It 'a message the job said nothing about is an error with an entry' {
        $state = (New-MessageActionRequest -Action 'RetryMessage' -Identity 'EX1\3\1', 'EX1\3\2').State
        $v = Complete-QueueAction -State $state -Result @([PSCustomObject]@{ Identity = 'EX1\3\1'; Success = $true })
        "$($v.Level)|$($v.Status)" | Should -Be 'Error|RetryMessage: 1 resumed, 0 failed, 1 unknown - no result returned'
        $script:Log | Should -Be 'RetryMessage|EX1\3\1|OK', 'RetryMessage|EX1\3\2|UNKNOWN: no result returned'
    }

    It 'a stray object in the answer and an entry that cannot be written leave the others' {
        Mock Write-OperatorLog { if ($Target -match '1$') { throw 'refused' }; $script:Log += "$Target|$Details" }
        Mock Write-AsyncLog {}
        $state = (New-MessageActionRequest -Action 'RetryMessage' -Identity 'EX1\3\1', 'EX1\3\2').State
        $v = Complete-QueueAction -State $state -Result @('stray'; 'EX1\3\1', 'EX1\3\2' | ForEach-Object { if ($_ -eq 'stray') { $_ } else { [PSCustomObject]@{ Identity = $_; Success = $true } } })
        "$($v.Level)|$($v.Status)" | Should -Be 'Warning|RetryMessage: 2 resumed. Operator log NOT written for 1 of 2, see Jobs'
        $script:Log | Should -Be 'EX1\3\2|OK'
    }

    It 'a logging change that could not start names its connectors' {
        Mock Start-AsyncJob { throw 'no runspace' }
        { Start-Request -Request @{ Name = 'x'; ScriptBlock = {}; Parameters = @{} } -State @{ Action = 'EnableLogging'; Target = 'EX1'; Connectors = 'c1, c2' } -Stamp (New-RequestStamp) } | Should -Throw '*no runspace*'
        $script:Log | Should -Be 'EnableLogging|EX1|FAILED, not started: no runspace (connectors: c1, c2)'
    }

    It 'an operator log that cannot be written is said beside the outcome' {
        Mock Write-OperatorLog { if ($Target -match '2$') { $script:OperatorLogMissed++ } }
        $state = (New-MessageActionRequest -Action 'RemoveMessage' -Identity 'EX1\3\1', 'EX1\3\2').State
        $v = Complete-QueueAction -State $state -Result @('EX1\3\1', 'EX1\3\2' | ForEach-Object { [PSCustomObject]@{ Identity = $_; Success = $true } })
        "$($v.Level)|$($v.Status)" | Should -Be 'Warning|RemoveMessage(NDR=False): 2 message(s) processed. Operator log NOT written for 1 of 2, see Jobs'
        (Complete-QueueAction -State (New-QueueActionRequest -Action 'RetryQueue' -Identity 'EX1\3').State -Result @([PSCustomObject]@{ Success = $true })).Level | Should -Be 'Ok'
    }

    It 'Remove-Message gets the identity and the choice about the NDR: <Ndr>' -TestCases @(@{ Ndr = $true }, @{ Ndr = $false }) {
        function script:Remove-Message { param($Identity, $WithNDR, [switch]$Confirm, $ErrorAction) $script:Log += "$Identity|$WithNDR|$Confirm" }
        $null = Remove-QueueMessages -MessageIdentities 'EX1\3\1', 'EX1\3\2' -WithNDR:$Ndr
        $script:Log | Should -Be "EX1\3\1|$Ndr|False", "EX1\3\2|$Ndr|False"
    }

    It 'an action whose job could not start is logged, a read is not' {
        Mock Start-AsyncJob { throw 'no runspace' }
        $r = New-MessageActionRequest -Action 'RetryMessage' -Identity 'EX1\3\1', 'EX1\3\2'
        { Start-Request -Request $r -State $r.State -Stamp (New-RequestStamp) } | Should -Throw '*no runspace*'
        { Start-Request -Request (New-QueuesRequest) } | Should -Throw '*no runspace*'
        $script:Log | Should -Be 'RetryMessage|EX1\3\1|FAILED, not started: no runspace', 'RetryMessage|EX1\3\2|FAILED, not started: no runspace'
    }
}

Describe 'A read with its table' {
    BeforeAll {
        # The answer of the real job, with the Exchange cmdlets replaced
        function script:Invoke-Request {
            param([hashtable]$Request, [string]$Fake)
            $ps = [powershell]::Create()
            try {
                foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow') { $null = $ps.AddScript(". '$(Join-Path $script:RepoRoot "lib/$f.ps1")'").Invoke(); $ps.Commands.Clear() }
                $null = $ps.AddScript("`$script:AppDataPath = '$(Join-Path $TestDrive 'appdata')'").Invoke(); $ps.Commands.Clear()
                $null = $ps.AddScript($Fake).Invoke(); $ps.Commands.Clear()
                $null = $ps.AddScript($Request.ScriptBlock)
                foreach ($k in $Request.Parameters.Keys) { $null = $ps.AddParameter($k, $Request.Parameters[$k]) }
                , @($ps.Invoke())
            } finally { $ps.Dispose() }
        }
    }

    It 'queues: rows and table' {
        $r = Invoke-Request (New-QueuesRequest -Server 'EX1') 'function Get-Queue { param($Server, $ResultSize, $ErrorAction) [PSCustomObject]@{ Identity = "$Server\3"; Status = "Retry"; MessageCount = 4 } }'
        $r.Count | Should -Be 1
        @($r[0].Queues).Count | Should -Be 1
        , $r[0].Table | Should -BeOfType ([System.Data.DataTable])
        $r[0].Table.Rows[0].Identity | Should -Be 'EX1\3'
    }

    It 'messages: a full page is seen as one' {
        $r = Invoke-Request (New-QueueMessagesRequest -Identity 'EX1\3') 'function Get-Message { param($Queue, $ResultSize, $ErrorAction) 1..$ResultSize | ForEach-Object { [PSCustomObject]@{ Identity = "$Queue\$_"; Status = "Ready" } } }'
        "$($r[0].Count)|$($r[0].ResultSize)|$($r[0].Table.Rows.Count)" | Should -Be '500|500|500'
    }

    It 'messages: the size of a page is that of the request' {
        $q = New-QueueMessagesRequest -Identity 'EX1\3'
        $q.Parameters.ResultSize = 7
        $r = Invoke-Request $q 'function Get-Message { param($Queue, $ResultSize, $ErrorAction) 1..$ResultSize | ForEach-Object { [PSCustomObject]@{ Identity = "$Queue\$_"; Status = "Ready" } } }'
        "$($r[0].Count)|$($r[0].Table.Rows.Count)" | Should -Be '7|7'
    }

    It 'queues: a silent server and an unknown scope are named beside the table' {
        $r = Invoke-Request (New-QueuesRequest -Server 'EX1', 'EX2' -ScopeError 'no list') 'function Get-Queue { param($Server, $ErrorAction) if ($Server -eq "EX2") { throw "silent" }; [PSCustomObject]@{ Identity = "$Server\3"; Status = "Retry"; MessageCount = 4 } }'
        "$($r[0].Table.Rows.Count)|$(@($r[0].Errors).Count)" | Should -Be '1|2'
        "$($r[0].Errors)" | Should -Match 'EX2: silent.*no list'
    }

    It 'errors: a silent server, a reached limit and an unknown scope are named beside the table' {
        $r = Invoke-Request (New-RecentErrorsRequest -Server 'EX1', 'EX2' -ScopeError 'no list') 'function Get-MessageTrackingLog { param($Server, $EventId, $Start, $ResultSize, $ErrorAction) if ($Server -eq "EX2") { throw "silent" }; if ($EventId -eq "FAIL") { 1..$ResultSize | ForEach-Object { [PSCustomObject]@{ Timestamp = Get-Date; EventId = $EventId; MessageId = "$_" } } } }'
        "$($r[0].Table.Rows.Count)|$($r[0].LimitedServers)" | Should -Be '1000|EX1 (FAIL)'
        "$($r[0].Errors)" | Should -Match 'EX2: silent.*no list'
        (Get-ErrorSummaryView -Read $r[0]).Missing | Should -Match 'EX2: silent.*\| .*EX1 \(FAIL\)'
    }

    It 'a missing cmdlet is an error, not an empty queue' {
        { Invoke-Request (New-QueueMessagesRequest -Identity 'EX1\3') '' } | Should -Throw
        { Invoke-Request (New-QueuesRequest -Server 'EX1') '' } | Should -Throw
        { Invoke-Request (New-RecentErrorsRequest -Server 'EX1') '' } | Should -Throw
    }

    It '<Action> calls its cmdlet once per message' -TestCases @(@{ Action = 'RetryMessage'; Cmdlet = 'Resume-Message' }, @{ Action = 'SuspendMessage'; Cmdlet = 'Suspend-Message' }, @{ Action = 'RemoveMessage'; Cmdlet = 'Remove-Message' }) {
        $calls = Join-Path $TestDrive "$Action.txt"
        $null = Invoke-Request (New-MessageActionRequest -Action $Action -Identity 'EX1\3\1', 'EX1\3\2') "function $Cmdlet { param(`$Identity, `$WithNDR, [switch]`$Confirm, `$ErrorAction) Add-Content -Path '$calls' -Value `$Identity }"
        @(Get-Content $calls) | Should -Be 'EX1\3\1', 'EX1\3\2'
    }
}
