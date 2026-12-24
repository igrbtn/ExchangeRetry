# Findings of the acceptance of 0.11.1 (T-53), numbered as in its report

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'

    $script:T0 = [datetime]'2026-12-23T10:00:00'
    # One event in the log of a server (On), as Exchange writes it: ServerHostname is its own field
    $script:NewLogged = {
        param([string]$On, [int]$Second, [string]$EventId, [string]$Id, [string]$ServerHostname, [string]$Sender = 's@x', [string]$To = 'r@x', [string]$Source = 'SMTP')
        [PSCustomObject]@{
            On = $On; Timestamp = $script:T0.AddSeconds($Second); ClientIp = ''; ClientHostname = 'c'; ServerIp = ''; ServerHostname = $ServerHostname; ConnectorId = 'C1'; Source = $Source; EventId = $EventId
            InternalMessageId = 7; MessageId = $Id; Recipients = @($To); RecipientStatus = @(); Sender = $Sender; ReturnPath = $Sender; Directionality = 'Incoming'; MessageSubject = 'Hello'
            TotalBytes = 10; RecipientCount = 1; RelatedRecipientAddress = ''; SourceContext = ''
        }
    }
    # A mail that EX2 accepts and hands to EX1, seen in the lab: SEND names the next hop, AGENTINFO nobody
    $script:CrossMail = {
        param([string]$Id, [string]$Sender = 's@x', [int]$At = 0)
        & $script:NewLogged 'EX2' ($At + 1) 'RECEIVE' $Id 'EX2' $Sender
        & $script:NewLogged 'EX2' ($At + 2) 'AGENTINFO' $Id '' $Sender -Source 'AGENT'
        & $script:NewLogged 'EX2' ($At + 3) 'SEND' $Id 'EX1.lab.test' $Sender
        & $script:NewLogged 'EX1' ($At + 4) 'RECEIVE' $Id 'EX1' $Sender
        & $script:NewLogged 'EX1' ($At + 5) 'DELIVER' $Id 'EX1' $Sender -Source 'STOREDRIVER'
    }
    function script:Get-MessageTrackingLog {
        [CmdletBinding()]
        param($Server, $Start, $End, $ResultSize, $EventId, $MessageId, $Sender, $Recipients, $Source)
        if ($Server -in $script:Down) { throw 'RPC server unavailable' }
        # Unqualified: the CLI has a script scope of its own
        $Logged | Where-Object { $_.On -eq $Server -and (-not $MessageId -or $_.MessageId -eq $MessageId) } | Select-Object * -ExcludeProperty On
    }
    $script:Down = @()
}

Describe 'Summary report' {
    BeforeAll {
        # a@x: 2 mails, 10 events. b@x: 3 mails, 3 events. An NDR has no sender
        $script:Logged = @(& $script:CrossMail '<a1>' 'a@x') + @(& $script:CrossMail '<a2>' 'A@x' 10) +
            @(foreach ($n in 1..3) { & $script:NewLogged 'EX1' (20 + $n) 'RECEIVE' "<b$n>" 'EX1' 'b@x' }) + @(& $script:NewLogged 'EX1' 30 'RECEIVE' '<n1>' 'EX1' '')
        $script:Block = {
            param([string]$Text, [string]$Head)
            $lines = @($Text -split '\r?\n')
            $at = [array]::IndexOf($lines, $Head)
            for ($i = $at + 1; $lines[$i]; $i++) { $lines[$i].Trim() }
        }
    }

    It 'N1: Top 20 Senders counts messages, the same as the statistics table By Sender' {
        $text = Get-TransportReportData -ReportType Summary -Server 'EX1', 'EX2'
        $top = @(& $script:Block $text 'Top 20 Senders:')
        $top | Should -Be @('3 msg  b@x', '2 msg  a@x', '1 msg  <>')
        $table = (Get-StatisticsData -Server 'EX1', 'EX2' -Start $script:T0 -End $script:T0.AddHours(1)).Sender
        $top | Should -Be @($table | ForEach-Object { "$($_.Messages) msg  $($_.Sender)" })
    }

    It 'N1: the first 20 of many, equal ones by name, and the events are folded once' {
        $keep = $script:Logged
        try {
            $script:Logged = @(foreach ($n in 25..1) { & $script:NewLogged 'EX1' $n 'RECEIVE' "<m$n>" 'EX1' ('u{0:00}@x' -f $n) })
            Mock Get-MessageSummary { & $script:Fold -TrackingData $TrackingData }
            $script:Fold = Get-Command Get-MessageSummary -CommandType Function
            $top = @(& $script:Block (Get-TransportReportData -ReportType Summary -Server 'EX1') 'Top 20 Senders:')
            $top | Should -Be @(1..20 | ForEach-Object { '1 msg  u{0:00}@x' -f $_ })
        } finally { $script:Logged = $keep }
        Should -Invoke Get-MessageSummary -Times 1 -Exactly
    }

    It 'N2: By Server counts what each server logged, whatever ServerHostname says' {
        $text = Get-TransportReportData -ReportType Summary -Server 'EX1', 'EX2', 'EX3'
        @(& $script:Block $text 'By Server:') | Should -Be @('EX1: 8 events', 'EX2: 6 events', 'EX3: 0 events')
    }

    It 'N2: a server that was not read has no count, only its line above' {
        $script:Down = @('EX2')
        try { $text = Get-TransportReportData -ReportType Summary -Server 'EX1', 'EX2' } finally { $script:Down = @() }
        @(& $script:Block $text 'By Server:') | Should -Be @('EX1: 8 events')
        $text | Should -Match 'INCOMPLETE, not read: EX2: RPC server unavailable'
    }
}

Describe 'N3: which server logged an event' {
    BeforeAll {
        $script:Logged = @(& $script:CrossMail '<a1>')
        $script:Want = 'EX2 RECEIVE EX2', 'EX2 AGENTINFO ', 'EX2 SEND EX1.lab.test', 'EX1 RECEIVE EX1', 'EX1 DELIVER EX1'
        $script:Tell = { param($Events) @($Events | ForEach-Object { "$($_.LoggedBy) $($_.EventId) $($_.ServerHostname)" }) }
        $script:Columns = 'Timestamp', 'ClientIp', 'ClientHostname', 'ServerIp', 'ServerHostname', 'ConnectorId', 'Source', 'EventId', 'InternalMessageId', 'MessageId', 'Recipients'
    }

    It 'a search says so in a last field of its own and leaves ServerHostname as Exchange has it' {
        $events = (Get-MessageTrackingRead -Server 'EX1', 'EX2').Events
        & $script:Tell $events | Should -Be $script:Want
        @($events[0].PSObject.Properties.Name) | Should -Be ($script:Columns + 'RecipientStatus', 'Sender', 'ReturnPath', 'Directionality', 'Subject', 'TotalBytes', 'RecipientCount', 'RelatedRecipientAddress', 'LoggedBy')
        (Get-MessageTrackingRead).Events | Should -BeNullOrEmpty
    }

    It 'the path of the message names it' {
        $text = Format-MessagePath -MessageId '<a1>' -Events (Get-MessageTrackingRead -Server 'EX1', 'EX2').Events
        @([regex]::Matches($text, 'Logged by: (\S+)') | ForEach-Object { $_.Groups[1].Value }) | Should -Be @('EX2', 'EX2', 'EX2', 'EX1', 'EX1')
        $text | Should -Match 'Logged by: EX2  Source: SMTP  ServerHostname: EX1\.lab\.test\r?\n'
    }

    It 'the trace across servers has it in the rows, in the table and for a server that did not answer' {
        $script:Down = @('EX3')
        try { $rows = @(Trace-CrossServerMessage -MessageId '<a1>' -Servers 'EX1', 'EX2', 'EX3') } finally { $script:Down = @() }
        & $script:Tell $rows | Should -Be ($script:Want + 'EX3 QUERY_ERROR EX3')
        @($rows[0].PSObject.Properties.Name) | Should -Be ($script:Columns + 'Sender', 'ReturnPath', 'Directionality', 'Subject', 'TotalBytes', 'RecipientCount', 'LoggedBy')
        @((ConvertTo-TrackingTable (Get-CrossTraceView -Rows $rows).Events).Rows | ForEach-Object { $_.LoggedBy }) | Should -Be @('EX2', 'EX2', 'EX2', 'EX1', 'EX1')
        [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'gui/xaml/ResultWindow.xaml')) | Should -Match 'Header="LoggedBy" Binding="\{Binding LoggedBy\}"[^\n]*\n\s*<DataGridTextColumn Header="ServerHostname"'
    }

    It 'the table of the tab has a column for every field of an event, the new one last and hidden' {
        $text = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'gui/xaml/Tracking.xaml'))
        $columns = @([regex]::Matches($text, '<DataGridTextColumn Header="([^"]+)" Binding="\{Binding ([^},]+)[^"]*"[^>]*>'))
        @($script:FollowEventField | Where-Object { $_ -notin $columns.ForEach({ $_.Groups[2].Value }) }) | Should -BeNullOrEmpty
        $columns[-1].Value | Should -BeLike '*Header="LoggedBy"*Visibility="Collapsed"*'
    }

    It 'without -Server it is the server of the session behind the command, or this computer' {
        $script:Logged = @(& $script:CrossMail '<a1>' | ForEach-Object { $_.On = $null; $_ })
        $keep = $env:COMPUTERNAME
        try {
            $env:COMPUTERNAME = 'EX7'
            $e = @((Get-MessageTrackingRead).Events)
            "$($e.Count) $(@($e.LoggedBy | Select-Object -Unique) -join ',')" | Should -Be '5 ex7'
            Get-TransportReportData -ReportType Summary | Should -Match 'By Server:\r?\n  ex7: 5 events\r?\n'
            Mock Get-Command { [PSCustomObject]@{ Module = New-Module { $script:PSSession = [PSCustomObject]@{ ComputerName = 'EX9.lab.test' } } } } -ParameterFilter { $Name -eq 'Get-MessageTrackingLog' }
            @((Get-MessageTrackingRead).Events)[0].LoggedBy | Should -Be 'ex9'
        } finally { $env:COMPUTERNAME = $keep; $script:Logged = @(& $script:CrossMail '<a1>') }
    }

    It 'an event that two names of one server bring is still shown once' {
        $script:Logged = @(& $script:CrossMail '<a1>') + @(& $script:CrossMail '<a1>' | ForEach-Object { if ($_.On -eq 'EX2') { $_.On = 'EX2.lab.test'; $_ } })
        try { @(Trace-CrossServerMessage -MessageId '<a1>' -Servers 'EX1', 'EX2', 'EX2.lab.test').Count | Should -Be 5 } finally { $script:Logged = @(& $script:CrossMail '<a1>') }
    }

    It 'the command line prints it, ServerHostname beside it when that is another server, and exports it' {
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        $file = Join-Path $TestDrive 'cli.csv'
        $out = & (Join-Path $script:RepoRoot 'ExchangeTrace.ps1') -MessageId '<a1>' -Server 'EX2' -OutputFile $file -OutputFormat CSV 6>&1 | Out-String -Width 1000
        $out = $out -replace '\r?\n'
        $out | Should -Match 'RECEIVE +SMTP +EX2 +\[C1\]'
        $out | Should -Match 'AGENTINFO +AGENT +EX2 +\[C1\]'
        $out | Should -Match 'SEND +SMTP +EX2 +\(ServerHostname EX1\.lab\.test\) +\[C1\]'
        & $script:Tell (Import-Csv $file) | Should -Be $script:Want[0..2]
    }
}

Describe 'N6: the protocol of a hop' {
    It '<From>: <With>' -TestCases @(
        @{ From = 'Exchange with TLS'; With = 'Microsoft SMTP Server'; Text = 'from A.lab (10.0.0.1) by B.lab (10.0.0.2) with Microsoft SMTP Server (version=TLS1_2, cipher=TLS_ECDHE_RSA_WITH_AES_256_GCM_SHA384) id 15.2.1544.4 via Mailbox Transport; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'Exchange 2010, TLS as a word'; With = 'Microsoft SMTP Server'; Text = 'from A.lab (10.0.0.1) by B.lab (10.0.0.2) with Microsoft SMTP Server (TLS) id 14.3.123.3; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'Exchange without TLS'; With = 'Microsoft SMTP Server'; Text = 'from A.lab (10.0.0.1) by B.lab (10.0.0.2) with Microsoft SMTP Server id 15.2.1544.4 via Frontend Transport; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'Exchange, mailbox'; With = 'mapi'; Text = 'from A.lab ([::1]) by A.lab ([::1]) with mapi id 15.02.1544.004; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'IIS SMTP'; With = 'Microsoft SMTPSVC'; Text = 'from web ([10.0.0.5]) by relay.lab with Microsoft SMTPSVC(8.5.9600.16384); Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'Postfix with TLS'; With = 'ESMTPS'; Text = 'from mx.x.test (mx.x.test [192.0.2.1]) (using TLSv1.3 with cipher TLS_AES_256_GCM_SHA384 (256/256 bits) key-exchange X25519 server-signature RSA-PSS (2048 bits)) (No client certificate requested) by mail.y.test (Postfix) with ESMTPS id 4XyZ1 for <r@y.test>; Mon, 21 Dec 2026 10:00:15 +0500 (UZT)' }
        @{ From = 'Postfix, local'; With = 'ESMTP'; Text = 'from localhost (localhost [127.0.0.1]) by mail.y.test (Postfix) with ESMTP id 4XyZ2 for <r@y.test>; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'Google'; With = 'ESMTPS'; Text = 'from mail-a1.google.com (mail-a1.google.com. [209.85.220.41]) by mx.google.com with ESMTPS id a1sor123.4.2026.12.21 for <r@y.test> (version=TLS1_3 cipher=TLS_AES_256_GCM_SHA384 bits=256/256); Mon, 21 Dec 2026 10:00:15 -0800 (PST)' }
        @{ From = 'Google, inside'; With = 'SMTP'; Text = 'by 2002:a05:6512:abc with SMTP id x1csp123; Mon, 21 Dec 2026 10:00:15 -0800 (PST)' }
        @{ From = 'Exim'; With = 'esmtps'; Text = 'from [192.0.2.1] (helo=mx) by mail.z.test with esmtps (TLS1.3) tls TLS_AES_256_GCM_SHA384 (Exim 4.96) (envelope-from <s@x>) id 1abc for r@z.test; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'nothing after it'; With = 'SMTP'; Text = 'from a by b with SMTP; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'no protocol, only a cipher in a comment'; With = $null; Text = 'from a (using TLSv1.2 with cipher X (128/128 bits)) by b id 1; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'comments in comments'; With = 'ESMTP'; Text = 'from a (x (with one (two)) with three) by b (c) with ESMTP (d (e)) id 1; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'a bracket too many'; With = 'ESMTP'; Text = 'from a (x)) by b with ESMTP id 1; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'a bracket that opens for good, a comment after it'; With = 'ESMTP'; Text = 'from a (x by b (with one) with ESMTP id 1; Mon, 21 Dec 2026 10:00:15 +0500' }
        @{ From = 'a comment that never ends'; With = 'Microsoft SMTP Server'; Text = 'from a by b with Microsoft SMTP Server (version=TLS1_2' }
    ) {
        $folded = $Text -replace ' (with|id|for) ', "`r`n`t`$1 "
        foreach ($raw in $Text, $folded) { (Parse-EmailHeaders -RawHeaders "Received: $raw`r`nSubject: x").Hops[0].With | Should -BeExactly $With }
    }

    It 'a header with 20000 comments in each other takes no time to speak of' {
        $text = 'Received: from a ' + ('(' * 20000) + (')' * 20000) + " by b with ESMTP id 1`r`nSubject: x"
        $text.Length | Should -BeGreaterThan 40000
        # The measure is this computer: the same text, one character after the other
        $own = (Measure-Command { $b = New-Object System.Text.StringBuilder; foreach ($c in $text.ToCharArray()) { if ("$c" -match '[()]') { [void]$b.Append($c) } } }).TotalMilliseconds
        $took = (Measure-Command { $script:Hop = (Parse-EmailHeaders -RawHeaders $text).Hops[0] }).TotalMilliseconds
        $script:Hop.With | Should -Be 'ESMTP'
        $took | Should -BeLessThan (10 * $own)
    }

    It 'the window and the command line show it whole' {
        $file = Join-Path $script:RepoRoot 'tests/fixtures/t38-headers.txt'
        $hops = (Parse-EmailHeaders -RawHeaders ([System.IO.File]::ReadAllText($file))).Hops
        @(Get-HopRows -Hops $hops | ForEach-Object { $_.With }) | Should -Be @('ESMTPS', 'Microsoft SMTP Server', 'Microsoft SMTP Server')
        $out = & (Join-Path $script:RepoRoot 'ExchangeTrace.ps1') -HeaderFile $file 6>&1 | Out-String -Width 1000
        [regex]::Matches(($out -replace '\r?\n'), '\(Microsoft SMTP Server\)').Count | Should -Be 2
    }
}

Describe 'N4: logs of a server that does not answer' {
    BeforeAll {
        $script:NetError = { param([int]$Code) New-Object System.IO.IOException "Windows says $Code", ([int](0x80070000L + $Code - 0x100000000L)) }
        $script:Share = '\\EX2\C$\Logs\SmtpReceive'
        $script:Readers = @(
            { Parse-SmtpProtocolLog -LogPath $script:Share }
            { Search-TransportLogs -LogPath $script:Share -Pattern 'x' }
            { Parse-ConnectivityLog -LogPath $script:Share }
            { Search-TransportLogs -LogPath '//EX2/C$/Logs' -Pattern 'x' }
            { Search-TransportLogs -LogPath '\\EX2\logs\*.log' -Pattern 'x' }
        )
    }

    It 'Windows error <Code>: no connection, in every reader' -TestCases @(51, 53, 59, 64, 121, 1203, 1222, 1225, 1231, 1232, 1236, 1256 | ForEach-Object { @{ Code = $_ } }) {
        $script:Code = $Code
        Mock Get-PathAttribute { throw (& $script:NetError $script:Code) }
        Mock Test-Path { $false }
        foreach ($r in $script:Readers) { $r | Should -Throw "*: no connection to the server EX2: Windows says $Code" }
        # Asked once: each question to a silent server takes its time
        Should -Invoke Test-Path -Times 0 -Exactly
    }

    It '<What>: the server answers, the path is not there' -TestCases @(
        @{ What = 'no such folder'; Thrown = { New-Object System.IO.DirectoryNotFoundException 'gone' } }
        @{ What = 'no such file'; Thrown = { New-Object System.IO.FileNotFoundException 'gone' } }
        @{ What = 'no such share'; Thrown = { & $script:NetError 67 } }
        @{ What = 'a name with a wrong character'; Thrown = { & $script:NetError 123 } }
        @{ What = 'a path Windows does not take'; Thrown = { & $script:NetError 161 } }
        @{ What = 'not a path'; Thrown = { New-Object System.ArgumentException 'illegal' } }
    ) {
        $script:Thrown = $Thrown
        Mock Get-PathAttribute { throw (& $script:Thrown) }
        Mock Test-Path { $false }
        foreach ($r in $script:Readers[0..2]) { $r | Should -Throw "*: Log path not found: $script:Share" }
    }

    It 'a path of this computer is not asked twice' {
        Mock Get-PathAttribute { throw 'not for this one' }
        Set-Content (Join-Path $TestDrive 'a.log') 'x'
        foreach ($path in "$TestDrive", (Join-Path $TestDrive '*')) { { Assert-LogPath -LogPath $path } | Should -Not -Throw }
        Should -Invoke Get-PathAttribute -Times 0 -Exactly
        foreach ($path in (Join-Path $TestDrive 'nowhere'), '\\?\C:\nowhere') { { Assert-LogPath -LogPath $path } | Should -Throw 'Log path not found:*' }
        Should -Invoke Get-PathAttribute -Times 2 -Exactly
    }

    It 'of <Path> the folder <Folder> is asked' -TestCases @(
        @{ Path = '\\EX2\logs\*.log'; Folder = '\\EX2\logs' }
        @{ Path = '\\EX2\logs\2026*\a?.log'; Folder = '\\EX2\logs' }
        @{ Path = '//EX2/logs/a?.log'; Folder = '//EX2/logs' }
        @{ Path = '\\EX2\logs\a.log'; Folder = '\\EX2\logs\a.log' }
    ) {
        $script:Folder = $Folder
        Mock Get-PathAttribute { }
        Mock Test-Path { $true }
        { Assert-LogPath -LogPath $Path } | Should -Not -Throw
        Should -Invoke Get-PathAttribute -Times 1 -Exactly -ParameterFilter { $Path -eq $script:Folder }
    }

    It 'a refusal is told as Windows tells it: <What>' -TestCases @(
        @{ What = 'no access'; Path = '\\EX2\logs'; Thrown = { New-Object System.UnauthorizedAccessException 'Access is denied' }; Say = 'Access is denied' }
        @{ What = 'no access here'; Path = 'C:\logs'; Thrown = { New-Object System.UnauthorizedAccessException 'Access is denied' }; Say = 'Access is denied' }
        @{ What = 'wrong password'; Path = '\\EX2\logs'; Thrown = { & $script:NetError 1326 }; Say = 'Windows says 1326' }
    ) {
        $script:Thrown = $Thrown
        Mock Get-PathAttribute { throw (& $script:Thrown) }
        Mock Test-Path { $false }
        { Assert-LogPath -LogPath $Path } | Should -Throw "Log path cannot be read: ${Path}: $Say"
        # Who may list the files needs no attributes of the folder
        Mock Test-Path { $true }
        { Assert-LogPath -LogPath $Path } | Should -Not -Throw
    }

    It 'the problem names the server of the share, not the connected one' {
        Reset-AppState; Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        $state = Get-ReadFailureView -Label 'NOT READ' -Reason 'Failed to parse SMTP protocol logs: no connection to the server EX2: Windows says 53' -Server (Get-LogServer -Path $script:Share)
        Set-AppProblem -Tab 'Logs' -Table 'Protocol log' -Problem $state.Problems
        @(Get-AppProblem -Tab 'Logs' | ForEach-Object { "$($_.Server)|$($_.Reason)" }) | Should -Be @('EX2|no connection to the server EX2: Windows says 53')
    }

    It 'really: a server that does not exist' -Skip:(-not ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)) {
        { Search-TransportLogs -LogPath '\\no-such-server-t53\logs' -Pattern 'x' } | Should -Throw '*: no connection to the server no-such-server-t53: *'
        { Search-TransportLogs -LogPath "\\localhost\$($TestDrive.ToString() -replace ':', '$')\nowhere" -Pattern 'x' } | Should -Throw '*Log path not found: *'
    }
}

Describe 'N5: the connected server goes silent' {
    BeforeAll {
        $script:KeepLog = ${function:Get-MessageTrackingLog}
        $script:Gone = 'no connection to the server: Connecting to remote server ex1 failed'
        $script:Told = { param([string]$Tab) @(Get-AppProblem -Tab $Tab | ForEach-Object { "$($_.Server)|$($_.Reason)|$($_.Tables -join ' + ')" }) }
        # What a command to a server does: cut (breaks while it runs), lost (no session), down (Exchange says so), ok
        $script:Ask = {
            param([string]$Server)
            switch ($script:Play["$Server"]) {
                'cut'  { throw (New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'Processing data from remote server ex1 failed') }
                'lost' { throw $script:Gone }
                'down' { throw (New-Object System.Management.Automation.RemoteException "The Transport service of $Server cannot be contacted") }
            }
        }
        function script:Get-Queue { [CmdletBinding()] param($Server, $Filter) & $script:Ask $Server; [PSCustomObject]@{ Identity = "$Server\1"; Status = 'Ready'; MessageCount = 0 } }
        function script:Get-MessageTrackingLog { [CmdletBinding()] param($Server, $Start, $End, $ResultSize, $EventId, $MessageId) & $script:Ask $Server; & $script:NewLogged $Server 1 'FAIL' '<x>' $Server }
        $script:All = 'EX1', 'EX2', 'EX3'
        $script:Reads = @(
            @{ Name = 'Get-QueueRead'; Do = { Get-QueueRead -Server $script:All } }
            @{ Name = 'Get-MessageTrackingRead'; Do = { Get-MessageTrackingRead -Server $script:All } }
            @{ Name = 'Get-TrackingEventsForPeriod'; Do = { Get-TrackingEventsForPeriod -Server $script:All -Start $script:T0 } }
            @{ Name = 'Get-RecentErrorRead'; Do = { Get-RecentErrorRead -Server $script:All } }
        )
        # The problem a tab reports for a read, as it does it
        $script:Report = { param([scriptblock]$Do, [string]$Table) $p = try { Get-ReadProblem -Errors (& $Do).Errors } catch { New-Problem -Kind Failed -Text "$_" }; Set-AppProblem -Tab 'T' -Table $Table -Problem @($p) -At $script:T0 }
    }
    AfterAll { Set-Item function:script:Get-MessageTrackingLog $script:KeepLog }
    BeforeEach { Reset-AppState; Set-AppConnected -Server 'ex1.lab.test' -TransportServers $script:All }

    It 'one entry for the one connection, whatever was asked and in how many tables' {
        $script:Play = @{ EX1 = 'lost'; EX2 = 'lost'; EX3 = 'lost' }
        & $script:Report { Get-QueueRead -Server $script:All } 'Queues'
        & $script:Report { Get-RecentErrorRead -Server $script:All } 'Recent errors'
        & $script:Told 'T' | Should -Be "EX1|$script:Gone|Queues: not read at 10:00:00, no data from EX1, EX2, EX3 + Recent errors: not read at 10:00:00, no data from EX1, EX2, EX3"
        @(Get-AppProblem -Tab 'T' -Table 'Queues').Count | Should -Be 1 -Because 'the icon counts the same'
    }

    It 'lost while a command runs: <Name> blames no living server' -TestCases @('Get-QueueRead', 'Get-MessageTrackingRead', 'Get-TrackingEventsForPeriod', 'Get-RecentErrorRead' | ForEach-Object { @{ Name = $_ } }) {
        $do = ($script:Reads | Where-Object { $_.Name -eq $Name }).Do
        foreach ($play in @{ EX1 = 'ok'; EX2 = 'cut'; EX3 = 'lost' }, @{ EX1 = 'ok'; EX2 = 'ok'; EX3 = 'cut' }) {
            $script:Play = $play
            & $script:Report $do 'A'
            $t = @(& $script:Told 'T')
            $t.Count | Should -Be 1
            $t[0] | Should -BeLike 'EX1|no connection to the server: Processing data from remote server ex1 failed|A: incomplete at 10:00:00, no data from *EX3'
            $t[0] | Should -Not -BeLike '*no data from EX1*' -Because 'its data had come'
        }
    }

    It 'a server that fails while the connection is good keeps its own entry: <Name>' -TestCases @('Get-QueueRead', 'Get-MessageTrackingRead', 'Get-TrackingEventsForPeriod', 'Get-RecentErrorRead' | ForEach-Object { @{ Name = $_ } }) {
        $script:Play = @{ EX1 = 'ok'; EX2 = 'down'; EX3 = 'ok' }
        & $script:Report ($script:Reads | Where-Object { $_.Name -eq $Name }).Do 'A'
        & $script:Told 'T' | Should -Be 'EX2|The Transport service of EX2 cannot be contacted|A: incomplete at 10:00:00'
    }

    It 'both at once: the failed server first, then the lost connection' {
        $script:Play = @{ EX1 = 'ok'; EX2 = 'down'; EX3 = 'lost' }
        & $script:Report { Get-QueueRead -Server $script:All } 'A'
        & $script:Told 'T' | Should -Be @('EX2|The Transport service of EX2 cannot be contacted|A: incomplete at 10:00:00', "EX1|$script:Gone|A: incomplete at 10:00:00, no data from EX3")
    }

    It 'two reasons of one loss are one entry, and nobody else is named when only it was asked' {
        Set-AppProblem -Tab 'T' -Table 'A' -At $script:T0 -Problem @(New-Problem -Kind Failed -Text 'Failed to get queues: EX1: no connection to the server: one')
        Set-AppProblem -Tab 'T' -Table 'B' -At $script:T0 -Problem @(New-Problem -Kind Failed -Text 'no connection to the server: two')
        & $script:Told 'T' | Should -Be 'EX1|no connection to the server: one|A: not read at 10:00:00 + B: not read at 10:00:00'
    }

    It 'Follow: one entry, with since when' {
        Set-AppProblem -Tab 'T' -Table 'A' -At $script:T0 -Problem @(foreach ($n in $script:All) { New-Problem -Kind Incomplete -Server $n -Text "${n}: $script:Gone" -Detail 'no data since 09:59:00' })
        & $script:Told 'T' | Should -Be "EX1|$script:Gone|A: incomplete at 10:00:00, no data since 09:59:00, no data from EX1, EX2, EX3"
    }

    It 'the reports with a server in the text and the connectors of the Dashboard say it as well' {
        $script:Play = @{ EX1 = 'cut'; EX2 = 'down'; EX3 = 'ok' }
        function script:Get-TransportConfig { [CmdletBinding()] param() [PSCustomObject]@{ GenerateCopyOfDSNFor = @() } }
        function script:Get-ExchangeDiagnosticInfo { [CmdletBinding()] param($Server, $Process, $Component) & $script:Ask $Server; '<Diagnostics/>' }
        function script:Get-TransportService { [CmdletBinding()] param($Identity) }
        function script:Get-SendConnector { [CmdletBinding()] param() & $script:Ask 'EX1' }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) & $script:Ask 'EX1' }
        $cut = 'no connection to the server: Processing data from remote server ex1 failed'
        $text = Get-TransportReportData -ReportType DSN -Server $script:All
        $text | Should -Match "\(EX1 ERROR: $cut\)"
        $text | Should -Match '\(EX2 ERROR: The Transport service of EX2 cannot be contacted\)'
        Get-TransportReportData -ReportType BackPressure -Server $script:All | Should -Match "diagnostics \(EX1\): $cut"
        $d = Get-DashboardData -Server 'EX3'
        "$($d.SendConnectors.Error)|$($d.ReceiveConnectors.Error)" | Should -Be "$cut|$cut"
    }

    It 'a command that names no server: <Report> gives the same entry as the others' -TestCases @('Connectors', 'AgentLog', 'RoutingTable', 'DSN', 'Pipeline', 'BackPressure' | ForEach-Object { @{ Report = $_ } }) {
        $script:Play = @{ EX1 = 'cut'; EX2 = 'lost'; EX3 = 'lost' }
        foreach ($name in 'Get-TransportConfig', 'Get-TransportService', 'Get-SendConnector', 'Get-ReceiveConnector', 'Get-TransportAgent', 'Get-AgentLog', 'Get-ExchangeDiagnosticInfo') {
            Set-Item "function:script:$name" { & $script:Ask 'EX1' }
        }
        $failures = [System.Collections.ArrayList]::new()
        $null = Get-TransportReportData -ReportType $Report -Server $script:All -Failures $failures
        $failures.Count | Should -BeGreaterThan 0
        Set-AppProblem -Tab 'T' -Table 'Report' -At $script:T0 -Problem (Get-ReportStateView -Failures $failures).Problems
        @(Get-AppProblem -Tab 'T' | ForEach-Object { "$($_.Server)|$($_.Reason)" }) | Should -Be 'EX1|no connection to the server: Processing data from remote server ex1 failed'
    }

    It 'a part that fails alone says it too: <Part>' -TestCases @(
        @{ Part = 'paths, Front End'; Do = { (Get-TransportLogPaths -Server 'EX1').FrontendError } }
        @{ Part = 'logging, Front End'; Do = { (Get-TransportLoggingStatus -Server 'EX1').FrontendError } }
        @{ Part = 'logging, send connectors'; Do = { (Get-TransportLoggingStatus -Server 'EX1').ConnectorErrors.Send } }
        @{ Part = 'logging, receive connectors'; Do = { (Get-TransportLoggingStatus -Server 'EX1').ConnectorErrors.Receive } }
        @{ Part = 'bindings, certificates'; Do = { & $script:Bound 0 } }
        @{ Part = 'bindings, send connectors'; Do = { & $script:Bound 1 } }
        @{ Part = 'bindings, receive connectors'; Do = { & $script:Bound 2 } }
    ) {
        $script:Play = @{ EX1 = 'cut' }
        function script:Get-TransportService { [CmdletBinding()] param($Identity) [PSCustomObject]@{ Name = 'EX1' } }
        foreach ($name in 'Get-FrontendTransportService', 'Get-SendConnector', 'Get-ReceiveConnector', 'Get-ExchangeCertificate') { Set-Item "function:script:$name" { & $script:Ask 'EX1' } }
        $script:Bound = { param($At) $f = [System.Collections.ArrayList]::new(); $null = Get-ConnectorCertificateBindings -Failures $f -WarningAction SilentlyContinue; $f[$At] -replace '^Failed to get [\w ]+: ' }
        & $Do | Should -Be 'no connection to the server: Processing data from remote server ex1 failed'
    }

    It 'so do paths, logging, messages of a queue, rules and certificates' {
        $script:Play = @{ EX1 = 'cut' }
        foreach ($name in 'Get-TransportService', 'Get-Message', 'Get-TransportRule', 'Get-ExchangeCertificate', 'Get-AcceptedDomain', 'Get-SendConnector', 'Get-ReceiveConnector') { Set-Item "function:script:$name" { & $script:Ask 'EX1' } }
        $n = 0
        foreach ($do in { Get-TransportLogPaths -Server 'EX1' }, { Get-TransportLoggingStatus -Server 'EX1' }, { Get-QueueMessages -QueueIdentity 'EX1\1' }, { Get-ExchangeTransportRules }, { Get-ExchangeAcceptedDomains }, { Get-ExchangeCertificates }) {
            $n++
            $said = try { & $do; 'nothing' } catch { "$_" }
            Set-AppProblem -Tab 'T' -Table "T$n" -At $script:T0 -Problem @(New-Problem -Kind Failed -Text $said)
        }
        @(Get-AppProblem -Tab 'T' | ForEach-Object { "$($_.Server)|$($_.Reason)" }) | Should -Be 'EX1|no connection to the server: Processing data from remote server ex1 failed'
    }
}

Describe 'N10: CSV files and formulas' {
    BeforeAll {
        $script:Rows = @(
            [PSCustomObject]@{ Subject = 'plain'; Number = 5; When = $script:T0; Span = [timespan]::FromSeconds(1); None = $null; Mid = 'a=b' }
            [PSCustomObject]@{ Subject = '=1+1'; Number = -5; When = $script:T0; Span = [timespan]::FromSeconds(-1); None = ''; Mid = "'=x" }
            [PSCustomObject]@{ Subject = '+1'; Number = -2.5; When = $script:T0; Span = $null; None = $null; Mid = ' =x' }
            [PSCustomObject]@{ Subject = '-1'; Number = [long]-7; When = $script:T0; Span = $null; None = $null; Mid = [char]'=' }
            [PSCustomObject]@{ Subject = '@SUM(A1)'; Number = [decimal]-1; When = $script:T0; Span = $null; None = $null; Mid = [uri]'-x' }
            [PSCustomObject]@{ Subject = "`tx"; Number = 0; When = $script:T0; Span = $null; None = $null; Mid = '' }
            [PSCustomObject]@{ Subject = "`rx"; Number = 0; When = $script:T0; Span = $null; None = $null; Mid = '' }
        )
        $script:Subjects = 'plain', "'=1+1", "'+1", "'-1", "'@SUM(A1)", "'`tx", "'`rx"
        # A mail with such a subject; the CLI finds the command by name
        $script:Logged = @(& $script:NewLogged 'EX1' 1 'RECEIVE' '<f1>' 'EX1' '=cmd@x' '+7@x')
        $script:Logged[0].MessageSubject = '=1+1'
        $script:Logged[0].TotalBytes = -3
    }

    It 'the window: a text gets the apostrophe, a number, a date and the row itself stay' {
        $file = Join-Path $TestDrive 'w.csv'
        $null = Export-ResultsToFile -Data $script:Rows -FilePath $file -Format CSV
        $back = @(Import-Csv $file)
        @($back.Subject) | Should -Be $script:Subjects
        # The comma is the decimal mark in some cultures
        @($back.Number -replace ',', '.') | Should -Be @('5', '-5', '-2.5', '-7', '-1', '0', '0')
        @($back.Mid) | Should -Be @('a=b', "'=x", ' =x', "'=", "'-x", '', '')
        $back[1].Span | Should -Be '-00:00:01'
        "$($back[1].None)$($back[0].None)" | Should -Be ''
        $script:Rows[1].Subject | Should -Be '=1+1'
        @($back[0].PSObject.Properties.Name) | Should -Be @($script:Rows[0].PSObject.Properties.Name)
    }

    It 'every cell is protected as if each had been looked at, whatever stands in the others' {
        $values = '=', '=1; b==2', '; b=-', '@{b=-1}', "`t", 'x', '', $null, -1, [char]'-', "line`r`n=two", '; c', ('=a', 'b' | Write-Output -NoEnumerate)
        $rows = @(foreach ($a in $values) { foreach ($b in $values) { [PSCustomObject]@{ a = $a; b = $b; 'c-d e' = $a } } })
        $rows += [PSCustomObject]@{ 'c-d e' = '-'; b = '='; a = '+' }
        foreach ($data in $rows, @($rows | Select-Object @{ n = 'x=y; b'; e = { $_.a } }, b), @((ConvertTo-DataTable $rows).Rows | Select-Object a, b), @((ConvertTo-DataTable $rows).Rows)) {
            # Of the file as it was before: the cells that Excel would run
            $data | Export-Csv (Join-Path $TestDrive 'f.csv') -NoTypeInformation -Encoding UTF8
            Export-CsvFile -Data $data -Path (Join-Path $TestDrive 'e.csv')
            $before = @(Import-Csv (Join-Path $TestDrive 'f.csv')); $after = @(Import-Csv (Join-Path $TestDrive 'e.csv'))
            $wrong = @(for ($i = 0; $i -lt $data.Count; $i++) {
                foreach ($p in $before[$i].PSObject.Properties) {
                    $v = $data[$i].($p.Name)
                    $want = if ($p.Value -match '^[=+\-@\t\r]' -and ($v -isnot [ValueType] -or $v -is [char])) { "'$($p.Value)" } else { $p.Value }
                    if ($after[$i].($p.Name) -cne $want) { "row $i $($p.Name): '$($after[$i].($p.Name))' for '$want'" }
                }
            })
            $after.Count | Should -Be $data.Count
            $wrong -join "`n" | Should -BeNullOrEmpty
        }
    }

    It 'a row with a text of its own is looked at as well' {
        $row = [PSCustomObject]@{ a = '=1'; b = 'x' } | Add-Member -MemberType ScriptMethod -Name ToString -Value { 'a row' } -Force -PassThru
        Export-CsvFile -Data $row -Path (Join-Path $TestDrive 'g.csv')
        (Import-Csv (Join-Path $TestDrive 'g.csv')).a | Should -Be "'=1"
    }

    It 'a file without such texts is the same as before, byte by byte' {
        $data = @($script:Rows[0], $script:Rows[0])
        $null = Export-ResultsToFile -Data $data -FilePath (Join-Path $TestDrive 'a.csv') -Format CSV
        $data | Export-Csv (Join-Path $TestDrive 'b.csv') -NoTypeInformation -Encoding UTF8
        (Get-FileHash (Join-Path $TestDrive 'a.csv')).Hash | Should -Be (Get-FileHash (Join-Path $TestDrive 'b.csv')).Hash
    }

    It 'chosen columns as well, and JSON has the data as they are' {
        $file = Join-Path $TestDrive 'c.csv'
        $null = Export-ResultsToFile -Data $script:Rows -FilePath $file -Format CSV -Columns 'Number', 'Subject'
        @((Import-Csv $file).Subject) | Should -Be $script:Subjects
        $null = Export-ResultsToFile -Data $script:Rows -FilePath (Join-Path $TestDrive 'c.json') -Format JSON
        @((Get-Content (Join-Path $TestDrive 'c.json') -Raw | ConvertFrom-Json) | ForEach-Object { $_.Subject }) | Should -Be @($script:Rows.Subject)
    }

    It 'the command line: CSV with it, JSON and the screen without' {
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        $cli = Join-Path $script:RepoRoot 'ExchangeTrace.ps1'
        $file = Join-Path $TestDrive 'cli'
        $out = & $cli -MessageId '<f1>' -Server 'EX1' -OutputFile "$file.csv" -OutputFormat CSV 6>&1 | Out-String -Width 1000
        $null = & $cli -MessageId '<f1>' -Server 'EX1' -OutputFile "$file.json" -OutputFormat JSON 6>&1
        $out | Should -Match 'Subject    : =1\+1'
        $c = Import-Csv "$file.csv"
        "$($c.Subject)|$($c.Sender)|$($c.Recipients)|$($c.TotalBytes)" | Should -Be "'=1+1|'=cmd@x|'+7@x|-3"
        $j = @(Get-Content "$file.json" -Raw | ConvertFrom-Json)[0]
        "$($j.Subject)|$($j.Sender)|$($j.Recipients)|$($j.TotalBytes)" | Should -Be '=1+1|=cmd@x|+7@x|-3'
    }

    It 'a name with brackets is this file and no pattern for another one: <Name>' -TestCases @(
        @{ Name = 'window CSV'; Ext = 'csv'; Write = { param($f) $null = Export-ResultsToFile -Data $script:Rows -FilePath $f -Format CSV } }
        @{ Name = 'window JSON'; Ext = 'json'; Write = { param($f) $null = Export-ResultsToFile -Data $script:Rows -FilePath $f -Format JSON } }
        @{ Name = 'command line CSV'; Ext = 'csv'; Write = { param($f) & $script:RunCli $f CSV } }
        @{ Name = 'command line JSON'; Ext = 'json'; Write = { param($f) & $script:RunCli $f JSON } }
        @{ Name = 'command line text'; Ext = 'txt'; Write = { param($f) & $script:RunCli $f Table } }
    ) {
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        $script:RunCli = { param($f, $format) $null = & (Join-Path $script:RepoRoot 'ExchangeTrace.ps1') -MessageId '<f1>' -Server 'EX1' -OutputFile $f -OutputFormat $format 6>&1 }
        $dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = [System.IO.Directory]::CreateDirectory((Join-Path $dir 'x[1]'))
        $other = Join-Path $dir "log1.$Ext"
        [System.IO.File]::WriteAllText($other, 'precious')
        foreach ($file in (Join-Path $dir "log[1].$Ext"), (Join-Path $dir "x[1]/n.$Ext")) {
            & $Write $file
            [System.IO.File]::ReadAllText($file) | Should -Match '=1\+1'
        }
        [System.IO.File]::ReadAllText($other) | Should -Be 'precious'
    }

    It 'the report of the command line as well' {
        function script:Get-ExchangeServer { [CmdletBinding()] param() }
        $dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = [System.IO.Directory]::CreateDirectory($dir)
        [System.IO.File]::WriteAllText((Join-Path $dir 'r1.json'), 'precious')
        $file = Join-Path $dir 'r[1].json'
        $out = & (Join-Path $script:RepoRoot 'ExchangeTrace.ps1') -Report Summary -Server 'EX1' -OutputFile $file 6>&1 | Out-String -Width 1000
        $out | Should -Match 'Report exported to'
        [System.IO.File]::ReadAllText($file) | ConvertFrom-Json | Should -Not -BeNullOrEmpty
        [System.IO.File]::ReadAllText((Join-Path $dir 'r1.json')) | Should -Be 'precious'
    }

    It 'the tables of the window show the text as it is' {
        $t = ConvertTo-TrackingTable (Get-MessageTrackingRead -Server 'EX1').Events
        "$($t.Rows[0].Subject)|$($t.Rows[0].Sender)" | Should -Be '=1+1|=cmd@x'
    }

    It 'no other place writes a CSV file but the operator log' {
        $all = @(Get-ChildItem $script:RepoRoot -Filter *.ps1 -File) + @(foreach ($d in 'lib', 'gui') { Get-ChildItem (Join-Path $script:RepoRoot $d) -Filter *.ps1 -File -Recurse })
        $found = @($all | Select-String -Pattern 'Export-Csv\b|ConvertTo-Csv\b' | Where-Object { $_.Line -notmatch '^\s*#' } | ForEach-Object { $_.Filename })
        ($found | Group-Object | ForEach-Object { "$($_.Name) $($_.Count)" } | Sort-Object) -join ', ' | Should -Be 'Core.ps1 1, Monitoring.ps1 3'
    }
}
