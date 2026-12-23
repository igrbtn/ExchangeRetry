# Follow (lib/Follow.ps1): what a read of the logs and of message tracking brings after the
# last one. Real files; a stand-in only for Get-MessageTrackingLog.

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'

    # --- Log files ---------------------------------------------------------------
    $script:Head = "#Software: Exchange`r`n#Date: {0}`r`n#Fields: date-time,session-id,sequence-number,data`r`n"
    $script:Line = { param([string]$Mark, [int[]]$Number) -join @(foreach ($n in $Number) { "2026-12-23T09:00:00.000Z,$Mark,$n,EHLO $Mark$n`r`n" }) }
    $script:Begin = { param([string]$Name, [string]$Date = $Name) $p = Join-Path $script:Dir $Name; [System.IO.File]::WriteAllText($p, ($script:Head -f $Date)); $script:Age++; [System.IO.File]::SetCreationTimeUtc($p, ([datetime]'2026-12-23T00:00:00Z').ToUniversalTime().AddHours($script:Age)) }
    $script:Write = { param([string]$Name, [string]$Text) [System.IO.File]::AppendAllText((Join-Path $script:Dir $Name), $Text) }
    # A read that goes on from the last one, as the window does it
    $script:Read = {
        param([hashtable]$More = @{})
        $r = Read-LogFollow -LogPath $script:Dir -Position $script:Pos -Field $script:Known @More
        $script:Pos = $r.Position
        $script:Known = $r.Fields
        $script:Last = $r
        @($r.Rows | ForEach-Object { "$($_.'session-id')$($_.'sequence-number')" }) -join ' '
    }
    $script:Told = { param($List) @($List | ForEach-Object { "$($_.Kind): $($_.Text) ($($_.Detail))" -replace '\d\d:\d\d:\d\d', 'HH:mm:ss' }) -join '; ' }

    # --- Tracking ----------------------------------------------------------------
    $script:T0 = [datetime]'2026-12-23T12:00:00'
    $script:Event = {
        param([string]$Server, [double]$Second, [string]$Id, [string]$To = 'a@x')
        $script:Log += [PSCustomObject]@{ On = $Server; Timestamp = $script:T0.AddSeconds($Second); ClientIp = ''; ClientHostname = ''; ServerIp = ''; ServerHostname = $Server; ConnectorId = ''; Source = 'SMTP'
            EventId = 'RECEIVE'; InternalMessageId = 1; MessageId = $Id; Recipients = @($To); RecipientStatus = @(); Sender = 's@x'; ReturnPath = ''; Directionality = ''; MessageSubject = 'x'; TotalBytes = 5; RecipientCount = 1; RelatedRecipientAddress = '' }
    }
    function Get-MessageTrackingLog {
        [CmdletBinding()]
        param($Server, $Start, $End, $ResultSize, $Sender, $MessageId, $Recipients, $EventId, $MessageSubject)
        $script:Asked += "$Server $($Start.ToString('HH:mm:ss')) $(if ($End) { $End.ToString('HH:mm:ss') } else { '-' }) $ResultSize"
        if ($script:Broken) { $script:Log | Where-Object { $_.On -eq $Server -and $_.Timestamp -ge $Start } | Select-Object -First $script:Broken; throw "session of $Server broke off" }
        if ($script:Down -contains $Server) { throw "RPC to $Server failed" }
        $hit = @($script:Log | Where-Object { $_.On -eq $Server -and $_.Timestamp -ge $Start -and (-not $End -or $_.Timestamp -le $End) -and (-not $Sender -or $_.Sender -eq $Sender) })
        # In no order: a limited answer is any part of the whole one
        [array]::Reverse($hit)
        if ("$ResultSize" -eq 'Unlimited') { $hit } else { $hit | Select-Object -First ([int]"$ResultSize") }
    }
    $script:Track = {
        param([double]$Second, [hashtable]$More = @{})
        $r = Read-TrackingFollow -Server $script:Servers -Begin $script:T0 -Position $script:Pos -Now $script:T0.AddSeconds($Second) @More
        $script:Pos = $r.Position
        $script:Last = $r
        @($r.Rows | ForEach-Object { $_.MessageId }) -join ' '
    }
}

Describe 'Follow: logs' {
    BeforeEach {
        $script:Dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:Dir
        $script:Pos = $null; $script:Known = @(); $script:Age = 0
        & $script:Begin 'RECV-1.LOG'
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' (1..3))
    }

    It 'begins with the end of the newest file and brings each added line once' {
        & $script:Begin 'RECV-2.LOG'
        & $script:Write 'RECV-2.LOG' (& $script:Line 'b' (1..2))
        & $script:Read | Should -Be 'b1 b2'
        & $script:Read | Should -Be ''
        & $script:Write 'RECV-2.LOG' (& $script:Line 'b' 3)
        & $script:Read | Should -Be 'b3'
        & $script:Read | Should -Be ''
        $script:Last.Problems.Count + $script:Last.Notes.Count | Should -Be 0
    }

    It 'the folder still shows the old length of an open file: the two newest are read all the same' {
        & $script:Begin 'RECV-2.LOG'
        $script:Stale = @(Get-FollowFile -LogPath $script:Dir)
        foreach ($f in $script:Stale) { $f.Refresh(); $null = $f.Length }
        Mock Get-FollowFile { $script:Stale }
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' 4)
        & $script:Write 'RECV-2.LOG' (& $script:Line 'b' 1)
        & $script:Read | Should -Be 'a4 b1'
    }

    It 'leaves the writer alone: open for writing, renamed and deleted meanwhile' {
        # The sharing is enforced only by Windows
        $code = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Follow.ps1'))
        [regex]::Matches($code, "File\]::Open\(").Count | Should -Be 2
        [regex]::Matches($code, "'Open', 'Read', \(\[System\.IO\.FileShare\]'ReadWrite, Delete'\)\)").Count | Should -Be 2
        $w = [System.IO.File]::Open((Join-Path $script:Dir 'RECV-1.LOG'), 'Append', 'Write', ([System.IO.FileShare]'ReadWrite, Delete'))
        try {
            & $script:Read | Should -Be 'a1 a2 a3'
            $b = [System.Text.Encoding]::UTF8.GetBytes((& $script:Line 'a' 4)); $w.Write($b, 0, $b.Length); $w.Flush()
            & $script:Read | Should -Be 'a4'
        } finally { $w.Dispose() }
    }

    It 'begins inside a long file at a whole line, with the fields of its beginning' {
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' (4..400))
        $got = (& $script:Read @{ TailBytes = 500 }) -split ' '
        $got[-1] | Should -Be 'a400'
        $got.Count | Should -BeGreaterThan 5
        $got.Count | Should -BeLessThan 15
        $got[0] | Should -Be "a$(401 - $got.Count)"
        $script:Last.Fields -join ',' | Should -Be '_SourceFile,date-time,session-id,sequence-number,data'
    }

    It 'leaves an unfinished last line for the next read' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' '2026-12-23T09:00:00.000Z,a,4,EH'
        & $script:Read | Should -Be ''
        & $script:Read | Should -Be ''
        & $script:Write 'RECV-1.LOG' "LO`r`n2026"
        & $script:Read | Should -Be 'a4'
        $script:Last.Rows[0].data | Should -Be 'EHLO'
    }

    It 'takes an unfinished last line when a newer file has taken over and it does not grow' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' '2026-12-23T09:00:00.000Z,a,4,EH'
        & $script:Read | Should -Be ''
        & $script:Begin 'RECV-2.LOG'
        & $script:Read | Should -Be 'a4'
        & $script:Write 'RECV-1.LOG' "LO`r`n$(& $script:Line 'a' 5)"
        & $script:Read | Should -Be 'a5'
    }

    It 'waits for the end of a last line that is written after the newer file has appeared' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' '2026-12-23T09:00:00.000Z,a,4,EH'
        & $script:Begin 'RECV-2.LOG'
        & $script:Read | Should -Be ''
        & $script:Write 'RECV-1.LOG' "LO`r`n"
        & $script:Read | Should -Be 'a4'
        $script:Last.Rows[0].data | Should -Be 'EHLO'
    }

    It 'a folder below that is gone is told once, not asked for with every read' {
        $null = New-Item -ItemType Directory -Path (Join-Path $script:Dir 'sub')
        & $script:Begin 'sub/SEND-1.LOG'
        & $script:Write 'sub/SEND-1.LOG' (& $script:Line 's' 1)
        $null = & $script:Read
        Remove-Item (Join-Path $script:Dir 'sub') -Recurse
        $null = & $script:Read
        "$($script:Last.Notes.Count) $($script:Last.Problems.Count)" | Should -Be '1 0'
        $script:Last.Notes[0].Text | Should -BeLike '*SEND-1.LOG is gone'
        $null = & $script:Read
        "$($script:Last.Notes.Count) $($script:Last.Problems.Count)" | Should -Be '0 0'
    }

    It 'takes two fields that differ only in case for one column' {
        $null = & $script:Read
        & $script:Begin 'RECV-2.LOG'
        & $script:Write 'RECV-2.LOG' "#Fields: date-time,Session-Id,sequence-number,data`r`n2026,b,1,d`r`n"
        & $script:Read | Should -Be 'b1'
        $table = New-LogFollowTable -Columns @(Get-LogColumn -Field $script:Last.Fields)
        $script:Last.Values[0].Count | Should -Be $table.Columns.Count
    }

    It 'reads the rest of the old file first, then the new files by their age' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' (4..5))
        foreach ($n in 9, 10) { & $script:Begin "RECV-$n.LOG"; & $script:Write "RECV-$n.LOG" (& $script:Line "n$n-" 1) }
        & $script:Read | Should -Be 'a4 a5 n9-1 n10-1'
        & $script:Read | Should -Be ''
    }

    It 'loses no line of an old file that is written to late' {
        foreach ($n in 2..5) { & $script:Begin "RECV-$n.LOG" }
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' 4)
        & $script:Read | Should -Be 'a4'
    }

    It 'follows two logs in one folder' {
        & $script:Begin 'SEND-1.LOG'
        & $script:Write 'SEND-1.LOG' (& $script:Line 's' 1)
        & $script:Read | Should -Be 'a1 a2 a3 s1'
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' 4)
        & $script:Write 'SEND-1.LOG' (& $script:Line 's' 2)
        & $script:Read | Should -Be 'a4 s2'
    }

    It 'skips nothing when more was written than one read takes' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' (4..8000))
        & $script:Begin 'RECV-2.LOG'
        & $script:Write 'RECV-2.LOG' (& $script:Line 'b' 1)
        $all = @(); $reads = 0
        do { $all += (& $script:Read @{ MaxBytes = 100000; MaxRows = 100000 }) -split ' ' | Where-Object { $_ }; $reads++; if ($script:Last.More) { $script:Last.Lag | Should -BeLike '0.* MB to read' } } while ($script:Last.More)
        $reads | Should -BeGreaterThan 1
        "$($script:Last.Lag)" | Should -Be ''
        $all -join ' ' | Should -Be "$(@(4..8000 | ForEach-Object { "a$_" }) -join ' ') b1"
    }

    It 'keeps the latest rows and says how many it cut off' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' (4..20))
        & $script:Read @{ MaxRows = 5 } | Should -Be 'a16 a17 a18 a19 a20'
        $script:Last.Cut | Should -Be 12
        $script:Last.Values.Count | Should -Be 5
    }

    It 'applies the filter as a load does, <Name>' -ForEach @(
        @{ Name = 'to a value'; Filter = 'ehlo A5' }
        @{ Name = 'literally'; Filter = '*' }
        @{ Name = 'to the file name'; Filter = 'recv-1' }
        @{ Name = 'not to the comma between two values'; Filter = 'a,5' }
        @{ Name = 'to a quoted value'; Filter = 'x,y' }
    ) {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' "$(& $script:Line 'a' (4..6))2026-12-23T09:00:00.000Z,q,7,`"x,y *`"`r`n"
        $followed = & $script:Read @{ Filter = $Filter }
        $loaded = @(Parse-SmtpProtocolLog -LogPath $script:Dir -Filter $Filter | Where-Object { [int]$_.'sequence-number' -gt 3 } | ForEach-Object { "$($_.'session-id')$($_.'sequence-number')" }) -join ' '
        $followed | Should -Be $loaded
    }

    It 'says that a file has become shorter and goes on from its new end' {
        $null = & $script:Read
        $p = Join-Path $script:Dir 'RECV-1.LOG'
        $text = [System.IO.File]::ReadAllText($p)
        [System.IO.File]::WriteAllText($p, $text.Substring(0, $text.Length - 60))
        & $script:Read | Should -Be ''
        & $script:Told $script:Last.Notes | Should -BeLike 'Incomplete: RECV-1.LOG has become shorter (read at HH:mm:ss from its new end*'
        & $script:Write 'RECV-1.LOG' "`r`n$(& $script:Line 'a' 9)"
        & $script:Read | Should -Be 'a9'
        $script:Last.Notes.Count | Should -Be 0
    }

    It 'reads another file of the same name from its beginning, <Name>, and says so' -ForEach @(@{ Name = 'shorter'; Count = 1 }, @{ Name = 'longer'; Count = 50 }) {
        $null = & $script:Read
        & $script:Begin 'RECV-1.LOG' 'another date'
        & $script:Write 'RECV-1.LOG' (& $script:Line 'z' (1..$Count))
        & $script:Read | Should -Be (@(1..$Count | ForEach-Object { "z$_" }) -join ' ')
        & $script:Told $script:Last.Notes | Should -BeLike 'Incomplete: RECV-1.LOG is another file now (*'
        & $script:Read | Should -Be ''
    }

    It 'says once that the file being read is gone, and goes on with the next one' {
        $null = & $script:Read
        Remove-Item (Join-Path $script:Dir 'RECV-1.LOG')
        & $script:Begin 'RECV-2.LOG'
        & $script:Write 'RECV-2.LOG' (& $script:Line 'b' 1)
        & $script:Read | Should -Be 'b1'
        & $script:Told $script:Last.Notes | Should -Be 'Incomplete: RECV-1.LOG is gone (rows written to it after HH:mm:ss are missing, if there were any)'
        & $script:Read | Should -Be ''
        $script:Last.Notes.Count | Should -Be 0
    }

    It 'says nothing about an old file that the service has deleted' {
        foreach ($n in 2..4) { & $script:Begin "RECV-$n.LOG" }
        $null = & $script:Read
        Remove-Item (Join-Path $script:Dir 'RECV-1.LOG')
        & $script:Read | Should -Be ''
        $script:Last.Notes.Count | Should -Be 0
        $script:Pos.Count | Should -Be 3
    }

    It 'tells since when a file cannot be read, reads the others, and later goes on without a gap' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' 4)
        & $script:Begin 'SEND-1.LOG'
        & $script:Write 'SEND-1.LOG' (& $script:Line 's' 1)
        $real = ${function:Read-LogAddition}
        Mock Read-LogAddition { if ($Path -like '*RECV-1*') { throw (New-Object System.IO.IOException 'locked') }; & $real @PesterBoundParameters }
        & $script:Read | Should -Be 's1'
        & $script:Told $script:Last.Problems | Should -Be 'Incomplete: locked (RECV-1.LOG, no data since HH:mm:ss)'
        $since = $script:Pos[(Join-Path $script:Dir 'RECV-1.LOG')].Failed.Since
        $null = & $script:Read
        $script:Pos[(Join-Path $script:Dir 'RECV-1.LOG')].Failed.Since | Should -Be $since
        Mock Read-LogAddition { & $real @PesterBoundParameters }
        & $script:Read | Should -Be 'a4'
        $script:Last.Problems.Count | Should -Be 0
    }

    It 'throws with the reason when the folder is away, and the position is as it was' {
        $null = & $script:Read
        $keep = $script:Pos
        Rename-Item $script:Dir "$($script:Dir)-away"
        { & $script:Read } | Should -Throw 'Could not find*'
        Rename-Item "$($script:Dir)-away" $script:Dir
        [object]::ReferenceEquals($script:Pos, $keep) | Should -BeTrue
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' 4)
        & $script:Read | Should -Be 'a4'
    }

    It 'changes no position it was given: an answer that is dropped comes again' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' 4)
        $first = Read-LogFollow -LogPath $script:Dir -Position $script:Pos
        $first.Rows.Count | Should -Be 1
        & $script:Read | Should -Be 'a4'
    }

    It 'reads again from where it began, with another filter' {
        $null = & $script:Read
        $begin = $script:Last.Begin
        & $script:Write 'RECV-1.LOG' (& $script:Line 'a' (4..6))
        & $script:Begin 'RECV-2.LOG'
        & $script:Write 'RECV-2.LOG' (& $script:Line 'b' 5)
        $null = & $script:Read
        $script:Pos = $begin
        & $script:Read @{ Filter = '5' } | Should -Be 'a5 b5'
    }

    It 'reads a file that its writer holds open, and does not keep the writer from anything' {
        $p = Join-Path $script:Dir 'RECV-1.LOG'
        $w = [System.IO.File]::Open($p, 'Append', 'Write', 'Read, Delete')
        try {
            $null = & $script:Read
            $b = [System.Text.Encoding]::UTF8.GetBytes((& $script:Line 'a' 4)); $w.Write($b, 0, $b.Length); $w.Flush()
            & $script:Read | Should -Be 'a4'
        } finally { $w.Dispose() }
    }

    It 'gives a field that appears later a column after the others' {
        $null = & $script:Read
        & $script:Write 'RECV-1.LOG' "#Fields: date-time,session-id,sequence-number,data,context`r`n2026,a,4,d,c`r`n"
        & $script:Read | Should -Be 'a4'
        $script:Last.Fields -join ',' | Should -Be '_SourceFile,date-time,session-id,sequence-number,data,context'
        $table = New-LogFollowTable -Columns @(Get-LogColumn -Field $script:Last.Fields)
        $script:Last.Values[0][0] = 'k'; $script:Last.Values[0][1] = 0
        $row = $table.Rows.Add($script:Last.Values[0])
        "$($row['context'])|$($row['sequence-number'].GetType().Name)|$($row['SearchText'] -replace "`n", '/')" | Should -Be 'c|Int64|RECV-1.LOG/2026/a/4/d/c'
    }

    It 'says once that a file has no #Fields line' {
        $null = & $script:Read
        & $script:Write 'OTHER.LOG' "one`r`n"
        $null = & $script:Read
        & $script:Told $script:Last.Notes | Should -Be 'Incomplete: Rows without a #Fields line were left out (OTHER.LOG)'
        & $script:Write 'OTHER.LOG' "two`r`n"
        $null = & $script:Read
        $script:Last.Notes.Count | Should -Be 0
    }
}

Describe 'Follow: message tracking' {
    BeforeEach {
        $script:Log = @(); $script:Asked = @(); $script:Down = @(); $script:Broken = 0; $script:Pos = $null; $script:Servers = @('EX1')
    }

    It 'brings each event once, in the order of the time' {
        & $script:Event 'EX1' 10 'm2'; & $script:Event 'EX1' 5 'm1'
        & $script:Track 20 | Should -Be 'm1 m2'
        & $script:Event 'EX1' 25 'm3'
        & $script:Track 30 | Should -Be 'm3'
        & $script:Track 40 | Should -Be ''
    }

    It 'does not lose an event that reaches the log late' {
        & $script:Event 'EX1' 400 'm1'
        $null = & $script:Track 401
        & $script:Event 'EX1' 130 'late'
        & $script:Track 410 | Should -Be 'late'
        & $script:Track 420 | Should -Be ''
    }

    It 'finds a late event also after a quiet time, when the clock has moved the position' {
        $null = & $script:Track 5000
        & $script:Event 'EX1' 4710 'late'
        & $script:Track 5010 | Should -Be 'late'
        $script:Asked[-1] | Should -Be 'EX1 13:13:20 - 5000'
    }

    It 'takes two equal events of one answer for two, and the same ones of the next answer for the same' {
        & $script:Event 'EX1' 5 'm1'; & $script:Event 'EX1' 5 'm1'
        & $script:Track 20 | Should -Be 'm1 m1'
        & $script:Event 'EX1' 5 'm1'
        & $script:Track 30 | Should -Be 'm1'
        & $script:Track 40 | Should -Be ''
        @($script:Pos.EX1.Seen.Keys).Count | Should -Be 3
    }

    It 'does not merge events that differ only in <Name>' -ForEach @(@{ Name = 'the recipient'; Id = 'm1'; To = 'b@x' }, @{ Name = 'the case of the Message-ID'; Id = 'M1'; To = 'a@x' }) {
        & $script:Event 'EX1' 5 'm1'
        $null = & $script:Track 20
        & $script:Event 'EX1' 5 $Id $To
        & $script:Track 30 | Should -BeExactly $Id
    }

    It 'keeps the filters and asks for nothing before the beginning' {
        $null = & $script:Event 'EX1' -10 'before'; & $script:Event 'EX1' 5 'm1'
        & $script:Track 20 @{ Search = @{ Sender = 'other@x' } } | Should -Be ''
        $script:Pos = $null
        & $script:Track 20 @{ Search = @{ Sender = 's@x' } } | Should -Be 'm1'
    }

    It 'skips nothing when a server has more events than one answer takes, in whatever order they come' {
        foreach ($i in 1..200) { & $script:Event 'EX1' ($i / 2) "m$i" }
        $all = @(); $reads = 0
        do { $all += (& $script:Track 120 @{ Limit = 30; MaxQueries = 3 }) -split ' ' | Where-Object { $_ }; $reads++; if ($script:Last.More) { $script:Last.Problems[0].Kind | Should -Be 'Limit' } } while ($script:Last.More -and $reads -lt 50)
        $reads | Should -BeGreaterThan 1
        $reads | Should -BeLessThan 50
        $all -join ' ' | Should -Be (@(1..200 | ForEach-Object { "m$_" }) -join ' ')
        $script:Last.Problems.Count | Should -Be 0
    }

    It 'moves on with every read when the overlap alone does not fit into the limit, and says up to when it has read' {
        $null = & $script:Track 1
        $all = @(); $next = 1; $at = 0; $before = $script:Pos.EX1.Through
        # Two events a second: the overlap holds 600 of them, one answer 20
        foreach ($round in 1..40) {
            $at = 20 * $round
            while ($next -le 2 * $at) { & $script:Event 'EX1' ($next / 2) "m$next"; $next++ }
            $all += (& $script:Track ($at + 1) @{ Limit = 20; MaxQueries = 4 }) -split ' ' | Where-Object { $_ }
            $script:Pos.EX1.Through | Should -BeGreaterThan $before
            $before = $script:Pos.EX1.Through
            if ($script:Last.More) {
                $script:Last.Lag | Should -Be "read up to $($before.ToString('HH:mm:ss'))"
                $script:Last.Problems[0].Kind | Should -Be 'Limit'
                $script:Last.Problems[0].Detail | Should -BeLike "read up to $($before.ToString('HH:mm:ss')),*"
            } else { $before | Should -BeGreaterThan $script:T0.AddSeconds($at - 2) }
        }
        $script:Pos.EX1.Seen.Count | Should -BeLessThan 1300
        $reads = 0
        while ($script:Last.More -and $reads -lt 20) { $all += (& $script:Track ($at + 1) @{ Limit = 20; MaxQueries = 4 }) -split ' ' | Where-Object { $_ }; $reads++ }
        $all -join ' ' | Should -Be (@(1..($next - 1) | ForEach-Object { "m$_" }) -join ' ')
    }

    It 'moves on even when no question of the usual number is small enough' {
        foreach ($i in 1..3000) { & $script:Event 'EX1' ($i / 10) "m$i" }
        $null = & $script:Track 301 @{ Limit = 15; MaxQueries = 1 }
        $script:Pos.EX1.Through | Should -BeGreaterThan $script:T0
        $script:Last.Rows.Count | Should -BeGreaterThan 0
    }

    It 'finds a late event on a server whose overlap does not fit into the limit' {
        $null = & $script:Track 1
        $found = @()
        foreach ($at in 1..40 | ForEach-Object { 20 * $_ }) {
            foreach ($s in ($at - 19)..$at) { & $script:Event 'EX1' $s "m$s" }
            if ($at -eq 300) { & $script:Event 'EX1' 60.5 'late' }
            $found += (& $script:Track ($at + 1) @{ Limit = 30 }) -split ' ' | Where-Object { $_ }
        }
        # 69; 107 when the overlap is asked for at once every time, in vain
        $script:Asked.Count | Should -BeLessThan 88
        @($found | Where-Object { $_ -eq 'late' }).Count | Should -Be 1
        $found.Count | Should -Be 801
        $script:Last.Problems.Count | Should -Be 0
    }

    It 'after a long gap reads each period once, not twice' {
        $null = & $script:Track 1
        foreach ($i in 1..2000) { & $script:Event 'EX1' (400 + 2 * $i) "m$i" }
        $script:Asked = @(); $all = @(); $reads = 0
        do { $all += (& $script:Track 5000 @{ Limit = 100 }) -split ' ' | Where-Object { $_ }; $reads++ } while ($script:Last.More -and $reads -lt 50)
        $all.Count | Should -Be 2000
        # 38; 71 when each period is read twice
        $script:Asked.Count | Should -BeLessThan 55
    }

    It 'tells when it cannot look for late events in time, and that new ones are complete' {
        $null = & $script:Track 1
        foreach ($i in 1..2000) { & $script:Event 'EX1' ($i / 4) "m$i" }
        $reads = 0
        do { $null = & $script:Track 500 @{ Limit = 40; MaxQueries = 2 }; $reads++ } while ($script:Last.More -and $reads -lt 80)
        & $script:Event 'EX1' 700 'new'
        $got = ''
        do { $got += & $script:Track 800 @{ Limit = 40; MaxQueries = 2 }; $reads++ } while ($script:Last.More -and $reads -lt 120)
        $got | Should -Be 'new'
        & $script:Told $script:Last.Problems | Should -BeLike 'Limit: Too many events to look for late ones in time (new events are complete, late ones are looked for up to HH:mm:ss so far)'
        $reads = 0
        while ($script:Last.Problems -and $reads -lt 80) { $null = & $script:Track 800 @{ Limit = 40; MaxQueries = 2 }; $reads++ }
        $script:Last.Problems.Count | Should -Be 0
    }

    It 'asks for longer periods again when it gets quiet' {
        $null = & $script:Track 1
        foreach ($i in 1..500) { & $script:Event 'EX1' ($i / 10) "m$i" }
        & $script:Event 'EX1' 20000 'last'
        $script:Asked = @(); $reads = 0
        do { $null = & $script:Track 20001 @{ Limit = 30 }; $reads++ } while ($script:Last.More -and $reads -lt 100)
        $script:Pos.EX1.Through | Should -Be $script:T0.AddSeconds(20000)
        $script:Asked.Count | Should -BeLessThan 90
    }

    It 'reads a single second whole that has more events than the limit' {
        foreach ($i in 1..40) { & $script:Event 'EX1' 5.5 "m$i" }
        $all = @(); $reads = 0
        do { $all += (& $script:Track 20 @{ Limit = 10 }) -split ' ' | Where-Object { $_ }; $reads++ } while ($script:Last.More -and $reads -lt 20)
        $all.Count | Should -Be 40
        $script:Last.More | Should -BeFalse
    }

    It 'goes on with the other servers when one is silent, asks it less often, and reads it later without a gap' {
        $script:Servers = 'EX1', 'EX2'
        & $script:Event 'EX2' 5 'b1'
        & $script:Track 10 | Should -Be 'b1'
        $script:Down = @('EX2')
        & $script:Event 'EX1' 12 'a1'; & $script:Event 'EX2' 12 'b2'
        & $script:Track 20 | Should -Be 'a1'
        "$($script:Last.Problems[0].Server) $(& $script:Told $script:Last.Problems)" | Should -Be 'EX2 Incomplete: EX2: RPC to EX2 failed (no data since HH:mm:ss)'
        $script:Asked = @()
        $script:Pos.EX2.Failed.Retry = $script:T0.AddSeconds(80)
        $null = & $script:Track 30
        $script:Asked -join ';' | Should -Not -BeLike '*EX2*'
        $script:Last.Problems.Count | Should -Be 1
        $script:Down = @()
        & $script:Track 90 | Should -Be 'b2'
        $script:Last.Problems.Count | Should -Be 0
    }

    It 'loses nothing when an answer breaks off in the middle after a long silence' {
        $script:Servers = 'EX1', 'EX2'
        $null = & $script:Track 1
        foreach ($i in 1..200) { & $script:Event 'EX1' (6 * $i) "m$i" }
        $script:Broken = 40
        { $null = & $script:Track 1201 } | Should -Throw '*session of EX1 broke off*'
        $script:Servers = @('EX1'); $script:Broken = 0
        (& $script:Track 1270) -split ' ' | Should -HaveCount 200
    }

    It 'a server whose answer broke off is told, the events of the others are shown' {
        $script:Servers = 'EX1', 'EX2'
        $null = & $script:Track 1
        & $script:Event 'EX1' 10 'a1'; & $script:Event 'EX1' 11 'a2'; & $script:Event 'EX2' 12 'b1'
        $real = ${function:Get-MessageTrackingLog}
        Mock Get-MessageTrackingLog { if ($Server -eq 'EX1') { $script:Log[0]; throw 'broke off' }; & $real @PesterBoundParameters }
        & $script:Track 20 | Should -Be 'b1'
        "$($script:Last.Problems[0].Server) $($script:Last.Problems[0].Text)" | Should -Be 'EX1 EX1: broke off'
        $script:Pos.EX1.Through | Should -Be $script:T0
    }

    It 'goes on when the clock was set back by an hour, and says so once' {
        & $script:Event 'EX1' 3500 'before'
        & $script:Track 3600 | Should -Be 'before'
        & $script:Event 'EX1' 60 'again'
        & $script:Track 70 | Should -Be 'again'
        & $script:Told $script:Last.Notes | Should -BeLike 'Incomplete: The clock went back (*'
        & $script:Event 'EX1' 75 'next'
        & $script:Track 80 | Should -Be 'next'
        $script:Last.Notes.Count | Should -Be 0
    }

    It 'the clock of a server that is a few minutes ahead is no clock set back' {
        & $script:Event 'EX1' 200 'ahead'
        & $script:Track 10 | Should -Be 'ahead'
        $null = & $script:Track 20
        $script:Last.Notes.Count | Should -Be 0
    }

    It 'a silent server is asked again when the clock was set back' {
        $script:Servers = 'EX1', 'EX2'
        $null = & $script:Track 10
        $script:Down = @('EX2'); $null = & $script:Track 20; $script:Down = @()
        $script:Pos.EX2.Failed.Retry = $script:T0.AddSeconds(3600)
        & $script:Event 'EX2' 25 'b1'
        & $script:Track 30 | Should -Be 'b1'
    }

    It 'the second look for late events moves on with every read, however few questions there are' {
        $null = & $script:Track 1
        foreach ($i in 1..3000) { & $script:Event 'EX1' ($i / 10) "m$i" }
        $reads = 0
        do { $null = & $script:Track 301 @{ Limit = 15 }; $reads++ } while ($script:Last.More -and $reads -lt 200)
        $script:Last.More | Should -BeFalse
        $before = $script:Pos.EX1.Late
        foreach ($at in 700, 710, 720, 730) {
            $null = & $script:Track $at @{ Limit = 15; MaxQueries = 1 }
            $script:Pos.EX1.Late | Should -BeGreaterThan $before
            $before = $script:Pos.EX1.Late
        }
    }

    It 'throws when no server could be read' {
        $script:Down = @('EX1')
        { & $script:Track 10 } | Should -Throw 'Message tracking query failed: EX1: RPC to EX1 failed'
    }

    It 'forgets events that no later read can bring again' {
        & $script:Event 'EX1' 5 'm1'
        $null = & $script:Track 20
        & $script:Event 'EX1' 2000 'm2'
        $null = & $script:Track 2001
        $script:Pos.EX1.Seen.Count | Should -Be 1
    }

    It 'fills a table with the columns and the levels of a search' {
        & $script:Event 'EX1' 5 'm1'
        $null = & $script:Track 20
        $table = New-TrackingFollowTable
        $script:Last.Values[0][1] = 7
        $row = $table.Rows.Add($script:Last.Values[0])
        "$($row['MessageId'])|$($row['Timestamp'].Ticks -eq $script:T0.AddSeconds(5).Ticks)|$($row['Recipients'])|$($row['InternalMessageId'].GetType().Name)|$($row['RowIndex'])|$($row['SameMessage'])" | Should -Be 'm1|True|a@x|Int64|7|False'
        $want = ConvertTo-TrackingTable @($script:Last.Rows)
        @($want.Columns | ForEach-Object { $_.ColumnName } | Sort-Object) -join ',' | Should -Be (@($table.Columns | ForEach-Object { $_.ColumnName } | Sort-Object) -join ',')
    }
}

Describe 'Follow: what the window says' {
    It 'takes the interval from the settings, <Value> gives <Seconds>' -ForEach @(@{ Value = 20; Seconds = 20 }, @{ Value = 1; Seconds = 5 }, @{ Value = 'x'; Seconds = 10 }, @{ Value = $null; Seconds = 10 }, @{ Value = -3; Seconds = 10 }) {
        (Get-FollowInterval -Settings @{ FollowIntervalSec = $Value }).TotalSeconds | Should -Be $Seconds
    }

    It 'is no failed table while there are rows of earlier reads' {
        $s = Get-FollowState -Reason 'no way' -Since ([datetime]'2026-12-23T09:08:07') -Note @(New-Problem -Kind Incomplete -Text 'gap')
        & $script:Told $s.Problems | Should -Be 'Incomplete: no way (no data since HH:mm:ss); Incomplete: gap ()'
        $s.Text | Should -Be 'no data since 09:08:07: no way'
        (Get-FollowState).Problems.Count | Should -Be 0
    }

    It 'says since when, up to when and what was cut off' {
        $t = [datetime]'2026-12-23T09:00:00'
        Format-FollowInfo -On $true -Began $t -AsOf $t.AddMinutes(1) -Cut 12 -More $true | Should -Be 'FOLLOWING since 09:00:00 | as of 09:01:00 | catching up | 12 older row(s) cut off'
        Format-FollowInfo -On $true -Began $t -More $true -Lag 'read up to 08:00:00' | Should -Be 'FOLLOWING since 09:00:00 | catching up, read up to 08:00:00'
        Format-FollowInfo -On $false -Began $t -AsOf $t.AddMinutes(1) | Should -Be 'Followed from 09:00:00 to 09:01:00'
    }
}
