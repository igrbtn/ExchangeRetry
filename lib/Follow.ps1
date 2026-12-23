#Requires -Version 5.1
<#
.SYNOPSIS
    Follow: read only what was added to the logs, or to message tracking, since the last read.
.DESCRIPTION
    No controls here; Read-LogFollow and Read-TrackingFollow run in a job. A read gets the
    position of the last one and returns the new rows together with the next position. The
    window takes both at once: an answer that is lost or dropped moves nothing, so its rows
    come with the next read.
    A position is never changed in place, for the same reason.
.NOTES
    Version: 0.11.2
#>

# Rows a followed table keeps
$script:FollowMaxRows = 5000
# Bytes of logs in one read; the rest follows at once
$script:FollowReadBytes = 4MB
# Where Follow begins in the file that is being written
$script:FollowTailBytes = 256KB
# Tracking: how far back Follow begins, and how far back each read looks again for events
# that reached the log late. The clocks of the domain differ by five minutes at most (Kerberos)
$script:FollowBack = [timespan]::FromMinutes(15)
$script:FollowOverlap = [timespan]::FromMinutes(5)

function Get-FollowInterval {
    # FollowIntervalSec of the settings; every read of tracking opens a session, so not below 5
    [CmdletBinding()]
    param([hashtable]$Settings = @{})
    $seconds = 0
    if (-not [int]::TryParse("$($Settings.FollowIntervalSec)", [ref]$seconds) -or $seconds -le 0) { $seconds = 10 }
    [timespan]::FromSeconds([math]::Max(5, $seconds))
}

# --- What the window says ----------------------------------------------------

function Get-FollowState {
    <#
    .SYNOPSIS
        State of a followed table for its head and for Set-ShellProblem.
    .PARAMETER Problem
        Of the last read: what it could not bring.
    .PARAMETER Note
        Of all reads since Follow began: gaps the rows on the screen have for good.
    .PARAMETER Reason
        Why nothing at all could be read; Since is the start of the last good read.
    #>
    [CmdletBinding()]
    param([array]$Problem = @(), [array]$Note = @(), [string]$Reason, $Since, [string]$Server, [datetime]$At = (Get-Date))
    $all = @(
        # Not 'Failed': the rows of the reads before are still there
        if ($Reason) { New-Problem -Kind Incomplete -Text $Reason -Server $Server -Detail (Format-FollowSince $Since) } else { $Problem }
        $Note
    ) | Where-Object { $_ }
    $text = if ($Reason) { "$(Format-FollowSince $Since): $Reason" } else { @($all | ForEach-Object { $_.Text }) -join '. ' }
    [PSCustomObject]@{ Text = $text; Level = $(if ($all) { 'Error' } else { '' }); At = $At; Problems = @($all) }
}

function Format-FollowSince {
    param($Time)
    if ($Time) { "no data since $(([datetime]$Time).ToString('HH:mm:ss'))" } else { 'nothing read yet' }
}

function Format-FollowInfo {
    # First part of the head: since when, up to when, and that older rows are gone
    [CmdletBinding()]
    param([bool]$On, [datetime]$Began, $AsOf, [int]$Cut, [bool]$More, [string]$Lag)
    $time = { param($t) ([datetime]$t).ToString('HH:mm:ss') }
    $parts = @(if ($On) { "FOLLOWING since $(& $time $Began)" } else { "Followed from $(& $time $Began)$(if ($AsOf) { " to $(& $time $AsOf)" })" })
    if ($On -and $AsOf) { $parts += "as of $(& $time $AsOf)" }
    if ($More) { $parts += "catching up$(if ($Lag) { ", $Lag" })" }
    if ($Cut -gt 0) { $parts += "$Cut older row(s) cut off" }
    $parts -join ' | '
}

# --- Logs --------------------------------------------------------------------

function Copy-FollowTable {
    param([hashtable]$Table)
    $copy = @{}
    foreach ($key in $Table.Keys) { $copy[$key] = if ($Table[$key] -is [hashtable]) { $Table[$key].Clone() } else { $Table[$key] } }
    $copy
}

function Get-FollowFile {
    # The log files of a folder with its subfolders, or the one file, oldest first
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogPath)
    if ([System.IO.File]::Exists($full)) { return New-Object System.IO.FileInfo $full }
    # Asked for its files at once: Exists says only no, this one says why
    $folder = New-Object System.IO.DirectoryInfo $full
    try { $found = $folder.GetFiles('*', [System.IO.SearchOption]::AllDirectories) } catch { throw $_.Exception.GetBaseException() }
    $all = foreach ($f in $found) { if ($f.Extension -in '.log', '.csv') { $f } }
    # -10 comes after -9
    @($all) | Where-Object { $_ } | Sort-Object CreationTimeUtc, { $_.Name.Length }, Name
}

function Read-LogAddition {
    <#
    .SYNOPSIS
        Whole lines of one file from its position on.
    .DESCRIPTION
        The writer may go on writing, rename and delete the file meanwhile. A last line
        without its end waits for the next read.
    .PARAMETER Record
        Position in the file: Offset; Align (Offset may be inside a line, begin with the
        next one); Head (first bytes, tells another file of the same name); Fields; Rest
        (bytes of the unfinished last line). It is changed: hand over a copy.
    .PARAMETER Closed
        A newer file has taken over. A last line without its end that has not grown since
        the last read is taken as it is then, nobody will finish it.
    .OUTPUTS
        Lines, More (the limit ended the read), Event ('', 'Shorter', 'Replaced') and Was
        (the position before that).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][hashtable]$Record, [long]$MaxBytes = 4MB, [bool]$Closed)

    $utf8 = [System.Text.Encoding]::UTF8
    $fs = [System.IO.File]::Open($Path, 'Open', 'Read', ([System.IO.FileShare]'ReadWrite, Delete'))
    try {
        $length = $fs.Length
        $first = New-Object byte[] ([int][math]::Min(8192, $length))
        $have = 0
        while ($have -lt $first.Length -and ($n = $fs.Read($first, $have, $first.Length - $have)) -gt 0) { $have += $n }
        $head = [Convert]::ToBase64String($first, 0, [math]::Min(255, $have))
        $known = "$($Record.Head)"
        # Both begin at a whole group of three bytes or end the file
        $same = [math]::Min($known.TrimEnd('=').Length, $head.TrimEnd('=').Length)
        $same -= $same % 4
        $what = ''
        $was = [long]$Record.Offset
        if ($known.Substring(0, $same) -cne $head.Substring(0, $same)) {
            $what = 'Replaced'
            $Record.Offset = 0L; $Record.Align = $false; $Record.Fields = $null; $Record.Rest = 0L
        } elseif ($length -lt $was) {
            $what = 'Shorter'
            $Record.Offset = $length; $Record.Align = $length -gt 0; $Record.Rest = 0L
        }
        $Record.Head = $head
        if (-not $Record.Fields -and $Record.Offset -gt 0) {
            $m = [regex]::Match($utf8.GetString($first, 0, $have), '(?m)^#Fields:\s*(.+?)\s*$')
            if ($m.Success) { $Record.Fields = [string[]]@($m.Groups[1].Value -split ',' | ForEach-Object { $_.Trim() }) }
        }

        # One byte earlier: whether a line ended just there
        $from = if ($Record.Align) { $Record.Offset - 1 } else { $Record.Offset }
        [void]$fs.Seek($from, 'Begin')
        $data = New-Object System.IO.MemoryStream
        $buffer = New-Object byte[] 262144
        $end = -1
        $more = $false
        while (($n = $fs.Read($buffer, 0, $buffer.Length)) -gt 0) {
            $at = [Array]::LastIndexOf($buffer, [byte]10, $n - 1)
            if ($at -ge 0) { $end = $data.Length + $at }
            $data.Write($buffer, 0, $n)
            # A line longer than the limit is read to its end all the same
            if ($data.Length -ge $MaxBytes -and $end -gt 0) { $more = $true; break }
        }
        $bytes = $data.GetBuffer()
        $size = $data.Length
        $start = 0
        if ($Record.Align) {
            $start = 1 + [Array]::IndexOf($bytes, [byte]10, 0, [int]$size)
            # Still inside that line: wait for its end
            if ($start -eq 0) { return [PSCustomObject]@{ Lines = @(); More = $false; Event = $what; Was = $was } }
        }
        $take = $end + 1
        $rest = $size - $take
        $unfinished = -not $more -and $Closed -and $rest -gt 0 -and $rest -eq $Record.Rest
        if ($unfinished) { $take = $size; $rest = 0 }
        $Record.Rest = if ($more) { 0L } else { [long]$rest }
        # Should it go on after all, its end is no line of its own
        $Record.Align = $unfinished
        $Record.Offset = [long]($from + $take)
        $text = if ($take -gt $start) { $utf8.GetString($bytes, $start, [int]($take - $start)) } else { '' }
        [PSCustomObject]@{ Lines = $text.TrimStart([char]0xFEFF) -split "`r?`n"; More = $more; Event = $what; Was = $was }
    } finally { $fs.Dispose() }
}

function New-LogPosition {
    # Where Follow begins: the last part of the file being written, the end of all others
    [CmdletBinding()]
    param([array]$File = @(), [long]$TailBytes, [hashtable]$Newest)
    $files = @{}
    foreach ($f in $File) {
        $record = @{ Offset = [long]$f.Length; Align = $f.Length -gt 0; Head = ''; Fields = $null; Rest = 0L; Live = $false; ReadAt = $null; Listed = "$($f.Length)|$($f.LastWriteTimeUtc.Ticks)" }
        $rank = $Newest[$f.FullName]
        if ($rank) {
            # The folder may show an old length of an open file, the file itself does not
            try {
                $fs = [System.IO.File]::Open($f.FullName, 'Open', 'Read', ([System.IO.FileShare]'ReadWrite, Delete'))
                try { $record.Offset = [long]$fs.Length } finally { $fs.Dispose() }
            } catch {}
            if ($rank -eq 1) { $record.Offset = [math]::Max(0L, $record.Offset - $TailBytes); $record.Live = $true }
            $record.Align = $record.Offset -gt 0
        }
        $files[$f.FullName] = $record
    }
    $files
}

function Get-NewestFile {
    # Place from the end (1, 2) of the two newest files of each kind: RECV2026122310-1.LOG and
    # CONNECTLOG... in one folder are two logs
    [CmdletBinding()]
    param([array]$File = @())
    $count = @{}
    $newest = @{}
    for ($i = $File.Count - 1; $i -ge 0; $i--) {
        $kind = "$($File[$i].DirectoryName)|$($File[$i].Name -replace '\d.*$')"
        $count[$kind] = 1 + [int]$count[$kind]
        if ($count[$kind] -le 2) { $newest[$File[$i].FullName] = $count[$kind] }
    }
    $newest
}

function Read-LogFollow {
    <#
    .SYNOPSIS
        Rows added to the logs of a folder since the last read, the older file first.
    .PARAMETER Position
        Of the last read, or nothing: then Follow begins here.
    .PARAMETER Field
        Fields the table has already; new ones come after them.
    .OUTPUTS
        Rows; Values for the table (New-LogFollowTable); Fields; Cut (rows left out because
        more than MaxRows came); More (the rest can be read at once); Lag (how much that is); Position; Begin (where
        Follow began); Files (their number); Problems; Notes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$LogPath, [string]$Filter, [hashtable]$Position, [string[]]$Field = @(),
        [int]$MaxRows = $script:FollowMaxRows, [long]$MaxBytes = $script:FollowReadBytes, [long]$TailBytes = $script:FollowTailBytes
    )

    $now = Get-Date
    $list = @(Get-FollowFile -LogPath $LogPath)
    $newest = Get-NewestFile -File $list
    if (-not $Position) {
        if ($list.Count -eq 0) { throw "No log files found in '$LogPath' (searched recursively)" }
        $Position = New-LogPosition -File $list -TailBytes $TailBytes -Newest $newest
    }
    $next = Copy-FollowTable $Position
    $about = @{ Server = Get-LogServer -Path $LogPath }
    $root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogPath).TrimEnd('\', '/')
    $short = { param($p) if ($p.Length -gt $root.Length + 1 -and $p.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $p.Substring($root.Length + 1) } else { Split-Path $p -Leaf } }
    $clock = { param($t) if ($t) { ([datetime]$t).ToString('HH:mm:ss') } else { 'Follow began' } }
    $notes = @()
    $info = New-LogReadInfo
    $rows = [System.Collections.Generic.List[PSObject]]::new()
    $names = @($Field) + '_SourceFile'
    $left = $MaxBytes
    $more = $false

    # A file that was being read and is not in the folder any more is asked for by its name:
    # over the network the list of a folder may be some seconds old
    $listed = @{}
    foreach ($f in $list) { $listed[$f.FullName] = $f }
    $lost = @($next.Keys | Where-Object { -not $listed[$_] })
    # Old ones that the service has deleted are no news
    foreach ($p in $lost) { if (-not $next[$p].Live -and -not $next[$p].Failed -and -not $next[$p].Gone) { $next.Remove($p) } }
    $todo = @($lost | Where-Object { $next[$_] -and -not $next[$_].Gone }) + @($list | ForEach-Object { $_.FullName })

    foreach ($p in $todo) {
        $f = $listed[$p]
        $r = $next[$p]
        $stamp = if ($f) { "$($f.Length)|$($f.LastWriteTimeUtc.Ticks)" }
        if ($r -and $f -and -not $newest[$p] -and -not $r.Live -and -not $r.Failed -and -not $r.Gone -and $r.Listed -eq $stamp) { continue }
        # The older files come first, also when they take the whole read
        if ($left -le 0) { $more = $true; break }
        if (-not $r) { $r = @{ Offset = 0L; Align = $false; Head = ''; Fields = $null; Rest = 0L; Live = $true; ReadAt = $null } }
        $name = & $short $p
        $before = $r.Clone()
        try { $part = Read-LogAddition -Path $p -Record $r -MaxBytes $left -Closed ($f -and $newest[$p] -ne 1) }
        catch {
            $x = $_.Exception.GetBaseException()
            $next[$p] = $before
            if ($x -is [System.IO.FileNotFoundException] -or $x -is [System.IO.DirectoryNotFoundException]) {
                $before.Remove('Failed')
                $before.Gone = $true
                $before.Live = $false
                $notes += New-Problem -Kind Incomplete -Text "$name is gone" -Detail "rows written to it after $(& $clock $before.ReadAt) are missing, if there were any" @about
            } elseif (-not $before.Failed) { $before.Failed = @{ Since = $before.ReadAt; Reason = $x.Message } }
            else { $before.Failed = @{ Since = $before.Failed.Since; Reason = $x.Message } }
            continue
        }
        $r.Remove('Failed')
        $r.Remove('Gone')
        $r.Listed = $stamp
        if ($part.Event -eq 'Shorter') { $notes += New-Problem -Kind Incomplete -Text "$name has become shorter" -Detail "read at $(& $clock $now) from its new end, byte $($r.Offset) instead of $($part.Was); rows may be missing" @about }
        if ($part.Event -eq 'Replaced') { $notes += New-Problem -Kind Incomplete -Text "$name is another file now" -Detail "read at $(& $clock $now) from its beginning; rows written to the earlier one after $(& $clock $before.ReadAt) are missing, if there were any" @about }
        $r.ReadAt = $now
        $r.Live = $newest[$p] -eq 1 -or $part.More -or $r.Rest -gt 0 -or $r.Offset -ne $before.Offset
        $left -= [math]::Max(0L, $r.Offset - $before.Offset)

        $bare = $info.NoFields.Count
        $names += @($r.Fields)
        $read = ConvertFrom-LogLines -Lines $part.Lines -FileName (Split-Path $p -Leaf) -Shown $name -Filter $Filter -FieldNames $r.Fields -Info $info -Results $rows
        $r.Fields = $read.FieldNames
        if ($info.NoFields.Count -gt $bare -and -not $r.Bare) {
            $r.Bare = $true
            $notes += New-Problem -Kind Incomplete -Text 'Rows without a #Fields line were left out' -Detail $name @about
        }
        $next[$p] = $r
        if ($part.More) { $more = $true; break }
    }

    # The length in the folder may be old, then it is a little more than this
    $lag = 0L
    if ($more) { foreach ($f in $list) { $lag += [math]::Max(0L, $f.Length - $(if ($next[$f.FullName]) { $next[$f.FullName].Offset } else { 0L })) } }
    $problems = @(foreach ($p in $next.Keys) {
        $failed = $next[$p].Failed
        if ($failed) { New-Problem -Kind Incomplete -Text $failed.Reason -Detail "$(& $short $p), $(Format-FollowSince $failed.Since)" @about }
    })
    $cut = [math]::Max(0, $rows.Count - $MaxRows)
    if ($cut -gt 0) { $rows.RemoveRange(0, $cut) }
    # Without regard to case, as the columns of the table
    $known = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $fields = [string[]]@($names + $info.Fields | Where-Object { $_ -and $known.Add($_) })
    [PSCustomObject]@{
        Rows = $rows; Values = ConvertTo-LogFollowValue -Rows $rows -Field $fields; Fields = $fields; Cut = $cut; More = $more
        Lag = $(if ($more) { "$([math]::Round($lag / 1MB, 1)) MB to read" })
        Position = $next; Begin = $Position; Files = $next.Count; Problems = $problems; Notes = $notes
    }
}

function New-LogFollowTable {
    <#
    .SYNOPSIS
        Empty table for followed log rows. The columns of the window come first, so a field
        that appears later is added at the end.
    .PARAMETER Columns
        Of Get-LogColumn.
    #>
    [CmdletBinding()]
    param([array]$Columns = @())
    $table = New-Object System.Data.DataTable
    [void]$table.Columns.Add('RowKey', [string])
    [void]$table.Columns.Add('RowIndex', [int])
    [void]$table.Columns.Add('SearchText', [string])
    foreach ($c in $Columns) { [void]$table.Columns.Add($c.Name, (Get-LogFollowType $c.Field)) }
    return , $table
}

function Get-LogFollowType {
    # The rows to come are not known, so the values cannot tell the type as in ConvertTo-LogTable
    param([string]$Field)
    if ($Field -eq 'sequence-number') { [long] } else { [string] }
}

function ConvertTo-LogFollowValue {
    # One list of values per row, in the order of New-LogFollowTable. The window sets RowKey and RowIndex
    [CmdletBinding()]
    param($Rows, [string[]]$Field = @())
    $width = $Field.Count
    $number = @(foreach ($f in $Field) { (Get-LogFollowType $f) -eq [long] })
    $list = New-Object 'System.Collections.Generic.List[object[]]'
    foreach ($row in $Rows) {
        $values = [object[]]::new($width + 3)
        $texts = [string[]]::new($width)
        for ($c = 0; $c -lt $width; $c++) {
            $v = [string]$row.($Field[$c])
            if ($v.Length -eq 0) { continue }
            $texts[$c] = $v
            # What is no number stays in the entry below the table
            $values[$c + 3] = if ($number[$c]) { $v -as [long] } else { $v }
        }
        $values[2] = [string]::Join("`n", $texts)
        $list.Add($values)
    }
    return , $list
}

# --- Message Tracking --------------------------------------------------------

function New-TrackingFollowTable {
    # Empty table with the columns of ConvertTo-TrackingTable. Their types are fixed: the
    # first events may lack a value the later ones have
    [CmdletBinding()]
    param()
    $table = New-Object System.Data.DataTable
    foreach ($c in Get-TrackingFollowColumn) { [void]$table.Columns.Add($c.Name, $c.Type) }
    return , $table
}

function Get-TrackingFollowColumn {
    $types = @{ RowIndex = [int]; SameMessage = [bool]; Timestamp = [datetime]; InternalMessageId = [long]; TotalBytes = [long]; RecipientCount = [long] }
    foreach ($name in @('RowKey', 'RowIndex', 'SameMessage', 'RowLevel', 'FullError') + $script:FollowEventField) {
        [PSCustomObject]@{ Name = $name; Type = $(if ($types[$name]) { $types[$name] } else { [string] }) }
    }
}

# Fields of an event of Get-MessageTrackingRead
$script:FollowEventField = 'Timestamp', 'ClientIp', 'ClientHostname', 'ServerIp', 'ServerHostname', 'ConnectorId', 'Source', 'EventId', 'InternalMessageId', 'MessageId',
    'Recipients', 'RecipientStatus', 'Sender', 'ReturnPath', 'Directionality', 'Subject', 'TotalBytes', 'RecipientCount', 'RelatedRecipientAddress', 'LoggedBy'

function ConvertTo-TrackingFollowValue {
    [CmdletBinding()]
    param([array]$Events = @(), [string[]]$Key = @())
    $list = New-Object 'System.Collections.Generic.List[object[]]'
    $table = ConvertTo-TrackingTable $Events
    if ($null -eq $table) { return , $list }
    $columns = @(Get-TrackingFollowColumn)
    $n = 0
    foreach ($row in $table.Rows) {
        $values = [object[]]::new($columns.Count)
        for ($c = 0; $c -lt $columns.Count; $c++) {
            $v = $row[$columns[$c].Name]
            if ($v -isnot [DBNull]) { $values[$c] = $v -as $columns[$c].Type }
        }
        $values[0] = $Key[$n++]
        $list.Add($values)
    }
    return , $list
}

function Get-FollowSecond {
    # The whole second at or before a time
    param([datetime]$Time)
    $Time.AddTicks(-($Time.Ticks % [timespan]::TicksPerSecond))
}

function Read-ServerAddition {
    <#
    .SYNOPSIS
        New events of one server.
    .DESCRIPTION
        An answer with as many events as the limit may lack any of them, so it is not used.
        Usually one question brings the overlap and what is new. When that is too much, the
        two are read apart in periods that fit: first on from Through, then once more what
        is older than the overlap by now, on from Late. Either moves on with every read,
        however many events there are.
    .PARAMETER Record
        Through (read whole up to here), Late (up to here also read again for late events),
        Final (Start and End of a period that was old enough at its first reading), Seen
        (events since Late, with their time), Behind (the last read did not reach the
        present), LateBehind (nor the end of the overlap), Span (seconds that fitted into
        one answer). It is changed: hand over a copy.
    .PARAMETER Add
        Called with each new event and its key.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server, [Parameter(Mandatory)][hashtable]$Search, [Parameter(Mandatory)][hashtable]$Record,
        [Parameter(Mandatory)][scriptblock]$Add, [int]$Limit = 5000, [int]$MaxQueries = 8, [datetime]$Now = (Get-Date))

    $ask = @{ Server = $Server; Search = $Search; Record = $Record; Add = $Add; Limit = $Limit; Now = $Now }
    $settled = Get-FollowSecond ($Now - $script:FollowOverlap)
    # As many as that in the overlap alone: the question would be in vain
    if (-not $Record.Behind -and -not $Record.LateBehind -and $Record.Seen.Count -lt $Limit) {
        $read = Read-FollowPeriod @ask -From (Get-FollowSecond $Record.Late)
        if ($read.Whole) {
            Set-FollowThrough -Record $Record -Newest $read.Newest -Quiet $settled
            $late = $Record.Through - $script:FollowOverlap
            if ($late -gt $Record.Late) { $Record.Late = $late }
            Remove-FollowSeen -Record $Record
            return
        }
    }

    $Record.Behind = $true
    $from = Get-FollowSecond $Record.Through
    $moved = $false
    for ($i = 0; $i -lt $MaxQueries -or -not $moved; $i++) {
        # Open at the end: the clock of the server may be ahead
        $to = if ($Record.Span -gt 0 -and $from.AddSeconds($Record.Span) -lt $Now) { $from.AddSeconds($Record.Span) }
        $read = Read-FollowPeriod @ask -From $from -To $to
        if (-not $read.Whole) { continue }
        $moved = $true
        if (-not $read.To) {
            Set-FollowThrough -Record $Record -Newest $read.Newest -Quiet $settled
            $Record.Behind = $false
            break
        }
        if ($read.To -le $settled) {
            if ($Record.Final -and $Record.Final.End -eq $from) { $Record.Final = @{ Start = $Record.Final.Start; End = $read.To } }
            else { $Record.Final = @{ Start = $from; End = $read.To } }
        }
        $Record.Through = $from = $read.To
    }

    $from = Get-FollowSecond $Record.Late
    $moved = $false
    for ($i = 0; $i -lt $MaxQueries -or -not $moved; $i++) {
        if ($Record.Final -and $from -ge $Record.Final.Start -and $from -lt $Record.Final.End) { $from = $Record.Final.End }
        $end = if ($Record.Through -lt $settled) { Get-FollowSecond $Record.Through } else { $settled }
        if ($from -ge $end) { break }
        $to = if ($Record.Span -gt 0 -and $from.AddSeconds($Record.Span) -lt $end) { $from.AddSeconds($Record.Span) } else { $end }
        $read = Read-FollowPeriod @ask -From $from -To $to
        if (-not $read.Whole) { continue }
        $moved = $true
        $from = $read.To
    }
    if ($from -gt $Record.Late) { $Record.Late = $from }
    $Record.LateBehind = $from -lt $end
    Remove-FollowSeen -Record $Record
}

function Read-FollowPeriod {
    # One question. Whole: the answer was used; otherwise Span is shorter now. To: up to
    # where, nothing for the present
    param([string]$Server, [hashtable]$Search, [hashtable]$Record, [scriptblock]$Add, [int]$Limit, [datetime]$From, $To, [datetime]$Now)
    $period = @{ Start = $From }
    if ($To) { $period.End = $To }
    $read = Get-MessageTrackingRead @Search @period -Server $Server -ResultSize $Limit
    if ($read.LimitedServers.Count -gt 0) {
        $whole = [int][math]::Ceiling(($(if ($To) { $To } else { $Now }) - $From).TotalSeconds)
        if ($whole -gt 1) { $Record.Span = [math]::Max(1, [int][math]::Floor($whole / 2)); return @{ Whole = $false } }
        # More in one second than fits: all of that second
        $To = $From.AddSeconds(1)
        $read = Get-MessageTrackingRead @Search -Start $From -End $To -Server $Server -ResultSize Unlimited
    }
    # Quieter again: try more at once
    elseif ($Record.Span -gt 0 -and $read.Events.Count -lt $Limit / 2) { $Record.Span = [math]::Min(86400, 2 * $Record.Span) }
    # An answer that broke off comes with the events so far, and the position would pass the rest
    if ($read.Errors.Count -gt 0) { throw ($read.Errors -join '; ') }
    $newest = $null
    # Equal events of one answer are different events, those of two answers the same ones
    $times = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([StringComparer]::Ordinal)
    foreach ($e in $read.Events) {
        $at = [datetime]$e.Timestamp
        $key = "$($at.Ticks)|$(@(foreach ($name in $script:FollowEventField) { if ($name -ne 'Timestamp') { "$($e.$name)" } }) -join '|')"
        $n = 0
        [void]$times.TryGetValue($key, [ref]$n)
        $times[$key] = $n + 1
        if ($n -gt 0) { $key = "$key|$($n + 1)" }
        if (-not $newest -or $at -gt $newest) { $newest = $at }
        if ($Record.Seen.ContainsKey($key)) { continue }
        $Record.Seen[$key] = $at
        $null = & $Add $e "$Server|$key"
    }
    @{ Whole = $true; To = $To; Newest = $newest }
}

function Reset-FollowClock {
    # The clock was set back, or the summer time has ended: positions ahead of it would skip
    # everything up to the old time. True when that was so
    param([hashtable]$Record, [datetime]$Now)
    if ($Record.Failed -and $Record.Failed.Retry -gt $Now.AddMinutes(2)) { $Record.Failed.Retry = $Now }
    # The clock of a server may be ahead by less than the overlap
    if ($Record.Through -le $Now + $script:FollowOverlap) { return $false }
    $Record.Through = $Record.Late = $Now - $script:FollowOverlap
    $Record.Final = $null
    $true
}

function Set-FollowThrough {
    # The present was reached. In a quiet hour the clock moves the position, else each read
    # would go back further
    param([hashtable]$Record, $Newest, [datetime]$Quiet)
    # Far ahead of the clock: events from before it was set back
    if ($Newest -and $Newest -gt $Quiet + $script:FollowOverlap + $script:FollowOverlap) { $Newest = $null }
    foreach ($t in $Newest, $Quiet) { if ($t -and $t -gt $Record.Through) { $Record.Through = $t } }
}

function Remove-FollowSeen {
    # Events no later read can bring again
    param([hashtable]$Record)
    $keep = $Record.Late.AddSeconds(-2)
    foreach ($key in @($Record.Seen.Keys)) { if ($Record.Seen[$key] -lt $keep) { [void]$Record.Seen.Remove($key) } }
}

function Read-TrackingFollow {
    <#
    .SYNOPSIS
        Tracking events that are new since the last read, with a position per server: one
        that is late or silent does not hold up the others, and is read from its own
        position when it answers again.
    .PARAMETER Search
        Filters of the search, for Get-MessageTrackingRead.
    .PARAMETER Begin
        No event before this time.
    .OUTPUTS
        As Read-LogFollow. Throws when no server could be read.
    #>
    [CmdletBinding()]
    param(
        [hashtable]$Search = @{}, [string[]]$Server = @(), [string]$ScopeError, [hashtable]$Position, [Parameter(Mandatory)][datetime]$Begin,
        [int]$MaxRows = $script:FollowMaxRows, [int]$Limit = 5000, [int]$MaxQueries = 8, [datetime]$Now = (Get-Date)
    )

    $new = New-Object 'System.Collections.Generic.List[object]'
    $add = { param($e, $key) $new.Add([PSCustomObject]@{ Time = [datetime]$e.Timestamp; Event = $e; Key = $key }) }
    $next = @{}
    $problems = @()
    $notes = @()
    $failures = @()
    $behind = @()
    foreach ($name in $Server) {
        $old = if ($Position) { $Position[$name] }
        $r = if ($old) { $old.Clone() } else { @{ Through = $Begin; Late = $Begin; Final = $null; Behind = $false; LateBehind = $false; Span = 0; ReadAt = $null } }
        $r.Seen = New-Object 'System.Collections.Generic.Dictionary[string,datetime]' ([StringComparer]::Ordinal)
        if ($old) { foreach ($key in $old.Seen.Keys) { $r.Seen[$key] = $old.Seen[$key] } }
        $next[$name] = $r
        if ($r.Failed) { $r.Failed = $r.Failed.Clone() }
        if (Reset-FollowClock -Record $r -Now $Now) {
            $notes += New-Problem -Kind Incomplete -Server $name -Text 'The clock went back' -Detail "read again from $($r.Through.ToString('HH:mm:ss')); events around that time may be missing or shown twice"
        }
        # A silent server costs its timeout, and the others wait for it
        if (-not $r.Failed -or $Now -ge $r.Failed.Retry) {
            try {
                Read-ServerAddition -Server $name -Search $Search -Record $r -Add $add -Limit $Limit -MaxQueries $MaxQueries -Now $Now
                $r.Remove('Failed')
                $r.ReadAt = $Now
            } catch {
                $since = if ($r.Failed) { $r.Failed.Since } else { $r.ReadAt }
                $r.Failed = @{ Since = $since; Retry = (Get-Date).AddSeconds(60); Reason = "$_" -replace '^Message tracking query failed: ' }
            }
        }
        if ($r.Failed) {
            $failures += $r.Failed.Reason
            $problems += New-Problem -Kind Incomplete -Text $r.Failed.Reason -Server $name -Detail (Format-FollowSince $r.Failed.Since)
        } elseif ($r.Behind) {
            $behind += $r.Through
            $problems += New-Problem -Kind Limit -Server $name -Text "More events than one read takes ($Limit in one answer)" -Detail "read up to $($r.Through.ToString('HH:mm:ss')), the rest comes with the next reads"
        } elseif ($r.LateBehind) {
            $problems += New-Problem -Kind Limit -Server $name -Text "Too many events to look for late ones in time" -Detail "new events are complete, late ones are looked for up to $($r.Late.ToString('HH:mm:ss')) so far"
        }
    }
    if ($failures.Count -eq @($Server).Count) { throw "Message tracking query failed: $($failures -join '; ')" }
    if ($ScopeError) { $problems += New-Problem -Kind Incomplete -Text (Format-ScopeError $ScopeError) }

    # By time within one read; what comes late stands below, with its own time
    $sorted = @($new | Sort-Object Time)
    $cut = [math]::Max(0, $sorted.Count - $MaxRows)
    if ($cut -gt 0) { $sorted = @($sorted[$cut..($sorted.Count - 1)]) }
    $rows = [System.Collections.Generic.List[PSObject]]::new()
    foreach ($s in $sorted) { $rows.Add($s.Event) }
    [PSCustomObject]@{
        Rows = $rows; Values = ConvertTo-TrackingFollowValue -Events $rows.ToArray() -Key @($sorted | ForEach-Object { $_.Key }); Fields = @(); Cut = $cut
        More = $behind.Count -gt 0; Lag = $(if ($behind) { "read up to $((@($behind) | Sort-Object)[0].ToString('HH:mm:ss'))" })
        Position = $next; Begin = @{}; Files = 0; Problems = $problems; Notes = $notes
    }
}
