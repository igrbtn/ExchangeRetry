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
    Version: 0.10.0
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
    $all = foreach ($f in $folder.GetFiles('*', [System.IO.SearchOption]::AllDirectories)) { if ($f.Extension -in '.log', '.csv') { $f } }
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
            if ($x -is [System.IO.FileNotFoundException]) {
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
    $fields = [string[]]@($names + $info.Fields | Where-Object { $_ } | Select-Object -Unique)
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
