<#
.SYNOPSIS
    Follow, the switch of Logs and Message Tracking that shows new rows as they come: when
    to read, new rows at the end of the table, a list that stands still while it is used.
.DESCRIPTION
    One helper for all tables. Every read is a job of its own and holds no session between
    two reads. What a read brings and where the next one begins is in lib/Follow.ps1;
    the tab gives its request, its head and the reason why Follow must end.
    The table of a normal load is replaced as a whole. This one grows: rows are added to
    the DataTable the grid shows, so selection, sorting and widths stay by themselves.
.NOTES
    Version: 0.11.3
#>

function Add-Follow {
    <#
    .SYNOPSIS
        Give a table its Follow. Returns its state.
    .PARAMETER Actions
        Scriptblocks, the first argument is always the state:
        Request  the request of the next read (New-LogFollowRequest, New-TrackingFollowRequest)
        Ended    why Follow must end now, or nothing
        Reset    empty the table of the tab before the first rows
        Prepare  param($f, $read): make or widen the table for these rows
        Added    after rows were added or cut off
        Show     param($f, $state): head and problems
        Failed   param($f, $reason): the first read failed, Follow is off again
        Server   whose data it is, when that is not the connected server (optional)
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)]$Grid, [Parameter(Mandatory)]$Toggle, [Parameter(Mandatory)]$Button, [Parameter(Mandatory)][hashtable]$Actions)
    $f = @{
        Name = $Name; Grid = $Grid; Toggle = $Toggle; Button = $Button; Actions = $Actions
        On = $false
        # A job is under way, also one whose answer is not wanted any more
        Busy = $false
        # Which job Busy is about
        Ticket = 0
        # Changes with every start and end: an answer of another run is not shown
        Run = 0
        NextAt = [datetime]::MaxValue
        Asked = $null
        # Start of the read under way, and of the last good one
        ReadAt = $null
        AsOf = $null
        Began = $null
        Position = $null
        # Position at the start of Follow, for reading again with another filter
        Begin = $null
        Table = $null
        Fields = @()
        Rows = $null
        # Rows taken off the list: RowIndex minus Offset is the place in Rows
        Offset = 0
        # Older rows the table does not have any more
        Cut = 0
        # Added while the list stood still
        New = 0
        # The list is at its end and goes on with it
        AtEnd = $true
        More = $false
        Lag = ''
        Files = 0
        Problems = @()
        Notes = @()
        Reason = ''
        Failures = 0
        Slow = $false
        # No read could begin for a long time
        Blocked = $false
    }
    $script:App.Follows[$Grid.Name] = $f
    Add-FollowScroll -Grid $Grid
    $f
}

function Add-FollowScroll {
    # The scrolling part of the table tells of itself through the table
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid)
    $Grid.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent, [System.Windows.Controls.ScrollChangedEventHandler] {
        param($s, $e)
        Set-FollowScroll -Follow $script:App.Follows[$s.Name] -Moved $e.VerticalChange -Grown $e.ExtentHeightChange -Resized $e.ViewportHeightChange -Offset $e.VerticalOffset -End ($e.ExtentHeight - $e.ViewportHeight)
    })
}

# --- On and off --------------------------------------------------------------

function Start-Follow {
    <#
    .SYNOPSIS
        Begin to follow. While Follow is on already: read again from where it began, with
        what is asked now, so rows that match another filter are not lost.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow, [Parameter(Mandatory)][hashtable]$Asked)
    $f = $Follow
    $again = $f.On -and $f.Begin
    $f.Run++
    $f.On = $true
    $f.Asked = $Asked
    if (-not $again) { $f.Begin = $null; $f.Began = Get-Date }
    $f.Position = $f.Begin
    $f.Table = $null
    $f.Fields = @()
    $f.Rows = [System.Collections.Generic.List[PSObject]]::new()
    $f.Offset = $f.Cut = $f.New = $f.Files = $f.Failures = 0
    $f.AsOf = $f.ReadAt = $null
    $f.AtEnd = $true
    $f.More = $f.Slow = $f.Blocked = $false
    $f.Problems = @()
    $f.Notes = @()
    $f.Reason = ''
    $f.NextAt = Get-Date
    # A sorting would put the new rows anywhere
    Set-GridTable -Grid $f.Grid
    $script:App.GridSort[$f.Grid.Name] = @()
    $null = & $f.Actions.Reset $f
    Show-Follow -Follow $f
    Show-FollowMark
    Set-ShellStatus "$($f.Name): following, a read every $($script:App.FollowInterval.TotalSeconds) s"
    # A search or load asked before must not land in this table, also when the first read has
    # to wait for one that still runs
    $null = New-RequestStamp -Slot (& $f.Actions.Request $f).Slot
    Update-Follow -Follow $f
}

function Stop-Follow {
    # The rows stay. Reason: why, for the status line. Forget: the connection is gone, and
    # a read that still waits for the silent server must not hold up those of the next one
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow, [string]$Reason, [switch]$Forget)
    $f = $Follow
    if ($Forget) { $f.Busy = $false; $f.Ticket++ }
    if (-not $f.On) { return }
    $f.Run++
    $f.On = $false
    $f.More = $f.Slow = $f.Blocked = $false
    $f.New = 0
    $f.NextAt = [datetime]::MaxValue
    Show-Follow -Follow $f
    Show-FollowMark
    Set-ShellStatus "$($f.Name): Follow is off$(if ($Reason) { ", $Reason" })"
}

function Show-FollowMark {
    # In the status line of the window: it can be seen from every tab
    [CmdletBinding()]
    param()
    $on = @($script:App.Follows.Values | Where-Object { $_.On } | ForEach-Object { $_.Name } | Sort-Object)
    $script:App.Ui.Shell.LblFollow.Text = if ($on) { "Following: $($on -join ', ')" } else { '' }
}

# --- Reading -----------------------------------------------------------------

function Update-Follow {
    # Every 200 ms
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    $f = $Follow
    if (-not $f.On) { return }
    $reason = & $f.Actions.Ended $f
    if ($reason) { Stop-Follow -Follow $f -Reason $reason; return }
    # The operator went back to the end, or took back the selection while the end was shown
    if ($f.New -gt 0 -and -not (Test-FollowHeld -Follow $f)) { $f.New = 0; Move-FollowEnd -Follow $f; Show-FollowControl -Follow $f }
    $now = Get-Date
    $patience = [math]::Max(30, 3 * $script:App.FollowInterval.TotalSeconds)
    if ($f.Busy) {
        if (-not $f.Slow -and $f.ReadAt -and ($now - $f.ReadAt).TotalSeconds -gt $patience) {
            $f.Slow = $true
            Show-Follow -Follow $f
        }
        return
    }
    # Further ahead than any wait: the clock was set back
    if ($now -lt $f.NextAt -and ($f.NextAt - $now).TotalSeconds -le 60 + $script:App.FollowInterval.TotalSeconds) { return }
    $f.NextAt = $now + $script:App.FollowInterval
    if ((Get-AsyncCleanupCount) -ge 10) {
        $last = if ($f.ReadAt) { $f.ReadAt } else { $f.Began }
        if (-not $f.Blocked -and ($now - $last).TotalSeconds -gt $patience) { $f.Blocked = $true; Show-Follow -Follow $f }
        return
    }
    $f.Blocked = $false
    $f.ReadAt = $now
    $f.Slow = $false
    $f.Ticket++
    try {
        $null = Start-Request -Request (& $f.Actions.Request $f) -State @{ Follow = $f; Run = $f.Run; Ticket = $f.Ticket } -OnComplete {
            param($result, $state)
            Complete-Follow -Follow $state.Follow -Run $state.Run -Read (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-Follow -Follow $state.Follow -Run $state.Run -Reason "$err"
        } -OnStale {
            param($result, $state)
            if ($state.Ticket -eq $state.Follow.Ticket) { $state.Follow.Busy = $false }
        }
        $f.Busy = $true
    } catch { Set-FollowFailure -Follow $f -Reason "$_" }
}

function Complete-Follow {
    # A read has ended. Rows and position are taken together or not at all
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow, [int]$Run, $Read, [string]$Reason)
    $f = $Follow
    $f.Busy = $false
    $f.Slow = $false
    if (-not $f.On -or $Run -ne $f.Run) { return }
    $ended = & $f.Actions.Ended $f
    if ($ended) { Stop-Follow -Follow $f -Reason $ended; return }
    if (-not $Reason -and -not $Read.Position) { $Reason = 'the read returned no data' }
    if ($Reason) { Set-FollowFailure -Follow $f -Reason $Reason; return }

    try {
        $null = & $f.Actions.Prepare $f $Read
        Add-FollowRow -Follow $f -Read $Read
    } catch {
        # A part of the rows may be in the table: another read would bring them twice
        Stop-Follow -Follow $f -Reason "the rows could not be shown: $_"
        throw
    }
    $f.Position = $Read.Position
    if (-not $f.Begin) { $f.Begin = $Read.Begin }
    $f.AsOf = $f.ReadAt
    $f.Files = $Read.Files
    $f.More = $Read.More
    $f.Lag = "$($Read.Lag)"
    $f.Problems = @($Read.Problems)
    $f.Notes = @(@($f.Notes) + @($Read.Notes) | Where-Object { $_ } | Select-Object -Last 20)
    if ($f.Reason) { Set-ShellStatus "$($f.Name): reading again$(if ($Read.Notes) { ', but rows may be missing, see Problems' } else { ', from where it stopped' })" }
    elseif ($Read.Notes) { Set-ShellStatus "$($f.Name): rows may be missing, see Problems" }
    $f.Reason = ''
    $f.Failures = 0
    if ($Read.More) { $f.NextAt = Get-Date }
    Show-Follow -Follow $f
}

function Set-FollowFailure {
    # The position stays, so the next good read goes on without a gap
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow, [Parameter(Mandatory)][string]$Reason)
    $f = $Follow
    if (-not $f.Begin) {
        # It never began: an ordinary failed load
        $f.Run++
        $f.On = $false
        Show-FollowMark
        Show-FollowControl -Follow $f
        $null = & $f.Actions.Failed $f $Reason
        return
    }
    $f.Failures++
    $f.Reason = $Reason
    $f.More = $false
    $f.NextAt = (Get-Date).AddSeconds([math]::Min(60, $script:App.FollowInterval.TotalSeconds * [math]::Pow(2, [math]::Min(6, $f.Failures - 1))))
    Show-Follow -Follow $f
    Set-ShellStatus "$($f.Name): $(Format-FollowSince $f.AsOf), $Reason"
}

function Show-Follow {
    # Head, problems, switch and button
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    $f = $Follow
    $reason = if ($f.Reason) { $f.Reason } elseif ($f.Slow) { "the read that began at $($f.ReadAt.ToString('HH:mm:ss')) has no answer yet" }
        elseif ($f.Blocked) { 'no read can begin: too many earlier ones still wait for a silent server' }
    $state = Get-FollowState -Problem $f.Problems -Note $f.Notes -Reason $reason -Since $f.AsOf -Server $(if ($f.Actions.Server) { & $f.Actions.Server $f })
    $null = & $f.Actions.Show $f $state
    Show-FollowControl -Follow $f
}

function Get-FollowInfo {
    # First part of the head of a followed table
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    Format-FollowInfo -On $Follow.On -Began $Follow.Began -AsOf $Follow.AsOf -Cut $Follow.Cut -More $Follow.More -Lag $Follow.Lag
}

# --- The list ----------------------------------------------------------------

function Test-FollowHeld {
    # The list stands still: a row is selected, the operator has scrolled up, or the
    # sorting puts new rows anywhere
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    $g = $Follow.Grid
    -not $Follow.AtEnd -or $g.SelectedItems.Count -gt 0 -or $g.Items.SortDescriptions.Count -gt 0
}

function Set-FollowScroll {
    <#
    .SYNOPSIS
        The table has moved. Without new rows it was the operator: remember whether the end
        is shown. The height does not tell: rows count as parts there, so it changes a
        little with every scrolling. Otherwise go on to the end if it was shown.
    #>
    [CmdletBinding()]
    param([hashtable]$Follow, [double]$Moved, [double]$Grown, [double]$Resized, [double]$Offset, [double]$End)
    if (-not $Follow -or -not $Follow.On) { return }
    $byHand = $Moved -ne 0 -and ($Grown -eq 0 -or ($Grown -gt 0 -and $Moved -lt 0))
    if ($byHand) { $Follow.AtEnd = $Offset -ge $End - 0.5 }
    elseif (($Grown -ne 0 -or $Resized -ne 0) -and -not (Test-FollowHeld -Follow $Follow)) { Move-FollowEnd -Follow $Follow }
}

function Move-FollowEnd {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    $scroll = Get-GridScroll -Grid $Follow.Grid
    if ($scroll) { $scroll.ScrollToBottom() }
}

function Add-FollowRow {
    # New rows at the end, the oldest ones off. What a standing list shows stays in its place
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow, [Parameter(Mandatory)]$Read)
    $f = $Follow
    $g = $f.Grid
    if ($Read.Rows.Count -eq 0) { return }
    $held = Test-FollowHeld -Follow $f
    $scroll = if ($held) { Get-GridScroll -Grid $g }
    # The first row may be shown in part only
    $first = if ($scroll) { [int][math]::Floor($scroll.VerticalOffset) }
    $part = if ($scroll) { $scroll.VerticalOffset - $first }
    $top = if ($scroll -and $g.Items.Count -gt 0) { $g.Items[[math]::Min($first, $g.Items.Count - 1)] }

    $script:App.FillingGrid = $true
    try {
        $all = $f.Table.Rows
        for ($i = 0; $i -lt $Read.Rows.Count; $i++) {
            $values = $Read.Values[$i]
            $index = $f.Offset + $f.Rows.Count
            if (-not $values[0]) { $values[0] = "$index" }
            $values[1] = $index
            $f.Rows.Add($Read.Rows[$i])
            [void]$all.Add($values)
        }
        $over = $f.Rows.Count - $script:FollowMaxRows
        if ($over -gt 0) {
            for ($i = 0; $i -lt $over; $i++) { $all.RemoveAt(0) }
            $f.Rows.RemoveRange(0, $over)
            $f.Offset += $over
        }
        $f.Cut += [math]::Max(0, $over) + $Read.Cut
    } finally { $script:App.FillingGrid = $false }

    if ($held) {
        $f.New += $Read.Rows.Count + $Read.Cut
        if ($top) {
            $at = $g.Items.IndexOf($top)
            $scroll.ScrollToVerticalOffset($(if ($at -ge 0) { $at + $part } else { 0 }))
        }
    } else { Move-FollowEnd -Follow $f }
    if ($f.Actions.Added) { $null = & $f.Actions.Added $f }
}

function Show-FollowControl {
    # The switch and the button. Two tables may share them: they are about the visible one
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    $f = $Follow
    if ("$($f.Grid.Visibility)" -eq 'Collapsed') { return }
    $f.Toggle.IsChecked = $f.On
    $f.Button.Content = "$($f.New) new row$(if ($f.New -ne 1) { 's' }), go to the end"
    $f.Button.Visibility = if ($f.On -and $f.New -gt 0) { 'Visible' } else { 'Collapsed' }
}

function Resume-Follow {
    # Back to the end: no selection and no sorting, and the list goes on
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Follow)
    $f = $Follow
    $g = $f.Grid
    $g.UnselectAll()
    $g.Items.SortDescriptions.Clear()
    foreach ($c in $g.Columns) { $c.SortDirection = $null }
    $f.AtEnd = $true
    $f.New = 0
    Move-FollowEnd -Follow $f
    Show-FollowControl -Follow $f
}
