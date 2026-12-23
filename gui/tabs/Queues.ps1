<#
.SYNOPSIS
    Queues tab: queues, messages of the selected queue, recent errors, and the actions
    on queues and messages.
.DESCRIPTION
    An action takes its target once, at the click, from the selected rows. The question
    and the job are both made from those values, and nothing on the screen is read
    again after the answer: rows, selection and connection may be others by then.
    The table of messages belongs to the selected queue or is empty.
.NOTES
    Version: 0.11.0
#>

function Initialize-QueuesTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Queues.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Queues = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    Add-CellTip -Style $root.FindResource('CellNumber')

    $saved = $script:App.Settings.WpfQueues
    if ($saved -isnot [hashtable]) { $saved = @{} }
    $share = $saved.QueuesShare -as [double]
    $ratio = $saved.ErrorsRatio -as [double]
    $script:App.Queues = @{
        # Of the last good read; Table is what the grid shows of Rows
        Rows          = @()
        Table         = $null
        Total         = $null
        State         = $null
        LastRead      = $null
        Events        = @()
        # Queue the table of messages belongs to, and when to read them
        MessagesQueue = ''
        MessagesDue   = [datetime]::MaxValue
        # Heights (Set-QueuesHeight)
        QueuesShare   = if ($share -gt 0.05 -and $share -lt 0.95) { $share } else { 0.5 }
        ErrorsRatio   = if ($ratio -gt 0.05 -and $ratio -lt 5) { $ratio } else { 0.5 }
        # The choice of the operator; a low window opens with the errors closed all the same
        ErrorsWanted  = $saved.ErrorsShown -ne $false
        ErrorsShown   = $true
        Placed        = $false
    }

    $ui = $script:App.Ui.Queues
    $ui.BtnRefresh.Add_Click({ Update-QueuesTab })
    $ui.TxtFilter.Add_TextChanged({ Show-Queues })
    $ui.GridQueues.Add_SelectionChanged({ Select-ShownQueue })
    $ui.GridMessages.Add_SelectionChanged({ Set-QueuesButtons })
    foreach ($grid in $ui.GridQueues, $ui.GridMessages, $ui.GridErrors) {
        $grid.Add_PreviewMouseWheel({ param($s, $e) Move-ShellPage -Page $script:App.Ui.Queues.Page -Grid $s -Wheel $e })
        $grid.Add_PreviewMouseRightButtonDown({ param($s, $e) Select-GridRowAt -Grid $s -Source $e.OriginalSource })
    }

    foreach ($item in $ui.BtnRetryQueue, $ui.MnuRetryQueue) { $item.Add_Click({ Start-QueueAction -Action 'RetryQueue' -Verb 'Retry' }) }
    foreach ($item in $ui.BtnSuspendQueue, $ui.MnuSuspendQueue) { $item.Add_Click({ Start-QueueAction -Action 'SuspendQueue' -Verb 'Suspend' }) }
    foreach ($item in $ui.BtnResumeQueue, $ui.MnuResumeQueue) { $item.Add_Click({ Start-QueueAction -Action 'ResumeQueue' -Verb 'Resume' }) }
    # Resume is what Exchange does; the operator log keeps the action name it always had
    foreach ($item in $ui.BtnRetryMsg, $ui.MnuRetryMsg) { $item.Add_Click({ Start-MessageAction -Action 'RetryMessage' -Verb 'Resume' -ShownAs 'ResumeMessage' }) }
    foreach ($item in $ui.BtnSuspendMsg, $ui.MnuSuspendMsg) { $item.Add_Click({ Start-MessageAction -Action 'SuspendMessage' -Verb 'Suspend' }) }
    foreach ($item in $ui.BtnRemoveMsg, $ui.MnuRemoveMsg) {
        $item.Add_Click({ Start-MessageAction -Action 'RemoveMessage' -Verb 'Remove' -WithNDR ([bool]$script:App.Ui.Queues.ChkNdr.IsChecked) })
    }
    $ui.MnuCopyQueue.Add_Click({ Copy-GridValue -Grid $script:App.Ui.Queues.GridQueues -Column 'Identity' })
    $ui.MnuCopyMsg.Add_Click({ Copy-GridValue -Grid $script:App.Ui.Queues.GridMessages -Column 'MessageId' })

    $ui.MnuTrackMsg.Add_Click({
        $row = $script:App.Ui.Queues.GridMessages.SelectedItem
        if ($null -ne $row) { Open-RowTracking -Row $row -TimeColumn 'DateReceived' }
    })
    $ui.GridErrors.Add_MouseDoubleClick({
        param($s, $e)
        if ("$($e.ChangedButton)" -ne 'Left') { return }
        # Not the selected row: a double click on a header or below the rows means none
        $container = Get-GridRowAt -Grid $s -Source $e.OriginalSource
        # Not yet: the click goes on to focus the cell, and that would open this tab again
        if ($container) { Invoke-ShellLater -Argument $container.Item -Code { param($row) Open-RowTracking -Row $row -TimeColumn 'Timestamp' } }
    })

    $ui.BtnErrors.Add_Click({ Switch-RecentErrors })
    $ui.BtnRefreshErrors.Add_Click({ Update-RecentErrors })
    $ui.BtnExportErrors.Add_Click({ Export-ShownData -Data $script:App.Queues.Events -DefaultName 'errors' })
    foreach ($part in $ui.Page, $ui.HeadQueues, $ui.HeadMessages, $ui.HeadErrors) { $part.Add_SizeChanged({ Set-QueuesHeight }) }

    Add-ProblemMark -Button $ui.MarkQueues -Tab 'Queues' -Table 'Queues'
    Add-ProblemMark -Button $ui.MarkMessages -Tab 'Queues' -Table 'Messages'
    Add-ProblemMark -Button $ui.MarkErrors -Tab 'Queues' -Table 'Recent errors'
    Clear-QueuesTab -Text 'Not connected'
    Add-ShellTab -Title 'Queues' -Root $root -Actions @{
        Clear     = { param($text) Clear-QueuesTab -Text $text }
        Connected = { Update-Queues; Update-RecentErrors }
        Auto      = { Update-QueuesTab; Update-RecentErrors }
        Refresh   = { Update-QueuesTab; Update-RecentErrors }
        Tick      = { if ((Get-Date) -ge $script:App.Queues.MessagesDue) { Update-QueueMessages } }
        Export    = { Export-ShownData -Data $script:App.Queues.Rows -DefaultName 'queues' }
        Find      = { [void]$script:App.Ui.Queues.TxtFilter.Focus() }
        Reset     = { $script:App.Ui.Queues.TxtFilter.Text = '' }
        Save      = { param($settings) Save-QueuesLayout -Settings $settings }
    }
}

function Clear-QueuesTab {
    # Another server, or none: nothing on the tab is about it
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    $ui = $script:App.Ui.Queues
    $state = [PSCustomObject]@{ Text = $Text; Level = '' }
    $script:App.Queues.LastRead = $null
    foreach ($busy in $ui.LblQueuesBusy, $ui.LblErrorsBusy) { $busy.Visibility = 'Collapsed' }
    $ui.LblAction.Text = ''
    $ui.BoxAction.Visibility = 'Collapsed'
    Set-Queues -State $state
    Set-RecentErrors -State $state -Info $Text
}

# --- Queues ------------------------------------------------------------------

function Set-Queues {
    # What the last read brought, or no rows and the reason
    [CmdletBinding()]
    param([array]$Rows = @(), $Table, $Total, [Parameter(Mandatory)]$State)
    $q = $script:App.Queues
    $q.Rows = $Rows
    $q.Table = $Table
    $q.Total = $Total
    $q.State = $State
    Show-Queues
    Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State $State
}

function Show-Queues {
    # The rows that pass the filter, and the head that counts them
    [CmdletBinding()]
    param()
    $q = $script:App.Queues
    $ui = $script:App.Ui.Queues
    Set-GridTable -Grid $ui.GridQueues -Table $q.Table -Filter (ConvertTo-RowFilter -Text $ui.TxtFilter.Text)
    $ui.HeadQueues.DataContext = Get-TablePanelView -Title 'Queues' -Total $q.Total -Shown $ui.GridQueues.Items.Count -State $q.State
    Select-ShownQueue
}

function Update-QueuesTab {
    [CmdletBinding()]
    param()
    Update-Queues
    Update-QueueMessages
}

function Update-Queues {
    [CmdletBinding()]
    param()
    if (-not $script:AppState.Connected) {
        Set-ShellStatus 'Queues: connect to a server first'
        return
    }
    Set-ShellStatus 'Refreshing queues...'
    $busy = $script:App.Ui.Queues.LblQueuesBusy
    # When this one cannot start, an earlier read still runs and its answer still comes
    $was = $busy.Visibility
    $busy.Visibility = 'Visible'
    $scope = Get-ShellScope
    try {
        $null = Start-Request -Request (New-QueuesRequest @scope) -OnComplete {
            param($result)
            $script:App.Ui.Queues.LblQueuesBusy.Visibility = 'Collapsed'
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the read returned no data' }
                $rows = @($read.Queues)
                $script:App.Queues.LastRead = Get-Date
                $state = Get-QueueStateView -Errors $read.Errors -Count $rows.Count -At $script:App.Queues.LastRead
                Set-Queues -Rows $rows -Table $read.Table -Total $rows.Count -State $state
                Set-ShellReadStatus -Text $state.Status -Tab 'Queues' -Table 'Queues'
            } catch { Show-QueuesFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-QueuesFailure -Reason "$err"
        }
    } catch {
        Show-QueuesFailure -Reason "$_"
        $busy.Visibility = $was
    }
}

function Show-QueuesFailure {
    # Rows of an earlier read must not pass for the current state (N7)
    [CmdletBinding()]
    param([string]$Reason)
    $script:App.Ui.Queues.LblQueuesBusy.Visibility = 'Collapsed'
    $state = Get-QueuesUnavailableView -Reason $Reason -LastRead $script:App.Queues.LastRead
    Set-Queues -State $state
    Set-ShellReadStatus -Text $state.Status -Tab 'Queues' -Table 'Queues'
}

function Set-QueuesButtons {
    # Nothing selected, nothing to act on
    [CmdletBinding()]
    param()
    if ($script:App.FillingGrid) { return }
    $ui = $script:App.Ui.Queues
    $queue = $null -ne $ui.GridQueues.SelectedItem
    foreach ($item in $ui.BtnRetryQueue, $ui.BtnSuspendQueue, $ui.BtnResumeQueue, $ui.MnuRetryQueue, $ui.MnuSuspendQueue, $ui.MnuResumeQueue, $ui.MnuCopyQueue) { $item.IsEnabled = $queue }
    $count = $ui.GridMessages.SelectedItems.Count
    $message = $count -gt 0
    # One message: the search takes one Message-ID
    $ui.MnuTrackMsg.IsEnabled = $count -eq 1 -and [bool]"$($ui.GridMessages.SelectedItem['MessageId'])"
    $ui.LblPicked.Text = if ($message) { "$count selected" } else { '' }
    foreach ($item in $ui.BtnRetryMsg, $ui.BtnSuspendMsg, $ui.BtnRemoveMsg, $ui.MnuRetryMsg, $ui.MnuSuspendMsg, $ui.MnuRemoveMsg, $ui.MnuCopyMsg) { $item.IsEnabled = $message }
}

# --- Messages of the selected queue ------------------------------------------

function Select-ShownQueue {
    # The messages follow the selected queue. The read waits a moment: the arrow keys
    # pass many rows on their way
    [CmdletBinding()]
    param()
    if ($script:App.FillingGrid) { return }
    $row = $script:App.Ui.Queues.GridQueues.SelectedItem
    $identity = if ($null -ne $row) { "$($row['Identity'])" } else { '' }
    if ($identity -cne $script:App.Queues.MessagesQueue -or -not $identity) {
        $script:App.Queues.MessagesQueue = $identity
        $script:App.Queues.MessagesDue = if ($identity) { (Get-Date).AddMilliseconds(250) } else { [datetime]::MaxValue }
        # A read of the earlier queue may still run: its answer is not wanted any more
        $null = New-RequestStamp -Slot 'Messages'
        Set-QueueMessages -State ([PSCustomObject]@{ Text = $(if ($identity) { 'Reading...' } else { 'Select a queue' }); Level = '' })
    }
    Set-QueuesButtons
}

function Set-QueueMessages {
    [CmdletBinding()]
    param($Table, $Total, [Parameter(Mandatory)]$State)
    $ui = $script:App.Ui.Queues
    $queue = $script:App.Queues.MessagesQueue
    $ui.LblMessagesBusy.Visibility = 'Collapsed'
    Set-GridTable -Grid $ui.GridMessages -Table $Table
    $ui.HeadMessages.DataContext = Get-TablePanelView -Title $(if ($queue) { "Messages in $queue" } else { 'Messages' }) -Total $Total -State $State
    Set-ShellProblem -Tab 'Queues' -Table 'Messages' -State $State
    Set-QueuesButtons
}

function Update-QueueMessages {
    [CmdletBinding()]
    param()
    $script:App.Queues.MessagesDue = [datetime]::MaxValue
    $queue = $script:App.Queues.MessagesQueue
    if (-not $queue -or -not $script:AppState.Connected) { return }
    # The first read of a queue says so in the head already
    $busy = $script:App.Ui.Queues.LblMessagesBusy
    $was = $busy.Visibility
    if ($script:App.Ui.Queues.HeadMessages.DataContext.Info -cne 'Reading...') { $busy.Visibility = 'Visible' }
    try {
        # Only the answer for the selected queue gets here (slot, Select-ShownQueue)
        $null = Start-Request -Request (New-QueueMessagesRequest -Identity $queue) -OnComplete {
            param($result)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the read returned no data' }
                Set-QueueMessages -Table $read.Table -Total $read.Count -State (Get-MessageLimitView -Count $read.Count -ResultSize $read.ResultSize -Server (Get-MessagesServer))
                Set-ShellStatus "Messages: $($read.Count) loaded"
            } catch { Show-MessagesFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-MessagesFailure -Reason "$err"
        }
    } catch {
        Show-MessagesFailure -Reason "$_"
        $busy.Visibility = $was
    }
}

function Get-MessagesServer {
    # Server of the selected queue: 'EX1\5'. The read of its messages goes there
    [CmdletBinding()]
    param()
    if ($script:App.Queues.MessagesQueue -match '^([^\\]+)\\') { $Matches[1] } else { '' }
}

function Show-MessagesFailure {
    [CmdletBinding()]
    param([string]$Reason)
    Set-QueueMessages -State (Get-ReadFailureView -Label 'MESSAGES UNAVAILABLE' -Reason $Reason -Server (Get-MessagesServer))
    Set-ShellStatus "Message load error: $Reason"
}

function Open-RowTracking {
    # The message of a row, in the Message Tracking tab
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Row, [Parameter(Mandatory)][string]$TimeColumn)
    $id = "$($Row['MessageId'])"
    if (-not $id) { Set-ShellStatus 'Message Tracking: this row has no Message-ID'; return }
    Show-TrackedMessage -MessageId $id -Time $Row[$TimeColumn]
}

# --- Actions -----------------------------------------------------------------

function Start-QueueAction {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Action, [Parameter(Mandatory)][string]$Verb)

    $row = $script:App.Ui.Queues.GridQueues.SelectedItem
    if ($null -eq $row) { Set-ShellStatus "$Verb queue: select a queue first"; return }
    $stamp = New-RequestStamp
    $identity = "$($row['Identity'])"
    $question = Format-QueueActionPrompt -Verb $Verb -Identity $identity -NextHop "$($row['NextHopDomain'])" -Status "$($row['Status'])" -MessageCount "$($row['MessageCount'])" -ReadAt $script:App.Queues.LastRead -ConnectedTo $stamp.Server
    Invoke-QueuesAction -Request (New-QueueActionRequest -Action $Action -Identity $identity) -Stamp $stamp -What "$Verb queue '$identity'" -Question $question
}

function Start-MessageAction {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Action, [Parameter(Mandatory)][string]$Verb, [bool]$WithNDR, [string]$ShownAs)

    $messages = @(foreach ($row in Get-SelectedRow -Grid $script:App.Ui.Queues.GridMessages) {
        [PSCustomObject]@{ Identity = "$($row['Identity'])"; FromAddress = "$($row['FromAddress'])"; Subject = "$($row['Subject'])" }
    })
    if ($messages.Count -eq 0) { Set-ShellStatus "$Verb messages: select messages first"; return }
    $stamp = New-RequestStamp
    $question = Format-MessageActionPrompt -Verb $Verb -Messages $messages -WithNDR:$WithNDR -Queue $script:App.Queues.MessagesQueue -ConnectedTo $stamp.Server
    $request = New-MessageActionRequest -Action $Action -Identity @($messages | ForEach-Object { $_.Identity }) -WithNDR $WithNDR -ShownAs $ShownAs
    Invoke-QueuesAction -Request $request -Stamp $stamp -What "$Verb $($messages.Count) message(s)" -Question $question -Danger:($Action -eq 'RemoveMessage')
}

function Invoke-QueuesAction {
    # Ask, then run the request as it was made at the click
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Request, [Parameter(Mandatory)][hashtable]$Stamp,
        [Parameter(Mandatory)][string]$What, [Parameter(Mandatory)][string]$Question, [switch]$Danger
    )

    if (-not (Confirm-Action -Text $Question -Danger:$Danger)) { return }
    # Jobs finish while the question is open: a Connect or Disconnect may have changed
    # the connection, and the action was confirmed for the earlier one (S3)
    $reason = Get-StaleReason -Stamp $Stamp
    if ($reason) {
        Set-ShellStatus "$What not done: $reason"
        Show-Message -Text "$What not done: $reason" -Title 'Connection changed' -Icon Warning
        return
    }
    # The outcome of the action before must not be taken for this one
    Show-ActionState -Text "${What}: running..."
    try {
        $null = Start-Request -Request $Request -Stamp $Stamp -State $Request.State -OnComplete {
            param($result, $state)
            Complete-ShownAction -View (Complete-QueueAction -State $state -Result @($result)) -Stamp $state.Stamp
        } -OnError {
            param($err, $state)
            Complete-ShownAction -View (Complete-QueueAction -State $state -Failed -Reason "$err") -Stamp $state.Stamp
        }
    } catch {
        # Start-Request has written the operator log
        Complete-ShownAction -View ([PSCustomObject]@{ Status = "$What not started: $_"; Level = 'Error' }) -Stamp $Stamp
    }
}

function Show-ActionState {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [string]$Level = '')
    $ui = $script:App.Ui.Queues
    $ui.LblAction.Text = ConvertTo-ShellLine "$(Get-Date -Format 'HH:mm:ss') $Text"
    $ui.LblAction.Tag = $Level
    $ui.BoxAction.Visibility = 'Visible'
}

function Complete-ShownAction {
    # The outcome stays on the tab: the status line is overwritten by the reads that follow
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View, [Parameter(Mandatory)][hashtable]$Stamp)
    # The tab shows another server by now, or none
    if (Test-ShownServer -Stamp $Stamp) {
        Show-ActionState -Text $View.Status -Level $View.Level
        # Also after a failure: a part of it may have been done
        Update-QueuesTab
    } elseif ($View.Level -ne 'Ok') {
        # The status line is overwritten within seconds by the reads of the new server
        Show-Message -Text "On $($Stamp.Server): $($View.Status)" -Title 'Action on the earlier server' -Icon Warning
    }
    Set-ShellStatus $View.Status
}

# --- Recent errors -----------------------------------------------------------

function Set-RecentErrors {
    [CmdletBinding()]
    param([array]$Events = @(), $Table, $Total, [Parameter(Mandatory)]$State, [string]$Info)
    $ui = $script:App.Ui.Queues
    $script:App.Queues.Events = $Events
    Set-GridTable -Grid $ui.GridErrors -Table $Table
    $ui.HeadErrors.DataContext = Get-TablePanelView -Title 'Recent errors' -Total $Total -State $State -Info $Info
    Set-ShellProblem -Tab 'Queues' -Table 'Recent errors' -State $State
}

function Update-RecentErrors {
    [CmdletBinding()]
    param()
    if (-not $script:AppState.Connected) {
        Set-ShellStatus 'Recent errors: connect to a server first'
        return
    }
    $busy = $script:App.Ui.Queues.LblErrorsBusy
    $was = $busy.Visibility
    $busy.Visibility = 'Visible'
    $scope = Get-ShellScope
    try {
        $null = Start-Request -Request (New-RecentErrorsRequest @scope) -OnComplete {
            param($result)
            $script:App.Ui.Queues.LblErrorsBusy.Visibility = 'Collapsed'
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the read returned no data' }
                $events = @($read.Events)
                $view = Get-ErrorSummaryView -Read $read
                $state = [PSCustomObject]@{ Text = "$($view.Missing)"; Level = $(if ($view.Warn) { 'Error' } else { '' }); At = Get-Date; Problems = @(Get-ReadProblem -Errors $read.Errors -LimitedServers $read.LimitedServers -ResultSize $read.ResultSize) }
                Set-RecentErrors -Events $events -Table $read.Table -Total $events.Count -State $state -Info "$($view.Counts) | As of $(Get-Date -Format 'HH:mm:ss')"
                Set-ShellReadStatus -Text "Errors: $($events.Count) loaded" -Tab 'Queues' -Table 'Recent errors'
            } catch { Show-RecentErrorsFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-RecentErrorsFailure -Reason "$err"
        }
    } catch {
        Show-RecentErrorsFailure -Reason "$_"
        $busy.Visibility = $was
    }
}

function Show-RecentErrorsFailure {
    # Zero counts would read as 'no errors' (B4)
    [CmdletBinding()]
    param([string]$Reason)
    $script:App.Ui.Queues.LblErrorsBusy.Visibility = 'Collapsed'
    $state = Get-ReadFailureView -Label 'ERRORS UNAVAILABLE' -Reason $Reason
    Set-RecentErrors -State $state
    Set-ShellReadStatus -Text "Recent errors not read at $($state.At.ToString('HH:mm:ss'))" -Tab 'Queues' -Table 'Recent errors'
}

# --- Heights -----------------------------------------------------------------

function Set-QueuesHeight {
    # Every table keeps its header and three rows. When that does not fit, the page
    # scrolls; the height is set here because inside a scrolling page a table would
    # otherwise become as high as all its rows (docs/gui-wpf.md, 3.3).
    [CmdletBinding()]
    param()
    $q = $script:App.Queues
    $ui = $script:App.Ui.Queues
    if ($ui.Page.ActualHeight -le 0) { return }
    if (-not $q.Placed) {
        $q.Placed = $true
        $q.ErrorsShown = $q.ErrorsWanted -and $script:App.Window.ActualHeight -ge 800
        Show-QueuesRows
    }
    # Header 30, three rows of 28, a horizontal scroll bar, the frame
    $table = 30 + 3 * 28 + 18 + 4
    $ui.RowQueues.MinHeight = $ui.HeadQueues.ActualHeight + $table
    $ui.RowMessages.MinHeight = $ui.HeadMessages.ActualHeight + $table
    $ui.RowErrors.MinHeight = $ui.HeadErrors.ActualHeight + $(if ($q.ErrorsShown) { $table } else { 2 })
    $need = $ui.RowQueues.MinHeight + $ui.RowMessages.MinHeight + $ui.RowErrors.MinHeight + 16
    # One less than the page: at 125% the height is rounded up to a whole pixel, and the page showed a dead scroll bar
    $ui.Panels.Height = [math]::Max([math]::Floor($ui.Page.ActualHeight) - 1, $need)
}

function Show-QueuesRows {
    # Heights of the three panels from the shares of the state
    [CmdletBinding()]
    param()
    $q = $script:App.Queues
    $ui = $script:App.Ui.Queues
    $ui.RowQueues.Height = New-Object System.Windows.GridLength $q.QueuesShare, 'Star'
    $ui.RowMessages.Height = New-Object System.Windows.GridLength (1 - $q.QueuesShare), 'Star'
    $ui.RowErrors.Height = if ($q.ErrorsShown) { New-Object System.Windows.GridLength $q.ErrorsRatio, 'Star' } else { [System.Windows.GridLength]::Auto }
    foreach ($part in $ui.GridErrors, $ui.SplitErrors) { $part.Visibility = if ($q.ErrorsShown) { 'Visible' } else { 'Collapsed' } }
    $ui.BtnErrors.Content = if ($q.ErrorsShown) { 'Hide' } else { 'Show' }
}

function Read-QueuesRows {
    # The splitters may have been moved
    [CmdletBinding()]
    param()
    $q = $script:App.Queues
    $ui = $script:App.Ui.Queues
    $both = $ui.RowQueues.ActualHeight + $ui.RowMessages.ActualHeight
    if (-not $q.Placed -or $both -le 0) { return }
    $q.QueuesShare = $ui.RowQueues.ActualHeight / $both
    if ($q.ErrorsShown) { $q.ErrorsRatio = $ui.RowErrors.ActualHeight / $both }
}

function Switch-RecentErrors {
    [CmdletBinding()]
    param()
    Read-QueuesRows
    $script:App.Queues.ErrorsShown = $script:App.Queues.ErrorsWanted = -not $script:App.Queues.ErrorsShown
    Show-QueuesRows
    Set-QueuesHeight
}

function Save-QueuesLayout {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Settings)
    Read-QueuesRows
    $q = $script:App.Queues
    $Settings.WpfQueues = @{ QueuesShare = [math]::Round($q.QueuesShare, 3); ErrorsRatio = [math]::Round($q.ErrorsRatio, 3); ErrorsShown = [bool]$q.ErrorsWanted }
}
