<#
.SYNOPSIS
    Message Tracking tab: the search, its events, the highlight of one message, message
    path, cross-server trace and export.
.DESCRIPTION
    The search reads the fields once, at the click; the head of the table says which
    search its rows answer. Follow (gui/Follow.ps1) shows new events as they are logged,
    with the filters of the search. Highlight, path and trace are about the message of the first
    selected row.
.NOTES
    Version: 0.11.0
#>

function Initialize-TrackingTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Tracking.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Tracking = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    Add-CellTip -Style $root.FindResource('CellNumber')

    $ui = $script:App.Ui.Tracking
    $script:App.Tracking = @{
        # Of the last good search, or of Follow; RowIndex of the table minus Offset is the
        # place in Events
        Events         = @()
        Offset         = 0
        Follow         = $null
        # The rows are those of Follow, also after its end
        Followed       = $false
        Table          = $null
        # Which search they answer and what is missing from it
        Info           = ''
        Missing        = ''
        # Highlighted rows and their message
        Marked         = @()
        MarkedId       = ''
        # End is fixed as soon as the operator edits it; the code fills the field too
        EndFixed       = $false
        SettingEnd     = $false
        SettingDate    = $false
        SettingColumns = $false
        DefaultColumns = @($ui.GridTracking.Columns | Where-Object { "$($_.Visibility)" -eq 'Visible' } | ForEach-Object { "$($_.Header)" })
    }

    $script:App.Tracking.Follow = Add-Follow -Name 'Message Tracking' -Grid $ui.GridTracking -Toggle $ui.ChkFollow -Button $ui.BtnNew -Actions @{
        Request = { param($f) $scope = $f.Asked.Scope; New-TrackingFollowRequest -Search $f.Asked.Search -Begin $f.Asked.Begin -Position $f.Position @scope }
        Ended   = { param($f) Get-TrackingFollowEnd }
        Reset   = { param($f) Reset-TrackingFollow }
        Prepare = { param($f, $read) if (-not $f.Table) { Set-TrackingFollowTable } }
        Added   = { param($f) Update-TrackingMark }
        Show    = { param($f, $state) Show-TrackingFollow -State $state }
        Failed  = { param($f, $reason) Show-TrackingFailure -Reason $reason }
    }

    Add-ProblemMark -Button $ui.MarkResults -Tab 'Message Tracking' -Table 'Results'
    foreach ($name in Get-TrackingEventName) { [void]$ui.CmbEvent.Items.Add($name) }
    $ui.CmbEvent.SelectedIndex = 0
    $ui.TxtStart.Text = Format-TrackingTime (Get-Date).AddDays(-1)
    Reset-TrackingEnd

    $ui.BtnSearch.Add_Click({ Start-TrackingSearch })
    $ui.ChkFollow.Add_Checked({ Switch-TrackingFollow })
    $ui.ChkFollow.Add_Unchecked({ Switch-TrackingFollow })
    $ui.BtnNew.Add_Click({ Resume-Follow -Follow $script:App.Tracking.Follow })
    foreach ($field in $ui.TxtMessageId, $ui.TxtSender, $ui.TxtRecipient, $ui.TxtSubject, $ui.TxtStart, $ui.TxtEnd) {
        $field.Add_KeyDown({ param($s, $e) if ("$($e.Key)" -eq 'Return') { $e.Handled = $true; if (-not $e.IsRepeat) { Start-TrackingSearch } } })
    }
    $ui.TxtStart.Add_TextChanged({ Show-TrackingEnd })
    $ui.TxtEnd.Add_TextChanged({
        if ($script:App.Tracking.SettingEnd) { return }
        $script:App.Tracking.EndFixed = $true
        Show-TrackingEnd
    })
    $ui.BtnNow.Add_Click({ Reset-TrackingEnd })
    $ui.PopStart.Add_Opened({ Show-PickedDate -Calendar $script:App.Ui.Tracking.CalStart -Text $script:App.Ui.Tracking.TxtStart.Text })
    $ui.PopEnd.Add_Opened({ Show-PickedDate -Calendar $script:App.Ui.Tracking.CalEnd -Text $script:App.Ui.Tracking.TxtEnd.Text })
    $ui.CalStart.Add_SelectedDatesChanged({ Set-PickedDate -Calendar $script:App.Ui.Tracking.CalStart -Field $script:App.Ui.Tracking.TxtStart -Popup $script:App.Ui.Tracking.PopStart })
    $ui.CalEnd.Add_SelectedDatesChanged({ Set-PickedDate -Calendar $script:App.Ui.Tracking.CalEnd -Field $script:App.Ui.Tracking.TxtEnd -Popup $script:App.Ui.Tracking.PopEnd })

    $ui.GridTracking.Add_SelectionChanged({ Select-ShownEvent })
    $ui.GridTracking.Add_PreviewMouseRightButtonDown({ param($s, $e) Select-GridRowAt -Grid $s -Source $e.OriginalSource })
    foreach ($item in $ui.BtnPath, $ui.MnuPath) { $item.Add_Click({ Show-MessagePath }) }
    $ui.BtnTrace.Add_Click({ Start-CrossTrace })
    $ui.MnuCopyId.Add_Click({ Copy-GridValue -Grid $script:App.Ui.Tracking.GridTracking -Column 'MessageId' })
    $ui.MnuCopySender.Add_Click({ Copy-GridValue -Grid $script:App.Ui.Tracking.GridTracking -Column 'Sender' })
    $ui.MnuExport.Add_Click({ Export-ShownData -Data (Get-PickedEvent) -DefaultName 'tracking-selected' })
    $ui.BtnExport.Add_Click({ Export-ShownData -Data $script:App.Tracking.Events -DefaultName 'tracking' })
    $ui.BtnCsv.Add_Click({ Export-TrackingColumns })

    foreach ($column in $ui.GridTracking.Columns) { [void]$ui.LstColumns.Items.Add("$($column.Header)") }
    Select-TrackingColumn -Name $script:App.Tracking.DefaultColumns
    $ui.LstColumns.Add_SelectionChanged({ Show-TrackingColumns })
    $ui.BtnColumnsAll.Add_Click({ Select-TrackingColumn -Name @($script:App.Ui.Tracking.LstColumns.Items) })
    $ui.BtnColumnsNone.Add_Click({ Select-TrackingColumn })
    $ui.BtnColumnsDefault.Add_Click({ Select-TrackingColumn -Name $script:App.Tracking.DefaultColumns })

    Clear-TrackingTab -Text 'Not connected'
    Add-ShellTab -Title 'Message Tracking' -Root $root -Actions @{
        Clear   = { param($text) Clear-TrackingTab -Text $text }
        Refresh = { Start-TrackingSearch }
        Export  = { Export-ShownData -Data $script:App.Tracking.Events -DefaultName 'tracking' }
        Find    = { [void]$script:App.Ui.Tracking.TxtMessageId.Focus() }
        Reset   = { Reset-TrackingFields }
        Tick    = { Update-Follow -Follow $script:App.Tracking.Follow }
    }
}

function Clear-TrackingTab {
    # Another server, or none. The fields are the question of the operator: they stay
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    Stop-Follow -Follow $script:App.Tracking.Follow -Reason 'the connection was changed' -Forget
    Set-TrackingRows -State ([PSCustomObject]@{ Text = $Text; Level = '' })
}

# --- Fields ------------------------------------------------------------------

function Reset-TrackingFields {
    # Escape closes what is open, and only then empties the fields
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Tracking
    $open = @($ui.PopStart, $ui.PopEnd, $ui.PopColumns | Where-Object { $_.IsOpen })
    if ($open) { $open[0].IsOpen = $false; return }
    if ($ui.CmbEvent.IsDropDownOpen) { $ui.CmbEvent.IsDropDownOpen = $false; return }
    foreach ($field in $ui.TxtMessageId, $ui.TxtSender, $ui.TxtRecipient, $ui.TxtSubject) { $field.Text = '' }
}

function Reset-TrackingEnd {
    # End follows the clock (N1)
    [CmdletBinding()]
    param([datetime]$Now = (Get-Date))
    $t = $script:App.Tracking
    $t.EndFixed = $false
    $t.SettingEnd = $true
    try { $script:App.Ui.Tracking.TxtEnd.Text = Format-TrackingTime $Now } finally { $t.SettingEnd = $false }
    Show-TrackingEnd
}

function Show-TrackingEnd {
    # Whether End follows the clock, or what is wrong with the period
    [CmdletBinding()]
    param([string]$Wrong)
    $ui = $script:App.Ui.Tracking
    $view = Get-TrackingEndView -UserSet $script:App.Tracking.EndFixed
    $ui.LblPeriod.Text = if ($Wrong) { $Wrong } else { $view.Text }
    $ui.LblPeriod.Tag = if ($Wrong) { 'Error' } elseif ($view.Fixed) { 'Warning' } else { '' }
    $ui.BtnNow.IsEnabled = $view.Fixed
}

function Show-PickedDate {
    # The calendar opens at the date of the field
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Calendar, [string]$Text)
    $time = ConvertTo-TrackingTime $Text
    if (-not $time) { $time = Get-Date }
    $script:App.Tracking.SettingDate = $true
    try {
        $Calendar.SelectedDate = $time.Date
        $Calendar.DisplayDate = $time.Date
    } finally { $script:App.Tracking.SettingDate = $false }
}

function Set-PickedDate {
    # The chosen day; the time of the field stays
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Calendar, [Parameter(Mandatory)]$Field, [Parameter(Mandatory)]$Popup)
    if ($script:App.Tracking.SettingDate -or -not $Calendar.SelectedDate) { return }
    $time = ConvertTo-TrackingTime $Field.Text
    $at = if ($time) { $time.TimeOfDay } else { [timespan]::Zero }
    $Field.Text = Format-TrackingTime ($Calendar.SelectedDate.Date + $at)
    # A calendar keeps the mouse after a click: the next one anywhere would be lost
    Clear-MouseCapture
    $Popup.IsOpen = $false
}

# --- Search ------------------------------------------------------------------

function Start-TrackingSearch {
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Tracking
    if (-not $script:AppState.Connected) {
        Set-ShellStatus 'Message Tracking: connect to a server first'
        return
    }
    $period = Read-TrackingPeriod -Start $ui.TxtStart.Text -End $ui.TxtEnd.Text -EndFixed $script:App.Tracking.EndFixed
    if ($period.Error) {
        Show-TrackingEnd -Wrong $period.Error
        Set-ShellStatus "Not searched: $($period.Error)"
        return
    }
    if ($script:App.Tracking.EndFixed) { Show-TrackingEnd } else { Reset-TrackingEnd -Now $period.End }
    $follow = $script:App.Tracking.Follow
    if ($follow.On) {
        $reason = Get-TrackingFollowEnd
        # The same period with the filters of now
        if (-not $reason) { Start-TrackingFollow -Begin $follow.Asked.Begin; return }
        Stop-Follow -Follow $follow -Reason $reason
    }
    Set-ShellStatus 'Searching message tracking logs...'
    # When this one cannot start, an earlier search still runs and its answer still comes
    $was = $ui.LblBusy.Visibility
    $ui.LblBusy.Visibility = 'Visible'
    $scope = Get-ShellScope
    try {
        $request = New-MessageTrackingRequest -Start $period.Start -End $period.End -MessageId $ui.TxtMessageId.Text -Sender $ui.TxtSender.Text -Recipient $ui.TxtRecipient.Text -Subject $ui.TxtSubject.Text -EventId "$($ui.CmbEvent.SelectedItem)" @scope
        $null = Start-Request -Request $request -State @{ Search = $request.Parameters.Params } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the read returned no data' }
                $view = Get-TrackingResultView -Read $read
                Set-TrackingRows -Events @($read.Events) -Table $read.Table -Total @($read.Events).Count -Info (Format-TrackingSearch -Search $state.Search) -State ([PSCustomObject]@{ Text = "$($view.Missing)"; Level = $view.Level; At = $view.At; Problems = $view.Problems })
                Set-ShellStatus "Tracking: $(@("$(@($read.Events).Count) results", $view.Missing | Where-Object { $_ }) -join ' | ')"
            } catch { Show-TrackingFailure -Reason "$_" }
        } -OnError {
            param($err)
            Show-TrackingFailure -Reason "$err"
        }
    } catch {
        Show-TrackingFailure -Reason "$_"
        $ui.LblBusy.Visibility = $was
    }
}

function Set-TrackingRows {
    # What the last search brought, or no rows and the reason
    [CmdletBinding()]
    param([array]$Events = @(), $Table, $Total, [Parameter(Mandatory)]$State, [string]$Info)
    $ui = $script:App.Ui.Tracking
    $t = $script:App.Tracking
    $t.Events = $Events
    $t.Offset = 0
    $t.Followed = $false
    $t.Table = $Table
    $t.Info = $Info
    $t.Missing = $State.Text
    $t.Marked = @()
    $t.MarkedId = ''
    $ui.LblBusy.Visibility = 'Collapsed'
    Set-GridTable -Grid $ui.GridTracking -Table $Table
    $ui.HeadResults.DataContext = Get-TablePanelView -Title 'Results' -Total $Total -State $State -Info $Info
    Set-ShellProblem -Tab 'Message Tracking' -Table 'Results' -State $State
    Select-ShownEvent
}

function Show-TrackingFailure {
    # Rows of an earlier search would pass for the answer to this one (S5)
    [CmdletBinding()]
    param([string]$Reason)
    Set-TrackingRows -State (Get-ReadFailureView -Label 'SEARCH FAILED' -Reason $Reason)
    Set-ShellStatus "Tracking error: $Reason"
}

function Show-TrackedMessage {
    <#
    .SYNOPSIS
        Search for one message of another tab. Nothing entered before may narrow it:
        the other filters are emptied and the period surely covers the message.
    .PARAMETER Time
        When the message was received or the event happened, as far as known.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$MessageId, $Time)
    $ui = $script:App.Ui.Tracking
    Stop-Follow -Follow $script:App.Tracking.Follow -Reason 'one message was asked for'
    foreach ($field in $ui.TxtSender, $ui.TxtRecipient, $ui.TxtSubject) { $field.Text = '' }
    $ui.CmbEvent.SelectedIndex = 0
    $ui.TxtMessageId.Text = $MessageId
    $ui.TxtStart.Text = Format-TrackingTime (Get-MessageSearchStart -Time $Time)
    Reset-TrackingEnd
    # Rows of another search under this Message-ID would be taken for its events
    Set-TrackingRows -State ([PSCustomObject]@{ Text = ''; Level = '' })
    Show-ShellTab -Title 'Message Tracking'
    Start-TrackingSearch
}

# --- Follow ------------------------------------------------------------------

function Switch-TrackingFollow {
    # The switch was changed, not only by a click: a screen reader sets it without one. What
    # Show-FollowControl sets is the state already
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Tracking
    $f = $script:App.Tracking.Follow
    if ([bool]$ui.ChkFollow.IsChecked -eq $f.On) { return }
    if ($f.On) { Stop-Follow -Follow $f; return }
    $wrong = ''
    if (-not $script:AppState.Connected) { $wrong = 'connect to a server first' }
    else {
        # It goes on with the clock, whatever End was fixed to
        Reset-TrackingEnd
        $period = Read-TrackingPeriod -Start $ui.TxtStart.Text
        if ($period.Error) { $wrong = $period.Error; Show-TrackingEnd -Wrong $wrong }
    }
    if ($wrong) {
        Set-ShellStatus "Message Tracking, not followed: $wrong"
        Show-FollowControl -Follow $f
        return
    }
    $begin = $period.End - $script:FollowBack
    Start-TrackingFollow -Begin $(if ($period.Start -gt $begin) { $period.Start } else { $begin })
}

function Start-TrackingFollow {
    [CmdletBinding()]
    param([Parameter(Mandatory)][datetime]$Begin)
    $ui = $script:App.Ui.Tracking
    $scope = Get-ShellScope
    $search = New-TrackingSearchParams -Start $Begin -End $Begin -MessageId $ui.TxtMessageId.Text -Sender $ui.TxtSender.Text -Recipient $ui.TxtRecipient.Text -Subject $ui.TxtSubject.Text -EventId "$($ui.CmbEvent.SelectedItem)"
    foreach ($name in 'Start', 'End') { $search.Remove($name) }
    Start-Follow -Follow $script:App.Tracking.Follow -Asked @{ Search = $search; Scope = $scope; ScopeName = "$($script:App.Ui.Shell.CmbScope.SelectedItem)"; Begin = $Begin }
}

function Get-TrackingFollowEnd {
    # The filters are no reason: the next Search hands them to Follow
    [CmdletBinding()]
    param()
    if ("$($script:App.Ui.Shell.CmbScope.SelectedItem)" -cne $script:App.Tracking.Follow.Asked.ScopeName) { 'the scope was changed' }
    elseif ($script:App.Tracking.EndFixed) { 'End was fixed' }
}

function Reset-TrackingFollow {
    # Rows of an earlier search would pass for followed ones
    [CmdletBinding()]
    param()
    Set-TrackingRows -State ([PSCustomObject]@{ Text = ''; Level = '' })
    $script:App.Tracking.Followed = $true
}

function Set-TrackingFollowTable {
    [CmdletBinding()]
    param()
    $t = $script:App.Tracking
    $t.Follow.Table = New-TrackingFollowTable
    $t.Table = $t.Follow.Table
    $t.Events = $t.Follow.Rows
    Set-GridTable -Grid $script:App.Ui.Tracking.GridTracking -Table $t.Table
}

function Update-TrackingMark {
    # The highlight also for new events of the marked message; rows cut off are no rows any more
    [CmdletBinding()]
    param()
    $t = $script:App.Tracking
    $t.Offset = $t.Follow.Offset
    $id = Get-PickedMessageId
    if ($id -and $id -eq $t.MarkedId) {
        $t.Marked = @(Get-MessageRow -MessageId $id)
        foreach ($row in $t.Marked) { if (-not $row['SameMessage']) { $row['SameMessage'] = $true } }
    }
    Select-ShownEvent
}

function Show-TrackingFollow {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$State)
    $ui = $script:App.Ui.Tracking
    $t = $script:App.Tracking
    $f = $t.Follow
    if (-not $t.Followed) { return }
    # Leave the field alone while Follow is off: End may have been fixed just now
    if ($f.On -and -not $t.EndFixed) { Reset-TrackingEnd }
    $search = $f.Asked.Search + @{ Start = $f.Asked.Begin; End = $(if ($f.AsOf) { $f.AsOf } else { Get-Date }); Server = $f.Asked.Scope.Server }
    # The time of the answer stands in the first part already
    $t.Info = "$(Get-FollowInfo -Follow $f) | $((Format-TrackingSearch -Search $search -At $search.End) -replace ', as of [\d:]+')"
    $t.Missing = $State.Text
    $ui.LblBusy.Visibility = if ($f.On -and -not $f.AsOf -and -not $f.Reason) { 'Visible' } else { 'Collapsed' }
    $ui.HeadResults.DataContext = Get-TablePanelView -Title 'Results' -Total $(if ($f.Table) { $f.Rows.Count }) -State $State -Info $t.Info
    Set-ShellProblem -Tab 'Message Tracking' -Table 'Results' -State $State
}

# --- Selected events ---------------------------------------------------------

function Get-PickedMessageId {
    # Message of the first selected row
    [CmdletBinding()]
    param()
    $row = $script:App.Ui.Tracking.GridTracking.SelectedItem
    if ($null -ne $row) { "$($row['MessageId'])" } else { '' }
}

function Get-MessageRow {
    # Rows of the table with the events of one message
    [CmdletBinding()]
    param([string]$MessageId)
    if (-not $MessageId -or $null -eq $script:App.Tracking.Table) { return }
    $script:App.Tracking.Table.Select("MessageId = '$($MessageId -replace "'", "''")'")
}

function Get-PickedEvent {
    # The events themselves, not their rows: a status has its whole text there
    [CmdletBinding()]
    param()
    foreach ($row in Get-SelectedRow -Grid $script:App.Ui.Tracking.GridTracking) { $script:App.Tracking.Events[$row['RowIndex'] - $script:App.Tracking.Offset] }
}

function Select-ShownEvent {
    # The highlight and the buttons follow the selection
    [CmdletBinding()]
    param()
    if ($script:App.FillingGrid) { return }
    $ui = $script:App.Ui.Tracking
    $t = $script:App.Tracking
    $id = Get-PickedMessageId
    if ($id -ne $t.MarkedId) {
        foreach ($row in $t.Marked) { if ("$($row.RowState)" -ne 'Detached') { $row['SameMessage'] = $false } }
        $t.MarkedId = $id
        $t.Marked = @(Get-MessageRow -MessageId $id)
        foreach ($row in $t.Marked) { $row['SameMessage'] = $true }
    }
    $count = $ui.GridTracking.SelectedItems.Count
    $ui.LblPicked.Text = if ($count -gt 0) { "$count selected" } else { '' }
    foreach ($item in $ui.BtnPath, $ui.BtnTrace, $ui.MnuPath, $ui.MnuCopyId) { $item.IsEnabled = [bool]$id }
    foreach ($item in $ui.MnuCopySender, $ui.MnuExport) { $item.IsEnabled = $count -gt 0 }
}

function Show-MessagePath {
    [CmdletBinding()]
    param()
    $id = Get-PickedMessageId
    if (-not $id) { Set-ShellStatus 'Select a row in the results first'; return }
    try {
        $events = @(foreach ($row in Get-MessageRow -MessageId $id) { $script:App.Tracking.Events[$row['RowIndex'] - $script:App.Tracking.Offset] })
        # The window may stay when the table has long shown another search
        $about = @("From the search $($script:App.Tracking.Info)")
        if ($script:App.Tracking.Missing) { $about += $script:App.Tracking.Missing }
        Show-ResultWindow -Title "Message Path: $id" -Text (($about -join "`r`n") + "`r`n`r`n" + (Format-MessagePath -MessageId $id -Events $events))
    } catch { Set-ShellStatus "Path error: $_" }
}

function Start-CrossTrace {
    [CmdletBinding()]
    param()
    $id = Get-PickedMessageId
    if (-not $id) { Set-ShellStatus 'Select a row in the results first'; return }
    $scope = Get-ShellScope
    $servers = @(Get-TraceServer -Scope $scope)
    if ($servers.Count -eq 0) { Set-ShellStatus 'Cross-server trace: connect to a server first'; return }
    Set-ShellStatus "Cross-server trace for $id..."
    $about = @{ Title = "Cross-Server Trace: $id (servers: $($servers -join ', '))"; ScopeError = $scope.ScopeError }
    try {
        $request = New-CrossTraceRequest -MessageId $id -Server $servers
        # Traces of two messages stand side by side: the second does not replace the first
        $request.Slot = $request.Name
        $null = Start-Request -Request $request -State $about -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read) { throw 'the trace returned no data' }
                $view = Get-CrossTraceView -Rows @($read.Rows) -ScopeError $state.ScopeError
                $view.Text = "As of $((Get-Date).ToString('HH:mm:ss')): $($view.Text)"
                Show-CrossTrace -Title $state.Title -Table $read.Table -View $view
            } catch { Show-CrossTrace -Title $state.Title -View (Get-ReadFailureView -Label 'TRACE FAILED' -Reason "$_") }
        } -OnError {
            param($err, $state)
            Show-CrossTrace -Title $state.Title -View (Get-ReadFailureView -Label 'TRACE FAILED' -Reason "$err")
        }
    } catch { Show-CrossTrace -Title $about.Title -View (Get-ReadFailureView -Label 'TRACE FAILED' -Reason "$_") }
}

function Show-CrossTrace {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Title, $Table, [Parameter(Mandatory)]$View)
    Set-ShellStatus "Cross-server trace: $($View.Text)"
    Show-ResultWindow -Title $Title -Table $Table -State $View
}

# --- Columns and export ------------------------------------------------------

function Select-TrackingColumn {
    # Tick these columns in the list and show them
    [CmdletBinding()]
    param([string[]]$Name = @())
    $list = $script:App.Ui.Tracking.LstColumns
    $script:App.Tracking.SettingColumns = $true
    try {
        $list.SelectedItems.Clear()
        foreach ($item in @($list.Items)) { if ($Name -contains $item) { [void]$list.SelectedItems.Add($item) } }
    } finally { $script:App.Tracking.SettingColumns = $false }
    Show-TrackingColumns
}

function Show-TrackingColumns {
    [CmdletBinding()]
    param()
    if ($script:App.Tracking.SettingColumns) { return }
    $ui = $script:App.Ui.Tracking
    $shown = @($ui.LstColumns.SelectedItems)
    foreach ($column in $ui.GridTracking.Columns) { $column.Visibility = if ($shown -contains "$($column.Header)") { 'Visible' } else { 'Collapsed' } }
}

function Export-TrackingColumns {
    # Every event, with the columns of the table in their order on the screen
    [CmdletBinding()]
    param()
    $columns = @($script:App.Ui.Tracking.GridTracking.Columns | Where-Object { "$($_.Visibility)" -eq 'Visible' } | Sort-Object DisplayIndex | ForEach-Object { "$($_.Header)" })
    if ($columns.Count -eq 0) {
        Show-Message -Text 'No column is shown: choose the columns to export.' -Title 'Export'
        return
    }
    Export-ShownData -Data $script:App.Tracking.Events -DefaultName 'tracking' -Columns $columns
}
