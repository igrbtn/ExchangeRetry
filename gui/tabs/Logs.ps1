<#
.SYNOPSIS
    Logs tab: protocol logs, connectivity logs and a text search in any transport log, and
    protocol logging of the connectors on and off.
.DESCRIPTION
    Three modes share the fields, and each keeps its own type, path, filter, rows, head and
    failure. Protocol filters while the files are parsed, Connectivity the rows that are
    already there, Search takes a regex and shows the lines around a match.
    A path the window has filled in follows the server; any other path is the operator's
    and stays.
    Follow (gui/Follow.ps1) shows new lines of Protocol and Connectivity as they are
    written. It filters while it reads, in both modes.
    A change of the logging reads the state first, asks with the names of the connectors,
    and changes those and no others.
.NOTES
    Version: 0.11.2
#>

function Initialize-LogsTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Logs.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Logs = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    Add-CellTip -Style $root.FindResource('CellNumber')

    $ui = $script:App.Ui.Logs
    $script:App.Logs = @{
        Mode      = 'Protocol'
        Modes     = @{
            Protocol     = @{ Grid = $ui.GridProtocol; Slot = 'ProtocolLogs'; Title = 'Protocol log entries'; Button = 'Load & Parse'; Label = 'Filter:'; File = 'protocol-logs' }
            Connectivity = @{ Grid = $ui.GridConnectivity; Slot = 'ConnectivityLogs'; Title = 'Connectivity log entries'; Button = 'Load'; Label = 'Filter:'; File = 'connectivity-logs' }
            Search       = @{ Grid = $ui.GridSearch; Slot = 'LogSearch'; Title = 'Matches'; Button = 'Search'; Label = 'Pattern (regex):'; File = 'log-search' }
        }
        # Styles for the columns, which are made in code
        Styles    = @{ Text = $root.FindResource('CellText'); Number = $root.FindResource('CellNumber'); Head = $root.FindResource('ColumnHead') }
        # The code fills the fields
        Setting   = $false
        # When the rows of Connectivity follow the filter: not at every key
        FilterDue = [datetime]::MaxValue
        # Why the server gave no paths, and when it was asked
        PathError = ''
        PathsAt   = $null
        # Of the last read of the logging or why it failed, and when
        Status    = $null
        StatusError = ''
        StatusAt  = $null
        # The change of the logging that runs: Stamp of its click, Text, At. Only its own end
        # takes it away, whatever server the window shows by then
        Change    = $null
        # Stamp of the change the action line is about
        ActionOf  = $null
    }
    foreach ($name in 'Protocol', 'Connectivity', 'Search') {
        # Filled: path the window has put into the field. Asked, Read and State: the last
        # answer; Columns: names of the columns the table has now
        $script:App.Logs.Modes[$name] += @{ Type = @(Get-LogTypeName -Mode $name)[0]; Path = ''; Filled = ''; Text = ''; RowFilter = ''; Followed = $false; Follow = $null; Asked = $null; Read = $null; State = $null; At = $null; Busy = $false; Columns = '' }
    }

    foreach ($name in 'Protocol', 'Connectivity') { $script:App.Logs.Modes[$name].Follow = Add-LogFollow -Mode $name }

    # Before the handler: filling the list is no choice of the operator
    $ui.LstMode.SelectedIndex = 0
    $ui.LstMode.Add_SelectionChanged({ Switch-LogMode })
    $ui.CmbType.Add_SelectionChanged({ Select-LogType })
    $ui.BtnBrowse.Add_Click({ Select-LogFolder })
    $ui.BtnLoad.Add_Click({ Start-LogRead })
    foreach ($field in $ui.TxtPath, $ui.TxtMaxFiles) {
        $field.Add_KeyDown({ param($s, $e) if ("$($e.Key)" -eq 'Return') { $e.Handled = $true; if (-not $e.IsRepeat) { Start-LogRead } } })
    }
    $ui.TxtFilter.Add_KeyDown({
        param($s, $e)
        if ("$($e.Key)" -ne 'Return') { return }
        $e.Handled = $true
        if ($e.IsRepeat) { return }
        # The filter of Connectivity needs no new load
        if ($script:App.Logs.Mode -eq 'Connectivity' -and $script:App.Logs.Modes.Connectivity.Read) { Set-LogRowFilter } else { Start-LogRead }
    })
    $ui.TxtFilter.Add_TextChanged({
        if ($script:App.Logs.Mode -eq 'Connectivity' -and -not $script:App.Logs.Setting) { $script:App.Logs.FilterDue = (Get-Date).AddMilliseconds(250) }
    })
    $ui.ChkFollow.Add_Checked({ Switch-LogFollow })
    $ui.ChkFollow.Add_Unchecked({ Switch-LogFollow })
    $ui.BtnNew.Add_Click({ Resume-Follow -Follow $script:App.Logs.Modes[$script:App.Logs.Mode].Follow })
    $ui.BtnExport.Add_Click({ Export-ShownLog })
    foreach ($grid in $ui.GridProtocol, $ui.GridConnectivity, $ui.GridSearch) { $grid.Add_SelectionChanged({ Show-LogDetail }) }
    $ui.BtnCheckLogging.Add_Click({ Update-LoggingState })
    $ui.BtnEnableLogging.Add_Click({ Start-LoggingChange -Action 'Enable' })
    $ui.BtnDisableLogging.Add_Click({ Start-LoggingChange -Action 'Disable' })

    Add-ProblemMark -Button $ui.MarkPaths -Tab 'Logs' -Table 'Log paths'
    Add-ProblemMark -Button $ui.MarkLogging -Tab 'Logs' -Table 'Protocol logging'
    # Of the open mode: what another one is missing is not said about this table
    Add-ProblemMark -Button $ui.MarkLogs -Tab 'Logs' -Table { $script:App.Logs.Modes[$script:App.Logs.Mode].Title }
    Clear-LogsTab -Text 'Not connected. A path entered by hand can be read all the same'
    Show-LogMode
    Add-ShellTab -Title 'Logs' -Root $root -Actions @{
        Clear     = { param($text) Clear-LogsTab -Text $text }
        # A failure is said on the panel
        Connected = { Update-LoggingState }
        LogPaths  = { param($reason) Set-LogPaths -Reason $reason }
        Refresh   = { Start-LogRead }
        Export    = { Export-ShownLog }
        Find      = { [void]$script:App.Ui.Logs.TxtFilter.Focus() }
        Reset     = { Reset-LogFields }
        Tick      = {
            if ((Get-Date) -ge $script:App.Logs.FilterDue) { Set-LogRowFilter }
            Update-Follow -Follow $script:App.Logs.Modes.Protocol.Follow
            Update-Follow -Follow $script:App.Logs.Modes.Connectivity.Follow
        }
    }
}

function Clear-LogsTab {
    # Another server, or none. A path entered by hand is the question of the operator: it stays
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    $l = $script:App.Logs
    foreach ($name in 'Protocol', 'Connectivity') { Stop-Follow -Follow $l.Modes[$name].Follow -Reason 'the connection was changed' -Forget }
    Save-LogFields
    $l.PathError = ''
    $l.Status = $null
    $l.StatusError = ''
    foreach ($m in $l.Modes.Values) {
        if ($m.Path -ceq $m.Filled) { $m.Path = '' }
        $m.Filled = ''
    }
    Show-LogFields
    $script:App.Ui.Logs.LblLoggingBusy.Visibility = 'Collapsed'
    if ($l.Change) { Show-LoggingAction -Text $l.Change.Text -Owner $l.Change.Stamp -At $l.Change.At }
    else {
        $l.ActionOf = $null
        $script:App.Ui.Logs.LblAction.Text = ''
        $script:App.Ui.Logs.BoxAction.Visibility = 'Collapsed'
    }
    Show-LoggingState
    # Last: it can fail in a table, and the state above must be that of the new server
    foreach ($name in @($l.Modes.Keys)) { Set-LogResult -Mode $name -State ([PSCustomObject]@{ Text = $Text; Level = '' }) }
}

# --- Modes and fields --------------------------------------------------------

function Save-LogFields {
    # Keep the fields with the mode they were filled in for
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Logs
    $m = $script:App.Logs.Modes[$script:App.Logs.Mode]
    # Nothing is chosen while the list is being filled
    if ($ui.CmbType.SelectedItem) { $m.Type = "$($ui.CmbType.SelectedItem)" }
    $m.Path = "$($ui.TxtPath.Text)"
    $m.Text = "$($ui.TxtFilter.Text)"
}

function Show-LogFields {
    # The fields of the open mode, and what is to be said about its path
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $ui = $script:App.Ui.Logs
    $m = $l.Modes[$l.Mode]
    $l.Setting = $true
    try {
        $ui.CmbType.Items.Clear()
        foreach ($name in Get-LogTypeName -Mode $l.Mode) { [void]$ui.CmbType.Items.Add($name) }
        $ui.CmbType.SelectedItem = $m.Type
        $ui.TxtPath.Text = $m.Path
        $ui.TxtFilter.Text = $m.Text
    } finally { $l.Setting = $false }
    Show-LogPathNote
}

function Show-LogPathNote {
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $ui = $script:App.Ui.Logs
    $type = $l.Modes[$l.Mode].Type
    $view = Get-LogPathView -Paths $script:App.LogPaths -LogType $type -Reason $l.PathError -At $(if ($l.PathsAt) { $l.PathsAt } else { Get-Date })
    $ui.LblPath.Text = if ($view.Text) { $view.Text } elseif ($script:AppState.Connected -and -not $script:App.LogPaths) { 'Reading the log paths of the server...' } else { '' }
    Set-ShellProblem -Tab 'Logs' -Table 'Log paths' -State $view
}

function Switch-LogMode {
    # Another mode was chosen: its fields and its result as they were left
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $mode = "$($script:App.Ui.Logs.LstMode.SelectedItem.Tag)"
    if (-not $mode) {
        # Ctrl and a click take the choice back: one mode is always open
        $script:App.Ui.Logs.LstMode.SelectedIndex = [array]::IndexOf(@('Protocol', 'Connectivity', 'Search'), $l.Mode)
        return
    }
    if ($mode -eq $l.Mode) { return }
    if ($l.FilterDue -ne [datetime]::MaxValue) { Set-LogRowFilter }
    Save-LogFields
    $l.Mode = $mode
    Show-LogFields
    Show-LogMode
}

function Show-LogMode {
    # Everything but the fields that depends on the open mode
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $ui = $script:App.Ui.Logs
    foreach ($name in $l.Modes.Keys) { $l.Modes[$name].Grid.Visibility = if ($name -eq $l.Mode) { 'Visible' } else { 'Collapsed' } }
    $m = $l.Modes[$l.Mode]
    $ui.LblFilter.Text = $m.Label
    $ui.BtnLoad.Content = $m.Button
    # A text search looks around each match, so there is nothing to follow
    $ui.ChkFollow.Visibility = if ($m.Follow) { 'Visible' } else { 'Collapsed' }
    if ($m.Follow) { Show-FollowControl -Follow $m.Follow } else { $ui.BtnNew.Visibility = 'Collapsed' }
    $ui.BoxLogging.Visibility = if ($l.Mode -eq 'Protocol') { 'Visible' } else { 'Collapsed' }
    Show-ShellProblems
    Show-LogHead
    Show-LogDetail
}

function Select-LogType {
    # The operator chose a type: its path is wanted, also in place of one entered by hand
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    if ($l.Setting) { return }
    Save-LogFields
    $m = $l.Modes[$l.Mode]
    # From now on the path is the operator's
    if ($m.Type -eq 'Custom...') { $m.Filled = '' }
    elseif ($script:App.LogPaths) {
        $m.Filled = Get-LogTypePath -Paths $script:App.LogPaths -LogType $m.Type
        $m.Path = $m.Filled
        $script:App.Ui.Logs.TxtPath.Text = $m.Path
    }
    Show-LogPathNote
    if ($l.Mode -eq 'Protocol') { Show-LoggingState }
}

function Set-LogPaths {
    # The server has given its paths, or a reason. What was typed meanwhile stays
    [CmdletBinding()]
    param([string]$Reason)
    $l = $script:App.Logs
    $l.PathError = $Reason
    $l.PathsAt = Get-Date
    Save-LogFields
    if ($script:App.LogPaths) {
        foreach ($m in $l.Modes.Values) {
            if ($m.Type -eq 'Custom...' -or ($m.Path.Trim() -and $m.Path -cne $m.Filled)) { continue }
            $m.Filled = Get-LogTypePath -Paths $script:App.LogPaths -LogType $m.Type
            $m.Path = $m.Filled
        }
    }
    # Only the path: writing the filter again would move the cursor of who is typing in it
    $m = $l.Modes[$l.Mode]
    if ($script:App.Ui.Logs.TxtPath.Text -cne $m.Path) { $script:App.Ui.Logs.TxtPath.Text = $m.Path }
    Show-LogPathNote
}

function Select-LogFolder {
    [CmdletBinding()]
    param()
    try {
        # It starts where the rows were read. Not at any path: a server that does not answer
        # would hold the window for a minute
        $m = $script:App.Logs.Modes[$script:App.Logs.Mode]
        $path = $script:App.Ui.Logs.TxtPath.Text
        $start = if ($m.Read -and $m.Asked.Path -eq $path) { $path } else { '' }
        $folder = Get-FolderPath -Start $start
        if ($folder) { $script:App.Ui.Logs.TxtPath.Text = "$folder" }
    } catch { Set-ShellStatus "Browse error: $_" }
}

function Reset-LogFields {
    # Escape closes an open list, and only then empties the filter
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Logs
    if ($ui.CmbType.IsDropDownOpen) { $ui.CmbType.IsDropDownOpen = $false; return }
    $ui.TxtFilter.Text = ''
}

# --- Reading -----------------------------------------------------------------

function Start-LogRead {
    # Load or search with the fields of the open mode
    [CmdletBinding()]
    param()
    Save-LogFields
    $mode = $script:App.Logs.Mode
    $m = $script:App.Logs.Modes[$mode]
    $path = $m.Path.Trim()
    if (-not $path) { Set-ShellStatus 'Logs: enter a path first'; return }
    if ($mode -eq 'Search' -and -not $m.Text) { Set-ShellStatus 'Logs: enter a pattern first'; return }
    $limit = Read-LogFileLimit -Text $script:App.Ui.Logs.TxtMaxFiles.Text
    $script:App.Ui.Logs.LblMaxFiles.Text = $limit.Error
    if ($limit.Error) { Set-ShellStatus "Not read: $($limit.Error)"; return }

    $asked = @{ Type = $m.Type; Path = $path; Typed = $m.Path -cne $m.Filled; MaxFiles = $limit.Value; Filter = ''; Pattern = '' }
    if ($m.Follow.On) {
        $reason = Get-LogFollowEnd -Mode $mode
        if (-not $reason) {
            $asked.Filter = $m.Text
            Start-Follow -Follow $m.Follow -Asked $asked
            return
        }
        Stop-Follow -Follow $m.Follow -Reason $reason
    }
    Set-ShellStatus "$($m.Title): reading $path..."
    # When this one cannot start, an earlier read of the mode still runs and its answer still comes
    $was = $m.Busy
    try {
        $request = switch ($mode) {
            'Protocol'     { $asked.Filter = $m.Text; New-ProtocolLogRequest -LogPath $path -MaxFiles $limit.Value -Filter $m.Text }
            'Connectivity' { New-ConnectivityLogRequest -LogPath $path -MaxFiles $limit.Value }
            'Search'       { $asked.Pattern = $m.Text; New-LogSearchRequest -LogPath $path -Pattern $m.Text -MaxFiles $limit.Value }
        }
        $null = Start-Request -Request $request -State @{ Mode = $mode; Asked = $asked } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                if (-not $read -or -not $read.Info) { throw 'the read returned no data' }
                $view = Get-LogTableState -Read $read -Path $state.Asked.Path
                Set-LogResult -Mode $state.Mode -Asked $state.Asked -Read $read -State $view
                Set-ShellStatus "$($script:App.Logs.Modes[$state.Mode].Title): $(@($read.Rows).Count) loaded$(if ($view.Text) { " | $($view.Text)" })"
            } catch { Show-LogFailure -Mode $state.Mode -Asked $state.Asked -Reason "$_" }
        } -OnError {
            param($err, $state)
            Show-LogFailure -Mode $state.Mode -Asked $state.Asked -Reason "$err"
        }
        $m.Busy = $true
        Show-LogHead
    } catch {
        Show-LogFailure -Mode $mode -Asked $asked -Reason "$_"
        $m.Busy = $was
        Show-LogHead
    }
}

function Set-LogResult {
    # What the last read of a mode brought, or no rows and the reason
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode, [hashtable]$Asked, $Read, [Parameter(Mandatory)]$State)
    $m = $script:App.Logs.Modes[$Mode]
    $m.Asked = $Asked
    $m.Read = $Read
    $m.State = $State
    $m.At = Get-Date
    $m.Busy = $false
    $m.Followed = $false
    Set-ShellProblem -Tab 'Logs' -Table $m.Title -State $State
    Show-LogRows -Mode $Mode
}

function Show-LogFailure {
    # Rows of an earlier read would pass for the answer to this one
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode, [hashtable]$Asked, [string]$Reason)
    $label = if ($Mode -eq 'Search') { 'SEARCH FAILED' } else { 'LOAD FAILED' }
    Set-LogResult -Mode $Mode -Asked $Asked -State (Get-ReadFailureView -Label $label -Reason $Reason -Server (Get-LogServer -Path $Asked.Path))
    Set-ShellStatus "$($script:App.Logs.Modes[$Mode].Title), error: $Reason"
}

function Set-LogRowFilter {
    # The filter of Connectivity was typed: for the rows that are there, or for Follow
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $m = $l.Modes.Connectivity
    if (-not $m.Follow.On) { Show-LogRows -Mode 'Connectivity'; return }
    $l.FilterDue = [datetime]::MaxValue
    if ($l.Mode -eq 'Connectivity') { $m.Text = "$($script:App.Ui.Logs.TxtFilter.Text)" }
    if ($m.Text -ceq $m.Follow.Asked.Filter) { return }
    $asked = $m.Follow.Asked.Clone()
    $asked.Filter = $m.Text
    Start-Follow -Follow $m.Follow -Asked $asked
}

function Show-LogRows {
    # The table of a mode; that of Connectivity with the filter of now
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode)
    $l = $script:App.Logs
    $m = $l.Modes[$Mode]
    $filter = ''
    if ($Mode -eq 'Connectivity') {
        $l.FilterDue = [datetime]::MaxValue
        if ($l.Mode -eq $Mode) { $m.Text = "$($script:App.Ui.Logs.TxtFilter.Text)" }
        $filter = $m.Text
    }
    $m.RowFilter = $filter
    if ($null -ne $m.Read.Table) { Set-LogColumn -Mode $m -Columns $m.Read.Columns -Table $m.Read.Table }
    Set-GridTable -Grid $m.Grid -Table $m.Read.Table -Filter (ConvertTo-RowFilter -Text $filter)
    if ($Mode -ne $l.Mode) { return }
    Show-LogHead
    Show-LogDetail
}

function Set-LogColumn {
    # The columns are those of the files. They stay as long as the names are the same, with
    # the widths and the sorting of the operator
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Mode, [Parameter(Mandatory)][array]$Columns, [Parameter(Mandatory)]$Table)
    $names = @(foreach ($c in $Columns) { "$($c.Field) $($Table.Columns[$c.Name].DataType)" }) -join ','
    if ($names -ceq $Mode.Columns) { return }
    $grid = $Mode.Grid
    # This also keeps the sorting, and one by a column that is gone would break the new table
    Set-GridTable -Grid $grid
    $script:App.GridSort[$grid.Name] = @(foreach ($s in $script:App.GridSort[$grid.Name]) { if ($s -and $Table.Columns.Contains($s.PropertyName)) { $s } })
    $Mode.Columns = ''
    $grid.Columns.Clear()
    foreach ($c in $Columns) { $grid.Columns.Add((New-LogGridColumn -Column $c -IsNumber ($Table.Columns[$c.Name].DataType -eq [long]))) }
    $Mode.Columns = $names
}

function New-LogGridColumn {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Column, [bool]$IsNumber)
    $styles = $script:App.Logs.Styles
    $c = New-Object System.Windows.Controls.DataGridTextColumn
    $c.Header = $Column.Field
    # The usual header takes a '_' for the mark of an access key and leaves it out
    $c.HeaderTemplate = $styles.Head
    # Brackets: without them 'date-time' is no valid path
    $c.Binding = New-Object System.Windows.Data.Binding "[$($Column.Name)]"
    $c.Binding.Mode = 'OneWay'
    $c.SortMemberPath = $Column.Name
    $c.ElementStyle = if ($IsNumber) { $styles.Number } else { $styles.Text }
    $c.MinWidth = $Column.MinWidth
    $c.Width = if ($Column.Width -gt 0) { New-Object System.Windows.Controls.DataGridLength $Column.Width } else { New-Object System.Windows.Controls.DataGridLength 1, 'Star' }
    $c
}

function Show-LogHead {
    # The head of the open mode is about the request its rows came from, not about the fields
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $ui = $script:App.Ui.Logs
    $m = $l.Modes[$l.Mode]
    $total = if ($m.Read) { $m.Read.Rows.Count }
    $shown = if ($m.Read -and $m.RowFilter) { $m.Grid.Items.Count }
    $info = if ($m.Followed) { "$(Get-FollowInfo -Follow $m.Follow) | $(Format-LogRequest -Asked $m.Asked -Read $m.Read -RowFilter $m.RowFilter)" }
        elseif ($m.Asked) { Format-LogRequest -Asked $m.Asked -Read $m.Read -RowFilter $m.RowFilter -At $(if ($m.Read) { $m.At }) }
    $ui.HeadLogs.DataContext = Get-TablePanelView -Title $m.Title -Total $total -Shown $shown -State $m.State -Info $info
    # An answer to what was typed, so it stands beside the field
    $wrong = if ($l.Mode -eq 'Search') { "$($m.Read.Info.PatternError)" }
    $ui.LblPattern.Text = if ($wrong) { ConvertTo-ShellLine "INVALID REGEX, searched as plain text: $wrong" } else { '' }
    $ui.LblBusy.Visibility = if ($m.Busy) { 'Visible' } else { 'Collapsed' }
}

function Show-LogDetail {
    # The selected row in full
    [CmdletBinding()]
    param()
    if ($script:App.FillingGrid) { return }
    $l = $script:App.Logs
    $m = $l.Modes[$l.Mode]
    $row = $m.Grid.SelectedItem
    $text = if ($null -ne $row -and $m.Read) { Format-LogRow -Row $m.Read.Rows[[int]$row['RowIndex'] - $m.Read.Offset] } else { '' }
    $box = $script:App.Ui.Logs.TxtDetail
    if ($box.Text -ceq $text) { return }
    $box.Text = $text
    $box.ScrollToHome()
}

function Get-ShownLogRow {
    # The rows of the open table as they were read, in the order of the files
    [CmdletBinding()]
    param()
    $m = $script:App.Logs.Modes[$script:App.Logs.Mode]
    if (-not $m.Read) { return }
    $rows = @($m.Read.Rows)
    if ($m.RowFilter) {
        $picked = [int[]]@(foreach ($r in $m.Grid.Items) { $r['RowIndex'] })
        [array]::Sort($picked)
        $rows = @(foreach ($i in $picked) { $rows[$i - $m.Read.Offset] })
    }
    # A CSV file has the columns of its first row only, and files may have different fields
    $names = @($m.Read.Columns | ForEach-Object { $_.Field })
    if ($script:App.Logs.Mode -ne 'Search' -and $rows.Count -gt 0 -and @($rows[0].PSObject.Properties).Count -lt $names.Count) {
        foreach ($row in $rows) {
            $all = [ordered]@{}
            foreach ($name in $names) { $all[$name] = $row.$name }
            [PSCustomObject]$all
        }
        return
    }
    $rows
}

function Export-ShownLog {
    [CmdletBinding()]
    param()
    # What was typed a moment ago is not in the table yet
    if ($script:App.Logs.FilterDue -ne [datetime]::MaxValue) { Set-LogRowFilter }
    Export-ShownData -Data @(Get-ShownLogRow) -DefaultName $script:App.Logs.Modes[$script:App.Logs.Mode].File
}

# --- Follow ------------------------------------------------------------------

function Add-LogFollow {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode)
    $ui = $script:App.Ui.Logs
    $m = $script:App.Logs.Modes[$Mode]
    $f = Add-Follow -Name "$Mode logs" -Grid $m.Grid -Toggle $ui.ChkFollow -Button $ui.BtnNew -Actions @{
        Request = { param($f) New-LogFollowRequest -Slot $script:App.Logs.Modes[$f.Mode].Slot -LogPath $f.Asked.Path -Filter $f.Asked.Filter -Position $f.Position -Field $f.Fields }
        Ended   = { param($f) Get-LogFollowEnd -Mode $f.Mode }
        Server  = { param($f) Get-LogServer -Path $f.Asked.Path }
        Reset   = { param($f) Reset-LogFollow -Mode $f.Mode }
        Prepare = { param($f, $read) Set-LogFollowTable -Mode $f.Mode -Field $read.Fields }
        Added   = {
            param($f)
            $script:App.Logs.Modes[$f.Mode].Read.Offset = $f.Offset
            if ($script:App.Logs.Mode -eq $f.Mode) { Show-LogDetail }
        }
        Show    = { param($f, $state) Show-LogFollow -Mode $f.Mode -State $state }
        Failed  = { param($f, $reason) Show-LogFailure -Mode $f.Mode -Asked $f.Asked -Reason $reason }
    }
    $f.Mode = $Mode
    $f
}

function Switch-LogFollow {
    # As Switch-TrackingFollow: also what Show-FollowControl sets comes here
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $f = $l.Modes[$l.Mode].Follow
    if (-not $f -or [bool]$script:App.Ui.Logs.ChkFollow.IsChecked -eq $f.On) { return }
    if ($f.On) { Stop-Follow -Follow $f; return }
    Save-LogFields
    $m = $l.Modes[$l.Mode]
    $path = $m.Path.Trim()
    if (-not $path) {
        Set-ShellStatus 'Logs: enter a path first'
        Show-FollowControl -Follow $f
        return
    }
    if ($l.Mode -eq 'Connectivity') { $l.FilterDue = [datetime]::MaxValue }
    Start-Follow -Follow $f -Asked @{ Type = $m.Type; Path = $path; Typed = $m.Path -cne $m.Filled; MaxFiles = 0; Filter = $m.Text; Pattern = '' }
}

function Get-LogFollowEnd {
    # The rows belong to one type and one path. The filter is no reason: Follow takes it over
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode)
    $l = $script:App.Logs
    $m = $l.Modes[$Mode]
    $path = if ($l.Mode -eq $Mode) { "$($script:App.Ui.Logs.TxtPath.Text)" } else { $m.Path }
    if ($m.Type -cne $m.Follow.Asked.Type) { 'the log type was changed' }
    elseif ($path.Trim() -cne $m.Follow.Asked.Path) { 'the path was changed' }
}

function Reset-LogFollow {
    # Rows of an earlier load would pass for followed ones
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode)
    $m = $script:App.Logs.Modes[$Mode]
    $m.Asked = $m.Follow.Asked
    $m.RowFilter = ''
    $m.Busy = $true
    $m.Followed = $true
    $m.Read = $null
    $m.State = [PSCustomObject]@{ Text = ''; Level = '' }
    if ($script:App.Logs.Mode -eq $Mode) { Show-LogDetail }
}

function Set-LogFollowTable {
    # The first rows bring the columns, and later ones may bring more of them
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode, [string[]]$Field = @())
    $m = $script:App.Logs.Modes[$Mode]
    $f = $m.Follow
    if ($f.Table -and $Field.Count -eq $f.Fields.Count) { return }
    $columns = @(Get-LogColumn -Field $Field)
    if ($f.Table) {
        # Not under the grid: its view does not know the new column
        Set-GridTable -Grid $m.Grid
        foreach ($c in $columns) { if (-not $f.Table.Columns.Contains($c.Name)) { [void]$f.Table.Columns.Add($c.Name, (Get-LogFollowType $c.Field)) } }
    } else { $f.Table = New-LogFollowTable -Columns $columns }
    $f.Fields = $Field
    $m.Read = [PSCustomObject]@{ Rows = $f.Rows; Offset = $f.Offset; Columns = $columns; Table = $f.Table; Info = @{ Read = 0 } }
    Set-LogColumn -Mode $m -Columns $columns -Table $f.Table
    Set-GridTable -Grid $m.Grid -Table $f.Table
}

function Show-LogFollow {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Mode, [Parameter(Mandatory)]$State)
    $m = $script:App.Logs.Modes[$Mode]
    $f = $m.Follow
    # A read that has the table for itself since then
    if (-not $m.Followed) { return }
    if ($m.Read) {
        $m.Read.Offset = $f.Offset
        $m.Read.Info.Read = $f.Files
    }
    $m.Busy = $f.On -and -not $f.AsOf -and -not $f.Reason
    $m.State = $State
    Set-ShellProblem -Tab 'Logs' -Table $m.Title -State $State
    if ($script:App.Logs.Mode -eq $Mode) { Show-LogHead }
}

# --- Protocol logging --------------------------------------------------------

function Get-ShownLogType {
    # The chosen log as lib/ names it: 'Frontend Receive Protocol' is FrontendReceiveProtocol
    [CmdletBinding()]
    param()
    $script:App.Logs.Modes.Protocol.Type -replace ' '
}

function Show-LoggingState {
    # Both lists of connectors of the chosen type, or why they are not known
    [CmdletBinding()]
    param()
    $l = $script:App.Logs
    $ui = $script:App.Ui.Logs
    $at = if ($l.StatusAt) { $l.StatusAt } else { Get-Date }
    $view = Get-LoggingPanelView -Status $l.Status -Reason $l.StatusError -LogType (Get-ShownLogType) -At $at
    Set-ShellProblem -Tab 'Logs' -Table 'Protocol logging' -State $view
    foreach ($part in @(@{ Label = $ui.LblLogging; Name = 'Summary' }, @{ Label = $ui.LblLoggingOn; Name = 'On' }, @{ Label = $ui.LblLoggingOff; Name = 'Off' })) {
        $part.Label.Text = ConvertTo-ShellLine $view.($part.Name)
        $part.Label.Tag = $view."$($part.Name)Level"
    }
    foreach ($label in $ui.LblLoggingOn, $ui.LblLoggingOff) { $label.Visibility = if ($label.Text) { 'Visible' } else { 'Collapsed' } }
    $ui.BtnCheckLogging.IsEnabled = $script:AppState.Connected
    # No connector sets the send log of the Front End service
    $canChange = $script:AppState.Connected -and -not $l.Change -and (Get-ShownLogType) -ne 'FrontendSendProtocol'
    foreach ($button in $ui.BtnEnableLogging, $ui.BtnDisableLogging) { $button.IsEnabled = $canChange }
}

function Set-LoggingState {
    # What a read of the logging brought, or the reason
    [CmdletBinding()]
    param($Status, [string]$Reason)
    $l = $script:App.Logs
    $l.Status = $Status
    $l.StatusError = $Reason
    $l.StatusAt = Get-Date
    $script:App.Ui.Logs.LblLoggingBusy.Visibility = 'Collapsed'
    Show-LoggingState
}

function Update-LoggingState {
    [CmdletBinding()]
    param()
    # The connection decides the server, not the text in the server field (B6)
    if (-not $script:AppState.Connected) { Set-ShellStatus 'Protocol logging: connect to a server first'; return }
    $busy = $script:App.Ui.Logs.LblLoggingBusy
    $was = $busy.Visibility
    try {
        $null = Start-Request -Request (New-LoggingStatusRequest -Server $script:AppState.Server) -OnComplete {
            param($result)
            try {
                $status = @($result) | Select-Object -First 1
                if (-not $status) { throw 'the read returned no data' }
                Set-LoggingState -Status $status
            } catch { Set-LoggingState -Reason "$_" }
        } -OnError {
            param($err)
            Set-LoggingState -Reason "$err"
        }
        $busy.Visibility = 'Visible'
    } catch {
        Set-LoggingState -Reason "$_"
        $busy.Visibility = $was
    }
}

function Start-LoggingChange {
    <#
    .SYNOPSIS
        Enable or Disable was clicked. The state is read again first: the question names
        the connectors as the server has them now, not as an earlier check showed them.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Enable', 'Disable')][string]$Action)
    if (-not $script:AppState.Connected) { Set-ShellStatus 'Protocol logging: connect to a server first'; return }
    if ($script:App.Logs.Change) { Set-ShellStatus $script:App.Logs.Change.Text; return }
    $type = Get-ShownLogType
    $click = New-RequestStamp
    $what = "$Action $type logging"
    Show-LoggingAction -Text "${what}: reading the state of $($click.Server)..."
    $busy = $script:App.Ui.Logs.LblLoggingBusy
    $was = $busy.Visibility
    try {
        $request = New-LoggingStatusRequest -Server $click.Server -ForChange
        $null = Start-Request -Request $request -State @{ Click = $click; LogType = $type; Action = $Action; What = $what } -OnComplete {
            param($result, $state)
            try {
                $status = @($result) | Select-Object -First 1
                if (-not $status) { throw 'the read returned no data' }
                Set-LoggingState -Status $status
                # Not from here: a question holds up the polling of the jobs
                Invoke-ShellLater -Argument ($state + @{ Status = $status }) -Code { param($ask) Confirm-LoggingChange -Ask $ask }
            } catch { Stop-LoggingChange -What $state.What -Reason "$_" -Unread }
        } -OnError {
            param($err, $state)
            Stop-LoggingChange -What $state.What -Reason "$err" -Unread
        } -OnStale {
            param($result, $state)
            $reason = Get-StaleReason -Stamp $state.Click
            # Without one a later click has taken its place
            if ($reason) { Show-LoggingRefusal -What $state.What -Reason $reason }
        }
        # A plain check that still runs is older than this read
        $null = New-RequestStamp -Slot 'LoggingStatus'
        $busy.Visibility = 'Visible'
    } catch {
        Stop-LoggingChange -What $what -Reason "$_" -Unread
        $busy.Visibility = $was
    }
}

function Stop-LoggingChange {
    # Nothing is changed, and the tab says why. Unread: the state could not be read
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$What, [string]$Reason, [string]$Level = 'Error', [switch]$Unread)
    if ($Unread) { Set-LoggingState -Reason $Reason }
    $text = "${What}: nothing was changed, $Reason"
    Show-LoggingAction -Text $text -Level $Level
    Set-ShellStatus $text
}

function Show-LoggingRefusal {
    # The connection is another one now. The tab may show another server: a box
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$What, [string]$Reason)
    Set-ShellStatus "$What not done: $Reason"
    Show-Message -Text "$What not done: $Reason" -Title 'Connection changed' -Icon Warning
}

function Get-LoggingAway {
    # Why the question must not come up now, or nothing. It comes after a read, and a 'y'
    # typed into something else would answer it with Yes
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Logs
    if ((Get-ShellTabTitle) -ne 'Logs') { return 'another tab is open by now' }
    if ($script:App.Logs.Mode -ne 'Protocol') { return 'another mode is open by now' }
    if (-not $script:App.Window.IsActive) { return 'another window is in front by now' }
    foreach ($field in $ui.TxtPath, $ui.TxtMaxFiles, $ui.TxtFilter, $script:App.Ui.Shell.CmbServer) {
        if ($field.IsKeyboardFocusWithin) { return 'the cursor is in a field by now' }
    }
}

function Confirm-LoggingChange {
    <#
    .SYNOPSIS
        Ask, and change exactly the connectors the question has named: the request is made
        before it, from the state that was read for this click.
    .PARAMETER Ask
        Click, LogType, Action and What of the click, Status, and Stamp of the read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Ask)
    if ($script:App.Closing) { return }
    $reason = Get-StaleReason -Stamp $Ask.Click
    if ($reason) { Show-LoggingRefusal -What $Ask.What -Reason $reason; return }
    # Enable or Disable was clicked again before this question came up
    if (Get-StaleReason -Stamp $Ask.Stamp) { return }

    $view = Get-ProtocolLoggingView -Status $Ask.Status -LogType $Ask.LogType -Action $Ask.Action
    $kind = $view.Kind.ToLowerInvariant()
    if (-not $view.Known) { Stop-LoggingChange -What $Ask.What -Reason $view.Reason; return }
    if ($view.Connectors.Count -eq 0) {
        $why = if ($view.Total -eq 0) { "there are no $kind connectors" }
            elseif ($view.NewState) { "all $($view.Total) $kind connector(s) are logging already" }
            else { "none of the $($view.Total) $kind connector(s) is logging" }
        Stop-LoggingChange -What $Ask.What -Reason $why -Level 'Warning'
        return
    }
    $away = Get-LoggingAway
    if ($away) { Stop-LoggingChange -What $Ask.What -Reason "not asked because $away. Click $($Ask.Action) again" -Level 'Warning'; return }
    $request = New-LoggingChangeRequest -Server $Ask.Click.Server -LogType $Ask.LogType -View $view
    if (-not (Confirm-Action -Text (Format-ProtocolLoggingPrompt -View $view -Server $Ask.Click.Server))) {
        if (-not (Get-StaleReason -Stamp $Ask.Click)) { Stop-LoggingChange -What $Ask.What -Reason 'answered No' -Level '' }
        return
    }
    # Jobs finish while the question is open: the connection may be another one by now (S3)
    $reason = Get-StaleReason -Stamp $Ask.Click
    if ($reason) { Show-LoggingRefusal -What $Ask.What -Reason $reason; return }

    $text = "$($Ask.What) for $($view.Connectors.Count) connector(s) on $($Ask.Click.Server) is running. Enable and Disable are off until it has ended"
    try {
        # Only the end of this change takes the lock away, so nothing may fail outside of the try
        $script:App.Logs.Change = @{ Stamp = $Ask.Click; Text = $text; At = Get-Date }
        Show-LoggingState
        Show-LoggingAction -Text $text -Owner $Ask.Click
        $null = Start-Request -Request $request -Stamp $Ask.Click -State $request.State -OnComplete {
            param($result, $state)
            Complete-LoggingChange -View (Get-LoggingOutcome -State $state -Result @($result)) -Stamp $state.Stamp
        } -OnError {
            param($err, $state)
            Complete-LoggingChange -View (Get-LoggingOutcome -State $state -Failed -Reason "$err") -Stamp $state.Stamp
        }
    } catch {
        # Start-Request has written the operator log
        Complete-LoggingChange -View ([PSCustomObject]@{ Status = "$($Ask.What) not started: $_"; Level = 'Error' }) -Stamp $Ask.Click
    }
}

function Show-LoggingAction {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [string]$Level = '', [hashtable]$Owner, [datetime]$At = (Get-Date))
    $ui = $script:App.Ui.Logs
    $script:App.Logs.ActionOf = $Owner
    $ui.LblAction.Text = ConvertTo-ShellLine "$($At.ToString('HH:mm:ss')) $Text"
    $ui.LblAction.Tag = $Level
    $ui.BoxAction.Visibility = 'Visible'
}

function Get-LoggingOutcome {
    # Writes the operator log and gives the view of the outcome, a view also when that fails:
    # without one the buttons would stay locked
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State, [array]$Result = @(), [switch]$Failed, [string]$Reason)
    try { Complete-QueueAction @PSBoundParameters }
    catch { [PSCustomObject]@{ Status = "$($State.Action): outcome unknown, the operator log may lack this change: $_"; Level = 'Error' } }
}

function Complete-LoggingChange {
    # The outcome stays on the tab, and the state is read again also after a failure: a part
    # of the connectors may have been changed. Also on another server: send connectors
    # belong to the whole organization
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View, [Parameter(Mandatory)][hashtable]$Stamp)
    $l = $script:App.Logs
    $here = Test-ShownServer -Stamp $Stamp
    $text = if ($here) { $View.Status } else { "On $($Stamp.Server): $($View.Status)" }
    if ($l.Change -and [object]::ReferenceEquals($l.Change.Stamp, $Stamp)) { $l.Change = $null }
    Show-LoggingState
    # A later line stays, the outcome comes in a box then
    $free = [object]::ReferenceEquals($l.ActionOf, $Stamp)
    if ($free) { Show-LoggingAction -Text $text -Level $View.Level -Owner $Stamp }
    if (-not $free -or (-not $here -and $View.Level -ne 'Ok')) {
        Show-Message -Text $text -Title $(if ($here) { 'Protocol logging' } else { 'Action on the earlier server' }) -Icon $(if ($View.Level -eq 'Ok') { 'Information' } else { 'Warning' })
    }
    if ($script:AppState.Connected) { Update-LoggingState }
    Set-ShellStatus $text
}
