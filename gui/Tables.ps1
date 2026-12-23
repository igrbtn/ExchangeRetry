<#
.SYNOPSIS
    Tables of the window: a new table without losing the place of the operator.
.NOTES
    Version: 0.10.0
#>

function Set-GridTable {
    <#
    .SYNOPSIS
        Give a DataGrid another DataTable. Selected rows, current row, sorting, scroll
        position and focus stay; rows are found again by their RowKey, and one that is
        gone is not selected any more.
    .DESCRIPTION
        While the table changes the grid reports a selection that is none, so handlers
        of SelectionChanged must look at $script:App.FillingGrid.
    .PARAMETER Table
        Of ConvertTo-*Table (lib/Views.ps1), or nothing for no rows.
    .PARAMETER Filter
        RowFilter of a DataView (ConvertTo-RowFilter).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid, $Table, [string]$Filter)

    $keep = @{}
    foreach ($row in $Grid.SelectedItems) { $keep["$($row['RowKey'])"] = $true }
    $current = if ($Grid.CurrentItem -is [System.Data.DataRowView]) { "$($Grid.CurrentItem['RowKey'])" }
    $column = $Grid.CurrentColumn
    $focused = $Grid.IsKeyboardFocusWithin
    # An empty table has no sorting: the one before it comes back with the next rows
    if ($null -ne $Grid.ItemsSource) { $script:App.GridSort[$Grid.Name] = @($Grid.Items.SortDescriptions) }
    $sort = @($script:App.GridSort[$Grid.Name] | Where-Object { $_ })
    $scroll = Get-GridScroll -Grid $Grid
    $across = if ($scroll) { $scroll.HorizontalOffset } else { 0 }
    $down = if ($scroll) { $scroll.VerticalOffset } else { 0 }

    $script:App.FillingGrid = $true
    try {
        if ($null -eq $Table) { $Grid.ItemsSource = $null; return }
        $view = New-Object System.Data.DataView $Table
        $view.RowFilter = $Filter
        $Grid.ItemsSource = $view
        $Grid.Items.SortDescriptions.Clear()
        foreach ($s in $sort) { $Grid.Items.SortDescriptions.Add($s) }
        foreach ($c in $Grid.Columns) {
            $c.SortDirection = $null
            foreach ($s in $sort) { if ($s.PropertyName -eq $c.SortMemberPath) { $c.SortDirection = $s.Direction } }
        }

        # Nothing was selected: no need to go through 50000 rows of a log
        $found = @(if ($keep.Count -gt 0) { foreach ($row in $Grid.Items) { if ($keep["$($row['RowKey'])"]) { $row } } })
        if ("$($Grid.SelectionMode)" -eq 'Single') { if ($found) { $Grid.SelectedItem = $found[0] } }
        # Much faster for a few hundred rows. Not when a new row is there: nobody selected it
        elseif ($found.Count -gt 1 -and $found.Count -eq $Grid.Items.Count) { $Grid.SelectAll() }
        elseif ($found) { Add-GridSelection -Grid $Grid -Row $found }

        $row = if ($current) { @(foreach ($r in $Grid.Items) { if ("$($r['RowKey'])" -eq $current) { $r; break } })[0] }
        if ($row -and $column) { $Grid.CurrentCell = New-Object System.Windows.Controls.DataGridCellInfo $row, $column }
        if ($scroll) {
            $Grid.UpdateLayout()
            $scroll.ScrollToHorizontalOffset($across)
            $scroll.ScrollToVerticalOffset($down)
        }
        if ($focused) {
            $Grid.UpdateLayout()
            $cell = if ($row -and $column) { $column.GetCellContent($row) }
            if ($cell -and $cell.Parent) { [void]$cell.Parent.Focus() } else { [void]$Grid.Focus() }
        }
    } finally { $script:App.FillingGrid = $false }
}

function Add-GridSelection {
    # Select many rows in one step. One by one each of them goes through all selected
    # before it: 20000 rows took 154 s on PowerShell 5.1 (T-43). WPF has the step for
    # its own tables, as protected methods of MultiSelector.
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid, [Parameter(Mandatory)][array]$Row)
    $flags = [System.Reflection.BindingFlags]'Instance, NonPublic'
    $type = [System.Windows.Controls.Primitives.MultiSelector]
    $begin = $type.GetMethod('BeginUpdateSelectedItems', $flags)
    $end = $type.GetMethod('EndUpdateSelectedItems', $flags)
    [void]$begin.Invoke($Grid, $null)
    try { foreach ($r in $Row) { [void]$Grid.SelectedItems.Add($r) } }
    finally { [void]$end.Invoke($Grid, $null) }
}

function Get-GridScroll {
    # The scrolling part of a table; nothing before the table was on the screen
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid)
    if ($Grid.Template) { $Grid.Template.FindName('DG_ScrollViewer', $Grid) }
}

function Get-SelectedRow {
    # Selected rows in the order of the table; the grid itself lists them as they were clicked
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid)
    $keys = @{}
    foreach ($row in $Grid.SelectedItems) { $keys["$($row['RowKey'])"] = $true }
    foreach ($row in $Grid.Items) { if ($keys["$($row['RowKey'])"]) { $row } }
}

function Select-GridRowAt {
    # The menu of a right click acts on the row under the mouse. Inside a selection the
    # selection stays (W3)
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid, $Source)
    $row = Get-GridRowAt -Grid $Grid -Source $Source
    if (-not $row -or $row.IsSelected) { return }
    $Grid.UnselectAll()
    $row.IsSelected = $true
}

function Get-GridRowAt {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Grid, $Source)
    [System.Windows.Controls.ItemsControl]::ContainerFromElement($Grid, $Source)
}

function Move-ShellPage {
    # A table takes the wheel even when all its rows are visible, and the page under it would stand still
    [CmdletBinding()]
    param($Page, $Grid, $Wheel)
    if ((Get-GridScroll -Grid $Grid).ScrollableHeight -gt 0) { return }
    # 48 for a notch of 120, as WPF scrolls by default
    $Page.ScrollToVerticalOffset($Page.VerticalOffset - $Wheel.Delta * 0.4)
    $Wheel.Handled = $true
}

function Clear-MouseCapture {
    [CmdletBinding()]
    param()
    [void][System.Windows.Input.Mouse]::Capture($null)
}

function Add-CellTip {
    # Before the style is used for the first time: then it is sealed. The styles based on
    # it take the handler with them.
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Style)
    $handler = [System.Windows.Controls.ToolTipEventHandler] { param($s, $e) if (-not (Test-CellTip -Cell $s)) { $e.Handled = $true } }
    $Style.Setters.Add((New-Object System.Windows.EventSetter ([System.Windows.FrameworkElement]::ToolTipOpeningEvent), $handler))
}

function Test-CellTip {
    # A tooltip that only repeats what can be read in the cell gets in the way (T-35)
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Cell)
    $tip = "$($Cell.ToolTip)"
    if (-not $tip) { return $false }
    $tip -cne $Cell.Text -or (Get-TextWidth -Cell $Cell) -gt $Cell.ActualWidth + 0.5
}

function Get-TextWidth {
    # Width the text of a cell would need
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Cell)
    $probe = New-Object System.Windows.Controls.TextBlock
    foreach ($name in 'Text', 'FontFamily', 'FontSize', 'FontWeight') { $probe.$name = $Cell.$name }
    $probe.Measure((New-Object System.Windows.Size ([double]::PositiveInfinity), ([double]::PositiveInfinity)))
    $probe.DesiredSize.Width
}
