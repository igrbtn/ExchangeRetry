<#
.SYNOPSIS
    ExchangeRetry v0.7.11 - Exchange Transport Manager GUI.
.DESCRIPTION
    WinForms GUI for monitoring and managing Microsoft Exchange transport.
    All Exchange operations run asynchronously via runspaces (lib/AsyncRunner.ps1).
    GUI never freezes; errors are caught gracefully.
.NOTES
    Version: 0.7.11
#>

#Requires -Version 5.1

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()

$scriptRoot = $PSScriptRoot

# Files downloaded as a ZIP carry the Mark-of-the-Web, which blocks dot-sourcing
# under RemoteSigned. Remove it so lib files load here and in async runspaces.
try {
    Get-ChildItem -Path $scriptRoot -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
} catch {}

# Load libraries; without them the GUI is unusable, so fail fast with a clear message
foreach ($libName in @('Core.ps1', 'Diagnostics.ps1', 'Monitoring.ps1', 'Views.ps1', 'AsyncRunner.ps1', 'AsyncRunnerWinForms.ps1')) {
    $libPath = Join-Path $scriptRoot "lib\$libName"
    try {
        . $libPath
    } catch {
        $msg = "Failed to load required library:`n$libPath`n`n$_`n`n" +
               "If the files were downloaded from the internet, unblock them:`n" +
               "  Get-ChildItem -Recurse '$scriptRoot' -Filter *.ps1 | Unblock-File`n`n" +
               "Or start with a relaxed policy for this session only:`n" +
               "  powershell.exe -ExecutionPolicy Bypass -File .\ExchangeRetry.ps1"
        [void][System.Windows.Forms.MessageBox]::Show($msg, 'ExchangeRetry - Startup Error', 'OK', 'Error')
        exit 1
    }
}

try { Initialize-AppData } catch {}
$script:Settings = try { Get-AppSettings } catch { @{} }

# --- Script-scope state -----------------------------------------------------
$script:Connected            = $false
$script:TransportServers     = @()
$script:TransportServersError = 'not connected yet'
$script:LastDashboardData    = $null
$script:LastQueueData        = @()
$script:LastMessageData      = @()
$script:LastErrorData        = @()
$script:LastTrackingResults  = @()
$script:LastProtocolData     = @()
$script:LastLogSearchResults = @()
$script:LastHeaderResult     = $null
$script:LastRulesData        = @()
$script:LastCertData         = @()
$script:LastStatisticsData   = @()
$script:LastReportText       = ''
$script:LogPaths             = $null

# ===============================================================================
# GUI HELPERS
# ===============================================================================

function New-StyledDGV {
    param([switch]$Multi)
    $dgv = New-Object System.Windows.Forms.DataGridView
    $dgv.ReadOnly = $true
    $dgv.AllowUserToAddRows = $false
    $dgv.AllowUserToDeleteRows = $false
    $dgv.SelectionMode = 'FullRowSelect'
    $dgv.AutoSizeColumnsMode = 'Fill'
    $dgv.RowHeadersVisible = $false
    $dgv.BackgroundColor = [System.Drawing.Color]::White
    $dgv.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(245,245,250)
    $dgv.BorderStyle = 'None'
    $dgv.Dock = 'Fill'
    if ($Multi) { $dgv.MultiSelect = $true } else { $dgv.MultiSelect = $false }
    return $dgv
}

function New-Btn {
    param([string]$Text, [int]$W=110, [string]$Color='')
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = $Text
    $btn.Width = $W
    $btn.Height = 28
    $btn.FlatStyle = 'Flat'
    $btn.Margin = New-Object System.Windows.Forms.Padding(3,4,3,4)
    if ($Color -eq 'Blue') {
        $btn.BackColor = [System.Drawing.Color]::FromArgb(50,100,200)
        $btn.ForeColor = [System.Drawing.Color]::White
    } elseif ($Color -eq 'Red') {
        $btn.BackColor = [System.Drawing.Color]::FromArgb(200,50,50)
        $btn.ForeColor = [System.Drawing.Color]::White
    } elseif ($Color -eq 'Green') {
        $btn.BackColor = [System.Drawing.Color]::FromArgb(50,150,80)
        $btn.ForeColor = [System.Drawing.Color]::White
    }
    return $btn
}

function New-ConsoleTextBox {
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ScrollBars = 'Both'
    $tb.WordWrap = $false
    $tb.ReadOnly = $true
    $tb.Font = New-Object System.Drawing.Font('Consolas', 11)
    $tb.BackColor = [System.Drawing.Color]::FromArgb(25,25,35)
    $tb.ForeColor = [System.Drawing.Color]::FromArgb(220,220,220)
    $tb.Dock = 'Fill'
    return $tb
}

function New-FlowBar {
    param([int]$H=40)
    $fp = New-Object System.Windows.Forms.FlowLayoutPanel
    $fp.Height = $H
    $fp.Dock = 'Top'
    $fp.FlowDirection = 'LeftToRight'
    $fp.WrapContents = $false
    $fp.Padding = New-Object System.Windows.Forms.Padding(2)
    return $fp
}

function New-BoldLabel {
    param([string]$Text)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $Text
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lbl.AutoSize = $true
    $lbl.Margin = New-Object System.Windows.Forms.Padding(4,8,4,4)
    return $lbl
}

function New-InlineLabel {
    param([string]$Text, [int]$MarginLeft=0)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $Text
    $lbl.AutoSize = $true
    $lbl.Margin = New-Object System.Windows.Forms.Padding($MarginLeft,8,4,4)
    return $lbl
}

function New-StateBar {
    # Own line above a grid for a failed or incomplete read; hidden otherwise
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Dock = 'Top'
    $lbl.Height = 24
    $lbl.AutoEllipsis = $true
    $lbl.TextAlign = 'MiddleLeft'
    $lbl.Visible = $false
    return $lbl
}

function Show-ReadState {
    # View of Get-LogReadView or Get-ReadFailureView: counter and state bar
    param([System.Windows.Forms.Label]$Counter, [System.Windows.Forms.Label]$Bar, $View)
    $Counter.Text = $View.Short
    $Counter.ForeColor = Get-LevelColor $View.Level
    $Bar.Text = $View.Text
    $Bar.ForeColor = Get-LevelColor $View.Level
    $Bar.Visible = [bool]$View.Text
}

function Show-Export {
    param([object]$Data, [string]$DefaultName='export')
    if (-not $Data -or ($Data | Measure-Object).Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('No data to export.','Export','OK','Information')
        return
    }
    $sfd = New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Filter = 'CSV Files (*.csv)|*.csv|JSON Files (*.json)|*.json'
    $sfd.FileName = "$DefaultName-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    if ($sfd.ShowDialog() -eq 'OK') {
        try {
            $fmt = if ($sfd.FileName -match '\.json$') { 'JSON' } else { 'CSV' }
            Export-ResultsToFile -Data $Data -FilePath $sfd.FileName -Format $fmt
            Update-StatusBar "Exported to $($sfd.FileName)"
        } catch {
            Update-StatusBar "Export error: $_"
        }
    }
}

function Update-StatusBar {
    param([string]$Text)
    try {
        if ($script:StatusLabel) {
            $script:StatusLabel.Text = $Text
        }
        if ($script:LastActionLabel) {
            $script:LastActionLabel.Text = "Last: $(Get-Date -Format 'HH:mm:ss') $Text"
        }
    } catch {}
}

function Set-DGVData {
    <#
    .SYNOPSIS
        Bind rows to a grid. With -KeyColumns the selection survives a refresh: the
        rows with the same key are selected again. When there are none (row gone,
        grid emptied by a failed read) nothing is selected, otherwise the
        grid picks its first row and the next action would hit another queue than
        the one the operator chose (R12).
    #>
    param(
        [System.Windows.Forms.DataGridView]$DGV,
        [array]$Data,
        [string[]]$KeyColumns = @()
    )
    # A binding error used to be swallowed here and left the grid empty without
    # a word (N5): report it in the status bar and the job console instead
    try {
        $keyOf = { param($row) (@($KeyColumns | ForEach-Object { "$($row.Cells[$_].Value)" }) -join "`n") }
        $selected = @{}
        $current = $null
        $hadRows = $KeyColumns.Count -gt 0 -and $DGV.Rows.Count -gt 0 -and
            @($KeyColumns | Where-Object { -not $DGV.Columns.Contains($_) }).Count -eq 0
        if ($hadRows) {
            foreach ($row in $DGV.SelectedRows) { $selected[(& $keyOf $row)] = $true }
            if ($DGV.CurrentRow) { $current = & $keyOf $DGV.CurrentRow }
        }

        $DGV.DataSource = $null
        $table = ConvertTo-DataTable -Data $Data
        if ($table) { $DGV.DataSource = $table }

        if ($KeyColumns.Count -gt 0 -and $DGV.Rows.Count -gt 0) {
            $match = @($DGV.Rows | Where-Object { $selected.ContainsKey((& $keyOf $_)) })
            # Moving the current cell selects its row, so it goes first
            $lead = @($match | Where-Object { (& $keyOf $_) -eq $current }) + $match | Select-Object -First 1
            $DGV.CurrentCell = if ($lead) { $lead.Cells[0] } else { $null }
            $DGV.ClearSelection()
            foreach ($row in $match) { $row.Selected = $true }
        }
    } catch {
        $msg = "Grid binding error: $_"
        $DGV.DataSource = $null
        Update-StatusBar $msg
        Write-AsyncLog ERROR $msg
        # The caller shows it on its tab
        throw $msg
    }
}

function Get-SelectedScope {
    try {
        if ($script:ScopeCombo -and $script:ScopeCombo.SelectedIndex -gt 0) {
            return $script:ScopeCombo.SelectedItem.ToString()
        }
    } catch {}
    return $null
}

function Get-ScopeServers {
    # Resolve the Scope selection to a server list. "(All Servers)" must expand to
    # every transport server: Get-Queue / Get-MessageTrackingLog without -Server
    # only read the local server, they never aggregate the organization.
    $scope = Get-SelectedScope
    if ($scope) { return ,@($scope) }
    $names = @()
    try {
        foreach ($ts in $script:TransportServers) {
            $n = if ($ts -is [string]) { $ts } else { "$($ts.Name)" }
            if ($n) { $names += $n }
        }
    } catch {}
    return ,@($names)
}

function Get-ScopeError {
    # Why "(All Servers)" covers the connected server only, or nothing (S4)
    if ((Get-ScopeServers).Count -gt 0) { return }
    if ($script:TransportServersError) { $script:TransportServersError } else { 'no transport server is known' }
}

function Test-ConnectedTo {
    # A dialog or a job may have let another Connect finish in between (S3)
    param([string]$Server)
    [bool]($script:Connected -and $Server -and $script:ConnectedServer -eq $Server)
}

function Clear-GridChoice {
    param([System.Windows.Forms.DataGridView]$DGV)
    $DGV.CurrentCell = $null
    $DGV.ClearSelection()
}

function Protect-GridChoice {
    <#
    .SYNOPSIS
        Only the operator selects a row (S6). A DataGridView picks its first row by
        itself when its tab is shown for the first time and whenever it gets the
        focus with nothing selected; the next action would then hit a row nobody
        chose. That happens after the events below, so the undo is posted.
    #>
    param([System.Windows.Forms.DataGridView]$DGV)
    $DGV.Add_HandleCreated({
        param($s, $e)
        [void]$s.BeginInvoke([Action[System.Windows.Forms.DataGridView]]{ param($g) Clear-GridChoice $g }, @($s))
    })
    $DGV.Add_Enter({
        param($s, $e)
        # With the mouse the grid selects nothing but the clicked row
        if ($s.SelectedRows.Count -gt 0 -or [System.Windows.Forms.Control]::MouseButtons -ne 'None') { return }
        [void]$s.BeginInvoke([Action[System.Windows.Forms.DataGridView]]{ param($g) Clear-GridChoice $g }, @($s))
    })
}

function Get-LevelColor {
    # Text color of a level returned by lib/Views.ps1
    param([string]$Level, [System.Drawing.Color]$Default = [System.Drawing.SystemColors]::ControlText)
    switch ($Level) {
        'Error'   { [System.Drawing.Color]::Red }
        'Warning' { [System.Drawing.Color]::FromArgb(200,150,0) }
        'Ok'      { [System.Drawing.Color]::Green }
        default   { $Default }
    }
}

function Set-RowLevelColor {
    # Background of a row by the level of its status column; no level, no change
    param([System.Windows.Forms.DataGridView]$Grid, [int]$RowIndex, [string]$Column, [string]$Kind)
    if ($RowIndex -lt 0 -or -not $Grid.Columns.Contains($Column)) { return }
    $row = $Grid.Rows[$RowIndex]
    $color = switch (Get-RowLevel -Kind $Kind -Value $row.Cells[$Column].Value) {
        'Error'   { if ($Kind -in 'Queue', 'Message') { [System.Drawing.Color]::FromArgb(255,200,200) } else { [System.Drawing.Color]::FromArgb(255,180,180) } }
        'Warning' { [System.Drawing.Color]::FromArgb(255,255,180) }
        'Notice'  { [System.Drawing.Color]::FromArgb(255,210,160) }
        'Ok'      { [System.Drawing.Color]::FromArgb(200,255,200) }
    }
    if ($color) { $row.DefaultCellStyle.BackColor = $color }
}

# ===============================================================================
# MAIN GUI FUNCTION
# ===============================================================================

function Show-ExchangeRetryGUI {

    # --- Form ----------------------------------------------------------------
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'ExchangeRetry v0.7.11 - Exchange Transport Manager'
    $form.Size = New-Object System.Drawing.Size(1400, 900)
    $form.MinimumSize = New-Object System.Drawing.Size(1100, 700)
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $form.StartPosition = 'CenterScreen'
    $form.KeyPreview = $true

    # Restore window size from settings
    try {
        if ($script:Settings.WindowWidth -and $script:Settings.WindowHeight) {
            $form.Size = New-Object System.Drawing.Size([int]$script:Settings.WindowWidth, [int]$script:Settings.WindowHeight)
        }
    } catch {}

    # --- Top Panel -----------------------------------------------------------
    $topPanel = New-FlowBar -H 44
    $topPanel.BackColor = [System.Drawing.Color]::FromArgb(240,240,245)

    $lblServer = New-BoldLabel -Text 'Exchange Server:'
    $txtServer = New-Object System.Windows.Forms.TextBox
    $txtServer.Width = 220
    $txtServer.Height = 24
    $txtServer.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    # Autocomplete from recent servers
    $txtServer.AutoCompleteMode = 'SuggestAppend'
    $txtServer.AutoCompleteSource = 'CustomSource'
    $autoComplete = New-Object System.Windows.Forms.AutoCompleteStringCollection
    try {
        if ($script:Settings.RecentServers) {
            foreach ($s in $script:Settings.RecentServers) { [void]$autoComplete.Add($s) }
        }
    } catch {}
    $txtServer.AutoCompleteCustomSource = $autoComplete
    # Try saved server, then auto-detect from EMS
    try {
        if ($script:Settings.LastServer) {
            $txtServer.Text = $script:Settings.LastServer
        } else {
            $detected = Get-LocalExchangeServer
            if ($detected) { $txtServer.Text = $detected }
        }
    } catch {}

    $btnConnect = New-Btn -Text 'Connect' -W 90 -Color 'Blue'
    $btnDisconnect = New-Btn -Text 'Disconnect' -W 90 -Color 'Red'
    $btnDisconnect.Visible = $false
    $lblConnStatus = New-InlineLabel -Text 'Not connected' -MarginLeft 6
    $lblConnStatus.ForeColor = [System.Drawing.Color]::Gray

    $lblScope = New-BoldLabel -Text 'Scope:'
    $script:ScopeCombo = New-Object System.Windows.Forms.ComboBox
    $script:ScopeCombo.Width = 200
    $script:ScopeCombo.DropDownStyle = 'DropDownList'
    $script:ScopeCombo.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    [void]$script:ScopeCombo.Items.Add('(All Servers)')
    $script:ScopeCombo.SelectedIndex = 0

    $chkAutoRefresh = New-Object System.Windows.Forms.CheckBox
    $chkAutoRefresh.Text = 'Auto-refresh'
    $chkAutoRefresh.AutoSize = $true
    $chkAutoRefresh.Margin = New-Object System.Windows.Forms.Padding(20,8,3,4)

    $topPanel.Controls.AddRange(@($lblServer, $txtServer, $btnConnect, $btnDisconnect, $lblConnStatus, $lblScope, $script:ScopeCombo, $chkAutoRefresh))
    $form.Controls.Add($topPanel)

    # --- Status Bar ----------------------------------------------------------
    $statusStrip = New-Object System.Windows.Forms.StatusStrip
    $script:StatusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:StatusLabel.Spring = $true
    $script:StatusLabel.TextAlign = 'MiddleLeft'
    $script:StatusLabel.Text = 'Ready'
    $script:LastActionLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:LastActionLabel.Text = ''
    $script:LastActionLabel.Alignment = 'Right'
    [void]$statusStrip.Items.Add($script:StatusLabel)
    [void]$statusStrip.Items.Add($script:LastActionLabel)
    $form.Controls.Add($statusStrip)

    # --- Job Console Panel (bottom) ------------------------------------------
    $jobPanel = New-JobConsolePanel -Height 130
    $form.Controls.Add($jobPanel)

    # --- Tab Control ---------------------------------------------------------
    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = 'Fill'
    $tabs.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $tabs.Padding = New-Object System.Drawing.Point(12, 4)
    $tabs.ItemSize = New-Object System.Drawing.Size(0, 28)

    # ===========================================================================
    # TAB 1: DASHBOARD
    # ===========================================================================
    $tabDash = New-Object System.Windows.Forms.TabPage
    $tabDash.Text = 'Dashboard'

    $dashToolbar = New-FlowBar -H 38
    $btnDashRefresh = New-Btn -Text 'Refresh' -W 90
    $dashToolbar.Controls.Add($btnDashRefresh)
    $tabDash.Controls.Add($dashToolbar)

    $dashSplit = New-Object System.Windows.Forms.SplitContainer
    $dashSplit.Dock = 'Fill'
    $dashSplit.Orientation = 'Horizontal'
    $dashSplit.SplitterDistance = 450

    $txtDashboard = New-ConsoleTextBox
    $dashSplit.Panel1.Controls.Add($txtDashboard)

    $alertPanel = New-Object System.Windows.Forms.Panel
    $alertPanel.Dock = 'Fill'
    $lblAlerts = New-BoldLabel -Text 'ALERTS: All clear'
    $lblAlerts.Dock = 'Top'
    $lblAlerts.ForeColor = [System.Drawing.Color]::Green
    $lblAlerts.Padding = New-Object System.Windows.Forms.Padding(4)
    $txtAlerts = New-ConsoleTextBox
    $alertPanel.Controls.Add($txtAlerts)
    $alertPanel.Controls.Add($lblAlerts)
    $dashSplit.Panel2.Controls.Add($alertPanel)

    $tabDash.Controls.Add($dashSplit)

    $refreshDashboard = {
        Update-StatusBar 'Refreshing dashboard...'
        $scopeVal = Get-ScopeServers
        Start-AsyncJob -Name 'Dashboard' -ScriptBlock {
            param($Server, $ScopeError)
            $data = Get-DashboardData -Server $Server -ScopeError $ScopeError
            return $data
        } -Parameters @{ Server = $scopeVal; ScopeError = (Get-ScopeError) } -OnComplete {
            param($result)
            try {
                $data = @($result) | Select-Object -First 1
                $script:LastDashboardData = $data
                if (-not $data) {
                    $txtDashboard.Text = 'Error: the refresh returned no data'
                    throw 'the refresh returned no data'
                }
                if ($data -and $data.PSObject.Properties['Text']) {
                    $txtDashboard.Text = "$($data.Text)"
                }
                # Alerts use the queues read by this refresh, never the Queues tab cache:
                # after a failed read that cache describes an earlier state (N7)
                $qd = @()
                $qErr = $null
                $qPart = $null
                if ($data -and $data.PSObject.Properties['QueueData'])  { $qd = @($data.QueueData) }
                if ($data -and $data.PSObject.Properties['QueueError']) { $qErr = $data.QueueError }
                if ($data -and $data.PSObject.Properties['QueueIncomplete']) { $qPart = $data.QueueIncomplete }
                $stats = @{}
                if ($data -and $data.PSObject.Properties['DeliveryStats'] -and $data.DeliveryStats -is [hashtable]) {
                    $stats = $data.DeliveryStats
                }
                $alerts = Test-TransportAlerts -QueueData $qd -DeliveryStats $stats -QueueError $qErr -QueueIncomplete $qPart
                $view = Get-AlertsView -Alerts $alerts
                $txtAlerts.Text = $view.Text
                $lblAlerts.Text = $view.Label
                $lblAlerts.ForeColor = Get-LevelColor $view.Level
                Update-StatusBar 'Dashboard refreshed'
            } catch {
                $view = Get-AlertsUnavailableView -Reason "$_"
                $txtAlerts.Text = $view.Text
                $lblAlerts.Text = $view.Label
                $lblAlerts.ForeColor = [System.Drawing.Color]::Red
                Update-StatusBar "Dashboard UI error: $_"
            }
        } -OnError {
            param($err)
            $txtDashboard.Text = "Error: $err"
            # Alerts of an earlier refresh no longer describe the server (W2)
            $view = Get-AlertsUnavailableView -Reason "$err"
            $txtAlerts.Text = $view.Text
            $lblAlerts.Text = $view.Label
            $lblAlerts.ForeColor = [System.Drawing.Color]::Red
            Update-StatusBar "Dashboard error: $err"
        }
    }
    $btnDashRefresh.Add_Click($refreshDashboard)

    # ===========================================================================
    # TAB 2: QUEUES (3-panel vertical split)
    # ===========================================================================
    $tabQueues = New-Object System.Windows.Forms.TabPage
    $tabQueues.Text = 'Queues'

    $queueSplitOuter = New-Object System.Windows.Forms.SplitContainer
    $queueSplitOuter.Dock = 'Fill'
    $queueSplitOuter.Orientation = 'Horizontal'
    $queueSplitOuter.SplitterDistance = 280

    $queueSplitInner = New-Object System.Windows.Forms.SplitContainer
    $queueSplitInner.Dock = 'Fill'
    $queueSplitInner.Orientation = 'Horizontal'
    $queueSplitInner.SplitterDistance = 250

    # --- Top: Queue grid ---
    $queueTopPanel = New-Object System.Windows.Forms.Panel
    $queueTopPanel.Dock = 'Fill'

    $queueToolbar = New-FlowBar -H 38
    $btnQueueRefresh = New-Btn -Text 'Refresh' -W 80
    $btnRetryQueue = New-Btn -Text 'Retry Queue' -W 100
    $txtQueueFilter = New-Object System.Windows.Forms.TextBox
    $txtQueueFilter.Width = 180
    $txtQueueFilter.Height = 24
    $txtQueueFilter.Margin = New-Object System.Windows.Forms.Padding(10,6,3,4)
    $lblQueueFilter = New-InlineLabel -Text 'Filter:'
    # Says when the grid was read, or that the last read failed (N7)
    $lblQueueState = New-InlineLabel -Text '' -MarginLeft 10
    $queueToolbar.Controls.AddRange(@($btnQueueRefresh, $btnRetryQueue, $lblQueueFilter, $txtQueueFilter, $lblQueueState))

    $dgvQueues = New-StyledDGV
    Protect-GridChoice $dgvQueues

    # Queue context menu
    $ctxQueue = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxQueueRetry = $ctxQueue.Items.Add('Retry Queue')
    $ctxQueueSuspend = $ctxQueue.Items.Add('Suspend Queue')
    $ctxQueueResume = $ctxQueue.Items.Add('Resume Queue')
    $ctxQueueCopyId = $ctxQueue.Items.Add('Copy Identity')
    $dgvQueues.ContextMenuStrip = $ctxQueue
    # A right click acts on the row under the cursor, not on the one selected before (W3)
    $dgvQueues.Add_CellMouseDown({
        param($s, $e)
        try {
            if ($e.Button -ne [System.Windows.Forms.MouseButtons]::Right -or $e.RowIndex -lt 0) { return }
            $s.ClearSelection()
            $s.Rows[$e.RowIndex].Selected = $true
            $col = if ($e.ColumnIndex -ge 0) { $e.ColumnIndex } else { 0 }
            $s.CurrentCell = $s.Rows[$e.RowIndex].Cells[$col]
        } catch {}
    })

    # Queue row color coding
    $dgvQueues.Add_CellFormatting({
        param($s, $e)
        try { Set-RowLevelColor -Grid $s -RowIndex $e.RowIndex -Column 'Status' -Kind 'Queue' } catch {}
    })

    $queueTopPanel.Controls.Add($dgvQueues)
    $queueTopPanel.Controls.Add($queueToolbar)
    $queueSplitOuter.Panel1.Controls.Add($queueTopPanel)

    # --- Middle: Messages grid ---
    $msgPanel = New-Object System.Windows.Forms.Panel
    $msgPanel.Dock = 'Fill'

    $msgToolbar = New-FlowBar -H 38
    $btnMsgRetry = New-Btn -Text 'Retry Selected' -W 110
    $btnMsgSuspend = New-Btn -Text 'Suspend Selected' -W 120
    $btnMsgRemove = New-Btn -Text 'Remove Selected' -W 115 -Color 'Red'
    $chkNDR = New-Object System.Windows.Forms.CheckBox
    $chkNDR.Text = 'NDR'
    $chkNDR.AutoSize = $true
    $chkNDR.Margin = New-Object System.Windows.Forms.Padding(10,8,3,4)
    # Only that the last load failed
    $lblMsgState = New-InlineLabel -Text '' -MarginLeft 10
    $msgToolbar.Controls.AddRange(@($btnMsgRetry, $btnMsgSuspend, $btnMsgRemove, $chkNDR, $lblMsgState))

    $dgvMessages = New-StyledDGV -Multi
    Protect-GridChoice $dgvMessages

    # Messages context menu
    $ctxMsg = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxMsgRetry = $ctxMsg.Items.Add('Retry')
    $ctxMsgSuspend = $ctxMsg.Items.Add('Suspend')
    $ctxMsgRemove = $ctxMsg.Items.Add('Remove')
    $ctxMsgCopyId = $ctxMsg.Items.Add('Copy MessageId')
    $ctxMsgTrack = $ctxMsg.Items.Add('Track in Message Tracking')
    $dgvMessages.ContextMenuStrip = $ctxMsg
    # Right click on a row outside the selection selects that row only; inside the
    # selection it keeps the multi-selection (W3)
    $dgvMessages.Add_CellMouseDown({
        param($s, $e)
        try {
            if ($e.Button -ne [System.Windows.Forms.MouseButtons]::Right -or $e.RowIndex -lt 0) { return }
            if ($s.Rows[$e.RowIndex].Selected) { return }
            $s.ClearSelection()
            $s.Rows[$e.RowIndex].Selected = $true
            $col = if ($e.ColumnIndex -ge 0) { $e.ColumnIndex } else { 0 }
            $s.CurrentCell = $s.Rows[$e.RowIndex].Cells[$col]
        } catch {}
    })

    # Message row color coding
    $dgvMessages.Add_CellFormatting({
        param($s, $e)
        try { Set-RowLevelColor -Grid $s -RowIndex $e.RowIndex -Column 'Status' -Kind 'Message' } catch {}
    })

    $msgPanel.Controls.Add($dgvMessages)
    $msgPanel.Controls.Add($msgToolbar)
    $queueSplitInner.Panel1.Controls.Add($msgPanel)

    # --- Bottom: Recent Errors ---
    $errorPanel = New-Object System.Windows.Forms.Panel
    $errorPanel.Dock = 'Fill'

    $errorToolbar = New-FlowBar -H 38
    $btnErrorRefresh = New-Btn -Text 'Refresh Errors' -W 110
    $btnErrorExport = New-Btn -Text 'Export...' -W 80
    $lblErrorSummary = New-InlineLabel -Text 'FAIL: 0 | DEFER: 0 | DSN: 0' -MarginLeft 10
    $errorToolbar.Controls.AddRange(@($btnErrorRefresh, $btnErrorExport, $lblErrorSummary))

    $dgvErrors = New-StyledDGV

    # Error row color coding
    $dgvErrors.Add_CellFormatting({
        param($s, $e)
        try { Set-RowLevelColor -Grid $s -RowIndex $e.RowIndex -Column 'EventId' -Kind 'Event' } catch {}
    })

    $errorPanel.Controls.Add($dgvErrors)
    $errorPanel.Controls.Add($errorToolbar)
    $queueSplitInner.Panel2.Controls.Add($errorPanel)

    $queueSplitOuter.Panel2.Controls.Add($queueSplitInner)
    $tabQueues.Controls.Add($queueSplitOuter)

    # --- Queue async actions ---
    $script:LastQueueTime = $null
    $showQueueFailure = {
        param([string]$reason)
        # Rows from an earlier read must not pass for the current state (N7)
        $script:LastQueueData = @()
        $script:LastMessageData = @()
        Set-DGVData -DGV $dgvQueues -Data @()
        Set-DGVData -DGV $dgvMessages -Data @()
        $lblMsgState.Text = ''
        $view = Get-QueuesUnavailableView -Reason $reason -LastRead $script:LastQueueTime
        $lblQueueState.Text = $view.Text
        $lblQueueState.ForeColor = Get-LevelColor $view.Level
        Update-StatusBar $view.Status
    }
    $showMessagesFailure = {
        param([string]$reason)
        $script:LastMessageData = @()
        Set-DGVData -DGV $dgvMessages -Data @()
        $view = Get-ReadFailureView -Label 'MESSAGES UNAVAILABLE' -Reason $reason
        $lblMsgState.Text = $view.Text
        $lblMsgState.ForeColor = Get-LevelColor $view.Level
        Update-StatusBar "Message load error: $reason"
    }
    $refreshQueues = {
        Update-StatusBar 'Refreshing queues...'
        $scopeVal = Get-ScopeServers
        Start-AsyncJob -Name 'Queues' -ScriptBlock {
            param($Server, $ScopeError)
            return Get-QueueRead -Server $Server -ScopeError $ScopeError
        } -Parameters @{ Server = $scopeVal; ScopeError = (Get-ScopeError) } -OnComplete {
            param($result, $state)
            try {
                $read = @($result) | Select-Object -First 1
                $script:LastQueueData = @($read.Queues)
                # The filter box as it is now: it may have changed while the job ran
                $filtered = @(Select-RowByText -Data $script:LastQueueData -Text $txtQueueFilter.Text)
                Set-DGVData -DGV $dgvQueues -Data $filtered -KeyColumns 'Identity'
                $script:LastQueueTime = Get-Date
                $view = Get-QueueStateView -Errors $read.Errors -Count $filtered.Count -At $script:LastQueueTime
                $lblQueueState.Text = $view.Text
                $lblQueueState.ForeColor = Get-LevelColor $view.Level ([System.Drawing.Color]::DimGray)
                Update-StatusBar $view.Status
            } catch {
                & $showQueueFailure "$_"
            }
        } -OnError {
            param($err, $state)
            & $showQueueFailure "$err"
        }
    }
    $btnQueueRefresh.Add_Click($refreshQueues)
    $txtQueueFilter.Add_TextChanged({
        # Filter is local-only (no async needed), just re-filter cached data
        try {
            $filtered = @(Select-RowByText -Data $script:LastQueueData -Text $txtQueueFilter.Text)
            Set-DGVData -DGV $dgvQueues -Data $filtered -KeyColumns 'Identity'
        } catch {}
    })

    # Retry / Suspend / Resume Queue share one flow: confirm, run the lib function
    # in a job, write the outcome to the operator log. The queue identity reaches
    # the callbacks through -State: the click handler's variables are gone by then.
    $runQueueAction = {
        param([string]$Action, [string]$Verb)
        if ($dgvQueues.SelectedRows.Count -eq 0) { Update-StatusBar "$Verb queue: select a queue first"; return }
        $identity = "$($dgvQueues.SelectedRows[0].Cells['Identity'].Value)"
        $confirm = [System.Windows.Forms.MessageBox]::Show("$Verb queue '$identity'?", 'Confirm', 'YesNo', 'Question')
        if ($confirm -ne 'Yes') { return }
        Start-AsyncJob -Name "$Action $identity" -ScriptBlock {
            param($Action, $Identity)
            switch ($Action) {
                'RetryQueue'   { Invoke-QueueRetry -QueueIdentity $Identity }
                'SuspendQueue' { Invoke-QueueSuspend -QueueIdentity $Identity }
                'ResumeQueue'  { Invoke-QueueResume -QueueIdentity $Identity }
            }
        } -Parameters @{ Action = $Action; Identity = $identity } -State @{ Action = $Action; Identity = $identity } -OnComplete {
            param($r, $state)
            $view = Get-QueueActionView -Action $state.Action -Identity $state.Identity -Result @($r)
            Write-OperatorLog -Action $state.Action -Target $state.Identity -Details $view.LogDetails
            Update-StatusBar $view.Status
            if ($view.Outcome -eq 'Done') { & $refreshQueues }
            if ($view.Label) {
                $lblQueueState.Text = $view.Label
                $lblQueueState.ForeColor = [System.Drawing.Color]::FromArgb(200,120,0)
            }
        } -OnError {
            param($err, $state)
            Write-OperatorLog -Action $state.Action -Target $state.Identity -Details "FAILED: $err"
            Update-StatusBar "$($state.Action) error: $err"
        }
    }

    $btnRetryQueue.Add_Click({
        try { & $runQueueAction 'RetryQueue' 'Retry' } catch { Update-StatusBar "Retry queue error: $_" }
    })
    $ctxQueueRetry.Add_Click({
        $btnRetryQueue.PerformClick()
    })

    $ctxQueueSuspend.Add_Click({
        try { & $runQueueAction 'SuspendQueue' 'Suspend' } catch { Update-StatusBar "Suspend queue error: $_" }
    })

    $ctxQueueResume.Add_Click({
        try { & $runQueueAction 'ResumeQueue' 'Resume' } catch { Update-StatusBar "Resume queue error: $_" }
    })

    $ctxQueueCopyId.Add_Click({
        try {
            if ($dgvQueues.SelectedRows.Count -gt 0) {
                $identity = "$($dgvQueues.SelectedRows[0].Cells['Identity'].Value)"
                [System.Windows.Forms.Clipboard]::SetText($identity)
                Update-StatusBar "Copied: $identity"
            }
        } catch {}
    })

    # Double-click queue -> load messages (async)
    $dgvQueues.Add_CellDoubleClick({
        param($s, $e)
        try {
            if ($e.RowIndex -lt 0) { return }
            $identity = "$($dgvQueues.Rows[$e.RowIndex].Cells['Identity'].Value)"
            Update-StatusBar "Loading messages for $identity..."
            Start-AsyncJob -Name "Messages $identity" -ScriptBlock {
                param($Identity)
                return @(Get-QueueMessages -QueueIdentity $Identity)
            } -Parameters @{ Identity = $identity } -OnComplete {
                param($result)
                try {
                    $script:LastMessageData = @($result)
                    Set-DGVData -DGV $dgvMessages -Data $script:LastMessageData -KeyColumns 'Identity'
                    $lblMsgState.Text = ''
                    Update-StatusBar "Messages: $($script:LastMessageData.Count) loaded"
                } catch {
                    & $showMessagesFailure "$_"
                }
            } -OnError {
                param($err)
                & $showMessagesFailure "$err"
            }
        } catch {}
    })

    # --- Message actions (async) ---
    # Queue message cmdlets (Resume/Suspend/Remove-Message) take the queue message Identity
    # (Server\Queue\Sequence), not the Internet MessageId
    # Identity, sender and subject of the selected rows, for the confirmation text (W3)
    $getSelectedMessages = {
        $sel = @()
        try {
            $cols = @($dgvMessages.Columns | ForEach-Object { $_.Name })
            # SelectedRows lists rows in reverse click order; the prompt lists them as the grid does
            foreach ($row in @($dgvMessages.SelectedRows | Sort-Object Index)) {
                $mid = "$($row.Cells['Identity'].Value)"
                if (-not $mid) { continue }
                $sel += [PSCustomObject]@{
                    Identity    = $mid
                    FromAddress = if ($cols -contains 'FromAddress') { "$($row.Cells['FromAddress'].Value)" } else { '' }
                    Subject     = if ($cols -contains 'Subject') { "$($row.Cells['Subject'].Value)" } else { '' }
                }
            }
        } catch {}
        return $sel
    }

    # Shared completion handler: per-item results from lib functions -> status + operator log
    $reportMessageOpResults = {
        param($results, $action)
        $view = Get-MessageActionView -Action $action -Results @($results)
        foreach ($entry in $view.LogEntries) {
            try { Write-OperatorLog -Action $action -Target $entry.Target -Details $entry.Details } catch {}
        }
        Update-StatusBar $view.Status
    }

    $btnMsgRetry.Add_Click({
        try {
            $sel = @(& $getSelectedMessages)
            if ($sel.Count -eq 0) { Update-StatusBar 'Select a message first'; return }
            $ids = @($sel | ForEach-Object { $_.Identity })
            $confirm = [System.Windows.Forms.MessageBox]::Show((Format-MessageActionPrompt -Verb 'Retry' -Messages $sel), 'Confirm', 'YesNo', 'Question')
            if ($confirm -eq 'Yes') {
                Start-AsyncJob -Name "RetryMessages ($($ids.Count))" -ScriptBlock {
                    param($MessageIds)
                    return @(Invoke-MessageRetry -MessageIdentities $MessageIds)
                } -Parameters @{ MessageIds = $ids } -OnComplete {
                    param($r)
                    & $reportMessageOpResults $r 'RetryMessage'
                } -OnError {
                    param($err)
                    Update-StatusBar "Retry error: $err"
                }
            }
        } catch { Update-StatusBar "Retry messages error: $_" }
    })
    $ctxMsgRetry.Add_Click({ $btnMsgRetry.PerformClick() })

    $btnMsgSuspend.Add_Click({
        try {
            $sel = @(& $getSelectedMessages)
            if ($sel.Count -eq 0) { Update-StatusBar 'Select a message first'; return }
            $ids = @($sel | ForEach-Object { $_.Identity })
            $confirm = [System.Windows.Forms.MessageBox]::Show((Format-MessageActionPrompt -Verb 'Suspend' -Messages $sel), 'Confirm', 'YesNo', 'Question')
            if ($confirm -eq 'Yes') {
                Start-AsyncJob -Name "SuspendMessages ($($ids.Count))" -ScriptBlock {
                    param($MessageIds)
                    return @(Suspend-QueueMessages -MessageIdentities $MessageIds)
                } -Parameters @{ MessageIds = $ids } -OnComplete {
                    param($r)
                    & $reportMessageOpResults $r 'SuspendMessage'
                } -OnError {
                    param($err)
                    Update-StatusBar "Suspend error: $err"
                }
            }
        } catch { Update-StatusBar "Suspend messages error: $_" }
    })
    $ctxMsgSuspend.Add_Click({ $btnMsgSuspend.PerformClick() })

    $btnMsgRemove.Add_Click({
        try {
            $sel = @(& $getSelectedMessages)
            if ($sel.Count -eq 0) { Update-StatusBar 'Select a message first'; return }
            $ids = @($sel | ForEach-Object { $_.Identity })
            $ndr = $chkNDR.Checked
            $msg = Format-MessageActionPrompt -Verb 'Remove' -Messages $sel -WithNDR:$ndr
            $confirm = [System.Windows.Forms.MessageBox]::Show($msg, 'Confirm', 'YesNo', 'Warning')
            if ($confirm -eq 'Yes') {
                Start-AsyncJob -Name "RemoveMessages ($($ids.Count))" -ScriptBlock {
                    param($MessageIds, $WithNDR)
                    return @(Remove-QueueMessages -MessageIdentities $MessageIds -WithNDR:$WithNDR)
                } -Parameters @{ MessageIds = $ids; WithNDR = $ndr } -State @{ WithNDR = [bool]$ndr } -OnComplete {
                    param($r, $state)
                    & $reportMessageOpResults $r ('RemoveMessage(NDR={0})' -f $state.WithNDR)
                } -OnError {
                    param($err)
                    Update-StatusBar "Remove error: $err"
                }
            }
        } catch { Update-StatusBar "Remove messages error: $_" }
    })
    $ctxMsgRemove.Add_Click({ $btnMsgRemove.PerformClick() })

    $ctxMsgCopyId.Add_Click({
        try {
            if ($dgvMessages.SelectedRows.Count -gt 0) {
                $mid = "$($dgvMessages.SelectedRows[0].Cells['InternetMessageId'].Value)"
                [System.Windows.Forms.Clipboard]::SetText($mid)
                Update-StatusBar "Copied: $mid"
            }
        } catch {}
    })

    # Track in Message Tracking context menu
    $ctxMsgTrack.Add_Click({
        try {
            if ($dgvMessages.SelectedRows.Count -gt 0) {
                $mid = "$($dgvMessages.SelectedRows[0].Cells['InternetMessageId'].Value)"
                $txtTrackMsgId.Text = $mid
                $tabs.SelectedTab = $tabTracking
            }
        } catch {}
    })

    # --- Error actions (async) ---
    $showErrorsFailure = {
        param([string]$reason)
        # Zero counts would read as 'no errors' (B4)
        $script:LastErrorData = @()
        Set-DGVData -DGV $dgvErrors -Data @()
        $view = Get-ReadFailureView -Label 'ERRORS UNAVAILABLE' -Reason $reason
        $lblErrorSummary.Text = $view.Text
        $lblErrorSummary.ForeColor = Get-LevelColor $view.Level
        Update-StatusBar "Error refresh: $reason"
    }
    $refreshErrors = {
        Update-StatusBar 'Refreshing errors...'
        $scopeVal = Get-ScopeServers
        Start-AsyncJob -Name 'RecentErrors' -ScriptBlock {
            param($Server, $ScopeError)
            return Get-RecentErrorRead -Server $Server -ScopeError $ScopeError
        } -Parameters @{ Server = $scopeVal; ScopeError = (Get-ScopeError) } -OnComplete {
            param($result)
            try {
                $read = @($result) | Select-Object -First 1
                $script:LastErrorData = @($read.Events)
                Set-DGVData -DGV $dgvErrors -Data $script:LastErrorData -KeyColumns 'Timestamp', 'EventId', 'MessageId'

                $view = Get-ErrorSummaryView -Read $read
                $lblErrorSummary.Text = $view.Text
                $lblErrorSummary.ForeColor = if ($view.Warn) { [System.Drawing.Color]::Red } else { [System.Drawing.SystemColors]::ControlText }
                Update-StatusBar "Errors: $($script:LastErrorData.Count) loaded"
            } catch {
                & $showErrorsFailure "$_"
            }
        } -OnError {
            param($err)
            & $showErrorsFailure "$err"
        }
    }
    $btnErrorRefresh.Add_Click($refreshErrors)
    $btnErrorExport.Add_Click({ Show-Export -Data $script:LastErrorData -DefaultName 'errors' })

    # Double-click error -> Message Tracking
    $dgvErrors.Add_CellDoubleClick({
        param($s, $e)
        try {
            if ($e.RowIndex -lt 0) { return }
            $midCol = $null
            foreach ($c in $s.Columns) { if ($c.Name -eq 'MessageId') { $midCol = $c.Index; break } }
            if ($null -ne $midCol) {
                $mid = "$($dgvErrors.Rows[$e.RowIndex].Cells[$midCol].Value)"
                if ($mid) {
                    $txtTrackMsgId.Text = $mid
                    $tabs.SelectedTab = $tabTracking
                }
            }
        } catch {}
    })

    # ===========================================================================
    # TAB 3: MESSAGE TRACKING
    # ===========================================================================
    $tabTracking = New-Object System.Windows.Forms.TabPage
    $tabTracking.Text = 'Message Tracking'

    $trackPanel = New-Object System.Windows.Forms.Panel
    $trackPanel.Dock = 'Fill'

    # Search bar row 1
    $trackBar1 = New-FlowBar -H 38
    $lblTrkMsgId = New-InlineLabel -Text 'Message-ID:'
    $txtTrackMsgId = New-Object System.Windows.Forms.TextBox
    $txtTrackMsgId.Width = 260
    $txtTrackMsgId.Height = 24
    $txtTrackMsgId.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    $lblTrkSender = New-InlineLabel -Text 'Sender:'
    $txtTrackSender = New-Object System.Windows.Forms.TextBox
    $txtTrackSender.Width = 180
    $txtTrackSender.Height = 24
    $txtTrackSender.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    $lblTrkRecip = New-InlineLabel -Text 'Recipient:'
    $txtTrackRecip = New-Object System.Windows.Forms.TextBox
    $txtTrackRecip.Width = 180
    $txtTrackRecip.Height = 24
    $txtTrackRecip.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $trackBar1.Controls.AddRange(@($lblTrkMsgId, $txtTrackMsgId, $lblTrkSender, $txtTrackSender, $lblTrkRecip, $txtTrackRecip))

    # Search bar row 2
    $trackBar2 = New-FlowBar -H 38
    $lblTrkStart = New-InlineLabel -Text 'Start:'
    $dtpStart = New-Object System.Windows.Forms.DateTimePicker
    $dtpStart.Format = 'Custom'
    $dtpStart.CustomFormat = 'yyyy-MM-dd HH:mm'
    $dtpStart.Width = 150
    $dtpStart.Value = (Get-Date).AddDays(-1)
    $dtpStart.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    $lblTrkEnd = New-InlineLabel -Text 'End:'
    $dtpEnd = New-Object System.Windows.Forms.DateTimePicker
    $dtpEnd.Format = 'Custom'
    $dtpEnd.CustomFormat = 'yyyy-MM-dd HH:mm'
    $dtpEnd.Width = 150
    $dtpEnd.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    # End follows the clock until the user picks a value (N1): the picker is filled
    # once at startup, and a search with that frozen End misses all newer mail
    $script:TrackEndUserSet = $false
    $script:TrackEndSetting = $false
    # Shows whether End follows the clock or is fixed, and 'Now' goes back to following (W5).
    # Last in the row: its text changes length and must not push Search off a narrow window (R11)
    $lblTrkEndMode = New-InlineLabel -Text '' -MarginLeft 0
    $btnTrkEndNow = New-Btn -Text 'Now' -W 50
    $updateTrackEndMode = {
        $view = Get-TrackingEndView -UserSet $script:TrackEndUserSet -End $dtpEnd.Value
        $lblTrkEndMode.Text = $view.Text
        $lblTrkEndMode.ForeColor = if ($view.Fixed) { [System.Drawing.Color]::FromArgb(200,120,0) } else { [System.Drawing.Color]::DimGray }
        $btnTrkEndNow.Enabled = $view.Fixed
    }
    $dtpEnd.Add_ValueChanged({
        if (-not $script:TrackEndSetting) {
            $script:TrackEndUserSet = $true
            & $updateTrackEndMode
        }
    })
    $btnTrkEndNow.Add_Click({
        $script:TrackEndUserSet = $false
        $script:TrackEndSetting = $true
        try { $dtpEnd.Value = Get-Date } finally { $script:TrackEndSetting = $false }
        & $updateTrackEndMode
    })
    & $updateTrackEndMode
    $lblTrkEvent = New-InlineLabel -Text 'EventId:'
    $cmbEventId = New-Object System.Windows.Forms.ComboBox
    $cmbEventId.DropDownStyle = 'DropDownList'
    $cmbEventId.Width = 120
    $cmbEventId.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    @('All','RECEIVE','SEND','DELIVER','SUBMIT','FAIL','DSN','DEFER','EXPAND','REDIRECT','RESOLVE','TRANSFER','POISONMESSAGE') | ForEach-Object { [void]$cmbEventId.Items.Add($_) }
    $cmbEventId.SelectedIndex = 0
    $lblTrkSubject = New-InlineLabel -Text 'Subject:'
    $txtTrackSubject = New-Object System.Windows.Forms.TextBox
    $txtTrackSubject.Width = 150
    $txtTrackSubject.Height = 24
    $txtTrackSubject.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    $btnTrackSearch = New-Btn -Text 'Search' -W 80 -Color 'Blue'
    $trackBar2.Controls.AddRange(@($lblTrkStart, $dtpStart, $lblTrkEnd, $dtpEnd, $btnTrkEndNow, $lblTrkEvent, $cmbEventId, $lblTrkSubject, $txtTrackSubject, $btnTrackSearch, $lblTrkEndMode))

    # Results grid
    $dgvTracking = New-StyledDGV -Multi
    Protect-GridChoice $dgvTracking

    # EventId color map
    $script:EventIdColors = @{
        'DELIVER'       = [System.Drawing.Color]::FromArgb(200,255,200)   # green
        'FAIL'          = [System.Drawing.Color]::FromArgb(255,180,180)   # red
        'DEFER'         = [System.Drawing.Color]::FromArgb(255,255,180)   # yellow
        'SEND'          = [System.Drawing.Color]::FromArgb(200,240,255)   # light blue
        'RECEIVE'       = [System.Drawing.Color]::FromArgb(230,230,255)   # lavender
        'DSN'           = [System.Drawing.Color]::FromArgb(255,210,160)   # orange
        'SUBMIT'        = [System.Drawing.Color]::FromArgb(220,235,255)   # pale blue
        'RESOLVE'       = [System.Drawing.Color]::FromArgb(230,255,240)   # mint
        'EXPAND'        = [System.Drawing.Color]::FromArgb(240,230,255)   # lilac
        'REDIRECT'      = [System.Drawing.Color]::FromArgb(255,230,240)   # pink
        'TRANSFER'      = [System.Drawing.Color]::FromArgb(220,245,245)   # teal
        'POISONMESSAGE' = [System.Drawing.Color]::FromArgb(255,150,150)   # dark red
    }
    # Highlighted MessageId (set on row click)
    $script:HighlightedMessageId = $null
    # Cached bold font for highlight rows (creating a Font per CellFormatting call leaks GDI handles)
    $script:TrackingBoldFont = $null

    # Tracking row color coding by EventId + MessageId highlight
    $dgvTracking.Add_CellFormatting({
        param($s, $e)
        try {
            if ($e.RowIndex -lt 0) { return }
            $row = $s.Rows[$e.RowIndex]

            # MessageId highlight takes priority
            if ($script:HighlightedMessageId) {
                $msgIdCol = $null
                foreach ($c in $s.Columns) { if ($c.Name -eq 'MessageId') { $msgIdCol = $c.Index; break } }
                if ($null -ne $msgIdCol) {
                    $msgId = "$($row.Cells[$msgIdCol].Value)"
                    if ($msgId -eq $script:HighlightedMessageId) {
                        if (-not $script:TrackingBoldFont) {
                            $script:TrackingBoldFont = New-Object System.Drawing.Font($s.Font, [System.Drawing.FontStyle]::Bold)
                        }
                        $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(180,210,255)
                        $row.DefaultCellStyle.Font = $script:TrackingBoldFont
                        return
                    }
                }
            }

            # EventId color coding
            $eventCol = $null
            foreach ($c in $s.Columns) { if ($c.Name -eq 'EventId') { $eventCol = $c.Index; break } }
            if ($null -ne $eventCol) {
                $val = "$($row.Cells[$eventCol].Value)"
                if ($script:EventIdColors.ContainsKey($val)) {
                    $row.DefaultCellStyle.BackColor = $script:EventIdColors[$val]
                    $row.DefaultCellStyle.Font = $s.Font
                }
            }
        } catch {}
    })

    # Click row to highlight all events with same MessageId
    $dgvTracking.Add_CellClick({
        param($s, $e)
        try {
            if ($e.RowIndex -lt 0) { return }
            $msgIdCol = $null
            foreach ($c in $s.Columns) { if ($c.Name -eq 'MessageId') { $msgIdCol = $c.Index; break } }
            if ($null -ne $msgIdCol) {
                $clickedMsgId = "$($s.Rows[$e.RowIndex].Cells[$msgIdCol].Value)"
                if ($script:HighlightedMessageId -eq $clickedMsgId) {
                    # Click same MessageId again to clear highlight
                    $script:HighlightedMessageId = $null
                } else {
                    $script:HighlightedMessageId = $clickedMsgId
                }
                $s.Invalidate()
            }
        } catch {}
    })

    # Tracking context menu
    $ctxTracking = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxTrkPath = $ctxTracking.Items.Add('Show Message Path')
    $ctxTrkCopyMsgId = $ctxTracking.Items.Add('Copy MessageId')
    $ctxTrkCopySender = $ctxTracking.Items.Add('Copy Sender')
    $ctxTrkExport = $ctxTracking.Items.Add('Export Selected')
    $dgvTracking.ContextMenuStrip = $ctxTracking

    # Bottom bar
    $trackBottom = New-FlowBar -H 38
    $btnTrackExport = New-Btn -Text 'Export...' -W 80
    $btnTrackCSV = New-Btn -Text 'Export CSV' -W 90 -Color 'Green'
    $btnShowPath = New-Btn -Text 'Show Message Path' -W 140
    $btnCrossTrace = New-Btn -Text 'Cross-Server Trace' -W 140
    $btnColumns = New-Btn -Text 'Columns...' -W 90
    $lblTrackCount = New-InlineLabel -Text '0 results' -MarginLeft 10
    $trackBottom.Dock = 'Bottom'
    $trackBottom.Controls.AddRange(@($btnTrackExport, $btnTrackCSV, $btnShowPath, $btnCrossTrace, $btnColumns, $lblTrackCount))

    $trackPanel.Controls.Add($dgvTracking)
    $trackPanel.Controls.Add($trackBottom)
    $trackPanel.Controls.Add($trackBar2)
    $trackPanel.Controls.Add($trackBar1)
    $tabTracking.Controls.Add($trackPanel)

    # --- Tracking actions (async) ---
    $showTrackFailure = {
        param([string]$reason)
        # Rows of an earlier search would pass for the answer to this one (S5)
        $script:LastTrackingResults = @()
        Set-DGVData -DGV $dgvTracking -Data @()
        $lblTrackCount.Text = "SEARCH FAILED at $((Get-Date).ToString('HH:mm:ss')): $reason"
        $lblTrackCount.ForeColor = [System.Drawing.Color]::Red
        Update-StatusBar "Tracking error: $reason"
    }
    $doTrackSearch = {
        Update-StatusBar 'Searching message tracking logs...'
        $endValue = Resolve-TrackingEnd -End $dtpEnd.Value -UserSet $script:TrackEndUserSet
        if (-not $script:TrackEndUserSet) {
            $script:TrackEndSetting = $true
            try { $dtpEnd.Value = $endValue } finally { $script:TrackEndSetting = $false }
        }
        $searchParams = New-TrackingSearchParams -Start $dtpStart.Value -End $endValue `
            -MessageId $txtTrackMsgId.Text -Sender $txtTrackSender.Text -Recipient $txtTrackRecip.Text `
            -Subject $txtTrackSubject.Text -EventId "$($cmbEventId.SelectedItem)" -Server (Get-ScopeServers)
        $searchParams['ScopeError'] = Get-ScopeError

        Start-AsyncJob -Name 'MessageTracking' -ScriptBlock {
            param($Params)
            return Get-MessageTrackingRead @Params
        } -Parameters @{ Params = $searchParams } -OnComplete {
            param($result)
            try {
                $read = @($result) | Select-Object -First 1
                $script:LastTrackingResults = @($read.Events)
                Set-DGVData -DGV $dgvTracking -Data $script:LastTrackingResults -KeyColumns 'Timestamp', 'EventId', 'MessageId'
                $view = Get-TrackingResultView -Read $read
                $lblTrackCount.Text = $view.Text
                $lblTrackCount.ForeColor = Get-LevelColor $view.Level
                Update-StatusBar "Tracking: $($view.Text)"
            } catch {
                & $showTrackFailure "$_"
            }
        } -OnError {
            param($err)
            & $showTrackFailure "$err"
        }
    }
    $btnTrackSearch.Add_Click($doTrackSearch)
    $btnTrackExport.Add_Click({ Show-Export -Data $script:LastTrackingResults -DefaultName 'tracking' })

    # Quick CSV export
    $btnTrackCSV.Add_Click({
        try {
            if (-not $script:LastTrackingResults -or $script:LastTrackingResults.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show('No data to export.','Export','OK','Information')
                return
            }
            $sfd = New-Object System.Windows.Forms.SaveFileDialog
            $sfd.Filter = 'CSV Files (*.csv)|*.csv'
            $sfd.FileName = "tracking-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
            if ($sfd.ShowDialog() -eq 'OK') {
                # Export only visible columns in current order
                $visibleCols = @()
                foreach ($col in $dgvTracking.Columns) {
                    if ($col.Visible) { $visibleCols += $col.Name }
                }
                $script:LastTrackingResults | Select-Object $visibleCols |
                    Export-Csv -Path $sfd.FileName -NoTypeInformation -Encoding UTF8
                Update-StatusBar "Exported to $($sfd.FileName)"
            }
        } catch { Update-StatusBar "CSV export error: $_" }
    })

    # Column chooser dialog
    $btnColumns.Add_Click({
        try {
            if ($dgvTracking.Columns.Count -eq 0) { return }

            $colForm = New-Object System.Windows.Forms.Form
            $colForm.Text = 'Choose Columns'
            $colForm.Size = New-Object System.Drawing.Size(350, 500)
            $colForm.StartPosition = 'CenterParent'
            $colForm.FormBorderStyle = 'FixedDialog'
            $colForm.MaximizeBox = $false
            $colForm.MinimizeBox = $false

            $clb = New-Object System.Windows.Forms.CheckedListBox
            $clb.Dock = 'Fill'
            $clb.CheckOnClick = $true
            $clb.Font = New-Object System.Drawing.Font('Segoe UI', 10)

            foreach ($col in $dgvTracking.Columns) {
                $idx = $clb.Items.Add($col.Name)
                $clb.SetItemChecked($idx, $col.Visible)
            }

            $btnPanel = New-Object System.Windows.Forms.FlowLayoutPanel
            $btnPanel.Dock = 'Bottom'
            $btnPanel.Height = 40
            $btnPanel.FlowDirection = 'RightToLeft'
            $btnPanel.Padding = New-Object System.Windows.Forms.Padding(4)

            $btnApply = New-Btn -Text 'Apply' -W 80 -Color 'Blue'
            $btnSelectAll = New-Btn -Text 'Select All' -W 90
            $btnSelectNone = New-Btn -Text 'Select None' -W 90

            $btnApply.Add_Click({
                for ($i = 0; $i -lt $clb.Items.Count; $i++) {
                    $colName = $clb.Items[$i]
                    $dgvTracking.Columns[$colName].Visible = $clb.GetItemChecked($i)
                }
                $colForm.Close()
            })
            $btnSelectAll.Add_Click({
                for ($i = 0; $i -lt $clb.Items.Count; $i++) { $clb.SetItemChecked($i, $true) }
            })
            $btnSelectNone.Add_Click({
                for ($i = 0; $i -lt $clb.Items.Count; $i++) { $clb.SetItemChecked($i, $false) }
            })

            $btnPanel.Controls.AddRange(@($btnApply, $btnSelectNone, $btnSelectAll))
            $colForm.Controls.Add($clb)
            $colForm.Controls.Add($btnPanel)
            $colForm.ShowDialog()
        } catch { Update-StatusBar "Column chooser error: $_" }
    })

    $showMessagePath = {
        try {
            if ($dgvTracking.SelectedRows.Count -eq 0) { Update-StatusBar 'Select a row in the results first'; return }
            $mid = "$($dgvTracking.SelectedRows[0].Cells['MessageId'].Value)"
            if (-not $mid) { return }
            $pathForm = New-Object System.Windows.Forms.Form
            $pathForm.Text = "Message Path: $mid"
            $pathForm.Size = New-Object System.Drawing.Size(800, 500)
            $pathForm.StartPosition = 'CenterParent'
            $pathTxt = New-ConsoleTextBox
            $pathTxt.Text = Format-MessagePath -MessageId $mid -Events $script:LastTrackingResults
            $pathForm.Controls.Add($pathTxt)
            $pathForm.ShowDialog()
        } catch { Update-StatusBar "Path error: $_" }
    }
    $btnShowPath.Add_Click($showMessagePath)
    $ctxTrkPath.Add_Click($showMessagePath)

    $showCrossTrace = {
        param($state, $view)
        $crossForm = New-Object System.Windows.Forms.Form
        $crossForm.Text = "Cross-Server Trace: $($state.MessageId) (servers: $($state.Servers))"
        $crossForm.Size = New-Object System.Drawing.Size(900, 600)
        $crossForm.StartPosition = 'CenterParent'
        $crossDGV = New-StyledDGV
        $crossBar = New-StateBar
        $crossBar.Text = $view.Text
        $crossBar.ForeColor = Get-LevelColor $view.Level
        $crossBar.Visible = $true
        $crossForm.Controls.Add($crossDGV)
        $crossForm.Controls.Add($crossBar)
        Set-DGVData -DGV $crossDGV -Data $view.Events
        Update-StatusBar "Cross-server trace: $($view.Text)"
        [void]$crossForm.ShowDialog()
    }
    $showCrossTraceFailure = {
        param($state, [string]$reason)
        $view = Get-ReadFailureView -Label 'TRACE FAILED' -Reason $reason
        & $showCrossTrace $state ([PSCustomObject]@{ Events = @(); Text = $view.Text; Level = $view.Level })
    }
    $btnCrossTrace.Add_Click({
        try {
            if ($dgvTracking.SelectedRows.Count -eq 0) { Update-StatusBar 'Select a row in the results first'; return }
            $mid = "$($dgvTracking.SelectedRows[0].Cells['MessageId'].Value)"
            if (-not $mid) { return }
            Update-StatusBar "Cross-server trace for $mid..."
            $serverList = Get-ScopeServers
            if ($serverList.Count -eq 0) {
                if (-not $script:ConnectedServer) { Update-StatusBar 'Cross-server trace: connect to a server first'; return }
                $serverList = @($script:ConnectedServer)
            }
            Start-AsyncJob -Name "CrossTrace $mid" -ScriptBlock {
                param($MessageId, $Servers)
                return @(Trace-CrossServerMessage -MessageId $MessageId -Servers $Servers)
            } -Parameters @{ MessageId = $mid; Servers = $serverList } -State @{ MessageId = $mid; Servers = ($serverList -join ', '); ScopeError = (Get-ScopeError) } -OnComplete {
                param($result, $state)
                try {
                    & $showCrossTrace $state (Get-CrossTraceView -Rows @($result) -ScopeError $state.ScopeError)
                } catch {
                    & $showCrossTraceFailure $state "$_"
                }
            } -OnError {
                param($err, $state)
                & $showCrossTraceFailure $state "$err"
            }
        } catch { Update-StatusBar "Cross-trace error: $_" }
    })

    $ctxTrkCopyMsgId.Add_Click({
        try {
            if ($dgvTracking.SelectedRows.Count -gt 0) {
                $v = "$($dgvTracking.SelectedRows[0].Cells['MessageId'].Value)"
                [System.Windows.Forms.Clipboard]::SetText($v)
            }
        } catch {}
    })
    $ctxTrkCopySender.Add_Click({
        try {
            if ($dgvTracking.SelectedRows.Count -gt 0) {
                $v = "$($dgvTracking.SelectedRows[0].Cells['Sender'].Value)"
                [System.Windows.Forms.Clipboard]::SetText($v)
            }
        } catch {}
    })
    $ctxTrkExport.Add_Click({
        try {
            $selected = @()
            foreach ($row in $dgvTracking.SelectedRows) {
                $obj = @{}
                foreach ($cell in $row.Cells) { $obj[$cell.OwningColumn.Name] = $cell.Value }
                $selected += [PSCustomObject]$obj
            }
            Show-Export -Data $selected -DefaultName 'tracking-selected'
        } catch {}
    })

    # ===========================================================================
    # TAB 4: PROTOCOL LOGS
    # ===========================================================================
    $tabProtocol = New-Object System.Windows.Forms.TabPage
    $tabProtocol.Text = 'Protocol Logs'

    $protoPanel = New-Object System.Windows.Forms.Panel
    $protoPanel.Dock = 'Fill'

    $protoToolbar = New-FlowBar -H 38
    $lblProtoType = New-InlineLabel -Text 'Log Type:'
    $cmbProtoType = New-Object System.Windows.Forms.ComboBox
    $cmbProtoType.Width = 140
    $cmbProtoType.DropDownStyle = 'DropDownList'
    $cmbProtoType.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    [void]$cmbProtoType.Items.AddRange(@('Send Protocol', 'Receive Protocol'))
    $cmbProtoType.SelectedIndex = 0
    $lblProtoPath = New-InlineLabel -Text 'Path:'
    $txtProtoPath = New-Object System.Windows.Forms.TextBox
    $txtProtoPath.Width = 300
    $txtProtoPath.Height = 24
    $txtProtoPath.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnProtoBrowse = New-Btn -Text 'Browse...' -W 80
    $lblProtoFilter = New-InlineLabel -Text 'Filter:' -MarginLeft 10
    $txtProtoFilter = New-Object System.Windows.Forms.TextBox
    $txtProtoFilter.Width = 150
    $txtProtoFilter.Height = 24
    $txtProtoFilter.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $lblProtoMax = New-InlineLabel -Text 'MaxFiles:' -MarginLeft 6
    $nudProtoMax = New-Object System.Windows.Forms.NumericUpDown
    $nudProtoMax.Width = 60
    $nudProtoMax.Minimum = 1
    $nudProtoMax.Maximum = 500
    $nudProtoMax.Value = 50
    $nudProtoMax.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnProtoLoad = New-Btn -Text 'Load & Parse' -W 100 -Color 'Blue'
    $protoToolbar.Controls.AddRange(@($lblProtoType, $cmbProtoType, $lblProtoPath, $txtProtoPath, $btnProtoBrowse, $lblProtoFilter, $txtProtoFilter, $lblProtoMax, $nudProtoMax, $btnProtoLoad))

    # Update path when log type changes
    $cmbProtoType.Add_SelectedIndexChanged({
        if ($script:LogPaths) {
            $txtProtoPath.Text = Get-LogTypePath -Paths $script:LogPaths -LogType "$($cmbProtoType.SelectedItem)"
        }
        # The button describes the selected type, not the one checked last (B6)
        & $showLoggingState
    })

    $dgvProtocol = New-StyledDGV

    $protoBottom = New-FlowBar -H 38
    $protoBottom.Dock = 'Bottom'
    $btnProtoExport = New-Btn -Text 'Export...' -W 80
    $btnCheckLogging = New-Btn -Text 'Check Logging' -W 110
    $btnToggleLogging = New-Btn -Text 'Enable Logging' -W 120 -Color 'Green'
    $lblLoggingStatus = New-InlineLabel -Text '' -MarginLeft 6
    $lblProtoCount = New-InlineLabel -Text '0 entries' -MarginLeft 10
    $protoBottom.Controls.AddRange(@($btnProtoExport, $btnCheckLogging, $btnToggleLogging, $lblLoggingStatus, $lblProtoCount))

    $barProtoState = New-StateBar
    $protoPanel.Controls.Add($dgvProtocol)
    $protoPanel.Controls.Add($barProtoState)
    $protoPanel.Controls.Add($protoBottom)
    $protoPanel.Controls.Add($protoToolbar)
    $tabProtocol.Controls.Add($protoPanel)

    $btnProtoBrowse.Add_Click({
        try {
            $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
            if ($fbd.ShowDialog() -eq 'OK') { $txtProtoPath.Text = $fbd.SelectedPath }
        } catch {}
    })

    $showProtoFailure = {
        param([string]$reason)
        # Rows of another file or filter would pass for the answer to this load
        $script:LastProtocolData = @()
        Set-DGVData -DGV $dgvProtocol -Data @()
        Show-ReadState -Counter $lblProtoCount -Bar $barProtoState -View (Get-ReadFailureView -Label 'LOAD FAILED' -Reason $reason)
        Update-StatusBar "Protocol log error: $reason"
    }
    $btnProtoLoad.Add_Click({
        if (-not $txtProtoPath.Text) { return }
        Update-StatusBar 'Parsing protocol logs...'
        $logPath = $txtProtoPath.Text
        $maxFiles = [int]$nudProtoMax.Value
        $filterText = $txtProtoFilter.Text
        Start-AsyncJob -Name 'ProtocolLogs' -ScriptBlock {
            param($LogPath, $MaxFiles, $Filter)
            $unread = New-Object System.Collections.ArrayList
            $p = @{ LogPath = $LogPath; MaxFiles = $MaxFiles; Unread = $unread }
            if ($Filter) { $p['Filter'] = $Filter }
            # A missing command or parameter ends only its statement: without the
            # rethrow the tab would show 0 entries as if the logs were read
            try { $rows = @(Parse-SmtpProtocolLog @p) } catch { throw }
            return [PSCustomObject]@{ Rows = $rows; Unread = @($unread) }
        } -Parameters @{ LogPath = $logPath; MaxFiles = $maxFiles; Filter = $filterText } -OnComplete {
            param($result)
            try {
                $read = @($result) | Select-Object -First 1
                $script:LastProtocolData = @($read.Rows)
                Set-DGVData -DGV $dgvProtocol -Data $script:LastProtocolData
                $view = Get-LogReadView -Count $script:LastProtocolData.Count -Unread $read.Unread
                Show-ReadState -Counter $lblProtoCount -Bar $barProtoState -View $view
                Update-StatusBar "Protocol logs: $($view.Short)"
            } catch {
                & $showProtoFailure "$_"
            }
        } -OnError {
            param($err)
            & $showProtoFailure "$err"
        }
    })
    $btnProtoExport.Add_Click({ Show-Export -Data $script:LastProtocolData -DefaultName 'protocol-logs' })

    # Logging status of the connected server, as last read
    $script:LastLoggingStatus = $null
    $getProtoLogType = { if ($cmbProtoType.SelectedIndex -eq 0) { 'SendProtocol' } else { 'ReceiveProtocol' } }
    $showLoggingState = {
        $view = Get-ProtocolLoggingView -Status $script:LastLoggingStatus -LogType (& $getProtoLogType)
        $btnToggleLogging.Text = $view.ButtonText
        $btnToggleLogging.ForeColor = [System.Drawing.Color]::White
        $btnToggleLogging.BackColor = if (-not $view.Known) { [System.Drawing.Color]::Gray }
            elseif ($view.IsOn) { [System.Drawing.Color]::FromArgb(200,50,50) }
            else { [System.Drawing.Color]::FromArgb(50,150,80) }
        if (-not $script:LastLoggingStatus) { return }
        $lblLoggingStatus.Text = Format-LoggingState -Status $script:LastLoggingStatus
        $lblLoggingStatus.ForeColor = if ($view.IsOn) { [System.Drawing.Color]::Green } else { [System.Drawing.Color]::FromArgb(180,0,0) }
    }
    $showLoggingError = {
        param([string]$reason)
        $script:LastLoggingStatus = $null
        & $showLoggingState
        $lblLoggingStatus.Text = "Error: $reason"
        $lblLoggingStatus.ForeColor = [System.Drawing.Color]::Red
        Update-StatusBar "Logging check error: $reason"
    }
    # The connection decides the server, not the text in the server field (B6)
    $getLoggingServer = {
        if ($script:Connected -and $script:ConnectedServer) { return $script:ConnectedServer }
        $lblLoggingStatus.Text = 'Connect to a server first'
        Update-StatusBar 'Protocol logging: connect to a server first'
    }
    $refreshLoggingStatus = {
        $serverVal = & $getLoggingServer
        if (-not $serverVal) { return }
        Start-AsyncJob -Name 'CheckLogging' -ScriptBlock {
            param($Server)
            return Get-TransportLoggingStatus -Server $Server
        } -Parameters @{ Server = $serverVal } -OnComplete {
            param($result)
            try {
                $script:LastLoggingStatus = @($result) | Select-Object -First 1
                & $showLoggingState
                Update-StatusBar 'Logging status checked'
            } catch {
                & $showLoggingError "$_"
            }
        } -OnError {
            param($err)
            & $showLoggingError "$err"
        }
    }
    $btnCheckLogging.Add_Click($refreshLoggingStatus)

    # Toggle logging. The state is read again first: the action follows what the
    # server says now, not the button text of an earlier check (B6)
    $btnToggleLogging.Add_Click({
        $serverVal = & $getLoggingServer
        if (-not $serverVal) { return }
        $logType = & $getProtoLogType
        Update-StatusBar "Reading logging state of $serverVal..."
        Start-AsyncJob -Name 'CheckLogging' -ScriptBlock {
            param($Server)
            return Get-TransportLoggingStatus -Server $Server
        } -Parameters @{ Server = $serverVal } -State @{ Server = $serverVal; LogType = $logType } -OnComplete {
            param($result, $state)
            try {
                if (-not (Test-ConnectedTo $state.Server)) { & $showConnectionChanged $state.Server; return }
                $script:LastLoggingStatus = @($result) | Select-Object -First 1
                & $showLoggingState
                & $confirmLoggingChange $state.Server $state.LogType
            } catch {
                Update-StatusBar "Logging change error: $_"
            }
        } -OnError {
            param($err)
            & $showLoggingError "$err"
        }
    })

    $showConnectionChanged = {
        param([string]$server)
        $now = if ($script:Connected) { "connected to $($script:ConnectedServer)" } else { 'disconnected' }
        $text = "Protocol logging not changed: it was asked for $server, but the window is now $now"
        Update-StatusBar $text
        [System.Windows.Forms.MessageBox]::Show($text, 'Protocol Logging', 'OK', 'Warning')
    }

    $confirmLoggingChange = {
        param([string]$server, [string]$type)
        $view = Get-ProtocolLoggingView -Status $script:LastLoggingStatus -LogType $type
        if (-not $view.Known) {
            [System.Windows.Forms.MessageBox]::Show("Nothing was changed: $($view.Reason)", 'Protocol Logging', 'OK', 'Warning')
            return
        }
        if ($view.Total -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("There are no $($view.Kind.ToLowerInvariant()) connectors to change.", 'Protocol Logging', 'OK', 'Information')
            return
        }
        $confirm = [System.Windows.Forms.MessageBox]::Show((Format-ProtocolLoggingPrompt -View $view -Server $server), 'Confirm', 'YesNo', 'Question')
        if ($confirm -ne 'Yes') { Update-StatusBar 'Protocol logging not changed'; return }
        # Jobs finish while the question is open: a Connect may have switched servers (S3)
        if (-not (Test-ConnectedTo $server)) { & $showConnectionChanged $server; return }

        $target = if ($view.Kind -eq 'Send') { 'organization' } else { $server }
        $logState = @{ Action = "$($view.Action)$($type)Logging"; Target = $target; Connectors = ($view.Connectors -join '; ') }
        Update-StatusBar "$($view.Action) $type logging..."
        Start-AsyncJob -Name "$($view.Action) $type" -ScriptBlock {
            param($Server, $LogType, $Enabled, $Connector)
            Set-TransportLogging -Server $Server -LogType $LogType -Enabled $Enabled -Connector $Connector
        } -Parameters @{ Server = $server; LogType = $type; Enabled = $view.NewState; Connector = $view.Connectors } -State $logState -OnComplete {
            param($result, $state)
            Write-OperatorLog -Action $state.Action -Target $state.Target -Details "OK: $($state.Connectors)"
            Update-StatusBar "$($state.Action): done"
            & $refreshLoggingStatus
        } -OnError {
            param($err, $state)
            # Some connectors may have changed before the error: read the state again
            Write-OperatorLog -Action $state.Action -Target $state.Target -Details "FAILED: $err (connectors: $($state.Connectors))"
            Update-StatusBar "$($state.Action) error: $err"
            & $refreshLoggingStatus
            [System.Windows.Forms.MessageBox]::Show("Error: $err", 'Logging Error', 'OK', 'Error')
        }
    }

    # ===========================================================================
    # TAB 5: LOG SEARCH
    # ===========================================================================
    $tabLogSearch = New-Object System.Windows.Forms.TabPage
    $tabLogSearch.Text = 'Log Search'

    $logSearchPanel = New-Object System.Windows.Forms.Panel
    $logSearchPanel.Dock = 'Fill'

    $logSearchToolbar = New-FlowBar -H 38
    $lblLogType = New-InlineLabel -Text 'Log Type:'
    $cmbLogType = New-Object System.Windows.Forms.ComboBox
    $cmbLogType.Width = 160
    $cmbLogType.DropDownStyle = 'DropDownList'
    $cmbLogType.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    [void]$cmbLogType.Items.AddRange(@('Send Protocol', 'Receive Protocol', 'Message Tracking', 'Connectivity', 'Routing Table', 'Pipeline Tracing', 'Custom...'))
    $cmbLogType.SelectedIndex = 0
    $lblLogPath = New-InlineLabel -Text 'Path:'
    $txtLogPath = New-Object System.Windows.Forms.TextBox
    $txtLogPath.Width = 300
    $txtLogPath.Height = 24
    $txtLogPath.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnLogBrowse = New-Btn -Text 'Browse...' -W 80
    $lblLogPattern = New-InlineLabel -Text 'Pattern:' -MarginLeft 10
    $txtLogPattern = New-Object System.Windows.Forms.TextBox
    $txtLogPattern.Width = 200
    $txtLogPattern.Height = 24
    $txtLogPattern.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnLogSearch = New-Btn -Text 'Search' -W 80 -Color 'Blue'
    $logSearchToolbar.Controls.AddRange(@($lblLogType, $cmbLogType, $lblLogPath, $txtLogPath, $btnLogBrowse, $lblLogPattern, $txtLogPattern, $btnLogSearch))

    $cmbLogType.Add_SelectedIndexChanged({
        # 'Custom...' keeps the path as it is
        if ($script:LogPaths -and "$($cmbLogType.SelectedItem)" -ne 'Custom...') {
            $txtLogPath.Text = Get-LogTypePath -Paths $script:LogPaths -LogType "$($cmbLogType.SelectedItem)"
        }
    })

    $logSplit = New-Object System.Windows.Forms.SplitContainer
    $logSplit.Dock = 'Fill'
    $logSplit.Orientation = 'Horizontal'
    $logSplit.SplitterDistance = 300

    $dgvLogSearch = New-StyledDGV
    $logSplit.Panel1.Controls.Add($dgvLogSearch)

    $txtLogContext = New-ConsoleTextBox
    $logSplit.Panel2.Controls.Add($txtLogContext)

    $logSearchBottom = New-FlowBar -H 38
    $logSearchBottom.Dock = 'Bottom'
    $btnLogExport = New-Btn -Text 'Export...' -W 80
    $lblLogCount = New-InlineLabel -Text '0 entries' -MarginLeft 10
    $logSearchBottom.Controls.AddRange(@($btnLogExport, $lblLogCount))
    $barLogState = New-StateBar

    $logSearchPanel.Controls.Add($logSplit)
    $logSearchPanel.Controls.Add($barLogState)
    $logSearchPanel.Controls.Add($logSearchBottom)
    $logSearchPanel.Controls.Add($logSearchToolbar)
    $tabLogSearch.Controls.Add($logSearchPanel)

    $btnLogBrowse.Add_Click({
        try {
            $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
            if ($fbd.ShowDialog() -eq 'OK') { $txtLogPath.Text = $fbd.SelectedPath }
        } catch {}
    })

    $showLogSearchFailure = {
        param([string]$reason)
        $script:LastLogSearchResults = @()
        Set-DGVData -DGV $dgvLogSearch -Data @()
        $txtLogContext.Text = ''
        Show-ReadState -Counter $lblLogCount -Bar $barLogState -View (Get-ReadFailureView -Label 'SEARCH FAILED' -Reason $reason)
        Update-StatusBar "Log search error: $reason"
    }
    $btnLogSearch.Add_Click({
        if (-not $txtLogPath.Text -or -not $txtLogPattern.Text) { return }
        Update-StatusBar 'Searching logs...'
        $logPathVal = $txtLogPath.Text
        $patternVal = $txtLogPattern.Text
        Start-AsyncJob -Name 'LogSearch' -ScriptBlock {
            param($LogPath, $Pattern)
            $unread = New-Object System.Collections.ArrayList
            # A missing command or parameter ends only its statement: without the
            # rethrow the tab would show 0 entries as if the logs were read
            try { $rows = @(Search-TransportLogs -LogPath $LogPath -Pattern $Pattern -Unread $unread) } catch { throw }
            return [PSCustomObject]@{ Rows = $rows; Unread = @($unread) }
        } -Parameters @{ LogPath = $logPathVal; Pattern = $patternVal } -OnComplete {
            param($result)
            try {
                $read = @($result) | Select-Object -First 1
                $script:LastLogSearchResults = @($read.Rows)
                # The context belongs to a row of the earlier search
                $txtLogContext.Text = ''
                Set-DGVData -DGV $dgvLogSearch -Data $script:LastLogSearchResults
                $view = Get-LogReadView -Count $script:LastLogSearchResults.Count -Unread $read.Unread
                Show-ReadState -Counter $lblLogCount -Bar $barLogState -View $view
                Update-StatusBar "Log search: $($view.Short)"
            } catch {
                & $showLogSearchFailure "$_"
            }
        } -OnError {
            param($err)
            & $showLogSearchFailure "$err"
        }
    })

    $dgvLogSearch.Add_CellClick({
        param($s, $e)
        try {
            if ($e.RowIndex -lt 0) { return }
            $contextCol = $null
            foreach ($c in $s.Columns) { if ($c.Name -eq 'Context') { $contextCol = $c.Index; break } }
            if ($null -ne $contextCol) {
                $txtLogContext.Text = "$($dgvLogSearch.Rows[$e.RowIndex].Cells[$contextCol].Value)"
            } else {
                $sb = [System.Text.StringBuilder]::new()
                foreach ($cell in $dgvLogSearch.Rows[$e.RowIndex].Cells) {
                    [void]$sb.AppendLine("$($cell.OwningColumn.Name): $($cell.Value)")
                }
                $txtLogContext.Text = $sb.ToString()
            }
        } catch {}
    })
    $btnLogExport.Add_Click({ Show-Export -Data $script:LastLogSearchResults -DefaultName 'log-search' })

    # ===========================================================================
    # TAB 6: HEADER ANALYZER
    # ===========================================================================
    $tabHeaders = New-Object System.Windows.Forms.TabPage
    $tabHeaders.Text = 'Header Analyzer'

    $headerSplit = New-Object System.Windows.Forms.SplitContainer
    $headerSplit.Dock = 'Fill'
    $headerSplit.Orientation = 'Horizontal'
    $headerSplit.SplitterDistance = 200

    # Top: input area
    $headerInputPanel = New-Object System.Windows.Forms.Panel
    $headerInputPanel.Dock = 'Fill'

    $headerToolbar = New-FlowBar -H 38
    $btnHeaderAnalyze = New-Btn -Text 'Analyze' -W 80 -Color 'Blue'
    $btnHeaderLoad = New-Btn -Text 'Load File...' -W 100
    $btnHeaderExport = New-Btn -Text 'Export...' -W 80
    $headerToolbar.Controls.AddRange(@($btnHeaderAnalyze, $btnHeaderLoad, $btnHeaderExport))

    $txtHeaderInput = New-Object System.Windows.Forms.TextBox
    $txtHeaderInput.Multiline = $true
    $txtHeaderInput.ScrollBars = 'Both'
    $txtHeaderInput.WordWrap = $false
    $txtHeaderInput.Dock = 'Fill'
    $txtHeaderInput.Font = New-Object System.Drawing.Font('Consolas', 10)

    $headerInputPanel.Controls.Add($txtHeaderInput)
    $headerInputPanel.Controls.Add($headerToolbar)
    $headerSplit.Panel1.Controls.Add($headerInputPanel)

    # Bottom: results (split vertical: left=info+hops, right=x-headers)
    $headerResultSplit = New-Object System.Windows.Forms.SplitContainer
    $headerResultSplit.Dock = 'Fill'
    $headerResultSplit.Orientation = 'Vertical'
    $headerResultSplit.SplitterDistance = 550

    # Left side: info + hops
    $headerLeftPanel = New-Object System.Windows.Forms.Panel
    $headerLeftPanel.Dock = 'Fill'

    $txtHeaderInfo = New-Object System.Windows.Forms.TextBox
    $txtHeaderInfo.Multiline = $true
    $txtHeaderInfo.ReadOnly = $true
    $txtHeaderInfo.ScrollBars = 'Vertical'
    $txtHeaderInfo.Dock = 'Top'
    $txtHeaderInfo.Height = 160
    $txtHeaderInfo.Font = New-Object System.Drawing.Font('Consolas', 9)
    $txtHeaderInfo.BackColor = [System.Drawing.Color]::FromArgb(250,250,255)

    $dgvHops = New-StyledDGV
    $dgvHops.Add_CellFormatting({
        param($s, $e)
        try { Set-RowLevelColor -Grid $s -RowIndex $e.RowIndex -Column 'Delay' -Kind 'Hop' } catch {}
    })

    $headerLeftPanel.Controls.Add($dgvHops)
    $headerLeftPanel.Controls.Add($txtHeaderInfo)
    $headerResultSplit.Panel1.Controls.Add($headerLeftPanel)

    # Right side: X-Headers
    $dgvXHeaders = New-StyledDGV
    $headerResultSplit.Panel2.Controls.Add($dgvXHeaders)

    $headerSplit.Panel2.Controls.Add($headerResultSplit)
    $tabHeaders.Controls.Add($headerSplit)

    $showHeaderFailure = {
        param([string]$label, [string]$reason)
        # Hops of the earlier message would pass for this one
        $script:LastHeaderResult = $null
        Set-DGVData -DGV $dgvHops -Data @()
        Set-DGVData -DGV $dgvXHeaders -Data @()
        $view = Get-ReadFailureView -Label $label -Reason $reason
        $txtHeaderInfo.Text = $view.Text
        Update-StatusBar $view.Text
    }
    $btnHeaderLoad.Add_Click({
        try {
            $ofd = New-Object System.Windows.Forms.OpenFileDialog
            $ofd.Filter = 'Text Files (*.txt)|*.txt|All Files (*.*)|*.*'
            if ($ofd.ShowDialog() -eq 'OK') {
                $txtHeaderInput.Text = [System.IO.File]::ReadAllText($ofd.FileName)
            }
        } catch { & $showHeaderFailure 'FILE NOT LOADED' "$_" }
    })

    $btnHeaderAnalyze.Add_Click({
        if (-not $txtHeaderInput.Text) { return }
        Update-StatusBar 'Analyzing headers...'
        try {
            # Header parsing is CPU-only, no Exchange calls, runs fast - keep sync
            $result = Parse-EmailHeaders -HeaderText $txtHeaderInput.Text
            $script:LastHeaderResult = $result

            $txtHeaderInfo.Text = Format-HeaderSummary -Result $result

            # Also when there are none: the rows of the earlier message must go
            Set-DGVData -DGV $dgvHops -Data @(Get-HopRows -Hops $result.Hops)
            Set-DGVData -DGV $dgvXHeaders -Data @(Get-HeaderRows -Result $result)

            Update-StatusBar 'Header analysis complete'
        } catch { & $showHeaderFailure 'ANALYSIS FAILED' "$_" }
    })

    $btnHeaderExport.Add_Click({
        try {
            if ($script:LastHeaderResult -and $script:LastHeaderResult.PSObject.Properties['Hops']) {
                Show-Export -Data @($script:LastHeaderResult.Hops) -DefaultName 'header-hops'
            }
        } catch {}
    })

    # ===========================================================================
    # TAB 7: DIAGNOSTICS (inner TabControl)
    # ===========================================================================
    $tabDiag = New-Object System.Windows.Forms.TabPage
    $tabDiag.Text = 'Diagnostics'

    $diagTabs = New-Object System.Windows.Forms.TabControl
    $diagTabs.Dock = 'Fill'

    # --- DNS sub-tab ---
    $tabDNS = New-Object System.Windows.Forms.TabPage
    $tabDNS.Text = 'DNS'

    $dnsToolbar = New-FlowBar -H 38
    $lblDnsDomain = New-InlineLabel -Text 'Domain:'
    # Editable combo: accepted domains are offered after connect, free text still allowed
    $txtDnsDomain = New-Object System.Windows.Forms.ComboBox
    $txtDnsDomain.Width = 250
    $txtDnsDomain.DropDownStyle = 'DropDown'
    $txtDnsDomain.AutoCompleteMode = 'SuggestAppend'
    $txtDnsDomain.AutoCompleteSource = 'ListItems'
    $txtDnsDomain.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $lblDnsExternal = New-InlineLabel -Text 'External DNS:' -MarginLeft 10
    $txtDnsExternal = New-Object System.Windows.Forms.TextBox
    $txtDnsExternal.Width = 110
    $txtDnsExternal.Height = 24
    $txtDnsExternal.Text = '8.8.8.8'
    $txtDnsExternal.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnDnsCheck = New-Btn -Text 'Check' -W 80 -Color 'Blue'
    $dnsToolbar.Controls.AddRange(@($lblDnsDomain, $txtDnsDomain, $lblDnsExternal, $txtDnsExternal, $btnDnsCheck))

    $txtDnsResults = New-ConsoleTextBox
    $tabDNS.Controls.Add($txtDnsResults)
    $tabDNS.Controls.Add($dnsToolbar)

    $btnDnsCheck.Add_Click({
        if (-not $txtDnsDomain.Text) { return }
        $domain = $txtDnsDomain.Text.Trim()
        $extDns = $txtDnsExternal.Text.Trim()
        Update-StatusBar "Checking DNS for $domain (internal + external)..."
        Start-AsyncJob -Name "DNS $domain" -ScriptBlock {
            param($Domain, $ExternalDns)
            # Internal view: the system resolver (usually AD DNS with the internal zone).
            # External view: a public resolver, i.e. what the rest of the world sees.
            $internal = Test-DomainMailHealth -Domain $Domain
            $external = $null
            $externalError = $null
            if ($ExternalDns) {
                try { $external = Test-DomainMailHealth -Domain $Domain -DnsServer $ExternalDns }
                catch { $externalError = "$_" }
            }
            return @{
                Internal      = $internal
                External      = $external
                ExternalDns   = $ExternalDns
                ExternalError = $externalError
            }
        } -Parameters @{ Domain = $domain; ExternalDns = $extDns } -State @{ Domain = $domain } -OnComplete {
            param($result, $state)
            try {
                $data = @($result) | Select-Object -First 1
                $view = Get-DnsHealthView -Domain $state.Domain -Data $data
                $txtDnsResults.Text = $view.Text
                Update-StatusBar $view.Status
            } catch {
                $txtDnsResults.Text = "Error: $_"
                Update-StatusBar "DNS UI error: $_"
            }
        } -OnError {
            param($err)
            $txtDnsResults.Text = "Error: $err"
            Update-StatusBar "DNS error: $err"
        }
    })

    # --- Transport Rules sub-tab ---
    $tabRules = New-Object System.Windows.Forms.TabPage
    $tabRules.Text = 'Transport Rules'

    $rulesToolbar = New-FlowBar -H 38
    $btnLoadRules = New-Btn -Text 'Load Rules' -W 100 -Color 'Blue'
    $lblRulesState = New-InlineLabel -Text '' -MarginLeft 10
    $rulesToolbar.Controls.AddRange(@($btnLoadRules, $lblRulesState))

    $dgvRules = New-StyledDGV
    $tabRules.Controls.Add($dgvRules)
    $tabRules.Controls.Add($rulesToolbar)

    $showRulesFailure = {
        param([string]$reason)
        $script:LastRulesData = @()
        Set-DGVData -DGV $dgvRules -Data @()
        $view = Get-ReadFailureView -Label 'RULES UNAVAILABLE' -Reason $reason
        $lblRulesState.Text = $view.Text
        $lblRulesState.ForeColor = Get-LevelColor $view.Level
        Update-StatusBar "Rules error: $reason"
    }
    $btnLoadRules.Add_Click({
        Update-StatusBar 'Loading transport rules...'
        Start-AsyncJob -Name 'TransportRules' -ScriptBlock {
            return @(Get-ExchangeTransportRules)
        } -OnComplete {
            param($result)
            try {
                $script:LastRulesData = @($result)
                Set-DGVData -DGV $dgvRules -Data @(Get-RuleRows -Rules $script:LastRulesData)
                $lblRulesState.Text = "$($script:LastRulesData.Count) rule(s)"
                $lblRulesState.ForeColor = [System.Drawing.Color]::DimGray
                Update-StatusBar "Transport rules: $($script:LastRulesData.Count) loaded"
            } catch {
                & $showRulesFailure "$_"
            }
        } -OnError {
            param($err)
            & $showRulesFailure "$err"
        }
    })

    # Double-click rule -> details popup
    $dgvRules.Add_CellDoubleClick({
        param($s, $e)
        try {
            if ($e.RowIndex -lt 0) { return }
            $ruleName = "$($dgvRules.Rows[$e.RowIndex].Cells['Name'].Value)"
            $ruleObj = $script:LastRulesData | Where-Object { $_.Name -eq $ruleName } | Select-Object -First 1
            if (-not $ruleObj) { return }
            $detailForm = New-Object System.Windows.Forms.Form
            $detailForm.Text = "Rule: $ruleName"
            $detailForm.Size = New-Object System.Drawing.Size(600, 400)
            $detailForm.StartPosition = 'CenterParent'
            $detailTxt = New-ConsoleTextBox
            $detailTxt.Text = Format-RuleCard -Rule $ruleObj
            $detailForm.Controls.Add($detailTxt)
            $detailForm.ShowDialog()
        } catch {}
    })

    # --- Certificates sub-tab ---
    $tabCerts = New-Object System.Windows.Forms.TabPage
    $tabCerts.Text = 'Certificates'

    $certsToolbar = New-FlowBar -H 38
    $btnLoadCerts = New-Btn -Text 'Load Certificates' -W 130 -Color 'Blue'
    $lblCertsState = New-InlineLabel -Text '' -MarginLeft 10
    $certsToolbar.Controls.AddRange(@($btnLoadCerts, $lblCertsState))

    $certSplit = New-Object System.Windows.Forms.SplitContainer
    $certSplit.Dock = 'Fill'
    $certSplit.Orientation = 'Horizontal'
    $certSplit.SplitterDistance = 300

    $dgvCerts = New-StyledDGV
    $dgvCerts.Add_CellFormatting({
        param($s, $e)
        try { Set-RowLevelColor -Grid $s -RowIndex $e.RowIndex -Column 'Status' -Kind 'Certificate' } catch {}
    })
    $certSplit.Panel1.Controls.Add($dgvCerts)

    $txtCertBindings = New-ConsoleTextBox
    $certSplit.Panel2.Controls.Add($txtCertBindings)

    $tabCerts.Controls.Add($certSplit)
    $tabCerts.Controls.Add($certsToolbar)

    $showCertsFailure = {
        param([string]$reason)
        $script:LastCertData = @()
        Set-DGVData -DGV $dgvCerts -Data @()
        $view = Get-ReadFailureView -Label 'CERTIFICATES UNAVAILABLE' -Reason $reason
        $txtCertBindings.Text = $view.Text
        $lblCertsState.Text = $view.Text
        $lblCertsState.ForeColor = Get-LevelColor $view.Level
        Update-StatusBar "Cert error: $reason"
    }
    $btnLoadCerts.Add_Click({
        Update-StatusBar 'Loading certificates...'
        Start-AsyncJob -Name 'Certificates' -ScriptBlock {
            $certs = @(Get-ExchangeCertificates)
            $failures = New-Object System.Collections.ArrayList
            $bindings = @(Get-ConnectorCertificateBindings -Failures $failures)
            return @{ Certs = $certs; Bindings = $bindings; Failures = @($failures) }
        } -OnComplete {
            param($result)
            try {
                $data = @($result) | Select-Object -First 1
                $script:LastCertData = @($data.Certs)
                Set-DGVData -DGV $dgvCerts -Data @(Get-CertificateRows -Certificates $script:LastCertData)
                $txtCertBindings.Text = Format-CertificateBindings -Bindings $data.Bindings -Failures $data.Failures
                $lblCertsState.Text = "$($script:LastCertData.Count) certificate(s)"
                $lblCertsState.ForeColor = [System.Drawing.Color]::DimGray
                Update-StatusBar "Certificates: $($script:LastCertData.Count) loaded"
            } catch {
                & $showCertsFailure "$_"
            }
        } -OnError {
            param($err)
            & $showCertsFailure "$err"
        }
    })

    # --- Connectivity Logs sub-tab ---
    $tabConnLogs = New-Object System.Windows.Forms.TabPage
    $tabConnLogs.Text = 'Connectivity Logs'

    $connLogToolbar = New-FlowBar -H 38
    $lblConnLogPath = New-InlineLabel -Text 'Log Path:'
    $txtConnLogPath = New-Object System.Windows.Forms.TextBox
    $txtConnLogPath.Width = 300
    $txtConnLogPath.Height = 24
    $txtConnLogPath.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnConnLogBrowse = New-Btn -Text 'Browse...' -W 80
    $lblConnLogFilter = New-InlineLabel -Text 'Filter:' -MarginLeft 10
    $txtConnLogFilter = New-Object System.Windows.Forms.TextBox
    $txtConnLogFilter.Width = 160
    $txtConnLogFilter.Height = 24
    $txtConnLogFilter.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $lblConnLogMax = New-InlineLabel -Text 'MaxFiles:' -MarginLeft 6
    $nudConnLogMax = New-Object System.Windows.Forms.NumericUpDown
    $nudConnLogMax.Width = 60
    $nudConnLogMax.Minimum = 1
    $nudConnLogMax.Maximum = 500
    $nudConnLogMax.Value = 50
    $nudConnLogMax.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    $btnConnLogLoad = New-Btn -Text 'Load' -W 70 -Color 'Blue'
    $btnConnLogExport = New-Btn -Text 'Export...' -W 80
    $lblConnLogCount = New-InlineLabel -Text '0 entries' -MarginLeft 10
    $connLogToolbar.Controls.AddRange(@($lblConnLogPath, $txtConnLogPath, $btnConnLogBrowse,
        $lblConnLogFilter, $txtConnLogFilter, $lblConnLogMax, $nudConnLogMax,
        $btnConnLogLoad, $btnConnLogExport, $lblConnLogCount))

    $dgvConnLog = New-StyledDGV
    $barConnLogState = New-StateBar
    $tabConnLogs.Controls.Add($dgvConnLog)
    $tabConnLogs.Controls.Add($barConnLogState)
    $tabConnLogs.Controls.Add($connLogToolbar)

    $script:LastConnLogData = @()
    $script:ConnLogUnread = @()
    $script:ConnLogFailed = $false

    # Current filter applied to the already-loaded rows (no re-parse needed)
    $getConnLogFiltered = {
        return ,@(Select-RowByText -Data $script:LastConnLogData -Text $txtConnLogFilter.Text)
    }

    $showConnLogFailure = {
        param([string]$reason)
        $script:LastConnLogData = @()
        $script:ConnLogUnread = @()
        $script:ConnLogFailed = $true
        Set-DGVData -DGV $dgvConnLog -Data @()
        Show-ReadState -Counter $lblConnLogCount -Bar $barConnLogState -View (Get-ReadFailureView -Label 'LOAD FAILED' -Reason $reason)
        Update-StatusBar "Connectivity log error: $reason"
    }
    $applyConnLogFilter = {
        # Typing in the filter must not turn 'failed' into '0 / 0 entries'
        if ($script:ConnLogFailed) { return }
        try {
            $filtered = & $getConnLogFiltered
            Set-DGVData -DGV $dgvConnLog -Data $filtered
            $view = Get-LogReadView -Count $script:LastConnLogData.Count -Shown @($filtered).Count -Unread $script:ConnLogUnread
            if (-not $view.Text -and $barConnLogState.Text -like 'LOG PATHS*') {
                $view.Text = $barConnLogState.Text
                $view.Level = 'Error'
            }
            Show-ReadState -Counter $lblConnLogCount -Bar $barConnLogState -View $view
        } catch {
            & $showConnLogFailure "$_"
        }
    }
    $txtConnLogFilter.Add_TextChanged($applyConnLogFilter)

    $btnConnLogBrowse.Add_Click({
        try {
            $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
            if ($fbd.ShowDialog() -eq 'OK') { $txtConnLogPath.Text = $fbd.SelectedPath }
        } catch {}
    })

    $btnConnLogLoad.Add_Click({
        if (-not $txtConnLogPath.Text) { return }
        $connPath = $txtConnLogPath.Text
        $maxFiles = [int]$nudConnLogMax.Value
        Update-StatusBar 'Parsing connectivity logs...'
        Start-AsyncJob -Name 'ConnectivityLogs' -ScriptBlock {
            param($LogPath, $MaxFiles)
            $unread = New-Object System.Collections.ArrayList
            # A missing command or parameter ends only its statement: without the
            # rethrow the tab would show 0 entries as if the logs were read
            try { $rows = @(Parse-ConnectivityLog -LogPath $LogPath -MaxFiles $MaxFiles -Unread $unread) } catch { throw }
            return [PSCustomObject]@{ Rows = $rows; Unread = @($unread) }
        } -Parameters @{ LogPath = $connPath; MaxFiles = $maxFiles } -OnComplete {
            param($result)
            try {
                $read = @($result) | Select-Object -First 1
                $script:LastConnLogData = @($read.Rows)
                $script:ConnLogUnread = @($read.Unread)
                $script:ConnLogFailed = $false
                $barConnLogState.Text = ''
                & $applyConnLogFilter
                if (-not $script:ConnLogFailed) { Update-StatusBar "Connectivity logs: $($lblConnLogCount.Text)" }
            } catch {
                & $showConnLogFailure "$_"
            }
        } -OnError {
            param($err)
            & $showConnLogFailure "$err"
        }
    })

    $btnConnLogExport.Add_Click({
        try {
            Show-Export -Data (& $getConnLogFiltered) -DefaultName 'connectivity-logs'
        } catch {}
    })

    $diagTabs.TabPages.AddRange(@($tabDNS, $tabRules, $tabCerts, $tabConnLogs))
    $tabDiag.Controls.Add($diagTabs)

    # ===========================================================================
    # TAB 8: STATISTICS
    # ===========================================================================
    $tabStats = New-Object System.Windows.Forms.TabPage
    $tabStats.Text = 'Statistics'

    $statsPanel = New-Object System.Windows.Forms.Panel
    $statsPanel.Dock = 'Fill'

    $statsToolbar = New-FlowBar -H 38
    $btnLoadStats = New-Btn -Text 'Load Statistics' -W 120 -Color 'Blue'
    $lblStatsPeriod = New-InlineLabel -Text 'Period:' -MarginLeft 10
    $cmbStatsPeriod = New-Object System.Windows.Forms.ComboBox
    $cmbStatsPeriod.DropDownStyle = 'DropDownList'
    $cmbStatsPeriod.Width = 100
    $cmbStatsPeriod.Margin = New-Object System.Windows.Forms.Padding(3,6,3,4)
    @('Last 1h','Last 6h','Last 24h','Last 7d') | ForEach-Object { [void]$cmbStatsPeriod.Items.Add($_) }
    $cmbStatsPeriod.SelectedIndex = 2
    $btnStatsExport = New-Btn -Text 'Export...' -W 80
    # Which period the grids show, or that the last load failed (R13)
    $lblStatsState = New-InlineLabel -Text '' -MarginLeft 10
    $statsToolbar.Controls.AddRange(@($btnLoadStats, $lblStatsPeriod, $cmbStatsPeriod, $btnStatsExport, $lblStatsState))

    $statsTabs = New-Object System.Windows.Forms.TabControl
    $statsTabs.Dock = 'Fill'

    $tabStatSender = New-Object System.Windows.Forms.TabPage
    $tabStatSender.Text = 'By Sender'
    $dgvStatSender = New-StyledDGV
    $tabStatSender.Controls.Add($dgvStatSender)

    $tabStatRecip = New-Object System.Windows.Forms.TabPage
    $tabStatRecip.Text = 'By Recipient'
    $dgvStatRecip = New-StyledDGV
    $tabStatRecip.Controls.Add($dgvStatRecip)

    $tabStatDomain = New-Object System.Windows.Forms.TabPage
    $tabStatDomain.Text = 'By Domain'
    $dgvStatDomain = New-StyledDGV
    $tabStatDomain.Controls.Add($dgvStatDomain)

    $tabStatHourly = New-Object System.Windows.Forms.TabPage
    $tabStatHourly.Text = 'By Hour'
    $dgvStatHourly = New-StyledDGV
    $tabStatHourly.Controls.Add($dgvStatHourly)

    $tabStatConnector = New-Object System.Windows.Forms.TabPage
    $tabStatConnector.Text = 'By Connector'
    $dgvStatConnector = New-StyledDGV
    $tabStatConnector.Controls.Add($dgvStatConnector)

    $statsTabs.TabPages.AddRange(@($tabStatSender, $tabStatRecip, $tabStatDomain, $tabStatHourly, $tabStatConnector))

    $statsPanel.Controls.Add($statsTabs)
    $statsPanel.Controls.Add($statsToolbar)
    $tabStats.Controls.Add($statsPanel)

    $script:StatsByTab = @{
        Sender    = @()
        Recipient = @()
        Domain    = @()
        Hourly    = @()
        Connector = @()
    }

    $showStatsFailure = {
        param([string]$period, [string]$reason)
        # Grids of an earlier load would pass for the period that failed
        foreach ($k in @($script:StatsByTab.Keys)) { $script:StatsByTab[$k] = @() }
        foreach ($grid in $dgvStatSender, $dgvStatRecip, $dgvStatDomain, $dgvStatHourly, $dgvStatConnector) {
            Set-DGVData -DGV $grid -Data @()
        }
        $lblStatsState.Text = "STATISTICS UNAVAILABLE ($period): $reason"
        $lblStatsState.ForeColor = [System.Drawing.Color]::Red
        Update-StatusBar "Statistics error: $reason"
    }

    $btnLoadStats.Add_Click({
        Update-StatusBar 'Loading statistics...'
        $periodText = $cmbStatsPeriod.SelectedItem.ToString()
        $hours = switch ($periodText) {
            'Last 1h'  { 1 }
            'Last 6h'  { 6 }
            'Last 24h' { 24 }
            'Last 7d'  { 168 }
            default    { 24 }
        }
        $statsParams = @{
            Start = (Get-Date).AddHours(-$hours)
            End   = Get-Date
        }
        $scopeVal = Get-ScopeServers
        if (@($scopeVal).Count -gt 0) { $statsParams['Server'] = $scopeVal }
        $statsParams['ScopeError'] = Get-ScopeError

        # Every event of the period, the same reader as the Dashboard and Summary (W1)
        Start-AsyncJob -Name "Statistics ($periodText)" -ScriptBlock {
            param($Params)
            return Get-StatisticsData @Params
        } -Parameters @{ Params = $statsParams } -State @{ Period = $periodText } -OnComplete {
            param($result, $state)
            try {
                $data = @($result) | Select-Object -First 1
                $script:StatsByTab.Sender    = @($data.Sender)
                $script:StatsByTab.Recipient = @($data.Recipient)
                $script:StatsByTab.Domain    = @($data.Domain)
                $script:StatsByTab.Hourly    = @($data.Hourly)
                $script:StatsByTab.Connector = @($data.Connector)

                Set-DGVData -DGV $dgvStatSender    -Data $script:StatsByTab.Sender
                Set-DGVData -DGV $dgvStatRecip     -Data $script:StatsByTab.Recipient
                Set-DGVData -DGV $dgvStatDomain    -Data $script:StatsByTab.Domain
                Set-DGVData -DGV $dgvStatHourly    -Data $script:StatsByTab.Hourly
                Set-DGVData -DGV $dgvStatConnector -Data $script:StatsByTab.Connector

                $lblStatsState.Text = "$($state.Period), loaded $((Get-Date).ToString('HH:mm:ss'))$(if (-not $data.Complete) { ' - INCOMPLETE' })"
                $lblStatsState.ForeColor = if ($data.Complete) { [System.Drawing.Color]::DimGray } else { [System.Drawing.Color]::Red }
                Update-StatusBar (Format-StatisticsStatus -Data $data -Period $state.Period)
            } catch {
                & $showStatsFailure $state.Period "$_"
            }
        } -OnError {
            param($err, $state)
            & $showStatsFailure $state.Period "$err"
        }
    })

    $btnStatsExport.Add_Click({
        try {
            $currentSubTab = $statsTabs.SelectedTab.Text
            $data = switch ($currentSubTab) {
                'By Sender'    { $script:StatsByTab.Sender }
                'By Recipient' { $script:StatsByTab.Recipient }
                'By Domain'    { $script:StatsByTab.Domain }
                'By Hour'      { $script:StatsByTab.Hourly }
                'By Connector' { $script:StatsByTab.Connector }
                default        { @() }
            }
            Show-Export -Data $data -DefaultName "stats-$($currentSubTab -replace ' ','-')"
        } catch {}
    })

    # ===========================================================================
    # TAB 9: REPORTS
    # ===========================================================================
    $tabReports = New-Object System.Windows.Forms.TabPage
    $tabReports.Text = 'Reports'

    $reportsPanel = New-Object System.Windows.Forms.Panel
    $reportsPanel.Dock = 'Fill'

    $reportsToolbar = New-FlowBar -H 38
    $lblReportType = New-InlineLabel -Text 'Report:'
    $cmbReportType = New-Object System.Windows.Forms.ComboBox
    $cmbReportType.DropDownStyle = 'DropDownList'
    $cmbReportType.Width = 160
    $cmbReportType.Margin = New-Object System.Windows.Forms.Padding(3,6,10,4)
    @('Full','Queues','Connectors','AgentLog','RoutingTable','DSN','Summary','Pipeline','BackPressure') | ForEach-Object { [void]$cmbReportType.Items.Add($_) }
    $cmbReportType.SelectedIndex = 0
    $btnRunReport = New-Btn -Text 'Run Report' -W 100 -Color 'Blue'
    $btnSaveReport = New-Btn -Text 'Save to File...' -W 110
    $reportsToolbar.Controls.AddRange(@($lblReportType, $cmbReportType, $btnRunReport, $btnSaveReport))

    $txtReport = New-Object System.Windows.Forms.TextBox
    $txtReport.Multiline = $true
    $txtReport.ScrollBars = 'Both'
    $txtReport.WordWrap = $false
    $txtReport.ReadOnly = $true
    $txtReport.Font = New-Object System.Drawing.Font('Consolas', 10)
    $txtReport.BackColor = [System.Drawing.Color]::FromArgb(25,25,35)
    $txtReport.ForeColor = [System.Drawing.Color]::FromArgb(220,220,220)
    $txtReport.Dock = 'Fill'

    $reportsPanel.Controls.Add($txtReport)
    $reportsPanel.Controls.Add($reportsToolbar)
    $tabReports.Controls.Add($reportsPanel)

    $showReportFailure = {
        param([string]$reason)
        # Save must not write the earlier report under a new name
        $script:LastReportText = $null
        $txtReport.Text = (Get-ReadFailureView -Label 'REPORT FAILED' -Reason $reason).Text
        Update-StatusBar "Report error: $reason"
    }
    $btnRunReport.Add_Click({
        $reportType = $cmbReportType.SelectedItem.ToString()
        Update-StatusBar "Running $reportType report..."
        $scopeVal = Get-ScopeServers
        Start-AsyncJob -Name "Report: $reportType" -ScriptBlock {
            param($ReportType, $Server, $ScopeError)
            $p = @{ ReportType = $ReportType; ScopeError = $ScopeError }
            if (@($Server).Count -gt 0) { $p['Server'] = $Server }
            return (Get-TransportReportData @p)
        } -Parameters @{ ReportType = $reportType; Server = $scopeVal; ScopeError = (Get-ScopeError) } -State @{ ReportType = $reportType } -OnComplete {
            param($result, $state)
            try {
                $script:LastReportText = $result
                $txtReport.Text = ($result | Out-String)
                Write-OperatorLog -Action 'RunReport' -Target $state.ReportType
                Update-StatusBar "$($state.ReportType) report generated"
            } catch {
                & $showReportFailure "$_"
            }
        } -OnError {
            param($err)
            & $showReportFailure "$err"
        }
    })

    $btnSaveReport.Add_Click({
        try {
            if (-not $script:LastReportText) {
                [System.Windows.Forms.MessageBox]::Show('No report to save.','Save','OK','Information')
                return
            }
            $sfd = New-Object System.Windows.Forms.SaveFileDialog
            $sfd.Filter = 'Text Files (*.txt)|*.txt|All Files (*.*)|*.*'
            $sfd.FileName = "report-$(Get-Date -Format 'yyyyMMdd-HHmmss').txt"
            if ($sfd.ShowDialog() -eq 'OK') {
                ($script:LastReportText | Out-String) | Set-Content -Path $sfd.FileName -Encoding UTF8
                Update-StatusBar "Report saved to $($sfd.FileName)"
            }
        } catch { Update-StatusBar "Save error: $_" }
    })

    # --- Assemble tabs -------------------------------------------------------
    $tabs.TabPages.AddRange(@($tabDash, $tabQueues, $tabTracking, $tabProtocol, $tabLogSearch, $tabHeaders, $tabDiag, $tabStats, $tabReports))
    $form.Controls.Add($tabs)
    # BringToFront sets z-order so Fill docks LAST (after Top/Bottom panels claim space)
    $tabs.BringToFront()

    # --- EMS detection flag -------------------------------------------------
    $script:IsEMS = Test-ExchangeManagementShell

    # Helper: delete a remoting module folder; a failure is shown, not fatal
    $removeRemoteModule = {
        param([string]$path)
        if (-not $path) { return }
        try { Remove-ExchangeRemoteModule -Path $path }
        catch { Write-AsyncLog WARN "$_" }
    }

    # Helper: put the log paths of the connected server into the tabs. Without
    # paths the fields are emptied: those of the previous server would be read
    # as if they were of this one. 'Custom...' keeps what the operator typed.
    $setLogPaths = {
        param($paths)
        $script:LogPaths = $paths
        $txtProtoPath.Text = Get-LogTypePath -Paths $paths -LogType "$($cmbProtoType.SelectedItem)"
        $txtConnLogPath.Text = Get-LogTypePath -Paths $paths -LogType 'Connectivity'
        if ("$($cmbLogType.SelectedItem)" -ne 'Custom...') {
            $txtLogPath.Text = Get-LogTypePath -Paths $paths -LogType "$($cmbLogType.SelectedItem)"
        }
    }
    $showLogPathsFailure = {
        param([string]$reason)
        # The fields are empty since the Connect; a path typed meanwhile stays
        $view = Get-ReadFailureView -Label 'LOG PATHS UNAVAILABLE' -Reason $reason
        foreach ($bar in $barProtoState, $barLogState, $barConnLogState) {
            # The state of the rows on the tab matters more
            if ($bar.Text -and $bar.Text -notlike 'LOG PATHS*') { continue }
            $bar.Text = $view.Text
            $bar.ForeColor = Get-LevelColor $view.Level
            $bar.Visible = $true
        }
        Update-StatusBar "Log paths: $reason"
    }

    # Helper: finish connect UI (shared by EMS and remote paths)
    $completeConnect = {
        param([string]$server, $transportServers, [string]$serversError)
        $script:Connected = $true
        $script:ConnectedServer = $server
        $script:TransportServers = @($transportServers | Where-Object { $_ })
        $script:TransportServersError = $serversError

        $lblConnStatus.Text = "Connected: $server"
        $lblConnStatus.ForeColor = [System.Drawing.Color]::Green
        if ($serversError) {
            $lblConnStatus.Text += ' (server list not read)'
            $lblConnStatus.ForeColor = [System.Drawing.Color]::FromArgb(200,120,0)
            Write-AsyncLog WARN "Transport server list not read, (All Servers) covers $server only: $serversError"
        }
        $btnConnect.Enabled = $true
        $btnDisconnect.Visible = $true
        try { Update-RecentServers -Server $server } catch {}

        # Populate scope combo
        $script:ScopeCombo.Items.Clear()
        [void]$script:ScopeCombo.Items.Add('(All Servers)')
        foreach ($ts in $script:TransportServers) {
            $name = if ($ts -is [string]) { $ts } else { $ts.Name }
            [void]$script:ScopeCombo.Items.Add($name)
        }
        $script:ScopeCombo.SelectedIndex = 0
        # Restore last used scope if it still exists
        try {
            $savedScope = "$($script:Settings.LastScope)"
            if ($savedScope -and $script:ScopeCombo.Items.Contains($savedScope)) {
                $script:ScopeCombo.SelectedItem = $savedScope
            }
        } catch {}

        Write-OperatorLog -Action 'Connect' -Target $server
        Update-StatusBar "Connected to $server"

        # Fetch log paths from transport config
        & $setLogPaths $null
        Start-AsyncJob -Name 'LogPaths' -ScriptBlock {
            param($Server)
            return Get-TransportLogPaths -Server $Server
        } -Parameters @{ Server = $server } -State @{ Server = $server } -OnComplete {
            param($result, $state)
            # An answer of the server connected before must not touch the paths of this one
            if (-not (Test-ConnectedTo $state.Server)) { return }
            try {
                $paths = ConvertTo-LogPathTable -Paths (@($result) | Select-Object -First 1)
                if (-not $paths['ServerName']) { throw 'the server returned no transport service' }
                & $setLogPaths $paths
                foreach ($bar in $barProtoState, $barLogState, $barConnLogState) {
                    if ($bar.Text -like 'LOG PATHS*') { $bar.Text = ''; $bar.Visible = $false }
                }
                Update-StatusBar "Log paths loaded from $($paths['ServerName'])"
            } catch {
                & $showLogPathsFailure "$_"
            }
        } -OnError {
            param($err, $state)
            if (-not (Test-ConnectedTo $state.Server)) { return }
            & $showLogPathsFailure "$err"
        }

        # Populate the DNS check dropdown with the organization's accepted domains
        Start-AsyncJob -Name 'AcceptedDomains' -ScriptBlock {
            return @(Get-ExchangeAcceptedDomains)
        } -OnComplete {
            param($result)
            try {
                $txtDnsDomain.Items.Clear()
                $defaultDomain = $null
                foreach ($d in @($result)) {
                    $dn = "$($d.DomainName)"
                    if ($dn) { [void]$txtDnsDomain.Items.Add($dn) }
                    if ($d.Default -and $dn) { $defaultDomain = $dn }
                }
                if (-not $txtDnsDomain.Text -and $defaultDomain) {
                    $txtDnsDomain.Text = $defaultDomain
                }
            } catch {}
        } -OnError {
            param($err)
            Update-StatusBar "Accepted domains: $err"
        }

        # Auto-refresh initial data
        & $refreshDashboard
        & $refreshQueues
        & $refreshErrors
        & $refreshLoggingStatus
    }

    # Helper: a Connect that failed. An earlier connection, if any, still works
    # (its module stays registered), so say so instead of 'Connection failed' (V2)
    $script:ConnectedServer = $null
    $showConnectFailure = {
        param([string]$server, [string]$reason)
        $btnConnect.Enabled = $true
        if ($script:Connected -and $script:ConnectedServer) {
            $lblConnStatus.Text = "Connected: $($script:ConnectedServer) (connect to $server failed)"
            $lblConnStatus.ForeColor = [System.Drawing.Color]::FromArgb(200,120,0)
            $txtServer.Text = $script:ConnectedServer
        } else {
            $lblConnStatus.Text = 'Connection failed'
            $lblConnStatus.ForeColor = [System.Drawing.Color]::Red
        }
        Update-StatusBar "Connection to $server failed: $reason"
    }

    # Helper: the new module is registered, so jobs go to the new server, but the
    # rest of completeConnect failed. State and label follow the module (W6).
    $showConnectSetupError = {
        param([string]$server, [string]$reason)
        $script:Connected = $true
        $script:ConnectedServer = $server
        $btnConnect.Enabled = $true
        $btnDisconnect.Visible = $true
        $txtServer.Text = $server
        $lblConnStatus.Text = "Connected: $server (setup incomplete: $reason)"
        $lblConnStatus.ForeColor = [System.Drawing.Color]::FromArgb(200,120,0)
        Update-StatusBar "Connected to $server, setup incomplete: $reason"
    }

    # --- Connect button ------------------------------------------------------
    $btnConnect.Add_Click({
        $server = $txtServer.Text.Trim()
        if (-not $server) {
            [System.Windows.Forms.MessageBox]::Show('Enter an Exchange server name.','Connect','OK','Warning')
            return
        }
        Update-StatusBar "Connecting to $server..."
        $lblConnStatus.Text = 'Connecting...'
        $lblConnStatus.ForeColor = [System.Drawing.Color]::FromArgb(200,150,0)
        $btnConnect.Enabled = $false

        if ($script:IsEMS) {
            # Already inside Exchange Management Shell - cmdlets are loaded, no PSSession needed
            try {
                $list = Get-TransportServerList
                & $completeConnect $server $list.Servers $list.Error
            } catch {
                & $showConnectFailure $server "EMS connect error: $_"
            }
        } else {
            # Remote connection via PSSession
            # Open-ExchangeRemoteModule throws when the module was not exported, so
            # the job fails and OnError reports why; nothing is marked Connected.
            # With a registered snap-in the jobs load Exchange cmdlets from it, so a
            # failed export is only a warning there (V4).
            Start-AsyncJob -Name "Connect $server" -ScriptBlock {
                param($Server, $AllowMissingModule)
                return Open-ExchangeRemoteModule -Server $Server -AllowMissingModule:$AllowMissingModule
            } -Parameters @{ Server = $server; AllowMissingModule = [bool]$script:ExchangeSnapin } -State @{ Server = $server } -OnComplete {
                param($result, $state)
                $switched = $false
                try {
                    if ($result.ModuleWarning) { Write-AsyncLog WARN "$($result.ModuleWarning); jobs use snap-in $($script:ExchangeSnapin)" }
                    # The module was exported in the Connect job's runspace; register it
                    # before completeConnect starts the first background jobs
                    $oldModule = Get-AsyncExchangeModule
                    Set-AsyncExchangeModule -Path $result.ModulePath
                    $switched = $true
                    if ($oldModule -and $oldModule -ne $result.ModulePath) { & $removeRemoteModule $oldModule }
                    & $completeConnect $state.Server $result.TransportServers $result.TransportServersError
                } catch {
                    if ($switched) {
                        # Jobs already run against the new server: the label must say so,
                        # not 'connected to the old one' (W6)
                        & $showConnectSetupError $state.Server "$_"
                    } else {
                        & $showConnectFailure $state.Server "setup error: $_"
                    }
                }
            } -OnError {
                param($err, $state)
                & $showConnectFailure $state.Server "$err"
                [System.Windows.Forms.MessageBox]::Show("Failed to connect to $($state.Server): $err",'Connection Error','OK','Error')
            }
        }
    })

    $btnDisconnect.Add_Click({
        try {
            $script:Connected = $false
            $script:ConnectedServer = $null
            $oldModule = Get-AsyncExchangeModule
            Set-AsyncExchangeModule -Path $null
            & $removeRemoteModule $oldModule
            $lblConnStatus.Text = 'Disconnected'
            $lblConnStatus.ForeColor = [System.Drawing.Color]::Gray
            $btnDisconnect.Visible = $false
            Update-StatusBar 'Disconnected'
        } catch {}
    })

    # --- Async Poller Timer --------------------------------------------------
    $asyncPoller = New-AsyncPollerTimer

    # --- Global auto-refresh timer -------------------------------------------
    $autoRefreshTimer = New-Object System.Windows.Forms.Timer
    $interval = try { if ($script:Settings.RefreshIntervalSec) { [int]$script:Settings.RefreshIntervalSec * 1000 } else { 30000 } } catch { 30000 }
    $autoRefreshTimer.Interval = $interval

    $autoRefreshTimer.Add_Tick({
        if (-not $script:Connected) { return }
        # Only auto-refresh if no jobs are currently running (avoid pileup)
        $running = Get-RunningJobCount
        if ($running -gt 0) { return }
        try {
            & $refreshDashboard
            & $refreshQueues
            & $refreshErrors
        } catch {}
    })

    $chkAutoRefresh.Add_CheckedChanged({
        if ($chkAutoRefresh.Checked) {
            $autoRefreshTimer.Start()
            Update-StatusBar 'Auto-refresh enabled'
        } else {
            $autoRefreshTimer.Stop()
            Update-StatusBar 'Auto-refresh disabled'
        }
    })

    # --- Keyboard shortcuts (form-level KeyPreview) --------------------------
    $form.Add_KeyDown({
        param($s, $e)
        try {
            # F5 = Refresh current tab
            if ($e.KeyCode -eq 'F5') {
                $e.Handled = $true
                switch ($tabs.SelectedTab) {
                    $tabDash     { & $refreshDashboard }
                    $tabQueues   { & $refreshQueues; & $refreshErrors }
                    $tabTracking { & $doTrackSearch }
                    default      { Update-StatusBar 'F5: No refresh action for this tab' }
                }
            }
            # Ctrl+E = Export
            if ($e.Control -and $e.KeyCode -eq 'E') {
                $e.Handled = $true
                switch ($tabs.SelectedTab) {
                    $tabQueues    { Show-Export -Data $script:LastQueueData -DefaultName 'queues' }
                    $tabTracking  { Show-Export -Data $script:LastTrackingResults -DefaultName 'tracking' }
                    $tabProtocol  { Show-Export -Data $script:LastProtocolData -DefaultName 'protocol' }
                    $tabLogSearch { Show-Export -Data $script:LastLogSearchResults -DefaultName 'log-search' }
                    default       { Update-StatusBar 'Ctrl+E: No export for this tab' }
                }
            }
            # Ctrl+F = Focus search/filter
            if ($e.Control -and $e.KeyCode -eq 'F') {
                $e.Handled = $true
                switch ($tabs.SelectedTab) {
                    $tabQueues    { $txtQueueFilter.Focus() }
                    $tabTracking  { $txtTrackMsgId.Focus() }
                    $tabProtocol  { $txtProtoFilter.Focus() }
                    $tabLogSearch { $txtLogPattern.Focus() }
                    default       {}
                }
            }
            # Escape = Clear filter/search
            if ($e.KeyCode -eq 'Escape') {
                $e.Handled = $true
                switch ($tabs.SelectedTab) {
                    $tabQueues    { $txtQueueFilter.Text = '' }
                    $tabTracking  { $txtTrackMsgId.Text = ''; $txtTrackSender.Text = ''; $txtTrackRecip.Text = ''; $txtTrackSubject.Text = '' }
                    $tabProtocol  { $txtProtoFilter.Text = '' }
                    $tabLogSearch { $txtLogPattern.Text = '' }
                    default       {}
                }
            }
        } catch {}
    })

    # --- Form events --------------------------------------------------------
    $form.Add_FormClosing({
        # Save settings
        try {
            $settings = Get-AppSettings
            $settings.WindowWidth = $form.Width
            $settings.WindowHeight = $form.Height
            $settings.LastServer = $txtServer.Text
            if ($script:ScopeCombo.SelectedItem) {
                $settings.LastScope = $script:ScopeCombo.SelectedItem.ToString()
            }
            $settings.SplitterPositions = @{
                Main   = $queueSplitOuter.SplitterDistance
                Detail = $queueSplitInner.SplitterDistance
            }
            Save-AppSettings -Settings $settings
        } catch {}

        # Stop timers
        try { $asyncPoller.Stop(); $asyncPoller.Dispose() } catch {}
        try { $autoRefreshTimer.Stop(); $autoRefreshTimer.Dispose() } catch {}

        # Cleanup async jobs
        try {
            foreach ($job in $script:AsyncJobs) {
                if ($job.Status -eq 'Running') {
                    try { $job.PowerShell.Stop() } catch {}
                    try { $job.PowerShell.Dispose() } catch {}
                    try { $job.Runspace.Close(); $job.Runspace.Dispose() } catch {}
                }
            }
        } catch {}

        # Background jobs are stopped; their remoting module folders are no longer
        # needed, including one a still-running Connect job had just exported (V3)
        & $removeRemoteModule (Get-AsyncExchangeModule)
        try { [void](Remove-StaleExchangeRemoteModules -IncludeCurrentProcess) } catch {}
    })

    # --- Leftovers of instances that crashed or closed during Connect (V3) -----
    try {
        $stale = Remove-StaleExchangeRemoteModules
        foreach ($f in @($stale.Failed)) { Write-AsyncLog WARN "$f" }
    } catch {}

    # --- Auto-connect when running inside EMS --------------------------------
    $form.Add_Shown({
        if ($script:IsEMS -and $txtServer.Text) {
            $btnConnect.PerformClick()
        }
    })

    # --- Show form -----------------------------------------------------------
    [void]$form.ShowDialog()
}

# ===============================================================================
# ENTRY POINT
# ===============================================================================

if ($MyInvocation.InvocationName -ne '.') {
    Show-ExchangeRetryGUI
}
