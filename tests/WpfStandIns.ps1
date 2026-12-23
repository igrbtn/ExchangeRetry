# Stand-ins of the controls and of everything that would start something, for the tests
# of the WPF window. Dot-source it in BeforeAll after lib/ and gui/.

# A stand-in of a control: its properties, and Add_* methods that keep the handler
$script:NewControl = {
    param([string]$Name, [hashtable]$Properties, [string[]]$Events = @())
    $c = [PSCustomObject]$Properties
    foreach ($e in $Events) {
        $c | Add-Member -MemberType ScriptMethod -Name "Add_$e" -Value ([scriptblock]::Create("param(`$h) `$script:Handlers['$Name.$e'] = `$h"))
    }
    $c
}
# Tells of every change, also of those the code makes, as in WPF
$script:NewCheck = {
    param([string]$Name)
    $c = & $script:NewControl $Name @{ Name = $Name; Value = $false; Visibility = 'Visible' } 'Checked', 'Unchecked'
    $c | Add-Member ScriptProperty IsChecked { $this.Value } { param($v) if ($this.Value -eq $v) { return }; $this.Value = $v; $h = $script:Handlers["$($this.Name).$(if ($v) { 'Checked' } else { 'Unchecked' })"]; if ($h) { $null = & $h } }
    $c
}
$script:NewCombo = {
    $c = [PSCustomObject]@{ Text = ''; Items = [System.Collections.ArrayList]@(); SelectedItem = $null }
    $c | Add-Member -MemberType ScriptProperty -Name SelectedIndex -Value { $this.Items.IndexOf($this.SelectedItem) }
    $c
}
$script:NewShell = {
    param([hashtable]$Settings = @{})
    Initialize-Shell -Settings $Settings
    $script:Handlers = @{}
    $log = [PSCustomObject]@{ Text = '' }
    $log | Add-Member ScriptMethod AppendText { param($t) $this.Text += $t }
    $log | Add-Member ScriptMethod ScrollToEnd {}
    $log | Add-Member ScriptMethod Clear { $this.Text = '' }
    $log | Add-Member ScriptMethod UpdateLayout {}
    $log | Add-Member ScriptMethod Add_IsVisibleChanged { param($h) $script:Handlers['TxtJobs.IsVisibleChanged'] = $h }
    $script:App.Ui.Shell = @{
        CmbServer = & $script:NewCombo; CmbScope = & $script:NewCombo; TxtJobs = $log
        BtnConnect    = & $script:NewControl 'BtnConnect' @{ IsEnabled = $true } 'Click'
        BtnDisconnect = & $script:NewControl 'BtnDisconnect' @{ Visibility = 'Collapsed' } 'Click'
        BtnJobsClear  = & $script:NewControl 'BtnJobsClear' @{} 'Click'
        ChkAuto       = & $script:NewControl 'ChkAuto' @{} 'Checked', 'Unchecked'
        LblConn       = [PSCustomObject]@{ Text = 'Not connected'; Tag = 'Idle' }
        LblStatus     = [PSCustomObject]@{ Text = 'Ready' }
        LblStatusTime = [PSCustomObject]@{ Text = '' }
        LblRunning    = [PSCustomObject]@{ Text = '' }
        LblFollow     = [PSCustomObject]@{ Text = '' }
        LblNoTabs     = [PSCustomObject]@{ Visibility = 'Visible' }
        BtnProblems   = & $script:NewControl 'BtnProblems' @{ Content = ''; Tag = ''; Visibility = 'Collapsed' } 'Click'
        Tabs          = & $script:NewControl 'Tabs' @{ Items = [System.Collections.ArrayList]@(); SelectedIndex = -1; Visibility = 'Collapsed' } 'SelectionChanged'
    }
    $script:App.Window = & $script:NewControl 'Window' @{ IsActive = $true; WindowState = 'Normal'; WindowStartupLocation = ''; Left = 10.5; Top = 20; Width = 1500; Height = 900; MinWidth = 0; MinHeight = 0; RestoreBounds = $null } 'PreviewKeyDown', 'ContentRendered', 'Closing'
    Set-ShellScope
    Initialize-ShellHandlers
    $script:Ui = $script:App.Ui.Shell
}

# From here on instead of the real ones: nothing starts, everything is noted
$script:RealStartRequest = ${function:Start-Request}
function Start-Request {
    param($Request, $OnComplete, $OnError, $OnStale, $State = @{}, $Stamp)
    if ($script:StartFails) { throw $script:StartFails }
    $script:Order += $Request.Name
    $script:Started += [PSCustomObject]@{ Request = $Request; OnComplete = $OnComplete; OnError = $OnError; OnStale = $OnStale; State = $State; Stamp = $Stamp }
}
function Show-Message { param($Text, $Title, $Icon) $script:Boxes += "$Icon|$Title|$Text" }
function Write-OperatorLog { param($Action, $Target, $Details) $script:Order += "log $Action $Target"; $script:OpLog += "$Action|$Target|$Details" }
function Update-RecentServers { param($Server) $script:Recent = $Server }
function Remove-RemoteModuleFolder { param($Path) if ($Path) { $script:Removed += $Path } }
# A stand-in of a table has no events; a real one is listened to, or its test proves nothing
$script:RealFollowScroll = ${function:Add-FollowScroll}
function Add-FollowScroll { param($Grid) if ($Grid.PSObject.Methods['AddHandler']) { & $script:RealFollowScroll -Grid $Grid } }
function Write-AsyncLog { param($Level, $Text) $script:JobLog += "$Level $Text" }

$script:Reset = {
    param([hashtable]$Settings = @{})
    Reset-AppState
    Set-AsyncExchangeModule -Path $null
    $script:AsyncJobs.Clear()
    $script:Started = @(); $script:Boxes = @(); $script:OpLog = @(); $script:Removed = @(); $script:JobLog = @(); $script:Order = @()
    $script:StartFails = $null; $script:Recent = $null
    & $script:NewShell $Settings
    $script:Ui.CmbServer.Text = ' EX1 '
    $script:Reply = [PSCustomObject]@{ ModulePath = 'mod1'; ModuleWarning = $null; TransportServers = @('EX1', 'EX2'); TransportServersError = $null }
}
# What the window shows of the connection, in one line
$script:Shown = { "$($script:Ui.LblConn.Text)|$($script:Ui.LblConn.Tag)|$($script:Ui.BtnConnect.IsEnabled)|$($script:Ui.BtnDisconnect.Visibility)" }
$script:Click = { param($Name) & $script:Handlers["$Name.Click"] }
# A click on a switch, or a program that sets it
$script:Tick = { param($Name) $script:Tab[$Name].IsChecked = -not $script:Tab[$Name].IsChecked }
$script:Answer = { $s = @($script:Started | Where-Object { $_.Request.Slot -eq 'Connect' })[-1]; & $s.OnComplete $script:Reply $s.State }
$script:Press = {
    param([string]$Key, [string]$Modifiers = 'None', [bool]$Repeat)
    $e = [PSCustomObject]@{ Key = $Key; IsRepeat = $Repeat; KeyboardDevice = [PSCustomObject]@{ Modifiers = $Modifiers }; Handled = $false }
    & $script:Handlers['Window.PreviewKeyDown'] $null $e
    $e.Handled
}

# --- For tabs whose test reads the controls from the XAML file itself ---

# Every named element of a file as a stand-in. A text box tells of every change, also of
# those the code makes; clearing the list of a combo box clears its text, as in WPF.
$script:XamlUi = {
    param([string]$File)
    $x = 'http://schemas.microsoft.com/winfx/2006/xaml'
    $ui = @{}
    $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot "xaml/$File.xaml"))
    foreach ($node in $xml.SelectNodes("//*[@*[local-name()='Name' and namespace-uri()='$x']]")) {
        $name = $node.GetAttribute('Name', $x)
        $ui[$name] = switch ($node.LocalName) {
            'DataGrid' { & $script:NewControl $name @{ Name = $name; Items = @(); SelectedItem = $null; SelectedItems = @(); Visibility = 'Visible' } 'MouseDoubleClick' }
            'TextBox' {
                $c = & $script:NewControl $name @{ Name = $name; Value = $node.GetAttribute('Text'); Focused = $false; Home = 0; Visibility = 'Visible' } 'TextChanged', 'KeyDown'
                $c | Add-Member ScriptProperty Text { $this.Value } { param($v) if ($this.Value -ceq $v) { return }; $this.Value = $v; $h = $script:Handlers["$($this.Name).TextChanged"]; if ($h) { & $h } }
                $c | Add-Member ScriptMethod Focus { $this.Focused = $true }
                $c | Add-Member ScriptMethod ScrollToHome { $this.Home++ }
                $c
            }
            'ComboBox' {
                $c = & $script:NewControl $name @{ Text = ''; Items = $null; SelectedItem = $null } 'KeyDown'
                $items = [PSCustomObject]@{ Owner = $c; List = [System.Collections.ArrayList]@() }
                $items | Add-Member ScriptMethod Add { param($v) $this.List.Add($v) }
                $items | Add-Member ScriptMethod Clear { $this.List.Clear(); $this.Owner.Text = '' }
                $c.Items = $items
                $c
            }
            'ListBox' {
                $list = @($node.SelectNodes("*[local-name()='ListBoxItem']") | ForEach-Object { [PSCustomObject]@{ Content = $_.GetAttribute('Content'); Tag = $_.GetAttribute('Tag') } })
                $c = & $script:NewControl $name @{ Items = $list; SelectedIndex = -1 } 'SelectionChanged'
                $c | Add-Member ScriptProperty SelectedItem { if ($this.SelectedIndex -ge 0) { $this.Items[$this.SelectedIndex] } }
                $c
            }
            'TabControl' { [PSCustomObject]@{ SelectedIndex = 0 } }
            'CheckBox' { & $script:NewCheck $name }
            default { & $script:NewControl $name @{ Text = $node.GetAttribute('Text'); Content = $node.GetAttribute('Content'); Tag = ''; Visibility = 'Collapsed'; DataContext = $null } 'Click' }
        }
    }
    $ui
}
# Bodies for the mocks of Set-GridTable and Add-ShellTab: the real ones need WPF
$script:FillGrid = { param($Grid, $Table) $Grid.Items = @(if ($null -ne $Table) { $v = New-Object System.Data.DataView $Table; $v }) }
# For Follow, which adds rows to the table the grid shows: the items are the live view, and the
# scrolling part tells only its place. Rows fit into the page while there are at most Page
$script:FillLive = {
    param($Grid, $Table, $Filter)
    $view = if ($null -ne $Table) { New-Object System.Data.DataView $Table } else { New-Object System.Data.DataView (New-Object System.Data.DataTable) }
    $view.RowFilter = $Filter
    Add-Member -InputObject $view NoteProperty SortDescriptions ([System.Collections.ArrayList]@()) -Force
    Add-Member -InputObject $view ScriptMethod IndexOf { param($r) for ($i = 0; $i -lt $this.Count; $i++) { if ([object]::ReferenceEquals($this[$i].Row, $r.Row)) { return $i } }; -1 } -Force
    $Grid.Items = $view
    $Grid.SelectedItems = @(); $Grid.SelectedItem = $null
}
$script:NewScroll = {
    [PSCustomObject]@{ VerticalOffset = 0; Asked = @() } |
        Add-Member ScriptMethod ScrollToBottom { $this.Asked += 'end' } -PassThru |
        Add-Member ScriptMethod ScrollToVerticalOffset { param($o) $this.Asked += "$o"; $this.VerticalOffset = $o } -PassThru
}
$script:AddTab = {
    param($Title, $Actions)
    $script:App.Tabs.Add($Actions)
    [void]$script:Ui.Tabs.Items.Add([PSCustomObject]@{ Header = $Title })
    $script:Ui.Tabs.SelectedIndex = 0
}
# What a tab has told about one table: 'Kind Server: Reason [Part] (Detail)', and with an empty
# area that says so a '!' before it
$script:Told = {
    param([string]$Tab, [string]$Table, $Empty)
    if (-not $script:AppState.Problems[$Tab] -or -not $script:AppState.Problems[$Tab][$Table]) { return $Empty }
    "$(if ($Empty) { '!' })$(@(foreach ($r in $script:AppState.Problems[$Tab][$Table].Rows) { "$($r.Kind) $($r.Server): $($r.Reason)$(if ($r.Part) { " [$($r.Part)]" })$(if ($r.Detail) { " ($($r.Detail))" })" }) -join '; ')"
}
# The icons in the heads that do not say what is stored of their table. Read from the store
# and not with the functions that draw them
$script:WrongMarks = {
    foreach ($m in $script:App.ProblemMarks) {
        $table = if ($m.Table -is [scriptblock]) { & $m.Table } else { $m.Table }
        $has = $script:AppState.Problems[$m.Tab] -and $script:AppState.Problems[$m.Tab][$table]
        $shown = "$($m.Button.Visibility)" -eq 'Visible'
        if ($shown -ne [bool]$has -or $shown -ne ("$($m.Button.Tag)" -match "^$([regex]::Escape($table)): [1-9]\d* problems?, open the list$")) { "$($m.Tab), ${table}: $($m.Button.Visibility) '$($m.Button.Tag)'" }
    }
}
# A head as 'Title|Info|Level|Told', the clock times replaced. Every test that looks at a head
# looks at the icons too
$script:HeadText = { param($Element, [string]$Tab, [string]$Table) $w = @(& $script:WrongMarks); if ($w) { throw "icon: $($w -join '; ')" }; $v = $Element.DataContext; "$($v.Title)|$($v.Info)|$($v.Level)|$(& $script:Told $Tab $Table $v.Empty)" -replace '\d\d:\d\d:\d\d', 'HH:mm:ss' }
$script:LastJob = { param([string]$Slot) @($script:Started | Where-Object { $_.Request.Slot -eq $Slot })[-1] }
$script:Bring = { param([string]$Slot, $Result) $j = & $script:LastJob $Slot; & $j.OnComplete $Result $j.State }
$script:Fail = { param([string]$Slot, [string]$Text) $j = & $script:LastJob $Slot; & $j.OnError $Text $j.State }
$script:JobCount = { param([string]$Slot) @($script:Started | Where-Object { $_.Request.Slot -eq $Slot }).Count }
$script:Connected = { & $script:Click 'BtnConnect'; & $script:Answer }
# The real Start-Request with its stamps, for mocks of Start-Request and Start-AsyncJob;
# Deliver gives an answer as the job runner does
$script:RealRequest = { param($Request, $State, $OnComplete, $OnError) & $script:RealStartRequest -Request $Request -State $State -OnComplete $OnComplete -OnError $OnError }
$script:Deliver = {
    param($Job, $Result)
    if ($Job.StaleReason -and "$(& $Job.StaleReason $Job.State)") { return 'dropped' }
    $null = & $Job.OnComplete $Result $Job.State
    'shown'
}
