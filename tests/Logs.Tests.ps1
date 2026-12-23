# Logs tab of the WPF window (docs/gui-wpf.md, step 12): its real handlers and the real
# requests over real files; stand-ins only for Exchange, the dialogs and WPF. On Windows
# also the real tab.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell', 'Follow', 'tabs/Logs') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'appdata'

    # --- Files -------------------------------------------------------------------
    $script:Head = '#Fields: date-time,connector-id,session-id,sequence-number,event,data,context'
    # A folder with one file per value: name = lines. A later file is an older one
    $script:NewFolder = {
        param([string]$Name, [System.Collections.IDictionary]$Files)
        $dir = Join-Path $TestDrive $Name
        $null = New-Item -ItemType Directory -Path $dir -Force
        $age = 0
        foreach ($f in $Files.Keys) {
            $path = Join-Path $dir $f
            $null = New-Item -ItemType Directory -Path (Split-Path $path) -Force
            Set-Content -LiteralPath $path -Value $Files[$f]
            (Get-Item -LiteralPath $path).LastWriteTime = ([datetime]'2026-12-22T12:00:00').AddHours(-$age)
            $age++
        }
        $dir
    }
    $script:Smtp = { param([string]$Mark, [int[]]$Number) $script:Head; foreach ($n in $Number) { "2026-12-22T09:00:0$($n % 10).000Z,EX1\Internet,08DE,$n,>,EHLO $Mark$n," } }
    $script:NewPaths = { param([string]$Server) [PSCustomObject]@{ ServerName = $Server; SendProtocolLog = "$Server-send"; ReceiveProtocolLog = "$Server-recv"; ConnectivityLog = "$Server-conn"; MessageTrackingLog = "$Server-track"; RoutingTableLog = ''; PipelineTracingPath = "$Server-pipe"; FrontendSendProtocolLog = "$Server-fsend"; FrontendReceiveProtocolLog = "$Server-frecv"; FrontendConnectivityLog = "$Server-fconn"; FrontendError = '' } }

    # --- Exchange ----------------------------------------------------------------
    # Connectors as 'name=level' or 'name=level=role'; Set-* changes them, except those named in Refuse
    $script:NewConnector = { param([string]$Text) $n, $l, $r = $Text -split '='; [PSCustomObject]@{ Identity = "id:$n"; Name = $n; ProtocolLoggingLevel = $l; TransportRole = $(if ($null -eq $r) { 'HubTransport' } else { $r }) } }
    function Get-FrontendTransportService { [CmdletBinding()] param($Identity) if ($script:FrontFails) { throw $script:FrontFails }; [PSCustomObject]@{ Name = $Identity; IntraOrgConnectorProtocolLoggingLevel = $script:FrontLevel } }
    function Get-TransportService { param($Identity) [PSCustomObject]@{ Name = $Identity; ConnectivityLogEnabled = $true; MessageTrackingLogEnabled = $true; PipelineTracingEnabled = $false } }
    function Get-SendConnector { [CmdletBinding()] param() if ($script:SendFails) { throw $script:SendFails }; $script:Send }
    function Get-ReceiveConnector { [CmdletBinding()] param($Server) $script:Receive }
    $script:Change = {
        param($List, $Identity, $Level)
        $c = @($List | Where-Object { $_.Identity -eq $Identity })[0]
        if ($script:RefuseSet -contains $c.Name) { throw "denied for $($c.Name)" }
        $script:Sets += "$($c.Name)=$Level"
        $c.ProtocolLoggingLevel = $Level
    }
    function Set-SendConnector { [CmdletBinding()] param($Identity, $ProtocolLoggingLevel) & $script:Change $script:Send $Identity $ProtocolLoggingLevel }
    function Set-ReceiveConnector { [CmdletBinding()] param($Identity, $ProtocolLoggingLevel) & $script:Change $script:Receive $Identity $ProtocolLoggingLevel }

    # --- The window --------------------------------------------------------------
    function Get-SavePath { param($DefaultName, [switch]$CsvOnly) $script:SaveName = $DefaultName; $script:SaveTo }
    function Get-FolderPath { param([string]$Start) $script:StartAt = $Start; if ($script:WhileOpen) { & $script:WhileOpen }; $script:Folder }
    function Confirm-Action { param($Text) $script:Asked += $Text; if ($script:WhileOpen) { & $script:WhileOpen }; $script:Say }
    function Invoke-ShellLater { param($Code, $Argument) $script:Later += [PSCustomObject]@{ Code = $Code; Argument = $Argument } }
    $script:RunLater = { $all = $script:Later; $script:Later = @(); foreach ($l in $all) { & $l.Code $l.Argument } }

    # Jobs run in this scope when the test says so, with the real code of the request.
    # Answers go through the check for stale ones, as in the job runner
    $script:Start = {
        $script:Jobs += [PSCustomObject]@{ Name = $Name; ScriptBlock = $ScriptBlock; Parameters = $Parameters; State = $State; OnComplete = $OnComplete; OnError = $OnError; StaleReason = $StaleReason; OnStale = $OnStale }
    }
    $script:JobOf = { param([string]$Name) @($script:Jobs | Where-Object { $_.Name -eq $Name })[-1] }
    $script:Tell = {
        param($Job, $Result, [string]$Fail)
        if ($Job.StaleReason -and "$(& $Job.StaleReason $Job.State)") { if ($Job.OnStale) { $null = & $Job.OnStale $Result $Job.State }; return 'dropped' }
        if ($Fail) { $null = & $Job.OnError $Fail $Job.State } else { $null = & $Job.OnComplete $Result $Job.State }
        'shown'
    }
    $script:RunJob = {
        param([string]$Name)
        $job = & $script:JobOf $Name
        $p = $job.Parameters
        $fail = ''
        $result = $null
        try { $result = @(& $job.ScriptBlock @p) } catch { $fail = "$_" }
        & $script:Tell $job $result $fail
    }
    $script:Connect = {
        param([string]$Server = 'EX1', [switch]$NoPaths)
        Set-AppConnected -Server $Server -TransportServers @($Server)
        Complete-ShellConnect
        if (-not $NoPaths) { $null = & $script:Tell (& $script:JobOf 'LogPaths') @(& $script:NewPaths $Server) }
    }
    $script:Mode = {
        param([int]$Index)
        $script:Tab.LstMode.SelectedIndex = $Index
        & $script:Handlers['LstMode.SelectionChanged']
    }
    $script:Type = { param([string]$Name) $script:Tab.CmbType.SelectedItem = $Name; & $script:Handlers['CmbType.SelectionChanged'] }
    $script:Load = { param([string]$Path) if ($Path) { $script:Tab.TxtPath.Text = $Path }; & $script:Click 'BtnLoad' }
    $script:LoadAll = {
        param([string]$Path)
        & $script:Load $Path
        $null = & $script:RunJob $script:App.Logs.Modes[$script:App.Logs.Mode].Slot
    }
    $script:Grid = { $script:App.Logs.Modes[$script:App.Logs.Mode].Grid }
    $script:Cells = { param([string]$Column) @((& $script:Grid).Items | ForEach-Object { "$($_[$Column])" }) -join ' ' }
    $script:Pick = { param([int]$Index) $g = & $script:Grid; $g.SelectedItem = $g.Items[$Index]; $g.SelectedItems = @($g.Items[$Index]); & $script:Handlers["$($g.Name).SelectionChanged"] }
    $script:HeadNow = { & $script:HeadText $script:Tab.HeadLogs 'Logs' $script:App.Logs.Modes[$script:App.Logs.Mode].Title }
    $script:TickLate = { if ($script:App.Logs.FilterDue -ne [datetime]::MaxValue) { $script:App.Logs.FilterDue = [datetime]::MinValue }; Invoke-ShellTab -Action Tick }

    # Everything a test of the handlers needs, for BeforeEach
    $script:Open = {
        & $script:Reset
        $script:Jobs = @(); $script:Later = @(); $script:Asked = @(); $script:Say = $true; $script:WhileOpen = $null
        $script:SaveTo = $null; $script:SaveName = $null; $script:Folder = $null
        $script:Sets = @(); $script:RefuseSet = @(); $script:SendFails = $null; $script:FrontFails = $null; $script:FrontLevel = 'Verbose'
        $script:Send = @((& $script:NewConnector 'Internet=Verbose'), (& $script:NewConnector 'Partner=None'), (& $script:NewConnector 'Fax=None'))
        $script:Receive = @((& $script:NewConnector 'Default=None'), (& $script:NewConnector 'Relay=None'))
        Initialize-LogsTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Logs
    }
    $script:MakeUi = {
        $ui = & $script:XamlUi 'Logs'
        $ui.CmbType | Add-Member NoteProperty IsDropDownOpen $false
        foreach ($b in 'BtnCheckLogging', 'BtnEnableLogging', 'BtnDisableLogging') { $ui[$b] | Add-Member NoteProperty IsEnabled $false }
        $ui.CmbType | Add-Member ScriptMethod Add_SelectionChanged { param($h) $script:Handlers['CmbType.SelectionChanged'] = $h }
        foreach ($g in 'GridProtocol', 'GridConnectivity', 'GridSearch') {
            $ui[$g] | Add-Member NoteProperty Columns ([System.Collections.ArrayList]@())
            $ui[$g] | Add-Member ScriptMethod Add_SelectionChanged ([scriptblock]::Create("param(`$h) `$script:Handlers['$g.SelectionChanged'] = `$h"))
        }
        $ui
    }
    # As the real one: rows by the filter, the selection by RowKey
    $script:FillFiltered = {
        param($Grid, $Table, $Filter)
        $keep = @($Grid.SelectedItems | ForEach-Object { "$($_['RowKey'])" })
        $Grid.Items = @(if ($null -ne $Table) { $v = New-Object System.Data.DataView $Table; $v.RowFilter = $Filter; $v })
        $Grid.SelectedItems = @($Grid.Items | Where-Object { $keep -contains "$($_['RowKey'])" })
        $Grid.SelectedItem = $Grid.SelectedItems | Select-Object -First 1
    }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncExchangeModule -Path $null
    Set-AsyncUi
}

Describe 'Handlers of the Logs tab' {
    BeforeEach {
        Mock Import-Xaml { [PSCustomObject]@{} | Add-Member ScriptMethod FindResource { param($k) $k } -PassThru }
        Mock Get-XamlElement { & $script:MakeUi }
        Mock Add-CellTip {}
        Mock Set-GridTable { & $script:FillFiltered $Grid $Table $Filter }
        Mock New-LogGridColumn { $script:RowsAtColumn += @((& $script:Grid).Items.Count); [PSCustomObject]@{ Name = $Column.Name; Header = $Column.Field; IsNumber = $IsNumber; SortDirection = $null } }
        Mock Add-ShellTab { & $script:AddTab $Title $Actions }
        Mock Start-Request { & $script:RealStartRequest @PesterBoundParameters }
        Mock Start-AsyncJob { if ($script:StartFails) { throw $script:StartFails }; . $script:Start }
        & $script:Open
    }

    Context 'Follow' {
        BeforeEach {
            Mock Set-GridTable { & $script:FillLive $Grid $Table $Filter }
            Mock Get-GridScroll { $script:Scroll }
            $script:Scroll = & $script:NewScroll
            foreach ($g in 'GridProtocol', 'GridConnectivity') { $script:Tab[$g] | Add-Member ScriptMethod UnselectAll { $this.SelectedItems = @(); $this.SelectedItem = $null } }
            $script:FollowDir = & $script:NewFolder "follow-$([guid]::NewGuid().ToString('N'))" ([ordered]@{ 'RECV-1.LOG' = & $script:Smtp 'A' 1, 2 })
            $script:File = Join-Path $script:FollowDir 'RECV-1.LOG'
            $script:Append = { param([int[]]$Number, [string]$Mark = 'A') Add-Content -LiteralPath $script:File -Value @(& $script:Smtp $Mark $Number | Select-Object -Skip 1) }
            $script:F = { $script:App.Logs.Modes[$script:App.Logs.Mode].Follow }
            # The interval has passed
            $script:Due = { $f = & $script:F; if ($f.NextAt -ne [datetime]::MaxValue) { $f.NextAt = [datetime]::MinValue }; Invoke-ShellTab -Action Tick }
            $script:Next = { & $script:Due; & $script:RunJob "Follow$($script:App.Logs.Modes[$script:App.Logs.Mode].Slot)" }
            $script:On = { param([string]$Filter) $script:Tab.TxtPath.Text = $script:FollowDir; $script:Tab.TxtFilter.Text = $Filter; & $script:Tick 'ChkFollow'; $null = & $script:RunJob "Follow$($script:App.Logs.Modes[$script:App.Logs.Mode].Slot)" }
            $script:Numbers = { & $script:Cells 'sequence-number' }
            $script:FollowJobs = { @($script:Jobs | Where-Object { $_.Name -like 'Follow*' }).Count }
            $script:Notes = { & $script:Told 'Logs' 'Protocol log entries' }
        }

        It 'shows the end of the log, then each new line once, and says everywhere that it is on' {
            & $script:On
            & $script:Numbers | Should -Be '1 2'
            & $script:Append 3
            $null = & $script:Next
            $null = & $script:Next
            & $script:Numbers | Should -Be '1 2 3'
            $script:Scroll.Asked[-1] | Should -Be 'end'
            "$($script:Tab.ChkFollow.IsChecked)|$($script:Ui.LblFollow.Text)|$($script:Tab.LblBusy.Visibility)" | Should -Be 'True|Following: Protocol logs|Collapsed'
            & $script:HeadNow | Should -Be "Protocol log entries (3)|FOLLOWING since HH:mm:ss | as of HH:mm:ss | Send Protocol (path entered by hand) | 1 file(s) read | $($script:FollowDir)||"
            # Quiet in the job log and no hold-up for the auto-refresh
            Should -Invoke Start-AsyncJob -ParameterFilter { $Name -eq 'FollowProtocolLogs' -and $Quiet }
        }

        It 'the icon follows the reads of Follow, and at once the mode that is open' {
            $mark = { "$($script:Tab.MarkLogs.Visibility) $($script:Tab.MarkLogs.Tag)" }
            & $script:On
            & $mark | Should -Be 'Hidden '
            $null = & $script:Due
            $null = & $script:Tell (& $script:JobOf 'FollowProtocolLogs') $null 'the share is gone'
            & $mark | Should -Be 'Visible Protocol log entries: 1 problem, open the list'
            # Another mode: nothing about the table of the first one
            & $script:Mode 1
            & $mark | Should -Be 'Hidden '
            $script:Tab.TxtPath.Text = Join-Path $TestDrive 'nowhere'
            & $script:LoadAll
            & $mark | Should -Be 'Visible Connectivity log entries: 1 problem, open the list'
            & $script:Mode 2
            & $mark | Should -Be 'Hidden '
            & $script:Mode 0
            & $mark | Should -Be 'Visible Protocol log entries: 1 problem, open the list'
            $null = & $script:Next
            & $mark | Should -Be 'Hidden '
            & $script:Mode 1
            & $mark | Should -Be 'Visible Connectivity log entries: 1 problem, open the list'
        }

        It 'reads after the interval, and never while the read before still runs' {
            $script:App.FollowInterval.TotalSeconds | Should -Be 10
            & $script:On
            Invoke-ShellTab -Action Tick
            & $script:FollowJobs | Should -Be 1
            & $script:Due
            & $script:FollowJobs | Should -Be 2
            & $script:Due; & $script:Due
            & $script:FollowJobs | Should -Be 2
            # Not even for another filter: the read that runs has to end first
            $script:Tab.TxtFilter.Text = 'x'
            & $script:Click 'BtnLoad'
            & $script:FollowJobs | Should -Be 2
            $null = & $script:RunJob 'FollowProtocolLogs'
            & $script:Due
            & $script:FollowJobs | Should -Be 3
        }

        It 'an earlier load does not land in the table of Follow, also while a read before still runs' {
            & $script:On
            & $script:Due
            $old = & $script:JobOf 'FollowProtocolLogs'
            & $script:Tick 'ChkFollow'
            & $script:Click 'BtnLoad'
            $load = $script:Jobs[-1]
            $load.Name | Should -Not -BeLike 'Follow*'
            & $script:Tick 'ChkFollow'
            & $script:FollowJobs | Should -Be 2
            $p = $load.Parameters
            & $script:Tell $load @(& $load.ScriptBlock @p) '' | Should -Be 'dropped'
            $m = $script:App.Logs.Modes.Protocol
            "$($m.Followed) $($m.Follow.On) $($m.Grid.Items.Count)" | Should -Be 'True True 0'
            $null = & $script:Tell $old $null 'late'
            $null = & $script:Next
            & $script:Numbers | Should -Be '1 2'
            & $script:HeadNow | Should -Match 'FOLLOWING since'
        }

        It 'goes on at once when a read could not take everything' {
            & $script:On
            $script:FollowReadBytes = 10
            try { & $script:Append 3; & $script:Append 4; $null = & $script:Next } finally { $script:FollowReadBytes = 4MB }
            (& $script:F).More = $true; (& $script:F).NextAt = Get-Date
            Invoke-ShellTab -Action Tick
            & $script:FollowJobs | Should -Be 3
        }

        It 'another filter reads again from where Follow began: no line that matches is lost' {
            & $script:On
            & $script:Append 3
            $null = & $script:Next
            & $script:Append 4, 13
            $script:Tab.TxtFilter.Text = 'A3'
            $script:Tab.BtnLoad.Content | Should -Be 'Load & Parse'
            & $script:Click 'BtnLoad'
            $null = & $script:RunJob 'FollowProtocolLogs'
            & $script:Numbers | Should -Be '3'
            & $script:Append 31, 5
            $null = & $script:Next
            & $script:Numbers | Should -Be '3 31'
            & $script:HeadNow | Should -Match "FOLLOWING since .* filter 'A3'"
            (& $script:F).On | Should -BeTrue
        }

        It 'an answer to the filter before is not shown' {
            & $script:On
            & $script:Append 3
            & $script:Due
            $old = & $script:JobOf 'FollowProtocolLogs'
            $script:Tab.TxtFilter.Text = 'A2'
            & $script:Click 'BtnLoad'
            $p = $old.Parameters
            $null = & $script:Tell $old @(& $old.ScriptBlock @p)
            (& $script:Grid).Items.Count | Should -Be 0
            $null = & $script:Next
            & $script:Numbers | Should -Be '2'
        }

        It 'Connectivity takes the filter over while it is typed' {
            & $script:Mode 1
            & $script:On
            & $script:Numbers | Should -Be '1 2'
            $script:Tab.TxtFilter.Text = 'a2'
            & $script:TickLate
            $null = & $script:RunJob 'FollowConnectivityLogs'
            & $script:Numbers | Should -Be '2'
            & $script:Append 3, 22
            $null = & $script:Next
            & $script:Numbers | Should -Be '2 22'
        }

        It 'stands still and counts: <Why>' -TestCases @(@{ Why = 'a row is selected' }, @{ Why = 'the operator has scrolled up' }, @{ Why = 'the table is sorted' }) {
            param($Why)
            & $script:On
            $g = & $script:Grid
            switch ($Why) {
                'a row is selected' { & $script:Pick 0 }
                'the operator has scrolled up' { Set-FollowScroll -Follow (& $script:F) -Moved -1 -Offset 0 -End 5 }
                'the table is sorted' { [void]$g.Items.SortDescriptions.Add('x') }
            }
            $script:Scroll.Asked = @()
            & $script:Append 3, 4
            $null = & $script:Next
            & $script:Append 5
            $null = & $script:Next
            $script:Scroll.Asked | Should -Not -Contain 'end'
            "$($script:Tab.BtnNew.Visibility) $($script:Tab.BtnNew.Content)" | Should -Be 'Visible 3 new rows, go to the end'
            & $script:Click 'BtnNew'
            "$($g.SelectedItems.Count) $($g.Items.SortDescriptions.Count) $($script:Tab.BtnNew.Visibility) $($script:Scroll.Asked[-1])" | Should -Be '0 0 Collapsed end'
            & $script:Append 6
            $null = & $script:Next
            $script:Tab.BtnNew.Visibility | Should -Be 'Collapsed'
        }

        It 'new rows and another height are no scrolling of the operator' {
            & $script:On
            $f = & $script:F
            Set-FollowScroll -Follow $f -Grown 5 -Offset 0 -End 5
            Set-FollowScroll -Follow $f -Resized -3 -Offset 2 -End 5
            $f.AtEnd | Should -BeTrue
            Set-FollowScroll -Follow $f -Moved -2 -Offset 3 -End 5
            $f.AtEnd | Should -BeFalse
            $f.AtEnd = $true
            # Rows count as parts in the height, so it changes a little while the operator scrolls
            Set-FollowScroll -Follow $f -Moved -600 -Resized 0.4 -Offset 400 -End 1000
            $f.AtEnd | Should -BeFalse
            $f.AtEnd = $true
            Set-FollowScroll -Follow $f -Moved -600 -Grown 5 -Offset 400 -End 1005
            $f.AtEnd | Should -BeFalse
            $f.New = 4
            Set-FollowScroll -Follow $f -Moved 2 -Offset 5 -End 5
            $f.AtEnd | Should -BeTrue
            Invoke-ShellTab -Action Tick
            $script:Tab.BtnNew.Visibility | Should -Be 'Collapsed'
        }

        It 'keeps the latest rows; a selected row keeps its text and its place while older ones go' {
            $script:FollowMaxRows = 4
            try {
                & $script:On
                & $script:Append 3, 4
                $null = & $script:Next
                & $script:Pick 3
                $script:Scroll.VerticalOffset = 2.6
                & $script:Append 5, 6
                $null = & $script:Next
                & $script:Numbers | Should -Be '3 4 5 6'
                # Also the part of the first row that is above the edge
                [math]::Round($script:Scroll.VerticalOffset, 3) | Should -Be 0.6
                & $script:HeadNow | Should -Match '^Protocol log entries \(4\)\|FOLLOWING .*\| 2 older row\(s\) cut off \|'
                & $script:Handlers['GridProtocol.SelectionChanged']
                $script:Tab.TxtDetail.Text | Should -Match 'sequence-number: 4'
                @(Get-ShownLogRow | ForEach-Object { $_.'sequence-number' }) -join ' ' | Should -Be '3 4 5 6'
            } finally { $script:FollowMaxRows = 5000 }
        }

        It 'ends when <Why>' -TestCases @(
            @{ Why = 'the path was changed'; Do = { $script:Tab.TxtPath.Text = 'elsewhere' } }
            @{ Why = 'the log type was changed'; Do = { & $script:Type 'Receive Protocol' } }
            @{ Why = 'the connection was changed'; Do = { Disconnect-Shell } }
        ) {
            param($Why, $Do)
            & $script:Connect
            & $script:On
            & $Do
            Invoke-ShellTab -Action Tick
            "$((& $script:F).On)|$($script:Tab.ChkFollow.IsChecked)|$($script:Ui.LblFollow.Text)" | Should -Be 'False|False|'
            $n = & $script:FollowJobs
            & $script:Due
            & $script:FollowJobs | Should -Be $n
            if ($Why -ne 'the connection was changed') { $script:Ui.LblStatus.Text | Should -Be "Protocol logs: Follow is off, $Why" }
        }

        It 'a read that waits for a silent server does not hold up the next connection' {
            & $script:Connect
            & $script:On
            & $script:Due
            $old = & $script:JobOf 'FollowProtocolLogs'
            Disconnect-Shell
            & $script:Connect
            $n = & $script:FollowJobs
            & $script:On
            & $script:FollowJobs | Should -Be ($n + 1)
            & $script:Due
            $new = & $script:FollowJobs
            # The late end of the old one frees nothing
            & $script:Tell $old $null 'timeout'
            & $script:Due
            & $script:FollowJobs | Should -Be $new
        }

        It 'an answer that arrives after the path was changed is not shown' {
            & $script:On
            & $script:Append 3
            & $script:Due
            $script:Tab.TxtPath.Text = 'elsewhere'
            $null = & $script:RunJob 'FollowProtocolLogs'
            & $script:Numbers | Should -Be '1 2'
            (& $script:F).On | Should -BeFalse
        }

        It 'goes on while another mode is open, and the switch belongs to the open one' {
            & $script:On
            & $script:Mode 1
            "$($script:Tab.ChkFollow.IsChecked) $($script:Tab.ChkFollow.Visibility)" | Should -Be 'False Visible'
            & $script:Append 3
            $script:App.Logs.Modes.Protocol.Follow.NextAt = [datetime]::MinValue
            Invoke-ShellTab -Action Tick
            $null = & $script:RunJob 'FollowProtocolLogs'
            $script:Tab.ChkFollow.IsChecked | Should -BeFalse
            & $script:Mode 2
            $script:Tab.ChkFollow.Visibility | Should -Be 'Collapsed'
            & $script:Mode 0
            $script:Tab.ChkFollow.IsChecked | Should -BeTrue
            & $script:Numbers | Should -Be '1 2 3'
        }

        It 'a failure keeps the rows and tells since when; then it goes on without a gap' {
            & $script:On
            & $script:Due
            $f = & $script:F
            $f.AsOf = [datetime]'2026-12-23T09:08:07'
            # The folder is of this computer, whatever server the window is connected to
            $script:AppState.Server = 'EX1'
            $null = & $script:Tell (& $script:JobOf 'FollowProtocolLogs') $null 'network away'
            & $script:Numbers | Should -Be '1 2'
            & $script:Notes | Should -Be 'Incomplete This computer: network away (no data since 09:08:07)'
            $script:Ui.LblStatus.Text | Should -Be 'Protocol logs: no data since 09:08:07, network away'
            foreach ($i in 1..4) { & $script:Due; $null = & $script:Tell (& $script:JobOf 'FollowProtocolLogs') $null 'network away' }
            ($f.NextAt - (Get-Date)).TotalSeconds | Should -BeGreaterThan 55
            ($f.NextAt - (Get-Date)).TotalSeconds | Should -BeLessThan 61
            & $script:Append 3
            $null = & $script:Next
            & $script:Numbers | Should -Be '1 2 3'
            & $script:Notes | Should -BeNullOrEmpty
            $script:Ui.LblStatus.Text | Should -Be 'Protocol logs: reading again, from where it stopped'
        }

        It 'a gap stays in Problems as long as its rows are on the screen' {
            & $script:On
            Remove-Item $script:File
            $script:File = Join-Path $script:FollowDir 'RECV-2.LOG'
            Set-Content $script:File (& $script:Smtp 'B' 7)
            $null = & $script:Next
            & $script:Append 8 'B'
            $null = & $script:Next
            & $script:Numbers | Should -Be '1 2 7 8'
            & $script:Notes | Should -Match '^Incomplete This computer: RECV-1.LOG is gone \(rows written to it after'
            & $script:Tick 'ChkFollow'
            & $script:Notes | Should -Match 'RECV-1.LOG is gone'
            & $script:HeadNow | Should -Match '\|Followed from HH:mm:ss to HH:mm:ss \|'
            & $script:LoadAll
            & $script:Notes | Should -BeNullOrEmpty
        }

        It 'a read without an answer is told after a while' {
            & $script:On
            & $script:Due
            (& $script:F).ReadAt = (Get-Date).AddSeconds(-31)
            Invoke-ShellTab -Action Tick
            & $script:Notes | Should -Match 'the read that began at \d\d:\d\d:\d\d has no answer yet \(no data since'
            $null = & $script:RunJob 'FollowProtocolLogs'
            & $script:Notes | Should -BeNullOrEmpty
        }

        It 'a first read that fails is a failed load, and Follow is off' {
            $script:Tab.TxtPath.Text = Join-Path $TestDrive 'gone'
            & $script:Tick 'ChkFollow'
            $null = & $script:RunJob 'FollowProtocolLogs'
            "$((& $script:F).On)|$($script:Tab.ChkFollow.IsChecked)|$($script:Ui.LblFollow.Text)" | Should -Be 'False|False|'
            & $script:HeadNow | Should -Match '!Failed This computer: '
        }

        It 'without a path it does not start' {
            $script:Tab.TxtPath.Text = ''
            & $script:Tick 'ChkFollow'
            "$($script:Tab.ChkFollow.IsChecked) $(& $script:FollowJobs)" | Should -Be 'False 0'
        }

        It 'a load after Follow has the table for itself' {
            & $script:On
            & $script:Tick 'ChkFollow'
            & $script:LoadAll
            & $script:HeadNow | Should -Match '^Protocol log entries \(2\)\|Send Protocol'
            $null = & $script:Due
            & $script:FollowJobs | Should -Be 1
        }

        It 'a field that comes later gets its column, and the rows stay' {
            & $script:On
            Add-Content $script:File '#Fields: date-time,session-id,sequence-number,extra', '2026,s,9,more'
            $null = & $script:Next
            & $script:Numbers | Should -Be '1 2 9'
            & $script:Cells 'extra' | Should -Be '  more'
            (& $script:Grid).Columns[-1].Name | Should -Be 'extra'
        }
    }

    Context 'Modes' {
        BeforeEach {
            $script:SmtpDir = & $script:NewFolder 'modes-smtp' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1, 2; 'b.log' = & $script:Smtp 'B' 3 })
            $script:ConnDir = & $script:NewFolder 'modes-conn' ([ordered]@{ 'c.log' = '#Fields: date-time,session,source,Destination,direction,description', 't1,S1,SMTP,mx.test,>,ok 100%', 't2,S2,SMTP,other.test,>,failed [x]' })
        }

        It 'each keeps its fields, rows, head and failure while the others work' {
            & $script:Connect
            $script:Tab.TxtFilter.Text = 'EHLO B'
            & $script:LoadAll $script:SmtpDir
            $first = & $script:HeadNow
            $first | Should -Be "Protocol log entries (1)|Send Protocol (path entered by hand) | filter 'EHLO B' | 2 file(s) read | as of HH:mm:ss | $($script:SmtpDir)||"

            & $script:Mode 1
            "$($script:Tab.CmbType.SelectedItem)|$($script:Tab.TxtPath.Text)|$($script:Tab.TxtFilter.Text)|$($script:Tab.BtnLoad.Content)" | Should -Be 'Connectivity|EX1-conn||Load'
            & $script:LoadAll (Join-Path $TestDrive 'gone')
            & $script:HeadNow | Should -Match '\|\|!Failed [^:]+: .*Log path not found: .*gone'

            & $script:Mode 2
            & $script:HeadNow | Should -Be 'Matches|No data from EX1 yet||'
            $script:Tab.TxtFilter.Text = 'EHLO A\d'
            & $script:LoadAll $script:SmtpDir
            & $script:HeadNow | Should -Match "^Matches \(2\)\|Send Protocol \(path entered by hand\) \| pattern 'EHLO A\\d' \| 2 file"

            & $script:Mode 0
            & $script:HeadNow | Should -Be $first
            "$($script:Tab.TxtFilter.Text)|$($script:Tab.TxtPath.Text)|$($script:Tab.BtnLoad.Content)" | Should -Be "EHLO B|$($script:SmtpDir)|Load & Parse"
            "$($script:Tab.GridProtocol.Visibility) $($script:Tab.GridConnectivity.Visibility) $($script:Tab.GridSearch.Visibility)" | Should -Be 'Visible Collapsed Collapsed'
            & $script:Mode 1
            & $script:HeadNow | Should -Match '!Failed This computer: '
        }

        It 'an answer goes to its own mode, also when another one is open by then' {
            & $script:Connect
            & $script:Load $script:SmtpDir
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
            & $script:Mode 1
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            & $script:RunJob 'ProtocolLogs' | Should -Be 'shown'
            & $script:HeadNow | Should -Match '^Connectivity log entries\|'
            $script:Tab.GridConnectivity.Items.Count | Should -Be 0
            & $script:Mode 0
            & $script:HeadNow | Should -Match '^Protocol log entries \(3\)'
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'Protocol filters in the job; another text in the field changes neither rows nor head' {
            $script:Tab.TxtFilter.Text = 'EHLO A'
            & $script:LoadAll $script:SmtpDir
            (& $script:JobOf 'ProtocolLogs').Parameters.Filter | Should -Be 'EHLO A'
            $before = & $script:HeadNow
            $script:Tab.TxtFilter.Text = 'nothing has this'
            $script:Tab.TxtPath.Text = 'elsewhere'
            & $script:TickLate
            & $script:HeadNow | Should -Be $before
            # Drawn anew it still speaks of the rows, not of the fields
            & $script:Mode 1
            & $script:Mode 0
            $script:Tab.TxtPath.Text | Should -Be 'elsewhere'
            & $script:HeadNow | Should -Be $before
            & $script:Cells 'data' | Should -Be 'EHLO A1 EHLO A2'
            $script:Jobs.Count | Should -Be 1
        }

        It 'Connectivity filters the loaded rows without a job: any column, any case, literally' -TestCases @(
            @{ Text = 'MX.test'; Rows = 'S1' }, @{ Text = '100%'; Rows = 'S1' }, @{ Text = '[x]'; Rows = 'S2' }, @{ Text = 's'; Rows = 'S1 S2' }, @{ Text = 'none'; Rows = '' }
        ) {
            & $script:Mode 1
            & $script:LoadAll $script:ConnDir
            $script:Tab.TxtFilter.Text = $Text
            # Not at every key
            & $script:Cells 'session' | Should -Be 'S1 S2'
            & $script:TickLate
            & $script:Cells 'session' | Should -Be $Rows
            & $script:HeadNow | Should -Match "rows with '$([regex]::Escape($Text))'"
            if ($Rows -eq 'S1') { & $script:HeadNow | Should -Match '^Connectivity log entries \(1 of 2\)' }
            $script:Jobs.Count | Should -Be 1
            $script:App.Logs.FilterDue | Should -Be ([datetime]::MaxValue)
        }

        It 'Protocol takes the filter as plain text in any case, as Connectivity does: <Text>' -TestCases @(
            @{ Text = '[10.0.0.5]'; Rows = '1' }, @{ Text = '[abc'; Rows = '2' }, @{ Text = 'EHLO MX*'; Rows = '3' }, @{ Text = '*'; Rows = '3' }, @{ Text = '?'; Rows = '' }, @{ Text = 'ehlo'; Rows = '1 2 3' }, @{ Text = '`'; Rows = '' },
            @{ Text = 'say "hi", x'; Rows = '4' }, @{ Text = '""'; Rows = '' }, @{ Text = 'A.LOG'; Rows = '1 2 3 4' }
        ) {
            $dir = & $script:NewFolder 'literal' @{ 'a.log' = '#Fields: number,data', '1,EHLO [10.0.0.5]', '2,EHLO [ABC', '3,ehlo mx*', '4,"say ""hi"", x"' }
            $script:Tab.TxtFilter.Text = $Text
            & $script:LoadAll $dir
            & $script:Cells 'number' | Should -Be $Rows
            & $script:HeadNow | Should -Match "\| filter '$([regex]::Escape($Text))' \| 1 file"
            & $script:HeadNow | Should -Not -Match 'Error'
        }

        It 'opening Connectivity again is no typing: the rows are not filtered anew' {
            & $script:Mode 1
            & $script:LoadAll $script:ConnDir
            $script:Tab.TxtFilter.Text = 'S2'
            & $script:TickLate
            & $script:Mode 0
            & $script:Mode 1
            "$($script:Tab.TxtFilter.Text) $($script:App.Logs.FilterDue -eq [datetime]::MaxValue)" | Should -Be 'S2 True'
        }

        It 'Enter in the filter of Connectivity filters at once and loads nothing again' {
            & $script:Mode 1
            & $script:LoadAll $script:ConnDir
            $script:Tab.TxtFilter.Text = 'S2'
            & $script:Handlers['TxtFilter.KeyDown'] $null ([PSCustomObject]@{ Key = 'Return'; IsRepeat = $false; Handled = $false })
            "$(& $script:Cells 'session') $($script:Jobs.Count)" | Should -Be 'S2 1'
        }

        It 'one mode is always open, also when the choice was taken back' {
            & $script:Mode 1
            & $script:Mode -1
            "$($script:Tab.LstMode.SelectedIndex) $($script:App.Logs.Mode)" | Should -Be '1 Connectivity'
        }

        It 'the filter of Connectivity does not turn a failure into no rows' {
            & $script:Mode 1
            & $script:LoadAll 'not-there'
            $script:Tab.TxtFilter.Text = 'x'
            & $script:TickLate
            & $script:HeadNow | Should -Match '^Connectivity log entries\|.*\|\|!Failed This computer: '
        }

        It 'a filter typed just before another mode is opened still counts, for its own mode' {
            & $script:Mode 1
            & $script:LoadAll $script:ConnDir
            $script:Tab.TxtFilter.Text = 'S2'
            & $script:Mode 0
            $script:Tab.TxtFilter.Text | Should -Be ''
            & $script:TickLate
            & $script:Mode 1
            "$($script:Tab.TxtFilter.Text) $(& $script:Cells 'session')" | Should -Be 'S2 S2'
        }

        It 'Text search: regex over the lines, and the lines around the selected match' {
            & $script:Mode 2
            $script:Tab.TxtFilter.Text = 'ehlo (A2|B3)'
            & $script:LoadAll $script:SmtpDir
            & $script:Cells 'LineNumber' | Should -Be '3 2'
            & $script:Pick 0
            $lines = $script:Tab.TxtDetail.Text -split "`r`n"
            $lines[0] | Should -Match 'a\.log$'
            @($lines | Where-Object { $_ -like '>>> 3:*EHLO A2*' }).Count | Should -Be 1
            @($lines | Where-Object { $_ -like '    2:*EHLO A1*' }).Count | Should -Be 1
        }

        It 'the detail shows every field of the row, follows the mode and goes with the rows' {
            & $script:LoadAll $script:SmtpDir
            & $script:Pick 1
            $script:Tab.TxtDetail.Text | Should -Match "(?s)^_SourceFile: a\.log`r`ndate-time: .*sequence-number: 2`r`n.*data: EHLO A2"
            & $script:Mode 1
            $script:Tab.TxtDetail.Text | Should -Be ''
            & $script:Mode 0
            $script:Tab.TxtDetail.Text | Should -Match 'EHLO A2'
            & $script:LoadAll 'not-there'
            "$($script:Tab.TxtDetail.Text)|$($script:Tab.GridProtocol.Items.Count)" | Should -Be '|0'
        }

        It 'a selected row is found again after a new load' {
            & $script:LoadAll $script:SmtpDir
            & $script:Pick 2
            Set-Content -LiteralPath (Join-Path $script:SmtpDir 'new.log') -Value (& $script:Smtp 'N' 8, 9)
            & $script:Click 'BtnLoad'
            $null = & $script:RunJob 'ProtocolLogs'
            $script:Tab.GridProtocol.Items.Count | Should -Be 5
            $script:Tab.TxtDetail.Text | Should -Match 'data: EHLO B3'
            Remove-Item -LiteralPath (Join-Path $script:SmtpDir 'new.log')
        }
    }

    Context 'What is missing' {
        It '<What>: no row of the earlier load stays' -TestCases @(
            @{ What = 'the folder does not exist'; Path = 'nowhere'; Reason = 'Log path not found: .*nowhere' }
            @{ What = 'the folder has no logs'; Path = 'EMPTY'; Reason = "No log files found in " }
        ) {
            & $script:LoadAll (& $script:NewFolder 'good' @{ 'a.log' = & $script:Smtp 'A' 1 })
            $script:Tab.GridProtocol.Items.Count | Should -Be 1
            if ($Path -eq 'EMPTY') { $Path = & $script:NewFolder 'empty' @{} }
            & $script:LoadAll $Path
            $script:Tab.GridProtocol.Items.Count | Should -Be 0
            & $script:HeadNow | Should -Match "^Protocol log entries\|.*$([regex]::Escape($Path))\|\|!Failed This computer: .*$Reason"
            $script:SaveTo = Join-Path $TestDrive 'none.csv'
            & $script:Click 'BtnExport'
            $script:Boxes[-1] | Should -Match 'No data to export'
        }

        It 'a job that fails, brings nothing or cannot start empties the table too' -TestCases @(@{ How = 'fail' }, @{ How = 'nothing' }, @{ How = 'start' }) {
            $dir = & $script:NewFolder 'good' @{ 'a.log' = & $script:Smtp 'A' 1 }
            & $script:LoadAll $dir
            if ($How -eq 'start') { $script:StartFails = 'no runspace' }
            & $script:Load
            if ($How -eq 'fail') { $null = & $script:Tell (& $script:JobOf 'ProtocolLogs') $null 'lost' }
            if ($How -eq 'nothing') { $null = & $script:Tell (& $script:JobOf 'ProtocolLogs') @() }
            $script:Tab.GridProtocol.Items.Count | Should -Be 0
            & $script:HeadNow | Should -Match "\|\|!Failed This computer: $(@{ fail = 'lost'; nothing = 'the read returned no data'; start = 'no runspace' }[$How])"
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'a read that cannot start leaves the mark of the one that still runs, whose rows still come' {
            & $script:Load (& $script:NewFolder 'twice' @{ 'a.log' = & $script:Smtp 'A' 1 })
            $script:StartFails = 'no runspace'
            & $script:Load
            & $script:HeadNow | Should -Match '!Failed This computer: no runspace'
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
            & $script:Mode 1
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            & $script:Mode 0
            $script:StartFails = $null
            $null = & $script:RunJob 'ProtocolLogs'
            "$($script:Tab.GridProtocol.Items.Count) $($script:Tab.LblBusy.Visibility)" | Should -Be '1 Collapsed'
        }

        It 'files that could not be read are named, before the reason' {
            $dir = & $script:NewFolder 'locked' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1; 'sub/b.log' = & $script:Smtp 'B' 2 })
            Mock Read-LogLines { throw 'in use' } -ParameterFilter { $Path -like '*b.log' }
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '^Protocol log entries \(1\)\|.*1 file\(s\) read.*\|\|Incomplete This computer: in use \(1 file\(s\): sub.b\.log\)$'
            $script:Ui.LblStatus.Text | Should -Match '1 loaded \| INCOMPLETE'
        }

        It 'none of the files could be read: a failure, not an empty table' {
            $dir = & $script:NewFolder 'locked' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1 })
            Mock Read-LogLines { throw 'in use' }
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '!Failed This computer: .*none of the'
        }

        It 'the limit of files is said in every mode: only the newest are read' -TestCases @(@{ Index = 0 }, @{ Index = 1 }, @{ Index = 2 }) {
            $dir = & $script:NewFolder 'many' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1; 'b.log' = & $script:Smtp 'B' 2; 'c.log' = & $script:Smtp 'C' 3 })
            & $script:Mode $Index
            $script:Tab.TxtMaxFiles.Text = ' 2 '
            if ($Index -eq 2) { $script:Tab.TxtFilter.Text = 'EHLO' }
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '\(2\)\|.*2 file\(s\) read.*\|\|Limit This computer: Only the newest 2 of 3 files were read$'
            $script:Tab.TxtMaxFiles.Text = '3'
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '\(3\)\|.*3 file\(s\) read.*\|\|$'
        }

        It 'the limit of rows is said in every mode, with the file, and only when a row is left out' -TestCases @(@{ Index = 0 }, @{ Index = 1 }, @{ Index = 2 }) {
            $dir = & $script:NewFolder 'long' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1, 2, 3; 'b.log' = & $script:Smtp 'B' 4 })
            & $script:Mode $Index
            if ($Index -eq 2) { $script:Tab.TxtFilter.Text = 'EHLO' }
            & $script:Load $dir
            $job = & $script:JobOf $script:App.Logs.Modes[$script:App.Logs.Mode].Slot
            $job.Parameters.MaxRows | Should -Be 50000
            $job.Parameters.MaxRows = 2
            $null = & $script:RunJob $job.Name
            & $script:HeadNow | Should -Match '\(2\)\|.*\|\|Limit This computer: Only the first 2 rows were read: stopped in a\.log, 1 more file\(s\) not opened$'
            & $script:Load $dir
            (& $script:JobOf $job.Name).Parameters.MaxRows = 4
            $null = & $script:RunJob $job.Name
            & $script:HeadNow | Should -Match '\(4\)\|.*\|\|$'
        }

        It 'rows without a #Fields line are not left out silently' {
            $dir = & $script:NewFolder 'bare' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1; 'b.log' = 'x,y', 'z,w'; 'c.log' = 'q' })
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '\|\|Incomplete This computer: Rows without a #Fields line were left out \(2 file\(s\): b\.log, c\.log\)$'
        }

        It 'an invalid regex is searched as text; that stands beside the field and is no problem' {
            $dir = & $script:NewFolder 'regex' @{ 'a.log' = 'one (two', 'three' }
            & $script:Mode 2
            $script:Tab.TxtFilter.Text = '(two'
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match "^Matches \(1\)\|.*pattern '\(two'.*\|\|$"
            $script:Tab.LblPattern.Text | Should -Match '^INVALID REGEX, searched as plain text: .+'
            $script:Ui.LblStatus.Text | Should -Match 'INVALID REGEX'
            & $script:Mode 0
            $script:Tab.LblPattern.Text | Should -Be ''
            & $script:Mode 2
            $script:Tab.LblPattern.Text | Should -Match 'INVALID REGEX'
            $script:Tab.TxtFilter.Text = 'two'
            & $script:LoadAll $dir
            $script:Tab.LblPattern.Text | Should -Be ''
        }

        It 'more than one thing: all names stand before all reasons' {
            $info = New-LogReadInfo
            $info.Found = 9; $info.Files = 5; $info.Read = 2; $info.StoppedIn = 'c.log'; $info.PatternError = 'bad'
            $read = [PSCustomObject]@{ Info = $info; MaxRows = 10; Unread = @([PSCustomObject]@{ File = 'x.log'; Reason = 'busy' }) }
            (Get-LogTableState -Read $read).Text | Should -Be 'INCOMPLETE, 1 log file(s) not read: x.log. ROW LIMIT, only the first 10 rows: stopped in c.log, 2 more file(s) not opened. FILE LIMIT, only the newest 5 of 9 files. INVALID REGEX, searched as plain text. First reason: busy. Regex: bad'
            @((Get-LogTableState -Read $read -Path '\\EX2\c$\logs').Problems | ForEach-Object { "$($_.Kind) $($_.Server) $($_.Text) $($_.Detail)".Trim() }) | Should -Be @(
                'Incomplete EX2 busy 1 file(s): x.log'
                'Limit EX2 Only the first 10 rows were read: stopped in c.log, 2 more file(s) not opened'
                'Limit EX2 Only the newest 5 of 9 files were read')
        }

        It 'files with the same reason are one entry, whatever the path in it; not more than 20 names' {
            $info = New-LogReadInfo
            $unread = @(1..30 | ForEach-Object { [PSCustomObject]@{ File = "f$_.log"; Reason = "Access to the path 'D:\logs\f$_.log' is denied." } }) + [PSCustomObject]@{ File = 'g.log'; Reason = 'busy' }
            $p = @((Get-LogTableState -Read ([PSCustomObject]@{ Info = $info; MaxRows = 10; Unread = $unread }) -Path 'D:\logs').Problems)
            "$($p.Count) $($p[0].Text)|$($p[1].Text) $($p[1].Detail)" | Should -Be "2 Access to the path '...' is denied.|busy 1 file(s): g.log"
            $p[0].Detail | Should -Match '^30 file\(s\): f1\.log, .*f20\.log and more$'
        }

        It 'Max files <Text>: not read, the field says why, the rows stay' -TestCases @(@{ Text = '0' }, @{ Text = '501' }, @{ Text = 'all' }, @{ Text = '' }, @{ Text = '1.5' }) {
            & $script:LoadAll (& $script:NewFolder 'good' @{ 'a.log' = & $script:Smtp 'A' 1 })
            $script:Tab.TxtMaxFiles.Text = $Text
            & $script:Load
            $script:Jobs.Count | Should -Be 1
            $script:Tab.LblMaxFiles.Text | Should -Match '1 to 500'
            $script:Tab.GridProtocol.Items.Count | Should -Be 1
            $script:Tab.TxtMaxFiles.Text = '500'
            & $script:Load
            "$($script:Jobs.Count)$($script:Tab.LblMaxFiles.Text)" | Should -Be '2'
        }

        It 'no path or no pattern: nothing starts, the status says what is missing' {
            & $script:Load
            $script:Ui.LblStatus.Text | Should -Be 'Logs: enter a path first'
            & $script:Mode 2
            & $script:Load 'x'
            $script:Ui.LblStatus.Text | Should -Be 'Logs: enter a pattern first'
            $script:Jobs.Count | Should -Be 0
        }
    }

    Context 'Path' {
        It 'comes from the server for the type of every mode, and follows the type' {
            & $script:Connect
            $script:Tab.TxtPath.Text | Should -Be 'EX1-send'
            & $script:Type 'Receive Protocol'
            $script:Tab.TxtPath.Text | Should -Be 'EX1-recv'
            & $script:Mode 2
            $script:Tab.CmbType.Items.List -join ',' | Should -Be 'Send Protocol,Receive Protocol,Frontend Send Protocol,Frontend Receive Protocol,Message Tracking,Connectivity,Frontend Connectivity,Routing Table,Pipeline Tracing,Custom...'
            foreach ($t in @('Message Tracking', 'track'), @('Connectivity', 'conn'), @('Pipeline Tracing', 'pipe'), @('Frontend Send Protocol', 'fsend'), @('Frontend Receive Protocol', 'frecv'), @('Frontend Connectivity', 'fconn'), @('Send Protocol', 'send')) {
                & $script:Type $t[0]
                $script:Tab.TxtPath.Text | Should -Be "EX1-$($t[1])"
            }
            & $script:Mode 0
            "$($script:Tab.CmbType.SelectedItem) $($script:Tab.TxtPath.Text)" | Should -Be 'Receive Protocol EX1-recv'
        }

        It '<Type> in its mode: its path, over a connect too; one entered by hand stays' -TestCases @(
            @{ Index = 0; Type = 'Frontend Receive Protocol'; Key = 'frecv' }, @{ Index = 0; Type = 'Frontend Send Protocol'; Key = 'fsend' }, @{ Index = 1; Type = 'Frontend Connectivity'; Key = 'fconn' }
        ) {
            & $script:Connect
            & $script:Mode $Index
            & $script:Type $Type
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)" | Should -Be "EX1-$Key|"
            & $script:Connect 'EX2'
            "$($script:Tab.CmbType.SelectedItem) $($script:Tab.TxtPath.Text)" | Should -Be "$Type EX2-$Key"
            $script:Tab.TxtPath.Text = 'D:\mine'
            & $script:Connect 'EX3'
            $script:Tab.TxtPath.Text | Should -Be 'D:\mine'
        }

        It 'Frontend paths that were not read: the reason stands at these types only, the other paths are good' {
            & $script:Connect -NoPaths
            $paths = & $script:NewPaths 'EX1'
            foreach ($n in 'FrontendSendProtocolLog', 'FrontendReceiveProtocolLog', 'FrontendConnectivityLog') { $paths.$n = '' }
            $paths.FrontendError = "no`r`naccess"
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @($paths)
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)" | Should -Be 'EX1-send|'
            foreach ($t in 'Frontend Send Protocol', 'Frontend Receive Protocol') {
                & $script:Type $t
                "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)|$(& $script:Told 'Logs' 'Log paths')" | Should -Be '|Log paths not read, see Problems|Failed EX1: no access [Front End service]'
            }
            & $script:Mode 1
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)" | Should -Be 'EX1-conn|'
            & $script:Type 'Frontend Connectivity'
            & $script:Told 'Logs' 'Log paths' | Should -Be 'Failed EX1: no access [Front End service]'
            & $script:Mode 2
            & $script:Type 'Routing Table'
            "$($script:Tab.LblPath.Text)|$(& $script:Told 'Logs' 'Log paths')" | Should -Be 'No path for Routing Table, see Problems|Incomplete EX1: The server has no path for Routing Table'
        }

        It 'a server whose Front End service has no path (set to nothing) says so' {
            & $script:Connect -NoPaths
            $paths = & $script:NewPaths 'EX1'
            $paths.FrontendReceiveProtocolLog = ''
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @($paths)
            & $script:Type 'Frontend Receive Protocol'
            & $script:Told 'Logs' 'Log paths' | Should -Be 'Incomplete EX1: The server has no path for Frontend Receive Protocol'
        }

        It 'Custom... keeps the path, over a connect too; a type without a path says so' {
            & $script:Connect
            & $script:Mode 2
            & $script:Type 'Routing Table'
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)|$(& $script:Told 'Logs' 'Log paths')" | Should -Be '|No path for Routing Table, see Problems|Incomplete EX1: The server has no path for Routing Table'
            & $script:Type 'Connectivity'
            & $script:Type 'Custom...'
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)" | Should -Be 'EX1-conn|'
            & $script:Connect 'EX2'
            $script:Tab.TxtPath.Text | Should -Be 'EX1-conn'
        }

        It 'the server without a path is the one that gave the paths, not the text of the connection' {
            & $script:Connect -NoPaths
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @(& $script:NewPaths 'MBX1')
            & $script:Mode 2
            & $script:Type 'Routing Table'
            & $script:Told 'Logs' 'Log paths' | Should -Be 'Incomplete MBX1: The server has no path for Routing Table'
        }

        It 'a path typed before the late answer stays, in its mode only' {
            & $script:Connect -NoPaths
            $script:Tab.LblPath.Text | Should -Be 'Reading the log paths of the server...'
            $script:Tab.TxtPath.Text = 'D:\mine'
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @(& $script:NewPaths 'EX1')
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)" | Should -Be 'D:\mine|'
            & $script:Mode 1
            $script:Tab.TxtPath.Text | Should -Be 'EX1-conn'
        }

        It 'typed in one mode while the answer comes in another: it stays as well' {
            & $script:Connect -NoPaths
            $script:Tab.TxtPath.Text = 'D:\mine'
            & $script:Mode 1
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @(& $script:NewPaths 'EX1')
            & $script:Mode 0
            $script:Tab.TxtPath.Text | Should -Be 'D:\mine'
        }

        It 'another server: the path of the earlier one goes, a typed one stays, a late answer is dropped' {
            & $script:Connect
            & $script:Mode 1
            $script:Tab.TxtPath.Text = 'D:\mine'
            & $script:Mode 0
            & $script:Connect 'EX2' -NoPaths
            $script:Tab.TxtPath.Text | Should -Be ''
            $late = & $script:JobOf 'LogPaths'
            & $script:Connect 'EX3' -NoPaths
            & $script:Tell $late @(& $script:NewPaths 'EX2') | Should -Be 'dropped'
            $script:Tab.TxtPath.Text | Should -Be ''
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @(& $script:NewPaths 'EX3')
            $script:Tab.TxtPath.Text | Should -Be 'EX3-send'
            & $script:Mode 1
            $script:Tab.TxtPath.Text | Should -Be 'D:\mine'
        }

        It 'paths that could not be read are said on the tab until they are there: <Fail>' -TestCases @(@{ Fail = 'no access' }, @{ Fail = '' }) {
            & $script:Connect -NoPaths
            $null = & $script:Tell (& $script:JobOf 'LogPaths') @([PSCustomObject]@{ ServerName = '' }) $Fail
            $told = "Log paths not read, see Problems|Failed EX1: $(if ($Fail) { $Fail } else { 'the server returned no transport service' })"
            "$($script:Tab.LblPath.Text)|$(& $script:Told 'Logs' 'Log paths')" | Should -Be $told
            & $script:Mode 1
            "$($script:Tab.LblPath.Text)|$(& $script:Told 'Logs' 'Log paths')" | Should -Be $told
            & $script:Connect
            "$($script:Tab.LblPath.Text)$(& $script:Told 'Logs' 'Log paths')" | Should -Be ''
        }

        It 'Browse sets the path, Cancel leaves it' {
            $script:Tab.TxtPath.Text = 'old'
            & $script:Click 'BtnBrowse'
            $script:Tab.TxtPath.Text | Should -Be 'old'
            $script:Folder = 'D:\picked'
            & $script:Click 'BtnBrowse'
            $script:Tab.TxtPath.Text | Should -Be 'D:\picked'
        }

        It 'Browse starts in the folder the rows came from, and nowhere else: another server may not answer' {
            $dir = & $script:NewFolder 'start' @{ 'a.log' = & $script:Smtp 'A' 1 }
            $script:Tab.TxtPath.Text = $dir
            & $script:Click 'BtnBrowse'
            $script:StartAt | Should -Be ''
            & $script:LoadAll $dir
            & $script:Click 'BtnBrowse'
            $script:StartAt | Should -Be $dir
            $script:Tab.TxtPath.Text = '\\EX9\logs'
            & $script:Click 'BtnBrowse'
            $script:StartAt | Should -Be ''
            & $script:LoadAll (Join-Path $dir 'gone')
            & $script:Click 'BtnBrowse'
            $script:StartAt | Should -Be ''
        }

        It 'the head marks a path that is not the one of the server' {
            & $script:Connect
            & $script:LoadAll
            & $script:HeadNow | Should -Match '^Protocol log entries\|Send Protocol \| up to 50 file\(s\) \| EX1-send\|\|!Failed This computer: '
        }
    }

    Context 'Connection' {
        It 'rows and awaited answers of the earlier connection are dropped in every mode' {
            $dir = & $script:NewFolder 'good' @{ 'a.log' = & $script:Smtp 'A' 1 }
            & $script:Connect
            & $script:LoadAll $dir
            & $script:Mode 1
            & $script:Load $dir
            & $script:Connect 'EX2'
            "$($script:Tab.LblBusy.Visibility) $(& $script:HeadNow)" | Should -Be 'Collapsed Connectivity log entries|No data from EX2 yet||'
            & $script:RunJob 'ConnectivityLogs' | Should -Be 'dropped'
            $script:Tab.GridConnectivity.Items.Count | Should -Be 0
            & $script:Mode 0
            "$($script:Tab.GridProtocol.Items.Count) $(& $script:HeadNow)" | Should -Be '0 Protocol log entries|No data from EX2 yet||'
        }

        It 'the second of two loads counts, also when the first answers last' {
            $a = & $script:NewFolder 'one' @{ 'a.log' = & $script:Smtp 'A' 1 }
            $b = & $script:NewFolder 'two' @{ 'b.log' = & $script:Smtp 'B' 2 }
            & $script:Load $a
            $first = & $script:JobOf 'ProtocolLogs'
            & $script:LoadAll $b
            $p = $first.Parameters
            & $script:Tell $first @(& $first.ScriptBlock @p) | Should -Be 'dropped'
            & $script:Cells 'data' | Should -Be 'EHLO B2'
        }

        It 'a tab that fails on the log paths does not take the others with it' {
            $script:App.Tabs.Insert(0, @{ LogPaths = { throw 'broken tab' } })
            & $script:Connect -NoPaths
            { $null = & $script:Tell (& $script:JobOf 'LogPaths') @(& $script:NewPaths 'EX1') } | Should -Throw '*broken tab*'
            $script:Tab.TxtPath.Text | Should -Be 'EX1-send'
        }
    }

    Context 'Keys and export' {
        It 'F5 and Enter load, a key held down does not; Ctrl+F finds the filter' {
            $script:Tab.TxtPath.Text = 'x'
            & $script:Press 'F5' | Should -BeTrue
            $script:Jobs.Count | Should -Be 1
            foreach ($field in 'TxtPath', 'TxtFilter', 'TxtMaxFiles') {
                $before = $script:Jobs.Count
                foreach ($repeat in $true, $false) {
                    $e = [PSCustomObject]@{ Key = 'Return'; IsRepeat = $repeat; Handled = $false }
                    & $script:Handlers["$field.KeyDown"] $null $e
                    $e.Handled | Should -BeTrue
                }
                $script:Jobs.Count | Should -Be ($before + 1)
            }
            $null = & $script:Press 'F' 'Control'
            $script:Tab.TxtFilter.Focused | Should -BeTrue
        }

        It 'Escape closes the open list first, and only then empties the filter' {
            $script:Tab.TxtFilter.Text = 'abc'
            $script:Tab.CmbType.IsDropDownOpen = $true
            & $script:Press 'Escape' | Should -BeFalse
            "$($script:Tab.CmbType.IsDropDownOpen) $($script:Tab.TxtFilter.Text)" | Should -Be 'False abc'
            $null = & $script:Press 'Escape'
            $script:Tab.TxtFilter.Text | Should -Be ''
        }

        It 'exports the rows as they were read: every field, no column of the window' {
            $dir = & $script:NewFolder 'export' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1, 2 })
            & $script:LoadAll $dir
            $script:SaveTo = Join-Path $TestDrive 'out.csv'
            $null = & $script:Press 'E' 'Control'
            $rows = @(Import-Csv $script:SaveTo)
            "$($rows.Count) $($rows[1].data) $($rows[1].'sequence-number')" | Should -Be '2 EHLO A2 2'
            $rows[0].PSObject.Properties.Name -join ',' | Should -Be '_SourceFile,date-time,connector-id,session-id,sequence-number,event,data,context'
            $script:SaveName | Should -Be 'protocol-logs'
        }

        It 'Connectivity exports the rows that pass the filter, also one typed just now, in the order of the files' {
            $dir = & $script:NewFolder 'exconn' @{ 'c.log' = '#Fields: session,description', 'S1,x', 'S2,y', 'S3,x' }
            & $script:Mode 1
            & $script:LoadAll $dir
            $script:Tab.TxtFilter.Text = 'x'
            $script:SaveTo = Join-Path $TestDrive 'out.json'
            & $script:Click 'BtnExport'
            @(Get-Content $script:SaveTo -Raw | ConvertFrom-Json | ForEach-Object { $_ } | ForEach-Object { $_.session }) -join ' ' | Should -Be 'S1 S3'
            $script:SaveName | Should -Be 'connectivity-logs'
            $grid = $script:Tab.GridConnectivity
            $grid.Items = @($grid.Items[1], $grid.Items[0])
            @(Get-ShownLogRow | ForEach-Object { $_.session }) -join ' ' | Should -Be 'S1 S3'
        }

        It 'files with other fields: all columns are in the table and in the file' {
            $dir = & $script:NewFolder 'mixed' ([ordered]@{ 'a.log' = '#Fields: date-time,data', 't1,one'; 'b.log' = '#Fields: date-time,extra', 't2,two' })
            & $script:LoadAll $dir
            @($script:Tab.GridProtocol.Columns | ForEach-Object { $_.Header }) -join ',' | Should -Be '_SourceFile,date-time,data,extra'
            & $script:Cells 'extra' | Should -Be ' two'
            $script:SaveTo = Join-Path $TestDrive 'mixed.csv'
            & $script:Click 'BtnExport'
            @(Import-Csv $script:SaveTo)[1].extra | Should -Be 'two'
        }

        It 'the search exports the lines around a match too' {
            $dir = & $script:NewFolder 'exsearch' @{ 'a.log' = 'one', 'two' }
            & $script:Mode 2
            $script:Tab.TxtFilter.Text = 'two'
            & $script:LoadAll $dir
            $script:SaveTo = Join-Path $TestDrive 'search.csv'
            & $script:Click 'BtnExport'
            $row = @(Import-Csv $script:SaveTo)[0]
            "$($row.PSObject.Properties.Name -join ',') $($row.Context -match 'one')" | Should -Be 'File,FilePath,LineNumber,MatchLine,Context True'
            $script:SaveName | Should -Be 'log-search'
        }
    }

    Context 'Columns of the grid' {
        It 'are made once for the same fields, and anew for others; sorting by one that is gone goes' {
            $a = & $script:NewFolder 'col1' @{ 'a.log' = & $script:Smtp 'A' 1 }
            $b = & $script:NewFolder 'col2' @{ 'b.log' = '#Fields: date-time,other', 't,1' }
            & $script:LoadAll $a
            $grid = $script:Tab.GridProtocol
            $first = $grid.Columns[0]
            & $script:LoadAll $a
            [object]::ReferenceEquals($grid.Columns[0], $first) | Should -BeTrue
            $script:App.GridSort['GridProtocol'] = @([PSCustomObject]@{ PropertyName = 'data' }, [PSCustomObject]@{ PropertyName = 'date-time' })
            $script:RowsAtColumn = @()
            & $script:LoadAll $b
            # A column over rows that do not have it would fail in every cell
            $script:RowsAtColumn -join ',' | Should -Be '0,0,0'
            @($grid.Columns | ForEach-Object { $_.Name }) -join ',' | Should -Be '_SourceFile,date-time,other'
            @($script:App.GridSort['GridProtocol'] | ForEach-Object { $_.PropertyName }) -join ',' | Should -Be 'date-time'
        }
    }

    Context 'Numbers' {
        It 'only a column of numbers is made as one' {
            & $script:LoadAll (& $script:NewFolder 'numbers' @{ 'a.log' = & $script:Smtp 'A' 1, 2 })
            @($script:Tab.GridProtocol.Columns | Where-Object { $_.IsNumber } | ForEach-Object { $_.Name }) -join ',' | Should -Be 'sequence-number'
        }
    }

    Context 'Protocol logging' {
        BeforeEach {
            & $script:Connect
            $script:OpLog = @()
            $script:Act = {
                param([string]$Button = 'BtnEnableLogging')
                & $script:Click $Button
                $null = & $script:RunJob 'CheckLogging'
                & $script:RunLater
            }
            $script:Named = { @($script:Asked[-1] -split "`r`n" | Where-Object { $_ -match ': (None|Verbose) -> ' }) -join ',' }
            $script:LogOf = { @($script:OpLog | Where-Object { $_ -like '*Logging|*' }) }
        }

        It 'without a connection nothing starts and the buttons are off' {
            Disconnect-Shell
            "$($script:Tab.BtnCheckLogging.IsEnabled) $($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'False False False'
            $count = $script:Jobs.Count
            foreach ($b in 'BtnCheckLogging', 'BtnEnableLogging', 'BtnDisableLogging') { & $script:Click $b }
            $script:Jobs.Count | Should -Be $count
            $script:Ui.LblStatus.Text | Should -Be 'Protocol logging: connect to a server first'
        }

        It 'Check shows both lists in a mixed state, and those of the other type at once' {
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            $script:Tab.LblLoggingOn.Text | Should -Be 'Logging now (1 of 3 send): Internet'
            $script:Tab.LblLoggingOff.Text | Should -Be 'Not logging (2 of 3 send): Partner, Fax'
            "$($script:Tab.LblLoggingOn.Tag) $($script:Tab.LblLoggingOff.Tag)" | Should -Be 'Ok Warning'
            $script:Tab.LblLogging.Text | Should -Match '^Send: 1/3 \| Recv: 0/2 \| Frontend recv: 0/0 \| Conn:ON \| Track:ON \| Pipe:OFF \(as of '
            & $script:Type 'Receive Protocol'
            $script:Tab.LblLoggingOff.Text | Should -Be 'Not logging (2 of 2 transport service receive): Default, Relay'
            $script:Tab.LblLoggingOn.Text | Should -Be 'Logging now (0 of 2 transport service receive): none'
            $script:Asked.Count | Should -Be 0
        }

        It 'connectors that could not be read are unknown, not none' {
            $script:SendFails = 'access denied'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            "$($script:Tab.LblLoggingOn.Text)|$(& $script:Told 'Logs' 'Protocol logging')" | Should -Match '^Send connectors: not read, see Problems\|Failed EX1: .*access denied.* \[send connectors\]$'
            $script:Tab.LblLoggingOff.Visibility | Should -Be 'Collapsed'
        }

        It 'a check that failed takes the lists of the earlier one away' {
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:Tell (& $script:JobOf 'CheckLogging') $null 'timed out'
            "$($script:Tab.LblLogging.Text)$($script:Tab.LblLoggingOn.Text)|$(& $script:Told 'Logs' 'Protocol logging')" | Should -Match '^Not read at \S+, see Problems\|Failed EX1: timed out$'
            $script:Tab.LblLoggingBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'Enable names and changes those that do not log, Disable those that do' {
            & $script:Act 'BtnEnableLogging'
            & $script:Named | Should -Be 'Partner: None -> Verbose,Fax: None -> Verbose'
            $script:Asked[0] | Should -Match 'Enable protocol logging for 2 of 3 send connector\(s\) of the whole organization'
            $script:Asked[0] | Should -Match 'Not changed, logging already: Internet'
            $script:Asked[0] | Should -Match 'Connected to: EX1'
            $script:Sets.Count | Should -Be 0
            $null = & $script:RunJob 'Enable SendProtocol'
            $script:Sets -join ',' | Should -Be 'Partner=Verbose,Fax=Verbose'
            & $script:LogOf | Should -Be @('EnableSendProtocolLogging|organization\Partner|OK', 'EnableSendProtocolLogging|organization\Fax|OK')

            $script:Sets = @()
            $script:Send[1].ProtocolLoggingLevel = 'None'
            & $script:Act 'BtnDisableLogging'
            & $script:Named | Should -Be 'Internet: Verbose -> None,Fax: Verbose -> None'
            $null = & $script:RunJob 'Disable SendProtocol'
            $script:Sets -join ',' | Should -Be 'Internet=None,Fax=None'
        }

        It 'receive connectors: those of the server, and the question says so' {
            & $script:Type 'Receive Protocol'
            $script:Receive = @(& $script:NewConnector 'Only=None')
            & $script:Act
            $script:Asked[0] | Should -Match 'Enable protocol logging for 1 of 1 transport service receive connector\(s\) on EX1\?'
            $script:Asked[0] | Should -Not -Match 'organization'
            $null = & $script:RunJob 'Enable ReceiveProtocol'
            "$($script:Sets)|$(& $script:LogOf)" | Should -Be 'Only=Verbose|EnableReceiveProtocolLogging|EX1\Only|OK'
        }

        It '<Type>: lists, question, change and log are of the connectors of its service only' -TestCases @(
            @{ Type = 'Frontend Receive Protocol'; Own = 'FrontendTransport'; Other = 'HubTransport'; Kind = 'frontend receive'; Name = 'FrontendReceiveProtocol'; Hint = $false }
            @{ Type = 'Receive Protocol'; Own = 'HubTransport'; Other = 'FrontendTransport'; Kind = 'transport service receive'; Name = 'ReceiveProtocol'; Hint = $true }
        ) {
            $script:Receive = @((& $script:NewConnector "Other=None=$Other"), (& $script:NewConnector "Own A=None=$Own"), (& $script:NewConnector "Own B=Verbose=$Own"), (& $script:NewConnector "Own C=None=$Own"), (& $script:NewConnector "Other on=Verbose=$Other"))
            & $script:Type $Type
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            $script:Tab.LblLoggingOn.Text | Should -Be "Logging now (1 of 3 $Kind): Own B"
            $script:Tab.LblLoggingOff.Text | Should -Be "Not logging (2 of 3 $Kind): Own A, Own C"
            & $script:Act
            $script:Asked[0] | Should -Match "^Enable protocol logging for 2 of 3 $Kind connector\(s\) on EX1\?"
            & $script:Named | Should -Be 'Own A: None -> Verbose,Own C: None -> Verbose'
            $script:Asked[0] | Should -Not -Match 'Other|organization'
            $script:Asked[0] -match 'Frontend connectors are not part of this' | Should -Be $Hint
            $null = & $script:RunJob "Enable $Name"
            $script:Sets -join ',' | Should -Be 'Own A=Verbose,Own C=Verbose'
            & $script:LogOf | Should -Be @("Enable${Name}Logging|EX1\Own A|OK", "Enable${Name}Logging|EX1\Own C|OK")
            & $script:Act 'BtnDisableLogging'
            $null = & $script:RunJob "Disable $Name"
            ($script:Receive | ForEach-Object { "$($_.Name)=$($_.ProtocolLoggingLevel)" }) -join ',' | Should -Be 'Other=None,Own A=None,Own B=None,Own C=None,Other on=Verbose'
        }

        It 'a server with connectors of one service only: the other type has none, and says which' {
            $script:Receive = @(& $script:NewConnector 'Front=None=FrontendTransport')
            & $script:Type 'Receive Protocol'
            & $script:Act
            "$($script:Tab.LblLoggingOn.Text)|$($script:Tab.LblAction.Text)" | Should -Match '^There are no transport service receive connectors\|.*nothing was changed, there are no transport service receive connectors$'
            $script:Asked.Count | Should -Be 0
        }

        It 'Frontend Send Protocol: the level of the service is shown, Enable and Disable are off for this type only' {
            & $script:Type 'Frontend Send Protocol'
            $script:Tab.LblLogging.Text | Should -Be 'State of the Front End service not read yet'
            "$($script:Tab.BtnCheckLogging.IsEnabled) $($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'True False False'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            "$($script:Tab.LblLoggingOn.Tag) $($script:Tab.LblLoggingOn.Text)" | Should -Be 'Ok Front End service on EX1, to the mailbox servers: Verbose (IntraOrgConnectorProtocolLoggingLevel)'
            $script:Tab.LblLoggingOff.Text | Should -Match '^No connector sets this, so Enable and Disable are off'
            $script:FrontLevel = 'None'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            "$($script:Tab.LblLoggingOn.Tag) $($script:Tab.LblLoggingOn.Text)" | Should -Match '^Warning .*: None \('
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'False False'
            & $script:Type 'Frontend Receive Protocol'
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'True True'
        }

        It 'the Front End service that was not read is unknown, and does not hide the connectors' {
            $script:FrontFails = 'front denied'
            & $script:Type 'Frontend Send Protocol'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            "$($script:Tab.LblLoggingOn.Text)$($script:Tab.LblLoggingOff.Text)|$(& $script:Told 'Logs' 'Protocol logging')" | Should -Be 'Front End service: not read, see Problems|Failed EX1: front denied [Front End service]'
            & $script:Type 'Send Protocol'
            $script:Tab.LblLoggingOn.Text | Should -Be 'Logging now (1 of 3 send): Internet'
        }

        It '<Type>, a connector with the role "<Role>": the list is unknown, and nothing is asked' -TestCases @(
            foreach ($role in '', ' ', '16384', 'Mailbox') {
                @{ Role = $role; Type = 'Frontend Receive Protocol'; Kind = 'Frontend receive' }
                @{ Role = $role; Type = 'Receive Protocol'; Kind = 'Transport service receive' }
            }
        ) {
            $script:Receive = @((& $script:NewConnector 'Front=None=FrontendTransport'), (& $script:NewConnector 'Hub=None'), (& $script:NewConnector "Odd=None=$Role"))
            & $script:Type $Type
            & $script:Act
            "$($script:Tab.LblLoggingOn.Text)|$(& $script:Told 'Logs' 'Protocol logging')" | Should -Be "$Kind connectors: not read, see Problems|Failed EX1: the transport role was not read for Odd [$($Kind.ToLowerInvariant()) connectors]"
            $script:Asked.Count | Should -Be 0
            $script:Tab.LblAction.Text | Should -Match 'nothing was changed, the transport role was not read for Odd'
        }

        It 'only roles that are bare numbers: unknown, not "there are no connectors"' {
            $script:Receive = @((& $script:NewConnector 'A=None=16384'), (& $script:NewConnector 'B=None=32'))
            & $script:Type 'Frontend Receive Protocol'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            & $script:Told 'Logs' 'Protocol logging' | Should -Be 'Failed EX1: the transport role was not read for A, B [frontend receive connectors]'
        }

        It '<Type>, a connector whose role becomes "<Then>" under the open question: none is changed' -TestCases @(
            @{ Type = 'Frontend Receive Protocol'; Own = 'FrontendTransport'; Then = 'HubTransport'; Service = 'Front End' }
            @{ Type = 'Receive Protocol'; Own = 'HubTransport'; Then = 'FrontendTransport'; Service = 'Transport service' }
            @{ Type = 'Receive Protocol'; Own = 'HubTransport'; Then = ''; Service = 'Transport service' }
        ) {
            $script:Receive = @((& $script:NewConnector "A=None=$Own"), (& $script:NewConnector "B=None=$Own"))
            & $script:Type $Type
            $script:WhileOpen = { $script:WhileOpen = $null; $script:Receive[1].TransportRole = $Then }
            & $script:Act
            & $script:Named | Should -Be 'A: None -> Verbose,B: None -> Verbose'
            $null = & $script:RunJob "Enable $($Type -replace ' ')"
            $script:Sets.Count | Should -Be 0
            $log = @(& $script:LogOf)
            $log.Count | Should -Be 2
            foreach ($line in $log) { $line | Should -Match "FAILED: connector\(s\) not found among the $Service connectors any more, or its role was not read: B; nothing was changed" }
        }

        It '<From>, then <To> before the question: the request is for the type of the click' -TestCases @(
            @{ From = 'Frontend Receive Protocol'; To = 'Receive Protocol'; Want = 'FrontendReceiveProtocol True Front' }
            @{ From = 'Receive Protocol'; To = 'Frontend Receive Protocol'; Want = 'ReceiveProtocol True Default' }
        ) {
            $script:Receive = @((& $script:NewConnector 'Default=None'), (& $script:NewConnector 'Front=None=FrontendTransport'))
            & $script:Type $From
            & $script:Click 'BtnEnableLogging'
            & $script:Type $To
            $null = & $script:RunJob 'CheckLogging'
            & $script:RunLater
            $p = $script:Jobs[-1].Parameters
            "$($p.LogType) $($p.Enabled) $($p.Connector -join ',')" | Should -Be $Want
        }

        It 'the question is not asked from the callback, and No changes nothing' {
            & $script:Click 'BtnEnableLogging'
            $null = & $script:RunJob 'CheckLogging'
            $script:Asked.Count | Should -Be 0
            $script:Say = $false
            & $script:RunLater
            $script:Asked.Count | Should -Be 1
            "$(@($script:Jobs | Where-Object { $_.Name -like '*SendProtocol' }).Count) $((& $script:LogOf).Count)" | Should -Be '0 0'
            $script:Tab.LblAction.Text | Should -Match 'nothing was changed, answered No'
        }

        It 'the state is that of the server at the click, not of an earlier check' {
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            $script:Send[1].ProtocolLoggingLevel = 'Verbose'
            & $script:Act
            & $script:Named | Should -Be 'Fax: None -> Verbose'
        }

        It 'a check that fails between the read and the question does not take the state of the click away' {
            & $script:Click 'BtnEnableLogging'
            $null = & $script:RunJob 'CheckLogging'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:Tell (& $script:JobOf 'CheckLogging') $null 'timed out'
            & $script:RunLater
            & $script:Named | Should -Be 'Partner: None -> Verbose,Fax: None -> Verbose'
        }

        It 'another type, mode and check while the question is open change nothing' {
            $script:WhileOpen = {
                $script:WhileOpen = $null
                & $script:Type 'Receive Protocol'
                & $script:Mode 2
                $script:Send[2].ProtocolLoggingLevel = 'Verbose'
                $script:Send += & $script:NewConnector 'New=None'
                & $script:Click 'BtnCheckLogging'
                $null = & $script:RunJob 'CheckLogging'
            }
            & $script:Act
            $p = (& $script:JobOf 'Enable SendProtocol').Parameters
            "$($p.LogType) $($p.Enabled) $($p.Connector -join ',')" | Should -Be 'SendProtocol True Partner,Fax'
            $null = & $script:RunJob 'Enable SendProtocol'
            $script:Send[3].ProtocolLoggingLevel | Should -Be 'None'
        }

        It 'the type is that of the click, also when it changes before the question' {
            & $script:Click 'BtnEnableLogging'
            & $script:Type 'Receive Protocol'
            $null = & $script:RunJob 'CheckLogging'
            & $script:RunLater
            $script:Asked[0] | Should -Match 'send connector'
        }

        It '<What> <When>: nothing runs, a box says why' -TestCases @(
            foreach ($when in 'under the question', 'before the question', 'while the state is read') {
                @{ When = $when; What = 'Disconnect'; Do = { Disconnect-Shell } }
                @{ When = $when; What = 'another server'; Do = { & $script:Connect 'EX7' } }
                @{ When = $when; What = 'the same server again'; Do = { & $script:Connect } }
            }
        ) {
            & $script:Click 'BtnEnableLogging'
            $read = & $script:JobOf 'CheckLogging'
            if ($When -eq 'while the state is read') { & $Do; & $script:Tell $read @() | Should -Be 'dropped' }
            else {
                $null = & $script:RunJob 'CheckLogging'
                if ($When -eq 'before the question') { & $Do } else { $script:WhileOpen = $Do }
            }
            & $script:RunLater
            $script:Asked.Count | Should -Be $(if ($When -eq 'under the question') { 1 } else { 0 })
            @($script:Jobs | Where-Object { $_.Name -like '*SendProtocol' }).Count | Should -Be 0
            $script:Sets.Count | Should -Be 0
            $script:Boxes.Count | Should -Be 1
            $script:Boxes[0] | Should -Match '^Warning\|Connection changed\|Enable SendProtocol logging not done: '
        }

        It 'a second click before the question takes the place of the first' {
            & $script:Click 'BtnEnableLogging'
            $null = & $script:RunJob 'CheckLogging'
            & $script:Click 'BtnDisableLogging'
            & $script:RunLater
            $script:Asked.Count | Should -Be 0
            $null = & $script:RunJob 'CheckLogging'
            & $script:RunLater
            "$($script:Asked.Count) $(& $script:Named)" | Should -Be '1 Internet: Verbose -> None'
            $script:Boxes.Count | Should -Be 0
        }

        It 'nothing to change: <Text>' -TestCases @(
            @{ Text = 'all 1 send connector\(s\) are logging already'; Button = 'BtnEnableLogging'; Set = @('A=Verbose') }
            @{ Text = 'none of the 1 send connector\(s\) is logging'; Button = 'BtnDisableLogging'; Set = @('A=None') }
            @{ Text = 'there are no send connectors'; Button = 'BtnEnableLogging'; Set = @() }
        ) {
            $script:Send = @($Set | ForEach-Object { & $script:NewConnector $_ })
            & $script:Act $Button
            "$($script:Asked.Count) $($script:Tab.LblAction.Tag)" | Should -Be '0 Warning'
            $script:Tab.LblAction.Text | Should -Match "nothing was changed, $Text"
        }

        It 'an unknown state changes nothing: <How>' -TestCases @(@{ How = 'connectors' }, @{ How = 'read' }, @{ How = 'empty' }) {
            if ($How -eq 'connectors') { $script:SendFails = 'access denied'; & $script:Act }
            else { & $script:Click 'BtnEnableLogging'; $null = & $script:Tell (& $script:JobOf 'CheckLogging') @() $(if ($How -eq 'read') { 'timed out' }); & $script:RunLater }
            "$($script:Asked.Count) $($script:Tab.LblAction.Tag)" | Should -Be '0 Error'
            $script:Tab.LblAction.Text | Should -Match "nothing was changed, .*$(@{ connectors = 'access denied'; read = 'timed out'; empty = 'no data' }[$How])"
        }

        It 'a part failed: the others are done, each is logged, the names stand before the reason' {
            $script:RefuseSet = @('Partner')
            & $script:Act
            $null = & $script:RunJob 'Enable SendProtocol'
            $script:Sets -join ',' | Should -Be 'Fax=Verbose'
            & $script:LogOf | Should -Be @('EnableSendProtocolLogging|organization\Partner|FAILED: denied for Partner', 'EnableSendProtocolLogging|organization\Fax|OK')
            $script:Tab.LblAction.Text | Should -Match 'EnableSendProtocolLogging: 1 ok, 1 failed, not done or unknown: organization\\Partner - denied for Partner$'
            $script:Tab.LblAction.Tag | Should -Be 'Error'
        }

        It 'a connector that is gone: none is changed, each is logged' {
            & $script:Act
            $script:Send = @($script:Send[0], $script:Send[1])
            $null = & $script:RunJob 'Enable SendProtocol'
            $script:Sets.Count | Should -Be 0
            $log = & $script:LogOf
            $log.Count | Should -Be 2
            foreach ($l in $log) { $l | Should -Match '\|FAILED: connector\(s\) not found any more: Fax; nothing was changed' }
        }

        It 'no answer is UNKNOWN: <How>' -TestCases @(@{ How = 'the job failed' }, @{ How = 'one is missing in the result' }, @{ How = 'an empty result' }, @{ How = 'the window closes' }) {
            & $script:Act
            $job = & $script:JobOf 'Enable SendProtocol'
            switch ($How) {
                'the job failed' { $null = & $script:Tell $job $null 'session lost'; $n = 2 }
                'one is missing in the result' { $null = & $script:Tell $job @([PSCustomObject]@{ Identity = 'organization\Partner'; Success = $true }); $n = 1 }
                'an empty result' { $null = & $script:Tell $job @(); $n = 2 }
                'the window closes' {
                    $entries = @(Get-UnfinishedActionEntry -Jobs @([PSCustomObject]@{ Status = 'Running'; State = $job.State }))
                    @($entries | ForEach-Object { "$($_.Action) $($_.Target)" }) | Should -Be @('EnableSendProtocolLogging organization\Partner', 'EnableSendProtocolLogging organization\Fax')
                    foreach ($e in $entries) { $e.Details | Should -Match '^UNKNOWN' }
                    return
                }
            }
            @(& $script:LogOf).Count | Should -Be 2
            @(& $script:LogOf | Where-Object { $_ -like '*|UNKNOWN*' }).Count | Should -Be $n
            $script:Tab.LblAction.Tag | Should -Be 'Error'
            $script:Tab.LblAction.Text | Should -Match 'organization\\Fax'
        }

        It '<Button>, when its read cannot start, leaves the mark of the one that still runs' -TestCases @(@{ Button = 'BtnCheckLogging' }, @{ Button = 'BtnEnableLogging' }) {
            # The read of the Connect
            $null = & $script:RunJob 'CheckLogging'
            $script:Tab.LblLoggingBusy.Visibility | Should -Be 'Collapsed'
            $script:StartFails = 'no runspace'
            & $script:Click $Button
            $script:Tab.LblLoggingBusy.Visibility | Should -Be 'Collapsed'
            $script:StartFails = $null
            & $script:Click 'BtnCheckLogging'
            $script:StartFails = 'no runspace'
            & $script:Click $Button
            & $script:Told 'Logs' 'Protocol logging' | Should -Match 'no runspace'
            $script:Tab.LblLoggingBusy.Visibility | Should -Be 'Visible'
            $script:StartFails = $null
            $null = & $script:RunJob 'CheckLogging'
            $script:Tab.LblLoggingBusy.Visibility | Should -Be 'Collapsed'
            "$($script:Tab.LblLogging.Text)$(& $script:Told 'Logs' 'Protocol logging')" | Should -Not -Match 'not read|no runspace'
        }

        It 'a job that cannot start is logged and said, and the buttons come back' {
            & $script:Click 'BtnEnableLogging'
            $null = & $script:RunJob 'CheckLogging'
            $script:WhileOpen = { $script:StartFails = 'no runspace' }
            & $script:RunLater
            @(& $script:LogOf).Count | Should -Be 2
            (& $script:LogOf)[0] | Should -Match '^EnableSendProtocolLogging\|organization\\Partner\|FAILED, not started: no runspace'
            $script:Tab.LblAction.Text | Should -Match 'not started: no runspace'
            $script:Tab.BtnEnableLogging.IsEnabled | Should -BeTrue
        }

        It 'an error of the program itself does not keep the buttons locked: <Where>' -TestCases @(
            @{ Where = 'before the job' }, @{ Where = 'at the end' }, @{ Where = 'at the end of a failed job' }
        ) {
            if ($Where -eq 'before the job') {
                & $script:Click 'BtnEnableLogging'
                $null = & $script:RunJob 'CheckLogging'
                Mock Show-LoggingAction { throw 'broken line' }
                & $script:RunLater
                # The line of this change never came up, so its end comes in a box
                $script:Boxes -join ';' | Should -Match 'not started: broken line'
                @($script:Jobs | Where-Object { $_.Name -like 'Enable*' }).Count | Should -Be 0
            } else {
                & $script:Act
                Mock Complete-QueueAction { throw 'broken view' }
                if ($Where -eq 'at the end') { $null = & $script:RunJob 'Enable SendProtocol' } else { $null = & $script:Tell (& $script:JobOf 'Enable SendProtocol') $null 'lost' }
                $script:Tab.LblAction.Text | Should -Match 'outcome unknown, the operator log may lack this change: broken view'
                $script:Tab.LblAction.Tag | Should -Be 'Error'
                $null = & $script:RunJob 'CheckLogging'
            }
            $script:App.Logs.Change | Should -BeNullOrEmpty
            $script:Tab.BtnEnableLogging.IsEnabled | Should -BeTrue
        }

        It 'while it runs the two buttons are off; after it the state is read again, also after a failure' -TestCases @(@{ Fail = '' }, @{ Fail = 'lost' }) {
            & $script:Act
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'False False'
            $reads = @($script:Jobs | Where-Object { $_.Name -eq 'CheckLogging' }).Count
            if ($Fail) { $null = & $script:Tell (& $script:JobOf 'Enable SendProtocol') $null $Fail } else { $null = & $script:RunJob 'Enable SendProtocol' }
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'True True'
            @($script:Jobs | Where-Object { $_.Name -eq 'CheckLogging' }).Count | Should -Be ($reads + 1)
            $null = & $script:RunJob 'CheckLogging'
            if (-not $Fail) { $script:Tab.LblLoggingOn.Text | Should -Be 'Logging now (3 of 3 send): Internet, Partner, Fax' }
            # The read leaves the outcome alone
            $script:Tab.LblAction.Text | Should -Match 'EnableSendProtocolLogging'
        }

        It 'a change that runs keeps the two buttons off on <Server> too; its outcome is logged and shown: <Fail>' -TestCases @(
            @{ Server = 'EX7'; Fail = '' }, @{ Server = 'EX7'; Fail = 'lost' }, @{ Server = 'EX1'; Fail = '' }, @{ Server = 'EX1'; Fail = 'lost' }
        ) {
            & $script:Act
            $job = & $script:JobOf 'Enable SendProtocol'
            & $script:Connect $Server
            "$($script:Tab.BtnCheckLogging.IsEnabled) $($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'True False False'
            "$($script:Tab.BoxAction.Visibility) $($script:Tab.LblAction.Text)" | Should -Match '^Visible \d\d:\d\d:\d\d Enable SendProtocol logging for 2 connector\(s\) on EX1 is running\. Enable and Disable are off'
            # An answer to the check and even a click change nothing about it
            $null = & $script:RunJob 'CheckLogging'
            $script:Tab.BtnEnableLogging.IsEnabled | Should -BeFalse
            $count = $script:Jobs.Count
            & $script:Click 'BtnDisableLogging'
            $script:Jobs.Count | Should -Be $count
            $script:Ui.LblStatus.Text | Should -Match 'on EX1 is running'

            if ($Fail) { $null = & $script:Tell $job $null $Fail } else { $null = & $script:RunJob 'Enable SendProtocol' }
            @(& $script:LogOf).Count | Should -Be 2
            $on = if ($Server -eq 'EX7') { 'On EX1: ' }
            $script:Tab.LblAction.Text | Should -Match "^\d\d:\d\d:\d\d ${on}EnableSendProtocolLogging"
            $script:Tab.LblAction.Tag | Should -Be $(if ($Fail) { 'Error' } else { 'Ok' })
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.BtnDisableLogging.IsEnabled)" | Should -Be 'True True'
            # Send connectors are those of the whole organization: read again on the other server too
            $script:Jobs.Count | Should -Be ($count + 1)
            (& $script:JobOf 'CheckLogging').Parameters.Server | Should -Be $Server
            $script:Boxes.Count | Should -Be $(if ($Fail -and $on) { 1 } else { 0 })
            if ($script:Boxes) { $script:Boxes[0] | Should -Match 'Action on the earlier server\|On EX1: .*organization\\Partner' }
        }

        It 'Disconnect does not end a change either: the line stays, the outcome comes' {
            & $script:Act
            Disconnect-Shell
            $script:Tab.LblAction.Text | Should -Match 'on EX1 is running'
            $count = $script:Jobs.Count
            $null = & $script:RunJob 'Enable SendProtocol'
            $script:Tab.LblAction.Text | Should -Match 'On EX1: EnableSendProtocolLogging'
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Jobs.Count - $count)" | Should -Be 'False 0'
        }

        It 'the end of another change does not release the buttons, and does not overwrite the line' {
            & $script:Act
            Complete-LoggingChange -View ([PSCustomObject]@{ Status = 'the other one'; Level = 'Ok' }) -Stamp (New-RequestStamp)
            "$($script:Tab.BtnEnableLogging.IsEnabled) $($script:Tab.LblAction.Text)" | Should -Match '^False .* is running'
            $script:Boxes -join ';' | Should -Be 'Information|Protocol logging|the other one'
        }

        It 'an outcome does not overwrite a later line: a box' {
            & $script:Act
            Show-LoggingAction -Text 'a later line'
            $null = & $script:RunJob 'Enable SendProtocol'
            $script:Tab.LblAction.Text | Should -Match 'a later line$'
            $script:Boxes -join ';' | Should -Match '^Information\|Protocol logging\|EnableSendProtocolLogging'
            $script:Tab.BtnEnableLogging.IsEnabled | Should -BeTrue
        }

        It 'Connect reads the state without a click; a failure is on the panel only; a late answer is dropped' {
            # BeforeEach has connected to EX1
            $first = & $script:JobOf 'CheckLogging'
            $first.Parameters.Server | Should -Be 'EX1'
            $script:Tab.LblLoggingBusy.Visibility | Should -Be 'Visible'
            & $script:Connect 'EX2'
            $second = & $script:JobOf 'CheckLogging'
            $second.Parameters.Server | Should -Be 'EX2'
            & $script:Tell $first @(Get-TransportLoggingStatus -Server 'EX1') | Should -Be 'dropped'
            $script:Tab.LblLoggingOn.Text | Should -Be ''
            $status = $script:Ui.LblStatus.Text
            $null = & $script:Tell $second $null 'timed out'
            "$($script:Tab.LblLogging.Text)|$(& $script:Told 'Logs' 'Protocol logging')" | Should -Match '^Not read at \S+, see Problems\|Failed EX2: timed out$'
            # Another type asks nobody: the failure is still that of the last read
            & $script:Type 'Receive Protocol'
            & $script:Told 'Logs' 'Protocol logging' | Should -Be 'Failed EX2: timed out'
            & $script:Type 'Send Protocol'
            "$($script:Boxes.Count) $($script:Ui.LblStatus.Text)" | Should -Be "0 $status"
            & $script:Connect 'EX3'
            & $script:Told 'Logs' 'Protocol logging' | Should -BeNullOrEmpty -Because 'that was the server before'
            $null = & $script:RunJob 'CheckLogging'
            $script:Tab.LblLoggingOn.Text | Should -Be 'Logging now (1 of 3 send): Internet'
        }

        It '<Button>: a check that was started before it is dropped' -TestCases @(@{ Button = 'BtnEnableLogging' }, @{ Button = 'BtnDisableLogging' }) {
            & $script:Click 'BtnCheckLogging'
            $plain = & $script:JobOf 'CheckLogging'
            $old = Get-TransportLoggingStatus -Server 'EX1'
            $script:Send = @(& $script:NewConnector 'Later=None')
            & $script:Click $Button
            $null = & $script:RunJob 'CheckLogging'
            & $script:Tell $plain $old | Should -Be 'dropped'
            $script:Tab.LblLoggingOff.Text | Should -Be 'Not logging (1 of 1 send): Later'
        }

        It 'closing the window before the question: it is not asked' {
            & $script:Click 'BtnEnableLogging'
            $null = & $script:RunJob 'CheckLogging'
            $script:App.Closing = $true
            $line = $script:Tab.LblAction.Text
            & $script:RunLater
            "$($script:Asked.Count) $($script:Boxes.Count) $($script:Sets.Count) $($script:Tab.LblAction.Text)" | Should -Be "0 0 0 $line"
        }

        It 'the operator is elsewhere when the question comes up: not asked, the panel says why: <Why> <Field>' -TestCases @(
            @{ Why = 'another tab is open'; Do = { [void]$script:Ui.Tabs.Items.Add([PSCustomObject]@{ Header = 'Queues' }); $script:Ui.Tabs.SelectedIndex = 1 }; Back = { $script:Ui.Tabs.SelectedIndex = 0 } }
            @{ Why = 'another mode is open'; Do = { & $script:Mode 1 }; Back = { & $script:Mode 0 } }
            @{ Why = 'another window is in front'; Do = { $script:App.Window.IsActive = $false }; Back = { $script:App.Window.IsActive = $true } }
            foreach ($name in 'TxtPath', 'TxtMaxFiles', 'TxtFilter', 'CmbServer') {
                @{ Why = 'the cursor is in a field'; Field = $name
                    Do = { $script:FieldNow = if ($Field -eq 'CmbServer') { $script:Ui.CmbServer } else { $script:Tab[$Field] }; $script:FieldNow | Add-Member NoteProperty IsKeyboardFocusWithin $true }
                    Back = { $script:FieldNow.IsKeyboardFocusWithin = $false } }
            }
        ) {
            & $script:Click 'BtnEnableLogging'
            $null = & $script:RunJob 'CheckLogging'
            . $Do
            & $script:RunLater
            "$($script:Asked.Count) $($script:Sets.Count) $($script:Tab.LblAction.Tag)" | Should -Be '0 0 Warning'
            $script:Tab.LblAction.Text | Should -Match "nothing was changed, not asked because $Why by now\. Click Enable again$"
            $script:Ui.LblStatus.Text | Should -Match 'nothing was changed, not asked'
            . $Back
            & $script:Act
            $script:Asked.Count | Should -Be 1
        }

        It 'a connect empties the state of the earlier server' {
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            & $script:Connect 'EX2'
            "$($script:Tab.LblLogging.Text)|$($script:Tab.LblLoggingOn.Text)|$($script:Tab.LblLoggingOff.Visibility)" | Should -Be 'State of the send connectors not read yet||Collapsed'
        }

        It 'the panel belongs to the mode Protocol' {
            $script:Tab.BoxLogging.Visibility | Should -Be 'Visible'
            & $script:Mode 1
            $script:Tab.BoxLogging.Visibility | Should -Be 'Collapsed'
        }
    }
}

Describe 'Table of a log' {
    BeforeAll {
        $script:TableOf = {
            param([string[]]$Lines)
            $dir = & $script:NewFolder "table-$([guid]::NewGuid().ToString('N'))" @{ 'a.log' = $Lines }
            Get-LogTableRead -Reader 'Parse-ConnectivityLog' -Arguments @{ LogPath = $dir; MaxFiles = 5 } -MaxRows 100
        }
        $script:Sorted = { param($Table, [string]$Column) $v = New-Object System.Data.DataView $Table; $v.Sort = "[$Column]"; @($v | ForEach-Object { "$($_[$Column])" }) -join ' ' }
    }

    It 'whole numbers sort as numbers, everything else is the text of the log' {
        $t = (& $script:TableOf '#Fields: date-time,sequence-number,code,mixed,empty', '2026-12-22T10:00:00.000Z,10,007,1,', '2026-12-22T09:00:00.000Z,2,010,x,', '2026-12-22T09:30:00.000Z,,1,3,').Table
        @($t.Columns | ForEach-Object { "$($_.ColumnName):$($_.DataType.Name)" }) -join ' ' | Should -Be '_SourceFile:String date-time:String sequence-number:Int64 code:String mixed:String empty:String RowKey:String RowIndex:Int32 SearchText:String'
        & $script:Sorted $t 'sequence-number' | Should -Be ' 2 10'
        & $script:Sorted $t 'code' | Should -Be '007 010 1'
        & $script:Sorted $t 'date-time' | Should -Be '2026-12-22T09:00:00.000Z 2026-12-22T09:30:00.000Z 2026-12-22T10:00:00.000Z'
        $t.Rows[2].IsNull('sequence-number') | Should -BeTrue
    }

    It 'one row with one field is a table of one row' {
        $read = & $script:TableOf '#Fields: data', 'x'
        "$($read.Table.Rows.Count) $($read.Table.Rows[0]['data']) $(@($read.Rows).Count) $(@($read.Columns).Count)" | Should -Be '1 x 1 2'
    }

    It 'no rows: no table, and the read still says which files' {
        $read = & $script:TableOf '#Fields: data'
        "$($null -eq $read.Table) $(@($read.Rows).Count) $($read.Info.Read)" | Should -Be 'True 0 1'
    }

    It 'equal lines have keys of their own' {
        $t = (& $script:TableOf '#Fields: data', 'x', 'X', 'x').Table
        @($t.Rows | ForEach-Object { $_['RowKey'].ToLowerInvariant() } | Select-Object -Unique).Count | Should -Be 3
        @($t.Rows | ForEach-Object { $_['RowIndex'] }) -join ' ' | Should -Be '0 1 2'
    }

    It 'names of fields cannot break a binding, a sorting or the columns of the window' {
        $columns = @(Get-LogColumn -Field 'date-time', 'a[0]', 'a(0)', 'RowKey', 'searchtext', '12', 'Data', 'data', 'cs/uri.x')
        @($columns | ForEach-Object { $_.Name }) -join ' ' | Should -Be 'date-time a_0_ a_0__2 RowKey_2 searchtext_2 _12 Data cs_uri_x'
        $read = & $script:TableOf '#Fields: RowKey,a]b,searchtext', '{Binding x},$(1+1),<Button/>'
        $row = $read.Table.Rows[0]
        "$($row['RowKey_2']) $($row['a_b']) $($row['searchtext_2'])" | Should -Be '{Binding x} $(1+1) <Button/>'
        & $script:Sorted $read.Table 'a_b' | Should -Be '$(1+1)'
    }

    It 'every table has a column that takes the rest of the width, and none is without a minimum' {
        foreach ($fields in @('date-time', 'data'), @('a', 'b'), @('File', 'LineNumber', 'MatchLine', 'FilePath'),
            @('_SourceFile', 'date-time', 'connector-id', 'session-id', 'sequence-number', 'local-endpoint', 'remote-endpoint', 'event', 'data', 'context'),
            @('_SourceFile', 'date-time', 'session', 'source', 'Destination', 'direction', 'description')) {
            $columns = @(Get-LogColumn -Field $fields)
            @($columns | Where-Object { $_.Width -eq 0 }).Count | Should -BeGreaterThan 0
            @($columns | Where-Object { $_.MinWidth -le 0 }).Count | Should -Be 0
            # They fit into the small window, scroll bar included
            ($columns | Measure-Object MinWidth -Sum).Sum | Should -BeLessOrEqual 1210
        }
    }

    It 'the head of a narrow column can be read or says that it goes on' {
        $head = @(Get-LogColumn -Field 'event', 'sequence-number', 'data')
        "$($head[0].MinWidth) $($head[1].MinWidth)" | Should -Be '60 90'
        [xml]$x = Get-Content (Join-Path $PSScriptRoot '../gui/xaml/Logs.xaml') -Raw
        $head = $x.SelectSingleNode("//*[local-name()='DataTemplate'][@*[local-name()='Key']='ColumnHead']/*")
        "$($head.TextTrimming) $($head.ToolTip)" | Should -Be 'CharacterEllipsis {Binding}'
    }

    It 'thousands of rows take seconds' {
        $lines = @('#Fields: date-time,session,number,description') + @(foreach ($i in 1..10000) { "2026-12-22T09:00:00.000Z,S$i,$i,text $i" })
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $read = & {
            $dir = & $script:NewFolder 'speed' @{ 'a.log' = $lines }
            Get-LogTableRead -Reader 'Parse-ConnectivityLog' -Arguments @{ LogPath = $dir; MaxFiles = 5 } -MaxRows 50000
        }
        $read.Table.Rows.Count | Should -Be 10000
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 30
    }

    It 'no pipeline in the loops over the rows' {
        $ast = (Get-Command ConvertTo-LogTable).ScriptBlock.Ast
        $loops = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.ForEachStatementAst] -and "$($a.Condition)" -in '$Rows', '$list' }, $true)
        @($loops).Count | Should -Be 2
        foreach ($l in $loops) {
            @($l.Body.FindAll({ param($a) $a -is [System.Management.Automation.Language.PipelineAst] -and $a.PipelineElements.Count -gt 1 }, $true)).Count | Should -Be 0
            @($l.Body.FindAll({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($a.Operator)" -eq 'PlusEquals' }, $true)).Count | Should -Be 0
        }
    }
}

Describe 'Reading logs' {
    BeforeAll {
        $script:Requests = @(
            @{ Name = 'Protocol'; Make = { param($Path, [hashtable]$More) New-ProtocolLogRequest -LogPath $Path @More } }
            @{ Name = 'Connectivity'; Make = { param($Path, [hashtable]$More) New-ConnectivityLogRequest -LogPath $Path @More } }
            @{ Name = 'Search'; Make = { param($Path, [hashtable]$More) New-LogSearchRequest -LogPath $Path -Pattern 'v' @More } }
        )
        # 'Continue' as in a job: Should -Throw makes every error end the code
        $script:RunRequest = { param([string]$Name, [string]$Path, [hashtable]$More) $r = & @($script:Requests | Where-Object { $_.Name -eq $Name })[0].Make $Path $More; $p = $r.Parameters; $ErrorActionPreference = 'Continue'; & $r.ScriptBlock @p }
    }

    It '<Name>: a read that fails ends the job with the reason' -TestCases @(@{ Name = 'Protocol' }, @{ Name = 'Connectivity' }, @{ Name = 'Search' }) {
        $gone = Join-Path $TestDrive 'never'
        { & $script:RunRequest $Name $gone @{} } | Should -Throw '*Log path not found*'
    }

    It '<Name>: when only the table fails, the job ends with that' -TestCases @(@{ Name = 'Protocol' }, @{ Name = 'Connectivity' }, @{ Name = 'Search' }) {
        $dir = & $script:NewFolder "broken-$Name" @{ 'a.log' = '#Fields: a', 'v1' }
        Mock Get-LogTableRead { throw 'table broke' }
        { & $script:RunRequest $Name $dir @{} } | Should -Throw '*table broke*'
    }

    It '<Name>: an empty name in #Fields costs its own column only' -TestCases @(@{ Name = 'Protocol' }, @{ Name = 'Connectivity' }) {
        $dir = & $script:NewFolder "empty-$Name" ([ordered]@{ 'a.log' = '#Fields: a,,b, ', 'v1,lost,v3,lost'; 'b.log' = '#Fields: a,b', 'v4,v5' })
        $read = & $script:RunRequest $Name $dir @{}
        @($read.Columns | ForEach-Object { $_.Field }) -join ',' | Should -Be '_SourceFile,a,b'
        @($read.Table.Rows | ForEach-Object { "$($_['a'])-$($_['b'])" }) -join ' ' | Should -Be 'v1-v3 v4-v5'
        @($read.Rows | ForEach-Object { "$($_.a)-$($_.b)" }) -join ' ' | Should -Be 'v1-v3 v4-v5'
    }

    It '<Name>: the file in which the read stopped is named with its subfolder' -TestCases @(@{ Name = 'Protocol' }, @{ Name = 'Connectivity' }, @{ Name = 'Search' }) {
        $dir = & $script:NewFolder "stop-$Name" @{ 'Sub/a.log' = '#Fields: a', 'v1', 'v2' }
        $read = & $script:RunRequest $Name $dir @{ MaxRows = 1 }
        "$(@($read.Rows).Count) $($read.Info.StoppedIn)" | Should -Match '^1 Sub[\\/]a\.log$'
    }

    It 'a whole number of more than 18 digits stays the text of the log' {
        $dir = & $script:NewFolder 'digits' @{ 'a.log' = '#Fields: long,fits', '1234567890123456789,123456789012345678', '99999999999999999999,2' }
        $t = (& $script:RunRequest 'Connectivity' $dir @{}).Table
        "$($t.Columns['long'].DataType.Name) $($t.Columns['fits'].DataType.Name) $($t.Rows[1]['long']) $($t.Rows[0]['fits'])" | Should -Be 'String Int64 99999999999999999999 123456789012345678'
    }
}

Describe 'Changing connectors one by one' {
    BeforeAll {
        # Two servers have a connector 'Default'. An error is one of the error stream, as
        # those of Exchange may be
        function Get-ReceiveConnector {
            [CmdletBinding()] param($Server)
            foreach ($c in $script:Both) {
                if ($script:ReadStops -eq $c.Name) { Write-Error 'read broke off' }
                if (-not $Server -or $c.Server -eq $Server) { $c }
            }
        }
        function Get-SendConnector { [CmdletBinding()] param() foreach ($c in $script:Both) { if ($script:ReadStops -eq $c.Name) { Write-Error 'read broke off' }; $c } }
        $script:Touch = { if ("$Identity" -eq $script:Refuse) { if ($script:Silent) { throw [System.Exception]::new('') }; Write-Error 'denied' }; $script:Touched += "$Identity" }
        function Set-ReceiveConnector { [CmdletBinding()] param($Identity, $ProtocolLoggingLevel) . $script:Touch }
        function Set-SendConnector { [CmdletBinding()] param($Identity, $ProtocolLoggingLevel) . $script:Touch }
        # 5.1 shows the type of an exception without a text, 7 shows nothing
        $script:NoText = '(no reason given|System\.Exception)'
        $script:Set = { param([string]$LogType, [string[]]$Name) @(Set-TransportLogging -Server 'EX2' -LogType $LogType -Enabled $true -Connector $Name) }
        $script:Say = { param($Result) @($Result | ForEach-Object { "$($_.Identity) $($_.Success) $($_.Error)".Trim() }) -join '; ' }
    }
    BeforeEach {
        $script:Both = @(foreach ($s in 'EX1', 'EX2') { foreach ($n in 'Default', 'Relay') { [PSCustomObject]@{ Identity = "$s\$n"; Name = $n; Server = $s; TransportRole = 'HubTransport' } } })
        $script:Touched = @(); $script:Refuse = ''; $script:Silent = $false; $script:ReadStops = ''
    }

    It 'receive connectors of the same name on another server are left alone' {
        & $script:Say (& $script:Set 'ReceiveProtocol' 'Default', 'Relay') | Should -Be 'Default True; Relay True'
        $script:Touched -join ',' | Should -Be 'EX2\Default,EX2\Relay'
    }

    It 'a connector that left the Front End service since the question: none is changed' {
        foreach ($c in $script:Both) { if ($c.Name -eq 'Default') { $c.TransportRole = 'FrontendTransport' } }
        & $script:Say (& $script:Set 'FrontendReceiveProtocol' 'Default', 'Relay') | Should -Match '^Default False connector\(s\) not found among the Front End connectors any more, or its role was not read: Relay; nothing was changed; Relay False'
        $script:Touched.Count | Should -Be 0
        & $script:Say (& $script:Set 'FrontendReceiveProtocol' 'Default') | Should -Be 'Default True'
        $script:Touched -join ',' | Should -Be 'EX2\Default'
        # Send connectors have no role
        & $script:Say (& $script:Set 'SendProtocol' 'Old') | Should -Be 'Old False connector(s) not found any more: Old; nothing was changed'
    }

    It '<LogType>: one that fails without ending the call has failed, the other is done; no text: <Quiet>' -TestCases @(
        foreach ($t in 'SendProtocol', 'ReceiveProtocol') { foreach ($q in $false, $true) { @{ LogType = $t; Quiet = $q } } }
    ) {
        $script:Both = @($script:Both[2, 3])
        $script:Refuse = 'EX2\Default'
        $script:Silent = $Quiet
        $result = & $script:Set $LogType 'Default', 'Relay'
        & $script:Say $result | Should -Match "^Default False $(if ($Quiet) { $script:NoText } else { 'denied' }); Relay True$"
        $script:Touched -join ',' | Should -Be 'EX2\Relay'
        (Get-MessageActionView -Action 'x' -Results $result -Noun 'connector(s)').LogEntries[0].Details | Should -Match "^FAILED: (denied|$($script:NoText))$"
    }

    It '<LogType>: a read that breaks off after a connector changes nothing, and says so' -TestCases @(@{ LogType = 'SendProtocol' }, @{ LogType = 'ReceiveProtocol' }) {
        $script:Both = @($script:Both[2, 3])
        $script:ReadStops = 'Relay'
        $result = & $script:Set $LogType 'Default'
        & $script:Say $result | Should -Be 'Default False connectors not read, nothing was changed: read broke off'
        $script:Touched.Count | Should -Be 0
        $view = Get-MessageActionView -Action 'x' -Results $result -Noun 'connector(s)'
        "$($view.Status) | $($view.LogEntries[0].Details)" | Should -Match 'nothing was changed.* \| FAILED: connectors not read, nothing was changed'
    }

    It 'refuses <What>: nothing is changed' -TestCases @(
        @{ What = 'another type of log'; Bad = 'LogType'; With = @{ LogType = 'Connectivity'; Connector = @('Default') } }
        @{ What = 'an empty list of names'; Bad = 'Connector'; With = @{ LogType = 'SendProtocol'; Connector = @() } }
    ) {
        { Set-TransportLogging -Server 'EX2' -Enabled $true -ErrorAction Stop @With } | Should -Throw "*'$Bad'*"
        $script:Touched.Count | Should -Be 0
    }
}

Describe 'Log paths of a server' {
    BeforeAll {
        function Get-TransportService { [CmdletBinding()] param($Identity) [PSCustomObject]@{ Name = $script:Host1; SendProtocolLogPath = 'C:\Logs\Hub\Send'; ReceiveProtocolLogPath = 'D:\Hub\Receive'; ConnectivityLogPath = 'C:\Logs\Hub\Conn' } }
        function Get-FrontendTransportService { [CmdletBinding()] param($Identity) $script:AskedFront += "$Identity"; & $script:Front }
        $script:Path3 = { param($p) "$($p.FrontendSendProtocolLog)|$($p.FrontendReceiveProtocolLog)|$($p.FrontendConnectivityLog)|$($p.FrontendError)" }
    }
    BeforeEach {
        $script:Host1 = 'EX1'; $script:AskedFront = @()
        $script:Front = { [PSCustomObject]@{ Name = 'EX1'; SendProtocolLogPath = 'C:\Logs\Front\Send'; ReceiveProtocolLogPath = 'E:\Front\Receive'; ConnectivityLogPath = 'C:\Logs\Front\Conn' } }
    }

    It 'the Frontend paths are those of the Front End service of the same server, as a share' {
        $p = Get-TransportLogPaths -Server 'ex1.lab'
        & $script:Path3 $p | Should -Be '\\EX1\C$\Logs\Front\Send|\\EX1\E$\Front\Receive|\\EX1\C$\Logs\Front\Conn|'
        "$($p.SendProtocolLog)|$($p.ReceiveProtocolLog)|$($p.ConnectivityLog)" | Should -Be '\\EX1\C$\Logs\Hub\Send|\\EX1\D$\Hub\Receive|\\EX1\C$\Logs\Hub\Conn'
        $script:AskedFront -join ',' | Should -Be 'EX1'
    }

    It 'on the server itself they stay local' {
        $script:Host1 = 'localhost'
        (Get-TransportLogPaths -Server 'localhost').FrontendReceiveProtocolLog | Should -Be 'E:\Front\Receive'
    }

    It 'a path the server does not have is empty, without a reason' {
        $script:Front = { [PSCustomObject]@{ Name = 'EX1'; SendProtocolLogPath = $null; ReceiveProtocolLogPath = 'E:\R'; ConnectivityLogPath = $null } }
        & $script:Path3 (Get-TransportLogPaths -Server 'EX1') | Should -Be '|\\EX1\E$\R||'
    }

    It 'a Front End service that <What>: the reason, and the other paths all the same' -TestCases @(
        @{ What = 'cannot be read'; Front = { throw 'denied' }; Reason = 'denied' }
        @{ What = 'reports an error only'; Front = { Write-Error 'not found' }; Reason = 'not found' }
        @{ What = 'answers nothing'; Front = {}; Reason = 'EX1 returned no Front End Transport service' }
        @{ What = 'fails without a text'; Front = { throw [System.Exception]::new('') }; Reason = '' }
    ) {
        $script:Front = $Front
        $p = Get-TransportLogPaths -Server 'EX1'
        # 5.1 shows the type of an exception without a text, 7 shows nothing
        & $script:Path3 $p | Should -Match "^\|\|\|$(if ($Reason) { $Reason } else { '(no reason given|System\.Exception)' })$"
        $p.SendProtocolLog | Should -Be '\\EX1\C$\Logs\Hub\Send'
    }

    It 'the logging level is that of the Front End service of the server that answered' {
        $script:Front = { [PSCustomObject]@{ IntraOrgConnectorProtocolLoggingLevel = 'Verbose' } }
        $s = Get-TransportLoggingStatus -Server 'ex1.lab'
        "$($s.FrontendIntraOrgLevel)|$($s.FrontendError)|$($script:AskedFront -join ',')" | Should -Be 'Verbose||EX1'
    }

    It 'a logging level that <What>: the reason, and the rest of the state all the same' -TestCases @(
        @{ What = 'cannot be read'; Front = { throw 'denied' }; Reason = 'denied' }
        @{ What = 'comes with an error only'; Front = { Write-Error 'not found' }; Reason = 'not found' }
        @{ What = 'is missing'; Front = { [PSCustomObject]@{ Name = 'EX1' } }; Reason = 'the server returned no logging level' }
        @{ What = 'gets no answer'; Front = {}; Reason = 'the server returned no logging level' }
        @{ What = 'fails without a text'; Front = { throw [System.Exception]::new('') }; Reason = '(no reason given|System\.Exception)' }
    ) {
        $script:Front = $Front
        $s = Get-TransportLoggingStatus -Server 'EX1'
        "$($s.ServerName)|$($s.FrontendIntraOrgLevel)|$($s.FrontendError)" | Should -Match "^EX1\|\|$Reason$"
    }
}

Describe 'The question about a logging change and its lists' {
    It 'one connector is a list of one in both lists' {
        $view = Get-ProtocolLoggingView -Status ([PSCustomObject]@{ SendConnectors = @(& $script:NewConnector 'Alone=None') }) -LogType SendProtocol -Action Enable
        "$($view.Connectors -is [array]) $($view.Silent -is [array]) $($view.Logging -is [array]) $($view.Connectors.Count) $($view.Logging.Count)" | Should -Be 'True True True 1 0'
    }

    It 'many connectors: every name is in the question, in a box that fits on a screen' {
        $status = [PSCustomObject]@{ SendConnectors = @(1..60 | ForEach-Object { & $script:NewConnector "C$_=None" }) }
        $text = Format-ProtocolLoggingPrompt -View (Get-ProtocolLoggingView -Status $status -LogType SendProtocol -Action Enable) -Server 'EX1'
        foreach ($i in 1..60) { $text | Should -Match "\bC$i\b" }
        @($text -split "`r`n").Count | Should -BeLessThan 12
    }
}

Describe 'Logs.xaml and its columns' {
    BeforeAll {
        $script:Xml = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Logs.xaml') -Raw)
        $script:Code = [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'tabs/Logs.ps1'))
    }

    It 'the modes of the list are those of the code' {
        @($script:Xml.SelectNodes("//*[local-name()='ListBoxItem']") | ForEach-Object { $_.GetAttribute('Tag') }) -join ',' | Should -Be 'Protocol,Connectivity,Search'
    }

    It 'the tables stand in a row that gives them a height, in the style that draws only visible rows' {
        foreach ($name in 'GridProtocol', 'GridConnectivity', 'GridSearch') {
            $grid = $script:Xml.SelectSingleNode("//*[@*[local-name()='Name']='$name']")
            $grid.GetAttribute('Style') | Should -Be '{DynamicResource Table}'
            $grid.ParentNode.LocalName | Should -Be 'Grid'
            for ($n = $grid.ParentNode; $n; $n = $n.ParentNode) { $n.LocalName | Should -Not -BeIn 'ScrollViewer', 'StackPanel' }
        }
    }

    It 'the columns are bound in brackets, sorted by an explicit name, with a header that keeps an underscore' {
        $script:Code | Should -Match 'Data\.Binding "\[\$\(\$Column\.Name\)\]"'
        $script:Code | Should -Match '\$c\.SortMemberPath = \$Column\.Name'
        $script:Code | Should -Match '\$c\.HeaderTemplate = \$styles\.Head'
        $script:Xml.SelectSingleNode("//*[local-name()='DataTemplate' and @*[local-name()='Key']='ColumnHead']") | Should -Not -BeNullOrEmpty
    }

    It 'text of a log is never run or read as XAML' {
        $lib = (Get-Command ConvertTo-LogTable, Get-LogTableRead, Get-LogColumn, Format-LogRow | ForEach-Object { "$($_.ScriptBlock)" }) -join "`n"
        "$($script:Code)$lib" | Should -Not -Match 'Invoke-Expression|\biex\b|XamlReader|ScriptBlock\]::Create|ExpandString'
    }
}

Describe 'The real Logs tab' -Skip:(-not $script:OnWindows) {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $script:Raise = { param($Item) $Item.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
        $script:Run = {
            param([double]$Height, [scriptblock]$Steps)
            & $script:Reset
            $script:Jobs = @(); $script:Later = @()
            Initialize-Shell -Settings @{ LastServer = 'EX1'; WpfWindow = @{ Width = 1280; Height = $Height } }
            New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
            Initialize-LogsTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
            Mock Get-ShellScreen { @{ Left = 0; Top = 0; Width = 1920; Height = 1080 } }
            Mock Start-Request { & $script:RealStartRequest @PesterBoundParameters }
            Mock Start-AsyncJob { . $script:Start }
            $script:Tab = $script:App.Ui.Logs
            $script:Seen = @{}
            $script:Steps = $Steps
            $script:App.Window.Add_ContentRendered({
                try { $script:App.Window.UpdateLayout(); & $script:Steps } catch { $script:Seen.Error = "$_ $($_.ScriptStackTrace)" }
                $script:App.Window.Close()
            })
            Show-ShellWindow
            $script:App.Window.Dispatcher.Invoke([System.Action] {}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
            $script:Seen.Error | Should -BeNullOrEmpty
        }
        $script:Read = {
            param([string]$Path)
            $script:Tab.TxtPath.Text = $Path
            & $script:Raise $script:Tab.BtnLoad
            $null = & $script:RunJob $script:App.Logs.Modes[$script:App.Logs.Mode].Slot
            $script:App.Window.UpdateLayout()
        }
    }

    It 'cells of date-time are filled, a header keeps its underscore, numbers sort as numbers, other fields bring other columns' {
        $script:DirA = & $script:NewFolder 'real1' @{ 'a.log' = & $script:Smtp 'A' (1..30) }
        $script:DirB = & $script:NewFolder 'real2' @{ 'b.log' = '#Fields: date-time,other', 't,1' }
        & $script:Run 720 {
            & $script:Read $script:DirA
            $grid = $script:Tab.GridProtocol
            $script:Seen.Cell = $grid.Columns[1].GetCellContent($grid.Items[0]).Text
            $script:Seen.Heads = "$($grid.Columns[0].Header) $($grid.Columns[1].SortMemberPath)"
            $script:Seen.Rows = [math]::Floor(($grid.ActualHeight - 30) / 28)
            foreach ($name in 'date-time', 'sequence-number') {
                $grid.Items.SortDescriptions.Clear()
                $grid.Items.SortDescriptions.Add((New-Object System.ComponentModel.SortDescription $name, 'Descending'))
                $script:Seen[$name] = "$($grid.Items[0]['sequence-number'])"
            }
            & $script:Read $script:DirB
            $script:Seen.Other = "$($grid.Items.Count) $(@($grid.Columns | ForEach-Object { $_.Header }) -join ',')"
            $script:Tab.LstMode.SelectedIndex = 1
            $script:Seen.Mode = "$($script:App.Logs.Mode) $($script:Tab.CmbType.SelectedItem) $($script:Tab.GridConnectivity.IsVisible)"
        }
        $script:Seen.Cell | Should -Be '2026-12-22T09:00:01.000Z'
        $script:Seen.Heads | Should -Be '_SourceFile date-time'
        $script:Seen.Rows | Should -BeGreaterOrEqual 3
        $script:Seen.Rows | Should -BeLessThan 25
        $script:Seen['sequence-number'] | Should -Be '30'
        $script:Seen.Other | Should -Be '1 _SourceFile,date-time,other'
        $script:Seen.Mode | Should -Be 'Connectivity Connectivity True'
    }
}
