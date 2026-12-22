# Logs tab of the WPF window (docs/gui-wpf.md, step 12): its real handlers and the real
# requests over real files; stand-ins only for Exchange, the dialogs and WPF. On Windows
# also the real tab.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell', 'tabs/Logs') { . (Join-Path $script:GuiRoot "$n.ps1") }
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
    $script:NewPaths = { param([string]$Server) [PSCustomObject]@{ ServerName = $Server; SendProtocolLog = "$Server-send"; ReceiveProtocolLog = "$Server-recv"; ConnectivityLog = "$Server-conn"; MessageTrackingLog = "$Server-track"; RoutingTableLog = ''; PipelineTracingPath = "$Server-pipe" } }

    # --- Exchange ----------------------------------------------------------------
    # Connectors as 'name level'; Set-* changes them, except those named in Refuse
    $script:NewConnector = { param([string]$Text) $n, $l = $Text -split '=', 2; [PSCustomObject]@{ Identity = "id:$n"; Name = $n; ProtocolLoggingLevel = $l } }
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
    function Get-FolderPath { if ($script:WhileOpen) { & $script:WhileOpen }; $script:Folder }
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
    $script:HeadNow = { & $script:HeadText $script:Tab.HeadLogs }
    $script:TickLate = { if ($script:App.Logs.FilterDue -ne [datetime]::MaxValue) { $script:App.Logs.FilterDue = [datetime]::MinValue }; Invoke-ShellTab -Action Tick }

    # Everything a test of the handlers needs, for BeforeEach
    $script:Open = {
        & $script:Reset
        $script:Jobs = @(); $script:Later = @(); $script:Asked = @(); $script:Say = $true; $script:WhileOpen = $null
        $script:SaveTo = $null; $script:SaveName = $null; $script:Folder = $null
        $script:Sets = @(); $script:RefuseSet = @(); $script:SendFails = $null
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
        Mock New-LogGridColumn { [PSCustomObject]@{ Name = $Column.Name; Header = $Column.Field; IsNumber = $IsNumber } }
        Mock Add-ShellTab { & $script:AddTab $Title $Actions }
        Mock Start-Request { & $script:RealStartRequest @PesterBoundParameters }
        Mock Start-AsyncJob { if ($script:StartFails) { throw $script:StartFails }; . $script:Start }
        & $script:Open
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
            & $script:HeadNow | Should -Match '\|Error\|LOAD FAILED at HH:mm:ss: .*Log path not found: .*gone'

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
            & $script:HeadNow | Should -Match 'LOAD FAILED'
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
            & $script:HeadNow | Should -Match '^Connectivity log entries\|.*\|Error\|LOAD FAILED'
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
            & $script:HeadNow | Should -Match "^Protocol log entries\|.*$([regex]::Escape($Path))\|Error\|LOAD FAILED at HH:mm:ss: .*$Reason"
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
            & $script:HeadNow | Should -Match "\|Error\|LOAD FAILED at HH:mm:ss: $(@{ fail = 'lost'; nothing = 'the read returned no data'; start = 'no runspace' }[$How])"
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'files that could not be read are named, before the reason' {
            $dir = & $script:NewFolder 'locked' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1; 'sub/b.log' = & $script:Smtp 'B' 2 })
            Mock Read-LogLines { throw 'in use' } -ParameterFilter { $Path -like '*b.log' }
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '^Protocol log entries \(1\)\|.*1 file\(s\) read.*\|Error\|INCOMPLETE, 1 log file\(s\) not read: sub.b\.log\. First reason: in use$'
            $script:Ui.LblStatus.Text | Should -Match '1 loaded \| INCOMPLETE'
        }

        It 'none of the files could be read: a failure, not an empty table' {
            $dir = & $script:NewFolder 'locked' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1 })
            Mock Read-LogLines { throw 'in use' }
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match 'LOAD FAILED at HH:mm:ss: .*none of the'
        }

        It 'the limit of files is said in every mode: only the newest are read' -TestCases @(@{ Index = 0 }, @{ Index = 1 }, @{ Index = 2 }) {
            $dir = & $script:NewFolder 'many' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1; 'b.log' = & $script:Smtp 'B' 2; 'c.log' = & $script:Smtp 'C' 3 })
            & $script:Mode $Index
            $script:Tab.TxtMaxFiles.Text = ' 2 '
            if ($Index -eq 2) { $script:Tab.TxtFilter.Text = 'EHLO' }
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '\(2\)\|.*2 file\(s\) read.*\|Error\|FILE LIMIT, only the newest 2 of 3 files$'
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
            & $script:HeadNow | Should -Match '\(2\)\|.*\|Error\|ROW LIMIT, only the first 2 rows: stopped in a\.log, 1 more file\(s\) not opened$'
            & $script:Load $dir
            (& $script:JobOf $job.Name).Parameters.MaxRows = 4
            $null = & $script:RunJob $job.Name
            & $script:HeadNow | Should -Match '\(4\)\|.*\|\|$'
        }

        It 'rows without a #Fields line are not left out silently' {
            $dir = & $script:NewFolder 'bare' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1; 'b.log' = 'x,y', 'z,w'; 'c.log' = 'q' })
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match '\|Error\|INCOMPLETE, rows without a #Fields line left out in 2 file\(s\): b\.log, c\.log$'
        }

        It 'an invalid regex is searched as text, and the head says so' {
            $dir = & $script:NewFolder 'regex' @{ 'a.log' = 'one (two', 'three' }
            & $script:Mode 2
            $script:Tab.TxtFilter.Text = '(two'
            & $script:LoadAll $dir
            & $script:HeadNow | Should -Match "^Matches \(1\)\|.*pattern '\(two'.*\|Error\|INVALID REGEX, searched as plain text\. Regex: .+"
        }

        It 'more than one thing: all names stand before all reasons' {
            $info = New-LogReadInfo
            $info.Found = 9; $info.Files = 5; $info.Read = 2; $info.StoppedIn = 'c.log'; $info.PatternError = 'bad'
            $read = [PSCustomObject]@{ Info = $info; MaxRows = 10; Unread = @([PSCustomObject]@{ File = 'x.log'; Reason = 'busy' }) }
            (Get-LogTableState -Read $read).Text | Should -Be 'INCOMPLETE, 1 log file(s) not read: x.log. ROW LIMIT, only the first 10 rows: stopped in c.log, 2 more file(s) not opened. FILE LIMIT, only the newest 5 of 9 files. INVALID REGEX, searched as plain text. First reason: busy. Regex: bad'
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
            $script:Tab.CmbType.Items.List -join ',' | Should -Be 'Send Protocol,Receive Protocol,Message Tracking,Connectivity,Routing Table,Pipeline Tracing,Custom...'
            foreach ($t in @('Message Tracking', 'track'), @('Connectivity', 'conn'), @('Pipeline Tracing', 'pipe'), @('Send Protocol', 'send')) {
                & $script:Type $t[0]
                $script:Tab.TxtPath.Text | Should -Be "EX1-$($t[1])"
            }
            & $script:Mode 0
            "$($script:Tab.CmbType.SelectedItem) $($script:Tab.TxtPath.Text)" | Should -Be 'Receive Protocol EX1-recv'
        }

        It 'Custom... keeps the path, over a connect too; a type without a path says so' {
            & $script:Connect
            & $script:Mode 2
            & $script:Type 'Routing Table'
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)|$($script:Tab.LblPath.Tag)" | Should -Be '|EX1 has no path for Routing Table|Error'
            & $script:Type 'Connectivity'
            & $script:Type 'Custom...'
            "$($script:Tab.TxtPath.Text)|$($script:Tab.LblPath.Text)" | Should -Be 'EX1-conn|'
            & $script:Connect 'EX2'
            $script:Tab.TxtPath.Text | Should -Be 'EX1-conn'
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
            $script:Tab.LblPath.Text | Should -Match "^LOG PATHS UNAVAILABLE at .*: $(if ($Fail) { $Fail } else { 'the server returned no transport service' })"
            $script:Tab.LblPath.Tag | Should -Be 'Error'
            & $script:Mode 1
            $script:Tab.LblPath.Text | Should -Match 'LOG PATHS UNAVAILABLE'
            & $script:Connect
            "$($script:Tab.LblPath.Text)$($script:Tab.LblPath.Tag)" | Should -Be ''
        }

        It 'Browse sets the path, Cancel leaves it' {
            $script:Tab.TxtPath.Text = 'old'
            & $script:Click 'BtnBrowse'
            $script:Tab.TxtPath.Text | Should -Be 'old'
            $script:Folder = 'D:\picked'
            & $script:Click 'BtnBrowse'
            $script:Tab.TxtPath.Text | Should -Be 'D:\picked'
        }

        It 'the head marks a path that is not the one of the server' {
            & $script:Connect
            & $script:LoadAll
            & $script:HeadNow | Should -Match '^Protocol log entries\|Send Protocol \| up to 50 file\(s\) \| EX1-send\|Error\|LOAD FAILED'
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
            & $script:LoadAll $b
            @($grid.Columns | ForEach-Object { $_.Name }) -join ',' | Should -Be '_SourceFile,date-time,other'
            @($script:App.GridSort['GridProtocol'] | ForEach-Object { $_.PropertyName }) -join ',' | Should -Be 'date-time'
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
            $script:Tab.LblLogging.Text | Should -Match '^Send: 1/3 \| Recv: 0/2 \| Conn:ON \| Track:ON \| Pipe:OFF \(as of '
            & $script:Type 'Receive Protocol'
            $script:Tab.LblLoggingOff.Text | Should -Be 'Not logging (2 of 2 receive): Default, Relay'
            $script:Tab.LblLoggingOn.Text | Should -Be 'Logging now (0 of 2 receive): none'
            $script:Asked.Count | Should -Be 0
        }

        It 'connectors that could not be read are unknown, not none' {
            $script:SendFails = 'access denied'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            "$($script:Tab.LblLoggingOn.Tag) $($script:Tab.LblLoggingOn.Text)" | Should -Match '^Error Send connectors NOT READ: .*access denied'
            $script:Tab.LblLoggingOff.Visibility | Should -Be 'Collapsed'
        }

        It 'a check that failed takes the lists of the earlier one away' {
            & $script:Click 'BtnCheckLogging'
            $null = & $script:RunJob 'CheckLogging'
            & $script:Click 'BtnCheckLogging'
            $null = & $script:Tell (& $script:JobOf 'CheckLogging') $null 'timed out'
            "$($script:Tab.LblLogging.Tag) $($script:Tab.LblLogging.Text)$($script:Tab.LblLoggingOn.Text)" | Should -Match '^Error LOGGING STATE UNAVAILABLE at .*: timed out$'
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
            $script:Asked[0] | Should -Match 'Enable protocol logging for 1 of 1 receive connector\(s\) on EX1\?'
            $script:Asked[0] | Should -Not -Match 'organization'
            $null = & $script:RunJob 'Enable ReceiveProtocol'
            "$($script:Sets)|$(& $script:LogOf)" | Should -Be 'Only=Verbose|EnableReceiveProtocolLogging|EX1\Only|OK'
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

        It 'an outcome for the earlier server is logged; the tab of the new one says nothing, a box what is not good' -TestCases @(@{ Fail = '' }, @{ Fail = 'lost' }) {
            & $script:Act
            $job = & $script:JobOf 'Enable SendProtocol'
            & $script:Connect 'EX7'
            $script:Tab.BtnEnableLogging.IsEnabled | Should -BeTrue
            $reads = @($script:Jobs | Where-Object { $_.Name -eq 'CheckLogging' }).Count
            if ($Fail) { $null = & $script:Tell $job $null $Fail } else { $null = & $script:RunJob 'Enable SendProtocol' }
            @(& $script:LogOf).Count | Should -Be 2
            $script:Tab.BoxAction.Visibility | Should -Be 'Collapsed'
            @($script:Jobs | Where-Object { $_.Name -eq 'CheckLogging' }).Count | Should -Be $reads
            $script:Boxes.Count | Should -Be $(if ($Fail) { 1 } else { 0 })
            if ($Fail) { $script:Boxes[0] | Should -Match 'Action on the earlier server\|On EX1: .*organization\\Partner' }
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
        foreach ($fields in @('date-time', 'data'), @('a', 'b'), @('File', 'LineNumber', 'MatchLine', 'FilePath')) {
            $columns = @(Get-LogColumn -Field $fields)
            @($columns | Where-Object { $_.Width -eq 0 }).Count | Should -BeGreaterThan 0
            @($columns | Where-Object { $_.MinWidth -le 0 }).Count | Should -Be 0
        }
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

Describe 'What the old window gets is as before' {
    It 'without the new parameters: rows and unread files, no limit, no table' {
        $dir = & $script:NewFolder 'old' ([ordered]@{ 'a.log' = & $script:Smtp 'A' 1, 2; 'b.log' = & $script:Smtp 'B' 3 })
        foreach ($request in (New-ProtocolLogRequest -LogPath $dir -MaxFiles 50 -Filter ''), (New-ConnectivityLogRequest -LogPath $dir -MaxFiles 50), (New-LogSearchRequest -LogPath $dir -Pattern 'EHLO')) {
            $p = $request.Parameters
            $read = & $request.ScriptBlock @p
            "$($read.PSObject.Properties.Name -join ',') $(@($read.Rows).Count)" | Should -Be 'Rows,Unread 3'
        }
    }

    It 'the toggle still goes by the connectors that log, and its question is the short one' {
        $status = [PSCustomObject]@{ SendConnectors = @((& $script:NewConnector 'A=Verbose'), (& $script:NewConnector 'B=None')) }
        $view = Get-ProtocolLoggingView -Status $status -LogType SendProtocol
        "$($view.Action) $($view.Connectors -join ',')" | Should -Be 'Disable A'
        Format-ProtocolLoggingPrompt -View $view -Server 'EX1' | Should -Not -Match '->|Connected to'
        (New-LoggingChangeRequest -Server 'EX1' -LogType SendProtocol -View $view).ContainsKey('State') | Should -BeFalse
    }

    It 'one connector is a list of one in both lists' {
        $view = Get-ProtocolLoggingView -Status ([PSCustomObject]@{ SendConnectors = @(& $script:NewConnector 'Alone=None') }) -LogType SendProtocol -Action Enable
        "$($view.Connectors -is [array]) $($view.Silent -is [array]) $($view.Logging -is [array]) $($view.Connectors.Count) $($view.Logging.Count)" | Should -Be 'True True True 1 0'
    }

    It 'many connectors: every name is in the question, in a box that fits on a screen' {
        $status = [PSCustomObject]@{ SendConnectors = @(1..60 | ForEach-Object { & $script:NewConnector "C$_=None" }) }
        $text = Format-ProtocolLoggingPrompt -View (Get-ProtocolLoggingView -Status $status -LogType SendProtocol -Action Enable) -Server 'EX1' -Detailed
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
