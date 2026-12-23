# Reports tab of the WPF window (docs/gui-wpf.md, step 13): its real handlers on stand-ins
# of the controls, its requests and views, the bindings of its XAML, and on Windows the
# real tab.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
    $script:Slices = @(
        @{ Title = 'By Sender'; Name = 'Sender' }, @{ Title = 'By Recipient'; Name = 'Recipient' }, @{ Title = 'By Domain'; Name = 'Domain' }
        @{ Title = 'By Hour'; Name = 'Hourly' }, @{ Title = 'By Connector'; Name = 'Connector' }
    )
    $script:Types = @('Full', 'Queues', 'Connectors', 'AgentLog', 'RoutingTable', 'DSN', 'Summary', 'Pipeline', 'BackPressure' | ForEach-Object { @{ Type = $_ } })
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'ResultWindow', 'Shell', 'Follow', 'tabs/Reports') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'reports'

    function script:Invoke-Job {
        param([hashtable]$Request, [string]$Fake)
        $ps = [powershell]::Create()
        try {
            foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow') { $null = $ps.AddScript(". '$(Join-Path $script:RepoRoot "lib/$f.ps1")'").Invoke(); $ps.Commands.Clear() }
            $null = $ps.AddScript("`$script:AppDataPath = '$(Join-Path $TestDrive 'appdata')'").Invoke(); $ps.Commands.Clear()
            $null = $ps.AddScript($Fake).Invoke(); $ps.Commands.Clear()
            $null = $ps.AddScript($Request.ScriptBlock)
            foreach ($k in $Request.Parameters.Keys) { $null = $ps.AddParameter($k, $Request.Parameters[$k]) }
            @($ps.Invoke())[0]
        } finally { $ps.Dispose() }
    }
    # Two messages of 21 December; EX2 does not answer
    $script:FakeLog = 'function Get-MessageTrackingLog { param($Server, $Start, $End, $EventId, $ResultSize, $ErrorAction) if ("$Server" -eq "EX2") { throw "RPC down" }
        foreach ($m in "a", "b") { foreach ($e in "RECEIVE", "DELIVER") { [PSCustomObject]@{ Timestamp = [datetime]"2026-12-21T10:00:00"; EventId = $e; Source = "SMTP"; MessageId = "<$m@x>"; Sender = "$m@x.test"; Recipients = @("r@y.test"); RecipientStatus = @(); ConnectorId = "C1"; TotalBytes = 1000; ServerHostname = "EX1" } } } }'
    $script:Real = Invoke-Job (New-StatisticsRequest -Period 'Last 24h' -Server 'EX1') $script:FakeLog

    function Get-SavePath { param($DefaultName, [switch]$CsvOnly, [switch]$AsText) $script:SaveName = "$DefaultName $AsText"; $script:SaveTo }
    $script:NewReport = { param([string]$Text = 'the report', [array]$Failures = @()) [PSCustomObject]@{ Text = $Text; Failures = $Failures } }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncUi
}

Describe 'Handlers of the Reports tab' {
    BeforeEach {
        & $script:Reset
        $script:SaveTo = $null; $script:SaveName = $null
        Mock Import-Xaml { [PSCustomObject]@{} | Add-Member ScriptMethod FindResource { param($k) $k } -PassThru }
        Mock Add-CellTip {}
        Mock Get-XamlElement { & $script:XamlUi 'Reports' }
        Mock Add-ShellTab { & $script:AddTab $Title $Actions }
        Mock Set-GridTable { & $script:FillGrid $Grid $Table }
        Initialize-ReportsTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Reports
        $script:Head = { (& $script:HeadText $script:Tab.HeadReport 'Reports' $(if ($script:Tab.HeadReport.DataContext.Title -match '^Report: (\w+)') { "Report $($Matches[1])" } else { 'Statistics' })) -replace '\d{4}-\d\d-\d\d \d\d:\d\d', 'TIME' }
        # The operator chooses a line on the left
        $script:Choose = {
            param([string]$Title)
            $items = @($script:Tab.LstReports.Items | ForEach-Object { $_.Content })
            $script:Tab.LstReports.SelectedIndex = [array]::LastIndexOf($items, $Title)
            & $script:Handlers['LstReports.SelectionChanged']
        }
        $script:Grids = 'GridSender', 'GridRecipient', 'GridDomain', 'GridHourly', 'GridConnector'
        $script:Asked = 'Last 24h (TIME - TIME), servers: EX1, EX2'
        $script:ScopeOf = { param($Type) Format-ReportScope -ReportType $Type -Scope @{ Server = @('EX1', 'EX2') } -SessionServer 'EX1' }
    }

    Context 'The list' {
        It 'has the five slices and every report' {
            $items = @($script:Tab.LstReports.Items | Where-Object { $_.Tag })
            $valid = (Get-Command Get-TransportReportData).Parameters['ReportType'].Attributes | Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] }
            @($items | Select-Object -Skip 5 | ForEach-Object { $_.Tag }) | Should -Be $valid.ValidValues
            @($items | Select-Object -First 5 | ForEach-Object { $_.Content }) | Should -Be 'By Sender', 'By Recipient', 'By Domain', 'By Hour', 'By Connector'
            @($items | Select-Object -First 5 | ForEach-Object { $_.Tag } | Sort-Object) | Should -Be @($script:App.Reports.Grids.Keys | Sort-Object)
            "$($script:Tab.CmbPeriod.Items.List -join ', ')|$($script:Tab.CmbPeriod.SelectedItem)" | Should -Be 'Last 1h, Last 6h, Last 24h, Last 7d|Last 24h'
        }

        It 'a slice has a period, a table and Export; a report its own time, a text and Save' {
            "$($script:Tab.BoxPeriod.Visibility) $($script:Tab.TxtReport.Visibility) $($script:Tab.BtnRun.Content) $($script:Tab.BtnSave.Content)" | Should -Be 'Visible Collapsed Load Statistics Export...'
            & $script:Head | Should -Be 'By Sender|Not connected||'
            & $script:Choose 'Summary'
            "$($script:Tab.BoxPeriod.Visibility) $($script:Tab.TxtReport.Visibility) $($script:Tab.BtnRun.Content) $($script:Tab.BtnSave.Content)" | Should -Be 'Collapsed Visible Run Report Save to File...'
            $script:Tab.LblHint.Text | Should -Be 'Period: the last 24 hours'
            & $script:Head | Should -Be 'Report: Summary|Not connected||'
            @($script:Grids | Where-Object { $script:Tab[$_].Visibility -eq 'Visible' }).Count | Should -Be 0
        }

        It 'a line whose choice is taken away is chosen again, an answer still arrives' {
            & $script:Connected
            & $script:Choose 'By Hour'
            & $script:Click 'BtnRun'
            $script:Tab.LstReports.SelectedIndex = -1
            # An answer in between, before the list has told
            & $script:Bring 'Statistics' $script:Real
            & $script:Head | Should -Match '^By Hour \(\d+\)\|.*\|\|$'
            & $script:Handlers['LstReports.SelectionChanged']
            $script:Tab.LstReports.SelectedIndex | Should -Be 4
            $script:Tab.LstReports.SelectedIndex = -1
            { & $script:Click 'BtnDisconnect' } | Should -Not -Throw
            & $script:Head | Should -Be 'By Hour|Disconnected||'
        }

        It 'the headings cannot be chosen; the note says which time a report is about' {
            $xml = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Reports.xaml') -Raw)
            $heads = @($xml.SelectNodes("//*[local-name()='ListBoxItem' and not(@Tag)]"))
            @($heads | ForEach-Object { "$($_.Content) $($_.Style)" }) | Should -Be 'Statistics {StaticResource ListHead}', 'Reports {StaticResource ListHead}'
            $xml.SelectSingleNode("//*[local-name()='Style' and @*[local-name()='Key']='ListHead']/*[@Property='IsEnabled']").Value | Should -Be 'False'
            & $script:Choose 'AgentLog'
            $script:Tab.LblHint.Text | Should -Be 'Current state and the last 100 log entries'
        }

        It 'without a connection nobody is asked' {
            & $script:Click 'BtnRun'
            & $script:Choose 'Full'
            $null = & $script:Press 'F5'
            $script:Started.Count | Should -Be 0
            $script:Ui.LblStatus.Text | Should -Be 'Reports: connect to a server first'
        }
    }

    Context 'Statistics' {
        It '<Way> loads the chosen period in the scope' -TestCases @(@{ Way = 'Load' }, @{ Way = 'F5' }) {
            & $script:Connected
            & $script:Head | Should -Be 'By Sender|No data from EX1 yet||'
            $script:Tab.CmbPeriod.SelectedItem = 'Last 7d'
            $script:Ui.CmbScope.SelectedItem = 'EX2'
            if ($Way -eq 'Load') { & $script:Click 'BtnRun' } else { $null = & $script:Press 'F5' }
            $p = (& $script:LastJob 'Statistics').Request.Parameters.Params
            "$(($p.End - $p.Start).TotalHours) $($p.Server)" | Should -Be '168 EX2'
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
            # Changed after the click: the head tells what was asked
            $script:Tab.CmbPeriod.SelectedItem = 'Last 1h'
            $script:Ui.CmbScope.SelectedItem = 'EX1'
            & $script:Bring 'Statistics' $script:Real
            & $script:Head | Should -Be 'By Sender (2)|Last 7d (TIME - TIME), servers: EX2, as of HH:mm:ss||'
            $script:Tab.HeadReport.DataContext.Info | Should -Match ([regex]::Escape("($($p.Start.ToString('yyyy-MM-dd HH:mm')) - $($p.End.ToString('yyyy-MM-dd HH:mm')))"))
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            $script:Ui.LblStatus.Text | Should -Be (Format-StatisticsStatus -Data $script:Real.Data -Period 'Last 7d')
        }

        It '<Title>: its table and its export, without another question' -TestCases $script:Slices {
            & $script:Connected
            & $script:Click 'BtnRun'
            & $script:Bring 'Statistics' $script:Real
            & $script:Choose $Title
            & $script:JobCount 'Statistics' | Should -Be 1
            @($script:Grids | Where-Object { $script:Tab[$_].Visibility -eq 'Visible' }) | Should -Be "Grid$Name"
            $rows = @($script:Real.Data.$Name)
            $rows.Count | Should -BeGreaterThan 0
            $script:Tab["Grid$Name"].Items.Count | Should -Be $rows.Count
            & $script:Head | Should -Be "$Title ($($rows.Count))|$script:Asked, as of HH:mm:ss||"
            $script:SaveTo = Join-Path $TestDrive "$Name.csv"
            & $script:Click 'BtnSave'
            $script:SaveName | Should -Be "stats-$($Title -replace ' ', '-') False"
            $saved = @(Import-Csv $script:SaveTo)
            $saved.Count | Should -Be $rows.Count
            @($saved[0].PSObject.Properties.Name) | Should -Be @($rows[0].PSObject.Properties.Name)
        }

        It 'servers not read are told once for all slices' {
            & $script:Connected
            & $script:Click 'BtnRun'
            $part = $script:Real.Data.PSObject.Copy()
            $part.Complete = $false; $part.Errors = @("EX2: RPC`r`ndown", 'EX3: denied')
            & $script:Bring 'Statistics' ([PSCustomObject]@{ Data = $part; Tables = $script:Real.Tables })
            foreach ($title in 'By Sender', 'By Connector') {
                & $script:Choose $title
                & $script:Head | Should -Match "^$title \(\d\)\|.*\|\|Incomplete EX2: RPC down; Incomplete EX1: EX3: denied$"
            }
            $script:Ui.LblStatus.Text | Should -Match 'INCOMPLETE'
        }

        It 'no message is an answer, a failure is not: <Way>' -TestCases @(@{ Way = 'job' }, @{ Way = 'no data' }, @{ Way = 'start' }) {
            & $script:Connected
            & $script:Click 'BtnRun'
            $none = [PSCustomObject]@{ Sender = @(); Recipient = @(); Domain = @(); Hourly = @(); Connector = @(); MessageCount = 0; EventCount = 0; Complete = $true; Errors = @() }
            & $script:Bring 'Statistics' ([PSCustomObject]@{ Data = $none; Tables = @{} })
            & $script:Head | Should -Be "By Sender (0)|$script:Asked, as of HH:mm:ss||"
            & $script:Click 'BtnRun'
            & $script:Bring 'Statistics' $script:Real
            if ($Way -eq 'start') { $script:StartFails = 'boom' }
            & $script:Click 'BtnRun'
            if ($Way -eq 'job') { & $script:Fail 'Statistics' 'boom' } elseif ($Way -eq 'no data') { & $script:Bring 'Statistics' $null }
            foreach ($title in 'By Sender', 'By Hour') {
                & $script:Choose $title
                & $script:Head | Should -Match "^$title\|$([regex]::Escape($script:Asked))\|\|!Failed EX1: (boom|the read returned no data)$"
            }
            foreach ($g in $script:Grids) { $script:Tab[$g].Items.Count | Should -Be 0 }
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            & $script:Click 'BtnSave'
            $script:Boxes | Should -Be '|Export|No data to export.'
        }
    }

    Context 'Reports' {
        It '<Type>: runs in the scope, shows and saves its text' -TestCases $script:Types {
            & $script:Connected
            & $script:Choose $Type
            & $script:Click 'BtnRun'
            $request = (& $script:LastJob 'Report').Request
            "$($request.Parameters.Params.ReportType) $($request.Parameters.Params.Server)" | Should -Be "$Type EX1 EX2"
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
            & $script:Bring 'Report' (& $script:NewReport "text of $Type")
            $script:Tab.TxtReport.Text | Should -Be "text of $Type"
            $script:Tab.TxtReport.Home | Should -Be 1
            & $script:Head | Should -Be "Report: $Type|$(& $script:ScopeOf $Type), as of HH:mm:ss||"
            "$($script:Ui.LblStatus.Text)|$($script:Tab.LblBusy.Visibility)" | Should -Be "$Type report generated|Collapsed"
            $script:OpLog | Should -Contain "RunReport|$Type|"
            $script:SaveTo = Join-Path $TestDrive "$Type.txt"
            $null = & $script:Press 'E' 'Control'
            $script:SaveName | Should -Be "report-$Type True"
            (Get-Content $script:SaveTo -Raw).Trim() | Should -Be "text of $Type"
        }

        It 'every report keeps its own text; another one has none to show or save' {
            & $script:Connected
            & $script:Choose 'Queues'; & $script:Click 'BtnRun'; & $script:Bring 'Report' (& $script:NewReport 'queues text')
            & $script:Choose 'DSN'
            "$($script:Tab.TxtReport.Text)|$(& $script:Head)" | Should -Be '|Report: DSN|No data from EX1 yet||'
            & $script:Click 'BtnSave'
            $script:Boxes | Should -Be '|Save|No report to save.'
            & $script:Choose 'Queues'
            $script:Tab.TxtReport.Text | Should -Be 'queues text'
        }

        It 'an answer that comes while another line is open goes to its own report' {
            & $script:Connected
            & $script:Choose 'Queues'; & $script:Click 'BtnRun'
            & $script:Choose 'DSN'
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            & $script:Bring 'Report' (& $script:NewReport 'queues text')
            $script:Tab.TxtReport.Text | Should -Be ''
            @($script:OpLog | Where-Object { $_ -like 'RunReport*' }) | Should -Be 'RunReport|Queues|'
            & $script:Choose 'By Sender'
            & $script:Head | Should -Be 'By Sender|No data from EX1 yet||'
            & $script:Choose 'Queues'
            $script:Tab.TxtReport.Text | Should -Be 'queues text'
        }

        It 'parts not read are told with their sections' {
            & $script:Connected
            & $script:Choose 'Full'; & $script:Click 'BtnRun'
            & $script:Bring 'Report' (& $script:NewReport 'half a report' @('QUEUE STATUS: ERROR: denied', 'BACK PRESSURE: ERROR: silent'))
            & $script:Head | Should -Be 'Report: Full|servers: EX1, EX2; agents and agent log: only the server of the session (EX1), as of HH:mm:ss||Incomplete EX1: denied [QUEUE STATUS]; Incomplete EX1: silent [BACK PRESSURE]'
            $script:Tab.TxtReport.Text | Should -Be 'half a report'
            $script:Ui.LblStatus.Text | Should -Be 'Full report generated, INCOMPLETE'
        }

        It 'the icon is that of the open line, at once when another one is chosen' {
            & $script:Connected
            & $script:Choose 'Queues'
            & $script:Click 'BtnRun'
            & $script:Bring 'Report' (& $script:NewReport 'q' @('QUEUES: denied'))
            $mark = { "$($script:Tab.MarkReport.Visibility) $($script:Tab.MarkReport.Tag)" }
            & $mark | Should -Be 'Visible Report Queues: 1 problem, open the list'
            foreach ($line in 'Summary', 'By Sender') { & $script:Choose $line; & $mark | Should -Be 'Hidden ' }
            & $script:Click 'BtnRun'
            & $script:Fail 'Statistics' 'EX1: a; EX2: b'
            foreach ($line in 'By Sender', 'By Hour') { & $script:Choose $line; & $mark | Should -Be 'Visible Statistics: 2 problems, open the list' }
            & $script:Choose 'Queues'
            & $mark | Should -Be 'Visible Report Queues: 1 problem, open the list'
            & $script:Click 'BtnRun'
            & $script:Bring 'Report' (& $script:NewReport 'q')
            & $mark | Should -Be 'Hidden '
        }

        It 'a failure removes the text: <Way>' -TestCases @(@{ Way = 'job' }, @{ Way = 'empty' }, @{ Way = 'no data' }, @{ Way = 'start' }) {
            & $script:Connected
            & $script:Choose 'Queues'; & $script:Click 'BtnRun'; & $script:Bring 'Report' (& $script:NewReport)
            if ($Way -eq 'start') { $script:StartFails = 'boom' }
            & $script:Click 'BtnRun'
            switch ($Way) { 'job' { & $script:Fail 'Report' 'boom' } 'empty' { & $script:Bring 'Report' (& $script:NewReport ' ') } 'no data' { & $script:Bring 'Report' $null } }
            & $script:Head | Should -Match '^Report: Queues\|servers: EX1, EX2\|\|!Failed EX1: (boom|the report is empty)$'
            "$($script:Tab.TxtReport.Text)$($script:Tab.LblBusy.Visibility)" | Should -Be 'Collapsed'
            @($script:OpLog | Where-Object { $_ -like 'RunReport*' }).Count | Should -Be 1
        }

        It 'a report that cannot start leaves the one that runs' {
            & $script:Connected
            & $script:Choose 'Full'; & $script:Click 'BtnRun'
            $script:StartFails = 'boom'
            & $script:Choose 'DSN'; & $script:Click 'BtnRun'
            "$(& $script:Head) $($script:Tab.LblBusy.Visibility)" | Should -Match '!Failed EX1: boom Collapsed$'
            & $script:Choose 'Full'
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
        }

        It 'the same <Line> that cannot start again leaves the one that runs, and its answer is shown' -TestCases @(@{ Line = 'Full' }, @{ Line = 'By Sender' }) {
            & $script:Connected
            & $script:Choose $Line; & $script:Click 'BtnRun'
            $script:StartFails = 'boom'
            & $script:Click 'BtnRun'
            "$(& $script:Head) $($script:Tab.LblBusy.Visibility)" | Should -Match '!Failed EX1: boom Visible$'
            if ($Line -eq 'Full') { & $script:Bring 'Report' (& $script:NewReport) } else { & $script:Bring 'Statistics' $script:Real }
            & $script:Head | Should -Match 'as of HH:mm:ss\|\|$'
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'the server of the session is where the jobs run: cmdlets in the window <Ems>, snap-in "<Snapin>"' -TestCases @(
            @{ Ems = $false; Snapin = 'Snap'; Reads = 'HERE' }, @{ Ems = $true; Snapin = $null; Reads = 'EX1' }
        ) {
            & $script:Connected
            & $script:Choose 'Pipeline'
            $here = $env:COMPUTERNAME
            $script:IsEMS = $Ems; $script:ExchangeSnapin = $Snapin; $env:COMPUTERNAME = 'HERE'
            try { & $script:Click 'BtnRun' } finally { $script:IsEMS = $false; $script:ExchangeSnapin = $null; $env:COMPUTERNAME = $here }
            & $script:Bring 'Report' (& $script:NewReport)
            & $script:Head | Should -Be "Report: Pipeline|only the server of the session ($Reads), not the scope, as of HH:mm:ss||"
        }

        It 'a saved report keeps letters outside ASCII' {
            $text = "$([char]0x041E)$([char]0x0442)$([char]0x0447)$([char]0x0435)$([char]0x0442)"
            & $script:Connected
            & $script:Choose 'DSN'; & $script:Click 'BtnRun'; & $script:Bring 'Report' (& $script:NewReport $text)
            $script:SaveTo = Join-Path $TestDrive 'letters.txt'
            & $script:Click 'BtnSave'
            [System.IO.File]::ReadAllText($script:SaveTo, [System.Text.Encoding]::UTF8).Trim() | Should -BeExactly $text
        }

        It 'a file that cannot be written is an error in the status line' {
            & $script:Connected
            & $script:Choose 'Queues'; & $script:Click 'BtnRun'; & $script:Bring 'Report' (& $script:NewReport)
            $script:SaveTo = Join-Path $TestDrive 'no/such/report.txt'
            & $script:Click 'BtnSave'
            $script:Ui.LblStatus.Text | Should -Match '^Save error: '
        }
    }

    Context 'Another server' {
        It 'Disconnect empties statistics and reports and hides what was running' {
            & $script:Connected
            & $script:Click 'BtnRun'; & $script:Bring 'Statistics' $script:Real; & $script:Click 'BtnRun'
            & $script:Choose 'Queues'; & $script:Click 'BtnRun'; & $script:Bring 'Report' (& $script:NewReport); & $script:Click 'BtnRun'
            & $script:Click 'BtnDisconnect'
            "$(& $script:Head)$($script:Tab.TxtReport.Text)$($script:Tab.LblBusy.Visibility)" | Should -Be 'Report: Queues|Disconnected||Collapsed'
            & $script:Choose 'By Hour'
            "$(& $script:Head)$($script:Tab.GridHourly.Items.Count)$($script:Tab.LblBusy.Visibility)" | Should -Be 'By Hour|Disconnected||0Collapsed'
        }

        It 'a late answer is dropped after a reconnect and after a second report' {
            & $script:Connected
            $script:Jobs = @()
            Mock Start-Request { & $script:RealRequest $Request $State $OnComplete $OnError }
            Mock Start-AsyncJob { $script:Jobs += [PSCustomObject]@{ State = $State; OnComplete = $OnComplete; StaleReason = $StaleReason } }
            & $script:Click 'BtnRun'
            & $script:Choose 'Full'; & $script:Click 'BtnRun'
            & $script:Choose 'DSN'; & $script:Click 'BtnRun'
            & $script:Deliver $script:Jobs[1] (& $script:NewReport 'full') | Should -Be 'dropped'
            & $script:Choose 'Full'
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            Set-AppConnected -Server 'EX9' -TransportServers @('EX9')
            Clear-ShellServer -Text 'No data from EX9 yet'
            & $script:Deliver $script:Jobs[0] $script:Real | Should -Be 'dropped'
            & $script:Deliver $script:Jobs[2] (& $script:NewReport 'dsn') | Should -Be 'dropped'
            & $script:Choose 'DSN'
            "$(& $script:Head)$($script:Tab.TxtReport.Text)" | Should -Be 'Report: DSN|No data from EX9 yet||'
        }
    }
}

Describe 'Functions behind the Reports tab' {
    BeforeAll {
        # As ExchangeTrace.ps1 asks for a report: without the list of failures
        $script:CliReport = { param([string]$Type, [string[]]$Server) @{ ScriptBlock = { param($Type, $Server) Get-TransportReportData -ReportType $Type -Server $Server }; Parameters = @{ Type = $Type; Server = $Server } } }
    }

    It 'statistics: one job gives the rows of Get-StatisticsData, and five tables' {
        $plain = Invoke-Job @{ ScriptBlock = { param($Params) Get-StatisticsData @Params }; Parameters = (New-StatisticsRequest -Period 'Last 24h' -Server 'EX1').Parameters } $script:FakeLog
        foreach ($name in 'Sender', 'Recipient', 'Domain', 'Hourly', 'Connector') {
            ($script:Real.Data.$name | ConvertTo-Json -Depth 3) | Should -Be ($plain.$name | ConvertTo-Json -Depth 3)
            $script:Real.Tables[$name].Rows.Count | Should -Be @($plain.$name).Count
            $script:Real.Tables[$name].Columns.Contains('RowKey') | Should -BeTrue
        }
        $script:Real.Tables.Sender.Columns['Messages'].DataType | Should -Be ([int])
        $script:Real.Tables.Sender.Rows[0].RowKey | Should -Be "$($script:Real.Data.Sender[0].Sender)"
    }

    It 'statistics: a silent server is named, all of them silent is an error' {
        $r = Invoke-Job (New-StatisticsRequest -Period 'Last 24h' -Server 'EX1', 'EX2') $script:FakeLog
        (Get-StatisticsStateView -Data $r.Data).Text | Should -Match 'INCOMPLETE, not read: EX2: .*RPC down'
        { Invoke-Job (New-StatisticsRequest -Period 'Last 24h' -Server 'EX2') $script:FakeLog } | Should -Throw '*RPC down*'
    }

    It 'statistics: an unknown list of servers alone is incomplete too' {
        $r = Invoke-Job (New-StatisticsRequest -Period 'Last 24h' -Server 'EX1' -ScopeError 'no list') $script:FakeLog
        $view = Get-StatisticsStateView -Data $r.Data
        "$($view.Level) $($view.Text)" | Should -Match '^Error INCOMPLETE, not read: .*no list'
    }

    It 'a report names every part that failed, and only those; the text is that of the CLI' {
        $fake = 'function Get-TransportAgent { throw "denied" }; function Get-AgentLog { throw "gone" }'
        $r = Invoke-Job (New-ReportRequest -ReportType 'AgentLog' -Server 'EX1') $fake
        $r.Failures.Count | Should -Be 2
        $r.Failures[0] | Should -Match ': ERROR getting agents: .*denied'
        $cli = Invoke-Job (& $script:CliReport 'AgentLog' 'EX1') $fake
        ($r.Text -replace 'Generated: .*') | Should -Be ($cli -replace 'Generated: .*')
        (Invoke-Job (New-ReportRequest -ReportType 'Pipeline' -Server 'EX1') 'function Get-TransportAgent { [PSCustomObject]@{ Identity = "a"; Priority = 1; Enabled = $true } }').Failures.Count | Should -Be 0
    }

    It 'a report: <What> alone is a missing part' -TestCases @(
        @{ What = 'a silent server'; Type = 'Queues'; Scope = @{ Server = @('EX1', 'EX2') }; Says = 'QUEUE STATUS: INCOMPLETE, servers not read: EX2: .*RPC down' }
        @{ What = 'an unknown list of servers'; Type = 'Queues'; Scope = @{ Server = @('EX1'); ScopeError = 'no list' }; Says = 'SERVERS: INCOMPLETE, not read: .*no list' }
        @{ What = 'a server without tracking'; Type = 'Summary'; Scope = @{ Server = @('EX1', 'EX2') }; Says = 'DELIVERY SUMMARY .*INCOMPLETE, not read: EX2: .*RPC down' }
    ) {
        $fake = "$script:FakeLog; function Get-Queue { param(`$Server, `$ResultSize, `$ErrorAction) if (`$Server -eq 'EX2') { throw 'RPC down' }; [PSCustomObject]@{ Identity = 'EX1\3'; Status = 'Ready'; MessageCount = 1 } }"
        $r = Invoke-Job (New-ReportRequest -ReportType $Type @Scope) $fake
        $r.Failures.Count | Should -Be 1
        $r.Failures[0] | Should -Match $Says
        (Get-ReportStateView -Failures $r.Failures).Level | Should -Be 'Error'
    }

    It '<Type>: every ERROR of the text is a missing part under its own section' -TestCases $script:Types {
        $fake = (@('Get-Queue', 'Get-SendConnector', 'Get-ReceiveConnector', 'Get-TransportAgent', 'Get-AgentLog', 'Get-TransportConfig', 'Get-TransportService', 'Get-MessageTrackingLog', 'Get-ExchangeDiagnosticInfo') | ForEach-Object { "function $_ { throw 'denied' }" }) -join '; '
        $r = Invoke-Job (New-ReportRequest -ReportType $Type -Server 'EX1', 'EX2') $fake
        $marks = @($r.Text -split "`r?`n" | Where-Object { $_ -cmatch 'ERROR|INCOMPLETE' })
        $marks.Count | Should -BeGreaterThan 0
        $r.Failures.Count | Should -Be $marks.Count
        $sections = @($r.Failures | ForEach-Object { ($_ -split ': ')[0] })
        if ($Type -eq 'DSN') { $sections | Should -Be 'DSN CONFIGURATION', 'DSN EVENTS', 'DSN EVENTS' }
        if ($Type -eq 'AgentLog') { $sections | Should -Be 'TRANSPORT AGENTS', 'AGENT LOG' }
        if ($Type -eq 'BackPressure') { $sections | Should -Be 'BACK PRESSURE / RESOURCE THROTTLING', 'BACK PRESSURE / RESOURCE THROTTLING', 'QUEUE DATABASE PATHS' }
        $cli = Invoke-Job (& $script:CliReport $Type 'EX1', 'EX2') $fake
        ($r.Text -replace 'Generated: .*') | Should -Be ($cli -replace 'Generated: .*')
    }

    It 'a server that never had an agent log is no missing part; the CLI says what it did' {
        $id = '[Server=EX1,RequestId=1,TimeStamp=1] [FailureCategory=Cmdlet-ArgumentException] C66732D4,Microsoft.Exchange.Management.AgentLog.GetAgentLog'
        $fake = "function Get-TransportAgent {}; function Get-AgentLog { throw (New-Object System.Management.Automation.ErrorRecord ([Exception]'The location does not exist'), '$id', 'NotSpecified', `$null) }"
        $r = Invoke-Job (New-ReportRequest -ReportType 'AgentLog' -Server 'EX1') $fake
        $r.Failures.Count | Should -Be 0
        $r.Text | Should -Match 'none: this server has no agent log'
        Invoke-Job (& $script:CliReport 'AgentLog' 'EX1') $fake | Should -Match 'ERROR getting agent logs: The location does not exist'
    }

    It 'an agent log that is refused or not reached (<Category>) stays a missing part' -TestCases @(
        @{ Category = 'Cmdlet-UnauthorizedAccessException' }, @{ Category = 'Cmdlet-RpcException' }
    ) {
        $id = "[Server=EX1,RequestId=1,TimeStamp=1] [FailureCategory=$Category] C66732D4,Microsoft.Exchange.Management.AgentLog.GetAgentLog"
        $fake = "function Get-TransportAgent {}; function Get-AgentLog { throw (New-Object System.Management.Automation.ErrorRecord ([Exception]'denied'), '$id', 'NotSpecified', `$null) }"
        $r = Invoke-Job (New-ReportRequest -ReportType 'AgentLog' -Server 'EX1') $fake
        @($r.Failures) | Should -Be 'AGENT LOG: ERROR getting agent logs: denied'
        $r.Text | Should -Not -Match 'no agent log'
    }

    It 'back pressure without an answer (<Answer>) is a part not read' -TestCases @(@{ Answer = '$null' }, @{ Answer = '""' }) {
        $r = Invoke-Job (New-ReportRequest -ReportType 'BackPressure' -Server 'EX1') "function Get-TransportService {}; function Get-ExchangeDiagnosticInfo { $Answer }"
        @($r.Failures) | Should -Be 'BACK PRESSURE / RESOURCE THROTTLING: EX1: no diagnostics came back'
    }

    It 'back pressure comes over a remote session as an object; its text is in the report' {
        $fake = 'function Get-TransportService {}; function Get-ExchangeDiagnosticInfo { $o = [PSCustomObject]@{ Result = 1 }; $o | Add-Member -Force ScriptMethod ToString { "<Diagnostics>ok</Diagnostics>" }; $o }'
        $r = Invoke-Job (New-ReportRequest -ReportType 'BackPressure' -Server 'EX1') $fake
        "$($r.Failures.Count) $($r.Text)" | Should -Match '^0 [\s\S]*<Diagnostics>ok</Diagnostics>'
    }

    It 'back pressure of a server that is not reached: the error is inside the answer, and still a part not read' {
        $fake = 'function Get-TransportService {}; function Get-ExchangeDiagnosticInfo { param($Server) if ($Server -eq "EX2") { "<Diagnostics>`r`n  <error>ProcessAccessManager RPC Error 6BA</error>`r`n  <message>Error 0x6ba (The RPC server is unavailable) `r`nEEInfo: x</message>`r`n</Diagnostics>" } else { "<Diagnostics><Components><error>old</error></Components></Diagnostics>" } }'
        $r = Invoke-Job (New-ReportRequest -ReportType 'BackPressure' -Server 'EX1', 'EX2') $fake
        @($r.Failures) | Should -Be 'BACK PRESSURE / RESOURCE THROTTLING: EX2: ProcessAccessManager RPC Error 6BA, Error 0x6ba (The RPC server is unavailable)'
    }

    It 'the head of <Type> says what comes from the server of the session' -TestCases @(
        @{ Type = 'Pipeline'; Says = 'only the server of the session (EX1), not the scope' }, @{ Type = 'AgentLog'; Says = 'only the server of the session (EX1), not the scope' }
        @{ Type = 'Full'; Says = 'servers: EX2; agents and agent log: only the server of the session (EX1)' }, @{ Type = 'Queues'; Says = 'servers: EX2' }
    ) { Format-ReportScope -ReportType $Type -Scope @{ Server = @('EX2') } -SessionServer 'EX1' | Should -Be $Says }

    It 'many servers are a number in the head' {
        Format-RequestScope -Scope @{ Server = @('EX1'); ScopeError = '' } | Should -Be 'servers: EX1'
        Format-RequestScope -Scope @{ Server = @(1..5 | ForEach-Object { "EX$_" }) } | Should -Be '5 servers'
    }

    It 'the columns of Reports.xaml are those of the statistics: Grid<Name>' -TestCases $script:Slices {
        $xml = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Reports.xaml') -Raw)
        $columns = @($xml.SelectNodes("//*[@*[local-name()='Name']='Grid$Name']//*[local-name()='DataGridTextColumn']"))
        @($columns | ForEach-Object { $_.GetAttribute('Header') }) | Should -Be @($script:Real.Data.$Name[0].PSObject.Properties.Name)
        foreach ($c in $columns) { $c.GetAttribute('Binding') | Should -Match "^\{Binding $($c.GetAttribute('Header'))[,}]" }
    }

    It 'the save dialog offers text files for a report' {
        [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'Dialogs.ps1')) | Should -Match "if \(\`$AsText\) \{ 'Text Files \(\*\.txt\)\|\*\.txt"
    }
}

Describe 'The real Reports tab' -Skip:(-not $script:OnWindows) {
    It 'goes from a slice to a report and back' {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        & $script:Reset
        Initialize-Shell -Settings @{ WpfWindow = @{ Width = 1280; Height = 720 } }
        New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        Initialize-ReportsTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        $tab = $script:App.Ui.Reports
        Set-Statistics -Tables $script:Real.Tables -Result @{ Data = $script:Real.Data; Info = 'asked'; State = [PSCustomObject]@{ Text = ''; Level = '' } }
        "$($tab.CmbPeriod.SelectedItem) $($tab.GridSender.Items.Count) $($tab.GridSender.Visibility) $($tab.HeadReport.DataContext.Title)" | Should -Be 'Last 24h 2 Visible By Sender (2)'
        $tab.LstReports.SelectedIndex = 7
        "$($tab.GridSender.Visibility) $($tab.TxtReport.Visibility) $($tab.HeadReport.DataContext.Title)" | Should -Be 'Collapsed Visible Report: Full'
        $tab.LstReports.UnselectAll()
        "$($tab.LstReports.SelectedIndex) $($tab.HeadReport.DataContext.Title)" | Should -Be '7 Report: Full'
        $tab.LstReports.SelectedIndex = 4
        "$($tab.GridHourly.Visibility) $($tab.GridHourly.Items.Count)" | Should -Be 'Visible 1'
    }
}
