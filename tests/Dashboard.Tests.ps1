# Dashboard tab of the WPF window (docs/gui-wpf.md, step 8): its real handlers on stand-ins
# of the controls, the bindings of its XAML against the view, and on Windows the real tab.
# The view itself is tested in Views.Tests.ps1.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell', 'Problems', 'Follow', 'tabs/Dashboard') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'dashboard'

    # An answer of Get-DashboardData
    $script:NewData = {
        param([int]$Messages = 7, [string]$Status = 'Retry')
        $stats = @{
            Messages = $Messages; Delivered = 5; Partial = 1; Failed = 1; Pending = 0; Deferred = 2; NDR = 3
            Recipients = 10; RecipientsDelivered = 8; RecipientsFailed = 2; RecipientsPending = 0; DeliveryRate = 80.0
        }
        [PSCustomObject]@{
            Text = ''; Generated = [datetime]'2026-12-22T10:20:30'; Scope = 'EX1'; DeliveryStats = $stats; DeliveryStats1h = $stats.Clone()
            SendConnectors = [PSCustomObject]@{ Total = 1; Enabled = 1; Disabled = 0; Error = $null }
            ReceiveConnectors = [PSCustomObject]@{ Total = 5; Enabled = 4; Disabled = 1; Error = $null }
            QueueData = @([PSCustomObject]@{ Identity = 'EX1\5'; Status = $Status; MessageCount = 3; LastError = '[{LED=451 4.4.397 no contact};{IP=}]'; NextRetryTime = [datetime]'2026-12-22T12:34:35' })
            QueueSummary = [PSCustomObject]@{ Queues = 1; Messages = 3; ByStatus = @([PSCustomObject]@{ Status = $Status; Queues = 1; Messages = 3 }) }
            QueueError = $null; QueueIncomplete = $null
        }
    }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncExchangeModule -Path $null
    Set-AsyncUi
}

Describe 'Handlers of the Dashboard tab' {
    BeforeEach {
        & $script:Reset
        # The tab as Initialize-DashboardTab builds it, without the WPF types
        Mock Import-Xaml { 'root' }
        Mock Get-XamlElement {
            $marks = @{}
            foreach ($n in 'MarkAlerts', 'MarkDelivery', 'MarkQueues', 'MarkConnectors') { $marks[$n] = & $script:NewControl $n @{ Tag = ''; Visibility = 'Hidden' } 'Click' }
            $marks + @{
                Body       = [PSCustomObject]@{ DataContext = $null }
                BtnRefresh = & $script:NewControl 'BtnRefresh' @{} 'Click'
                LblBusy    = [PSCustomObject]@{ Visibility = 'Collapsed' }
                GridRetry  = & $script:NewControl 'GridRetry' @{} 'PreviewMouseWheel'
                Page       = [PSCustomObject]@{ VerticalOffset = 100 } | Add-Member ScriptMethod ScrollToVerticalOffset { param($y) $this.VerticalOffset = $y } -PassThru
            }
        }
        Mock Add-ShellTab { $script:App.Tabs.Add($Actions); $script:Ui.Tabs.SelectedIndex = 0; $script:TabTitle = "$Title $Root" }
        Initialize-DashboardTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Dashboard
        $script:View = { $script:Tab.Body.DataContext }
        # An array also when there is one: PowerShell 5.1 has no Count of a single object
        $script:Reads = { , @($script:Started | Where-Object { $_.Request.Slot -eq 'Dashboard' }) }
        $script:Connect = { & $script:Click 'BtnConnect'; & $script:Answer }
        # Answer number $At of the tab
        $script:Reply1 = { param($Data, [int]$At = -1) $r = (& $script:Reads)[$At]; & $r.OnComplete $Data $r.State }
        $script:Refuse = { param($Text) $r = (& $script:Reads)[-1]; & $r.OnError $Text $r.State }
        # What is on the tab, in one line
        $script:Icons = { (@('Alerts', 'Delivery', 'Queues', 'Connectors' | Where-Object { $script:Tab."Mark$_".Visibility -eq 'Visible' }) -join ' ') }
        $script:OnTab = { & $script:WrongMarks | Should -BeNullOrEmpty; $v = & $script:View; "$($v.Note -replace '\d\d:\d\d:\d\d', 'T')|$($v.Alerts.Label)|$($v.HasData)|$($script:Tab.LblBusy.Visibility)" }
    }

    It 'before Connect: a text, no panels; Refresh, F5 and auto-refresh ask nobody' {
        $script:TabTitle | Should -Be 'Dashboard root'
        & $script:OnTab | Should -Be 'Not connected||False|Collapsed'
        & $script:Click 'BtnRefresh'
        & $script:Press 'F5' | Should -BeTrue
        $script:App.NextRefresh = [datetime]::MinValue
        Invoke-ShellTick
        (& $script:Reads).Count | Should -Be 0
        $script:Ui.LblStatus.Text | Should -Be 'Dashboard: connect to a server first'
        & $script:OnTab | Should -Be 'Not connected||False|Collapsed'
    }

    It 'Connect reads at once, with the scope of the window; the answer fills the panels' {
        & $script:Connect
        & $script:OnTab | Should -Be 'No data from EX1 yet||False|Visible'
        (& $script:Reads).Count | Should -Be 1
        (& $script:Reads)[0].Request.Parameters.Server | Should -Be @('EX1', 'EX2')
        & $script:Reply1 (& $script:NewData)
        & $script:OnTab | Should -Be '|ALERTS: CRITICAL|True|Collapsed'
        (& $script:View).Delivery.Rows[0].Day | Should -Be '7'
        $script:Ui.LblStatus.Text | Should -Be 'Dashboard updated at 10:20:30'
    }

    It 'the scope error of an unread server list goes with the request' {
        & $script:Click 'BtnConnect'
        $script:Reply.TransportServers = @(); $script:Reply.TransportServersError = 'denied'
        & $script:Answer
        (& $script:Reads)[0].Request.Parameters.ScopeError | Should -Be 'denied'
    }

    It '<Way> reads again for the selected server; the figures stay until the answer' -TestCases @(
        @{ Way = 'Refresh' }, @{ Way = 'F5' }, @{ Way = 'auto-refresh' }
    ) {
        & $script:Connect
        & $script:Reply1 (& $script:NewData)
        $script:Ui.CmbScope.SelectedItem = 'EX2'
        switch ($Way) {
            'Refresh' { & $script:Click 'BtnRefresh' }
            'F5' { $null = & $script:Press 'F5' }
            'auto-refresh' { $script:App.NextRefresh = [datetime]::MinValue; Invoke-ShellTick }
        }
        (& $script:Reads).Count | Should -Be 2
        (& $script:Reads)[1].Request.Parameters.Server | Should -Be @('EX2')
        & $script:OnTab | Should -Be '|ALERTS: CRITICAL|True|Visible'
        $script:Ui.LblStatus.Text | Should -Be 'Refreshing dashboard...'
        & $script:Reply1 (& $script:NewData 9)
        (& $script:View).Delivery.Rows[0].Day | Should -Be '9'
        $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
    }

    It 'a failed refresh leaves neither the figures nor All clear' {
        & $script:Connect
        $calm = & $script:NewData 0 'Ready'
        $calm.DeliveryStats = $calm.DeliveryStats1h = @{ DeliveryRate = $null }
        & $script:Reply1 $calm
        & $script:OnTab | Should -Be '|ALERTS: All clear|True|Collapsed'
        & $script:Click 'BtnRefresh'
        & $script:Refuse 'no answer'
        & $script:OnTab | Should -Be 'No data: not read at T, see Problems|ALERTS: UNAVAILABLE|False|Collapsed'
        $script:Ui.LblStatus.Text | Should -Match '^Dashboard not read at \d\d:\d\d:\d\d, 1 problem$'
        & $script:Icons | Should -Be 'Alerts Delivery Queues Connectors'
        # The reason is one line of the Problems window
        @(Get-AppProblem -Tab 'Dashboard' | ForEach-Object { "$($_.Server) $($_.Reason)" }) | Should -Be 'EX1 no answer'
        & $script:Click 'BtnRefresh'
        & $script:Reply1 $calm
        @(Get-AppProblem -Tab 'Dashboard').Count | Should -Be 0
        "$(& $script:Icons)|$($script:Ui.LblStatus.Text)" | Should -Be '|Dashboard updated at 10:20:30'
    }

    It 'a click on an icon opens the Problems window' {
        & $script:Connect
        Mock Show-ProblemsWindow { }
        foreach ($n in 'Alerts', 'Delivery', 'Queues', 'Connectors') { & $script:Handlers["Mark$n.Click"] }
        Should -Invoke Show-ProblemsWindow -Times 4 -Exactly
    }

    It 'a real alert and a read in part: the alert keeps its label, the icon stands beside it' {
        & $script:Connect
        $data = & $script:NewData
        $data.QueueIncomplete = 'EX2: silent'
        & $script:Reply1 $data
        & $script:OnTab | Should -Be '|ALERTS: CRITICAL|True|Collapsed'
        (& $script:View).Alerts.Rows.Message -join '|' | Should -Not -Match 'silent|not read'
        "$(& $script:Icons)|$($script:Tab.MarkAlerts.Tag)|$($script:Ui.LblStatus.Text)" | Should -Be 'Alerts Queues|Alerts: 1 problem, open the list|Dashboard updated at 10:20:30, 1 problem'
    }

    It 'the badge counts what was read in part, and alerts that could not be evaluated' {
        & $script:Connect
        $data = & $script:NewData
        $data.QueueIncomplete = 'EX1: silent'
        $data.DeliveryStats.Incomplete = 'EX1: slow'
        $data.SendConnectors.Error = 'denied'
        & $script:Reply1 $data
        @(Get-AppProblem -Tab 'Dashboard' | ForEach-Object { "$($_.Reason)|$($_.Tables -join '+')" -replace ' at [\d:]+' }) | Should -Be 'silent|Alerts: incomplete+Queues: incomplete', 'slow|Alerts: incomplete+Delivery, last 24 hours: incomplete', 'denied|Alerts: incomplete+Connectors, send: not read'
        "$(& $script:Icons)|$($script:Ui.LblStatus.Text)" | Should -Be 'Alerts Delivery Queues Connectors|Dashboard updated at 10:20:30, 3 problems'
        Mock Get-AlertThreshold { throw 'bad limit' }
        & $script:Click 'BtnRefresh'
        & $script:Reply1 (& $script:NewData)
        @(Get-AppProblem -Tab 'Dashboard' | ForEach-Object { "$($_.Server) $($_.Reason) $($_.Tables)" -replace ' at \S+$' }) | Should -Be 'This computer bad limit Alerts: not read'
        & $script:Icons | Should -Be 'Alerts'
    }

    It 'warnings about the list of servers are no problem of the refresh' {
        & $script:Connect
        Set-AppProblem -Tab 'Dashboard' -Table 'Exchange servers' -At (Get-Date) -Problem @(New-Problem -Kind Warning -Server 'EX3' -Text 'corrupted')
        & $script:Reply1 (& $script:NewData)
        "$($script:Ui.LblStatus.Text)|$(@(Get-AppProblem -Tab 'Dashboard').Count)" | Should -Be 'Dashboard updated at 10:20:30|1'
        $data = & $script:NewData
        $data.QueueIncomplete = 'EX3: silent'
        & $script:Click 'BtnRefresh'
        & $script:Reply1 $data
        "$($script:Ui.LblStatus.Text)|$(@(Get-AppProblem -Tab 'Dashboard').Count)" | Should -Be 'Dashboard updated at 10:20:30, 1 problem|2'
    }

    It 'queues that came with a failed read raise no alert' {
        $data = & $script:NewData
        $data.QueueData[0].MessageCount = 100000
        @(Get-DashboardAlert -Data $data).Message -join '|' | Should -Match '100000'
        $data.QueueError = 'denied'
        @(Get-DashboardAlert -Data $data).Message -join '|' | Should -Not -Match '100000'
    }

    It 'an answer without data, one that cannot be shown and a job that cannot start are failures too' {
        & $script:Connect
        & $script:Reply1 $null
        & $script:OnTab | Should -Be 'No data: not read at T, see Problems|ALERTS: UNAVAILABLE|False|Collapsed'
        $script:Ui.LblStatus.Text | Should -Match '^Dashboard not read at \S+, 1 problem$'
        (Get-AppProblem -Tab 'Dashboard').Reason | Should -Be 'the refresh returned no data'

        & $script:Reply1 (& $script:NewData)
        & $script:Click 'BtnRefresh'
        & $script:Reply1 ([PSCustomObject]@{ Generated = $null })
        & $script:OnTab | Should -Be 'No data: not read at T, see Problems|ALERTS: UNAVAILABLE|False|Collapsed'

        & $script:Reply1 (& $script:NewData)
        $script:StartFails = 'no runspace'
        & $script:Click 'BtnRefresh'
        & $script:OnTab | Should -Be 'No data: not read at T, see Problems|ALERTS: UNAVAILABLE|False|Collapsed'
        $script:Ui.LblStatus.Text | Should -Match '^Dashboard not read at \S+, 1 problem$'
        (Get-AppProblem -Tab 'Dashboard').Reason | Should -Be 'no runspace'
    }

    It 'a refresh that cannot start leaves the mark of the one that still runs' {
        & $script:Connect
        & $script:Click 'BtnRefresh'
        $script:StartFails = 'no runspace'
        & $script:Click 'BtnRefresh'
        & $script:OnTab | Should -Be 'No data: not read at T, see Problems|ALERTS: UNAVAILABLE|False|Visible'
        & $script:Reply1 (& $script:NewData)
        $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
    }

    It 'Disconnect and another server take the figures away, also while a read runs' {
        & $script:Connect
        & $script:Reply1 (& $script:NewData)
        & $script:Click 'BtnRefresh'
        & $script:Click 'BtnDisconnect'
        & $script:OnTab | Should -Be 'Disconnected||False|Collapsed'
        $script:Ui.LblStatus.Text | Should -Be 'Disconnected'

        & $script:Connect
        & $script:Reply1 (& $script:NewData)
        $script:Ui.CmbServer.Text = 'EX7'
        $script:Reply.TransportServers = @('EX7')
        & $script:Connect
        & $script:OnTab | Should -Be 'No data from EX7 yet||False|Visible'
        (& $script:Reads)[-1].Request.Parameters.Server | Should -Be @('EX7')
    }

    It 'the wheel over the retry table moves the page, unless the table has rows to scroll' {
        $part = [PSCustomObject]@{ ScrollableHeight = 0 }
        $template = [PSCustomObject]@{ Part = $part } | Add-Member ScriptMethod FindName { param($n, $g) if ($n -eq 'DG_ScrollViewer') { $this.Part } } -PassThru
        $grid = [PSCustomObject]@{ Template = $template }
        $wheel = [PSCustomObject]@{ Delta = -120; Handled = $false }
        & $script:Handlers['GridRetry.PreviewMouseWheel'] $grid $wheel
        "$($script:Tab.Page.VerticalOffset) $($wheel.Handled)" | Should -Be '148 True'
        $part.ScrollableHeight = 5
        $wheel.Handled = $false
        & $script:Handlers['GridRetry.PreviewMouseWheel'] $grid $wheel
        "$($script:Tab.Page.VerticalOffset) $($wheel.Handled)" | Should -Be '148 False'
    }

    It 'Ctrl+E has nothing to export' {
        & $script:Press 'E' 'Control' | Should -BeTrue
        $script:Ui.LblStatus.Text | Should -Be 'Ctrl+E: No export for this tab'
    }
}

Describe 'Bindings of Dashboard.xaml' {
    It 'every binding names a member of the view, and every member is bound' {
        $xml = New-Object System.Xml.XmlDocument
        $xml.LoadXml([System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Dashboard.xaml')))
        $data = & $script:NewData
        $data.QueueIncomplete = 'EX2: silent'
        $data.DeliveryStats.Incomplete = 'EX2: silent'
        $view = Get-DashboardView -Data $data | Select-Object * -ExcludeProperty States
        $script:Members = @{}
        # Path below the view -> members there; for a list those of its rows
        $collect = {
            param($Object, [string]$At)
            foreach ($p in $Object.PSObject.Properties) {
                $path = if ($At) { "$At.$($p.Name)" } else { $p.Name }
                $v = $p.Value
                if ($v -is [System.Data.DataTable]) { foreach ($c in $v.Columns) { $script:Members["$path[$($c.ColumnName)]"] = 0 } }
                elseif ($v -is [array]) { foreach ($c in $v[0].PSObject.Properties) { $script:Members["$path/$($c.Name)"] = 0 } }
                elseif ($v -is [System.Management.Automation.PSCustomObject]) { & $collect $v $path }
                else { $script:Members[$path] = 0 }
            }
        }
        & $collect $view ''
        $bad = foreach ($a in $xml.SelectNodes('//@*')) {
            if ($a.Value -notmatch '^\{Binding (?!RelativeSource)([\w.\[\]]+)(?:, Converter=\{StaticResource BoolToVisibility\})?\}$') {
                if ($a.Value -match '\{Binding') { "not understood: $($a.Value)" }
                continue
            }
            $path = $Matches[1]
            if ($a.LocalName -eq 'ItemsSource') {
                if (-not @($script:Members.Keys | Where-Object { $_ -match "^$([regex]::Escape(($path -replace '\.DefaultView$')))[/\[]" })) { $a.Value }
                continue
            }
            $list = $a.OwnerElement.SelectSingleNode('ancestor::*[(local-name()="ItemsControl" or local-name()="DataGrid") and @ItemsSource][1]')
            $inRow = $a.OwnerElement.SelectSingleNode('ancestor-or-self::*[local-name()="DataTemplate" or local-name()="DataGridTextColumn"]')
            $keys = if ($inRow) {
                $from = $list.GetAttribute('ItemsSource') -replace '^\{Binding |\}$' -replace '\.DefaultView$'
                # A column is bound by its plain name: a click on its header sorts by the
                # path of the binding, and there is no column called '[Identity]'
                if ($a.OwnerElement.LocalName -eq 'DataGridTextColumn') { "$from[$path]" }
                elseif ($path.StartsWith('[')) { "$from$path" } else { "$from/$path" }
            } elseif ($a.OwnerElement.SelectSingleNode('ancestor::*[local-name()="Style"]')) {
                # A style of a row, used below: Kind of the figures, FullError of the retry queues
                if ($path.StartsWith('[')) { "Queues.Retry$path" } else { "Delivery.Rows/$path" }
            } else { $path }
            if ($script:Members.ContainsKey($keys)) { $script:Members[$keys]++ } else { "$($a.Value) wants $keys" }
        }
        $bad | Should -BeNullOrEmpty
        # Status goes to the status line of the window, States to the icons and the badge
        @($script:Members.Keys | Where-Object { $script:Members[$_] -eq 0 -and $_ -notmatch '^Status$' }) | Should -BeNullOrEmpty -Because 'the tab must show it'
        $script:Members.Count | Should -BeGreaterThan 30
    }
}

Describe 'Columns of the delivery table' {
    It 'the figures of <Member> stand under "<Head>"' -TestCases @(
        @{ Head = 'Last 1 hour'; Member = 'Hour' }, @{ Head = 'Last 24 hours'; Member = 'Day' }
    ) {
        $x = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Dashboard.xaml') -Raw)
        $column = { param($Text) @($x.SelectNodes("//*[local-name()='TextBlock']") | Where-Object { $_.GetAttribute('Text') -eq $Text } | ForEach-Object { $_.GetAttribute('Grid.Column') }) -join ',' }
        & $column $Head | Should -Match '^[12]$'
        & $column "{Binding $Member}" | Should -Be (& $column $Head)
    }
}

Describe 'The real Dashboard tab' -Skip:(-not $script:OnWindows) {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        # Every visible text below an element, with the colour of the text
        $script:Texts = {
            param($Element)
            if ($Element -is [System.Windows.UIElement] -and -not $Element.IsVisible) { return }
            if ($Element -is [System.Windows.Controls.TextBlock] -and $Element.Text) { "$($Element.Text)<$($Element.Foreground.Color)>" }
            for ($i = 0; $i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Element); $i++) {
                & $script:Texts ([System.Windows.Media.VisualTreeHelper]::GetChild($Element, $i))
            }
        }
        $script:Look = { param($Name) $script:App.Window.UpdateLayout(); $script:Seen[$Name] = @(& $script:Texts $script:App.Ui.Dashboard.Body) }
    }

    It 'shows the text before Connect, the figures, and the failure' {
        & $script:Reset
        Initialize-Shell -Settings @{ LastServer = 'EX1' }
        New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        Initialize-DashboardTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        Set-AppConnected -Server 'EX1' -TransportServers @('EX1')
        $script:Seen = @{}
        $script:App.Window.Add_ContentRendered({
            try {
                & $script:Look 'Empty'
                $click = New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)
                $script:App.Ui.Dashboard.BtnRefresh.RaiseEvent($click)
                & $script:Look 'Busy'
                $read = $script:Started[-1]
                & $read.OnComplete (& $script:NewData) $read.State
                & $script:Look 'Data'
                # The part Move-DashboardPage looks for
                $grid = $script:App.Ui.Dashboard.GridRetry
                $script:Seen.Inner = $grid.Template.FindName('DG_ScrollViewer', $grid) -is [System.Windows.Controls.ScrollViewer]
                & $read.OnError 'no answer' $read.State
                & $script:Look 'Failed'
            } catch { $script:Seen.Error = "$_" }
            $script:App.Window.Close()
        })
        Show-ShellWindow
        # A tick may still be posted; a later test that pumps messages would run it
        $script:App.Window.Dispatcher.Invoke([System.Action] {}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $script:Seen.Error | Should -BeNullOrEmpty
        $script:Seen.Inner | Should -BeTrue
        $script:Seen.Empty -replace '<.*' | Should -Be @('Refresh', 'Not connected')
        $script:Seen.Busy -replace '<.*' | Should -Contain 'Refreshing...'
        $data = $script:Seen.Data
        $plain = $data -replace '<.*'
        foreach ($text in 'As of 2026-12-22 10:20:30', 'Scope: EX1', 'ALERTS: CRITICAL', 'Critical: 1, Warning: 1, Check: 1', "Retry queue detected: 'EX1\5'", 'Delivery rate, recipients',
            '1 queue(s), 3 message(s)', 'Retry', 'Retry queues: 1', 'EX1\5', '3', '2026-12-22 12:34:35', '451 4.4.397 no contact', '1: 1 enabled, 0 disabled', '5: 4 enabled, 1 disabled') {
            $plain | Should -Contain $text
        }
        $plain | Should -Not -Contain 'Refreshing...'
        $data | Should -Contain 'ALERTS: CRITICAL<#FFC00000>'
        $data | Should -Contain 'Warning<#FFA65300>'
        @($data | Where-Object { $_ -eq '80.0%<#FFC00000>' }).Count | Should -Be 2
        $plain = $script:Seen.Failed -replace '<.*'
        $plain | Should -Contain 'ALERTS: UNAVAILABLE'
        $plain -match '^No data: not read at \d\d:\d\d:\d\d, see Problems$' | Should -HaveCount 1
        $plain | Should -Not -Contain 'Delivery'
    }
}
