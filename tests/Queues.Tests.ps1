# Queues tab of the WPF window (docs/gui-wpf.md, step 9): its real handlers on stand-ins
# of the controls, the bindings of its XAML, and on Windows the real tab. Tables, texts
# and the operator log entries themselves are tested in QueueTables.Tests.ps1.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
    # Way to start an action, what must be asked and what must run
    $script:QueueActions = @(
        @{ Item = 'BtnRetryQueue'; Verb = 'Retry'; Action = 'RetryQueue' }, @{ Item = 'MnuRetryQueue'; Verb = 'Retry'; Action = 'RetryQueue' }
        @{ Item = 'BtnSuspendQueue'; Verb = 'Suspend'; Action = 'SuspendQueue' }, @{ Item = 'MnuSuspendQueue'; Verb = 'Suspend'; Action = 'SuspendQueue' }
        @{ Item = 'BtnResumeQueue'; Verb = 'Resume'; Action = 'ResumeQueue' }, @{ Item = 'MnuResumeQueue'; Verb = 'Resume'; Action = 'ResumeQueue' }
    )
    $script:MessageActions = @(
        foreach ($at in 'Btn', 'Mnu') {
            foreach ($ndr in $false, $true) {
                @{ Item = "${at}RetryMsg"; Ndr = $ndr; Verb = 'Resume'; Action = 'RetryMessage'; Log = 'RetryMessage'; Danger = $false; Sent = $false }
                @{ Item = "${at}SuspendMsg"; Ndr = $ndr; Verb = 'Suspend'; Action = 'SuspendMessage'; Log = 'SuspendMessage'; Danger = $false; Sent = $false }
                @{ Item = "${at}RemoveMsg"; Ndr = $ndr; Verb = 'Remove'; Action = 'RemoveMessage'; Log = "RemoveMessage(NDR=$ndr)"; Danger = $true; Sent = $ndr }
            }
        }
    )
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell', 'Follow', 'tabs/Queues') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'queues'

    $script:Led = '[{LED=451 4.4.0 no contact};{MSG=};{FQDN=}]'
    # Answers of the three reads, as the job gives them
    $script:NewQueues = {
        param([string[]]$Identity = @('EX1\3', 'EX1\4', 'EX2\7'), [array]$Errors = @())
        $rows = @($Identity | ForEach-Object { [PSCustomObject]@{ Identity = $_; DeliveryType = 'SmartHost'; Status = 'Retry'; MessageCount = 5; NextHopDomain = "hop$($_[-1])"; LastError = $script:Led; NextRetryTime = [datetime]'2026-12-22T10:00:00' } })
        [PSCustomObject]@{ Queues = $rows; Errors = $Errors; Table = ConvertTo-QueueTable $rows }
    }
    $script:NewMessages = {
        param([string]$Queue = 'EX1\3', [int[]]$Number = @(1, 2, 3), [int]$ResultSize = 500)
        $rows = @($Number | ForEach-Object { [PSCustomObject]@{ Identity = "$Queue\$_"; InternetMessageId = "<m$_@x>"; Subject = "Subject $_"; FromAddress = "s$_@x"; Status = 'Ready'; Size = "$_ KB ($($_ * 1024) bytes)"; DateReceived = [datetime]'2026-12-22T09:00:00'; RetryCount = $_; LastError = $script:Led; SourceIP = '10.0.0.1'; SCL = 1 } })
        [PSCustomObject]@{ Count = $rows.Count; ResultSize = $ResultSize; Table = ConvertTo-MessageTable $rows }
    }
    $script:NewErrors = {
        param([int]$Count = 2, [array]$Errors = @())
        $rows = @(for ($i = 1; $i -le $Count; $i++) { [PSCustomObject]@{ Timestamp = ([datetime]'2026-12-22T09:00:00').AddMinutes($i); EventId = 'FAIL'; Sender = 's@x'; Recipients = 'r@x'; MessageSubject = "Error $i"; RecipientStatus = $script:Led; MessageId = "<e$i@x>"; ServerHostname = 'EX1' } })
        [PSCustomObject]@{ Events = $rows; Errors = $Errors; LimitedServers = @(); ResultSize = 1000; Table = ConvertTo-ErrorTable $rows }
    }

    # Asked instead of the message box. WhileOpen is what happens while it is open
    function Confirm-Action {
        param($Text, [switch]$Danger)
        $script:Asked += [PSCustomObject]@{ Text = $Text -replace "`r"; Danger = [bool]$Danger }
        if ($script:WhileOpen) { & $script:WhileOpen }
        $script:Say
    }
    function Get-SavePath { param($DefaultName) $script:SaveName = $DefaultName; $script:SaveTo }
    function Set-ClipboardText { param($Text) $script:Clipboard = $Text }

    # Requests of a slot, and those of actions
    $script:Reads = { param($Slot) , @($script:Started | Where-Object { $_.Request.Slot -eq $Slot }) }
    $script:Acts = { , @($script:Started | Where-Object { -not $_.Request.Slot }) }
    $script:Finish = { param($Job, $Result, [string]$Fail) $state = $Job.State + @{ Stamp = $Job.Stamp }; if ($Fail) { & $Job.OnError $Fail $state } else { & $Job.OnComplete $Result $state } }
    $script:Reply1 = { param($Slot, $Result) & $script:Finish (& $script:Reads $Slot)[-1] $Result }
    $script:Refuse = { param($Slot, $Text) & $script:Finish (& $script:Reads $Slot)[-1] $null $Text }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncExchangeModule -Path $null
    Set-AsyncUi
}

Describe 'Handlers of the Queues tab' {
    BeforeEach {
        & $script:Reset
        $script:Asked = @(); $script:Say = $true; $script:WhileOpen = $null; $script:SaveTo = $null; $script:SaveName = $null; $script:Clipboard = $null
        Mock Import-Xaml { [PSCustomObject]@{} | Add-Member ScriptMethod FindResource { param($k) $k } -PassThru }
        Mock Add-CellTip {}
        Mock Get-XamlElement {
            $ui = @{}
            foreach ($m in [regex]::Matches([System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Queues.xaml')), '<(\w+) x:Name="(\w+)"')) {
                $name = $m.Groups[2].Value
                $ui[$name] = switch ($m.Groups[1].Value) {
                    'DataGrid' { & $script:NewControl $name @{ Name = $name; Items = @(); SelectedItem = $null; SelectedItems = @() } 'SelectionChanged', 'PreviewMouseWheel', 'PreviewMouseRightButtonDown', 'MouseDoubleClick' }
                    'TextBox' { & $script:NewControl $name @{ Text = ''; Focused = $false } 'TextChanged' | Add-Member ScriptMethod Focus { $this.Focused = $true } -PassThru }
                    default { & $script:NewControl $name @{ Text = ''; Tag = ''; Visibility = 'Collapsed'; IsEnabled = $false; IsChecked = $false; DataContext = $null; Content = '' } 'Click', 'SizeChanged' }
                }
            }
            $ui
        }
        Mock Add-ShellTab { $script:App.Tabs.Add($Actions); $script:Ui.Tabs.SelectedIndex = 0; $script:TabTitle = $Title }
        # The real one needs WPF, it has its own test below. Like the real one it reports
        # an empty selection while the table changes
        Mock Set-GridTable {
            $keep = @($Grid.SelectedItems | ForEach-Object { "$($_['RowKey'])" })
            $script:App.FillingGrid = $true
            $Grid.SelectedItem = $null; $Grid.SelectedItems = @()
            if ($script:Handlers["$($Grid.Name).SelectionChanged"]) { & $script:Handlers["$($Grid.Name).SelectionChanged"] }
            $Grid.Items = @(if ($null -ne $Table) { $v = New-Object System.Data.DataView $Table; $v.RowFilter = $Filter; $v })
            $Grid.SelectedItems = @($Grid.Items | Where-Object { $keep -contains "$($_['RowKey'])" })
            $Grid.SelectedItem = if ($Grid.SelectedItems.Count) { $Grid.SelectedItems[0] }
            $script:App.FillingGrid = $false
        }
        Initialize-QueuesTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Queues
        # The operator picks rows by key, in this order
        $script:Pick = {
            param([string]$Grid, [string[]]$Key = @())
            $g = $script:Tab[$Grid]
            $g.SelectedItems = @(foreach ($k in $Key) { $g.Items | Where-Object { $_['RowKey'] -eq $k } })
            $g.SelectedItem = if ($g.SelectedItems.Count) { $g.SelectedItems[0] }
            & $script:Handlers["$Grid.SelectionChanged"]
        }
        $script:Tick = { $script:App.Queues.MessagesDue = if ($script:App.Queues.MessagesDue -eq [datetime]::MaxValue) { [datetime]::MaxValue } else { [datetime]::MinValue }; Invoke-ShellTick }
        $script:Connect = { & $script:Click 'BtnConnect'; & $script:Answer }
        # Connected, three queues, EX1\3 selected with three messages
        $script:Open = {
            & $script:Connect
            & $script:Reply1 'Queues' (& $script:NewQueues)
            & $script:Reply1 'RecentErrors' (& $script:NewErrors)
            & $script:Pick 'GridQueues' 'EX1\3'
            & $script:Tick
            & $script:Reply1 'Messages' (& $script:NewMessages)
        }
        $script:Head = { param($Name) $v = $script:Tab["Head$Name"].DataContext; "$($v.Title)|$($v.Info)|$($v.Level)|$(& $script:Told 'Queues' $(if ($Name -eq 'Errors') { 'Recent errors' } else { $Name }) $v.Empty)" }
        $script:Keys = { param($Grid) @($script:Tab[$Grid].Items | ForEach-Object { $_['RowKey'] }) -join ' ' }
        $script:Enabled = { param([string]$Of) @('Btn', 'Mnu' | ForEach-Object { foreach ($v in 'Retry', 'Suspend', $(if ($Of -eq 'Queue') { 'Resume' } else { 'Remove' })) { $script:Tab["$_$v$Of"].IsEnabled } }) + $script:Tab["MnuCopy$Of"].IsEnabled | Select-Object -Unique }
    }

    Context 'Reads' {
        It 'before Connect: texts, no rows, no button, and nobody is asked' {
            $script:TabTitle | Should -Be 'Queues'
            & $script:Head 'Queues' | Should -Be 'Queues|Not connected||'
            & $script:Head 'Errors' | Should -Be 'Recent errors|Not connected||'
            & $script:Head 'Messages' | Should -Be 'Messages|Select a queue||'
            & $script:Enabled 'Queue' | Should -Be $false
            & $script:Enabled 'Msg' | Should -Be $false
            & $script:Click 'BtnRefresh'; & $script:Click 'BtnRefreshErrors'; $null = & $script:Press 'F5'
            $script:App.NextRefresh = [datetime]::MinValue; Invoke-ShellTick
            $script:Started.Count | Should -Be 0
        }

        It 'Connect reads queues and errors with the scope, the answers fill the tab' {
            & $script:Connect
            & $script:Head 'Queues' | Should -Be 'Queues|No data from EX1 yet||'
            "$($script:Tab.LblQueuesBusy.Visibility) $($script:Tab.LblErrorsBusy.Visibility)" | Should -Be 'Visible Visible'
            foreach ($slot in 'Queues', 'RecentErrors') {
                (& $script:Reads $slot).Count | Should -Be 1
                $p = (& $script:Reads $slot)[0].Request.Parameters
                $p.Server | Should -Be @('EX1', 'EX2')
            }
            & $script:Reply1 'Queues' (& $script:NewQueues)
            & $script:Reply1 'RecentErrors' (& $script:NewErrors)
            & $script:Keys 'GridQueues' | Should -Be 'EX1\3 EX1\4 EX2\7'
            & $script:Head 'Queues' | Should -Match '^Queues \(3\)\|As of \d\d:\d\d:\d\d\|\|$'
            & $script:Head 'Errors' | Should -Match '^Recent errors \(2\)\|FAIL: 2 \| DEFER: 0 \| DSN: 0 \| As of \d\d:\d\d:\d\d\|\|$'
            "$($script:Tab.LblQueuesBusy.Visibility) $($script:Tab.LblErrorsBusy.Visibility)" | Should -Be 'Collapsed Collapsed'
            (& $script:Reads 'Messages').Count | Should -Be 0
        }

        It 'a silent server is named over the rows of the others' {
            & $script:Connect
            & $script:Reply1 'Queues' (& $script:NewQueues -Errors @('EX2: silent'))
            & $script:Reply1 'RecentErrors' (& $script:NewErrors -Errors @('EX2: silent'))
            & $script:Head 'Queues' | Should -Match '^Queues \(3\)\|As of \S+\|\|Incomplete EX2: silent$'
            & $script:Head 'Errors' | Should -Match '^Recent errors \(2\)\|FAIL: 2 \| DEFER: 0 \| DSN: 0 \| As of \S+\|\|Incomplete EX2: silent$'
            $script:Ui.LblStatus.Text | Should -Be 'Errors: 2 loaded, 1 problem'
        }

        It 'the status line counts the problems of the table that was read, not of the tab' {
            & $script:Connect
            & $script:Reply1 'Queues' (& $script:NewQueues -Errors @('EX1: slow', 'EX2: silent'))
            $script:Ui.LblStatus.Text | Should -Be 'Queues: 3 loaded, 2 problems'
            & $script:Reply1 'RecentErrors' (& $script:NewErrors -Errors @('EX2: denied'))
            $script:Ui.LblStatus.Text | Should -Be 'Errors: 2 loaded, 1 problem'
            & $script:Click 'BtnRefresh'
            & $script:Reply1 'Queues' (& $script:NewQueues)
            $script:Ui.LblStatus.Text | Should -Be 'Queues: 3 loaded'
            & $script:Click 'BtnRefresh'
            & $script:Refuse 'Queues' 'lost'
            $script:Ui.LblStatus.Text | Should -Match '^Queues not read at .*, 1 problem$'
        }

        It '<Way> reads <Slots> again' -TestCases @(
            @{ Way = 'Refresh'; Slots = 'Queues Messages' }, @{ Way = 'F5'; Slots = 'Queues Messages RecentErrors' }
            @{ Way = 'auto-refresh'; Slots = 'Queues Messages RecentErrors' }, @{ Way = 'Refresh Errors'; Slots = 'RecentErrors' }
        ) {
            & $script:Open
            $script:Started = @()
            switch ($Way) {
                'Refresh' { & $script:Click 'BtnRefresh' }
                'Refresh Errors' { & $script:Click 'BtnRefreshErrors' }
                'F5' { $null = & $script:Press 'F5' }
                'auto-refresh' { $script:App.NextRefresh = [datetime]::MinValue; Invoke-ShellTick }
            }
            @($script:Started | ForEach-Object { $_.Request.Slot }) -join ' ' | Should -Be $Slots
        }

        It 'the filter hides rows and counts them, Ctrl+F goes there, Escape empties it' {
            & $script:Open
            $script:Tab.TxtFilter.Text = 'HOP7'
            & $script:Handlers['TxtFilter.TextChanged']
            & $script:Keys 'GridQueues' | Should -Be 'EX2\7'
            & $script:Head 'Queues' | Should -Match '^Queues \(1 of 3\)'
            # The filter as it is when the answer comes
            & $script:Click 'BtnRefresh'
            & $script:Reply1 'Queues' (& $script:NewQueues)
            & $script:Keys 'GridQueues' | Should -Be 'EX2\7'
            $null = & $script:Press 'F' 'Control'
            $script:Tab.TxtFilter.Focused | Should -BeTrue
            $null = & $script:Press 'Escape'
            $script:Tab.TxtFilter.Text | Should -Be ''
        }

        It 'a failed read of the queues leaves neither queues nor messages' {
            & $script:Open
            & $script:Click 'BtnRefresh'
            & $script:Refuse 'Queues' 'no answer'
            "$(& $script:Keys 'GridQueues')$(& $script:Keys 'GridMessages')" | Should -Be ''
            & $script:Head 'Queues' | Should -Match '^Queues\|\|\|!Failed EX1: no answer \(last good read \S+\)$'
            & $script:Head 'Messages' | Should -Be 'Messages|Select a queue||'
            & $script:Enabled 'Queue' | Should -Be $false
            & $script:Enabled 'Msg' | Should -Be $false
            $script:App.Queues.Rows.Count | Should -Be 0
        }

        It 'a failed read of the errors shows no zero counts' {
            & $script:Open
            & $script:Click 'BtnRefreshErrors'
            & $script:Refuse 'RecentErrors' 'no answer'
            & $script:Keys 'GridErrors' | Should -Be ''
            & $script:Head 'Errors' | Should -Match '^Recent errors\|\|\|!Failed EX1: no answer$'
            $script:App.Queues.Events.Count | Should -Be 0
        }

        It 'no answer, and a job that cannot start, are failures too' {
            & $script:Open
            foreach ($slot in 'Queues', 'RecentErrors') { $null = & $script:Press 'F5'; & $script:Reply1 $slot $null }
            & $script:Head 'Queues' | Should -Match '!Failed EX1: '
            & $script:Head 'Errors' | Should -Match '!Failed EX1: '
            & $script:Open
            $script:StartFails = 'no runspace'
            $null = & $script:Press 'F5'
            & $script:Head 'Queues' | Should -Match '!Failed EX1: no runspace'
            & $script:Head 'Errors' | Should -Match '!Failed EX1: no runspace'
            "$($script:Tab.LblQueuesBusy.Visibility) $($script:Tab.LblErrorsBusy.Visibility)" | Should -Be 'Collapsed Collapsed'
        }

        It 'a read that cannot start leaves the mark of the one that still runs' {
            & $script:Open
            $marks = { "$($script:Tab.LblQueuesBusy.Visibility) $($script:Tab.LblMessagesBusy.Visibility) $($script:Tab.LblErrorsBusy.Visibility)" }
            $null = & $script:Press 'F5'
            & $marks | Should -Be 'Visible Visible Visible'
            $script:StartFails = 'no runspace'
            # Alone: with F5 the failed read of the queues takes the selection, and with it the messages
            Update-QueueMessages
            & $script:Head 'Messages' | Should -Match '!Failed EX1: no runspace'
            & $marks | Should -Be 'Visible Visible Visible'
            $null = & $script:Press 'F5'
            & $marks | Should -Be 'Visible Collapsed Visible'
            foreach ($slot in 'Queues', 'RecentErrors') { & $script:Refuse $slot 'down' }
            & $marks | Should -Be 'Collapsed Collapsed Collapsed'
        }

        It 'Disconnect and another server take everything away, the last action too' {
            & $script:Open
            & $script:Click 'BtnRetryQueue'
            & $script:Finish (& $script:Acts)[-1] @([PSCustomObject]@{ Success = $true })
            $script:Tab.BoxAction.Visibility | Should -Be 'Visible'
            & $script:Click 'BtnDisconnect'
            "$(& $script:Keys 'GridQueues')$(& $script:Keys 'GridMessages')$(& $script:Keys 'GridErrors')" | Should -Be ''
            & $script:Head 'Queues' | Should -Be 'Queues|Disconnected||'
            & $script:Head 'Errors' | Should -Be 'Recent errors|Disconnected||'
            "$($script:Tab.BoxAction.Visibility)|$($script:App.Queues.Rows.Count)|$($script:App.Queues.Events.Count)|$($script:App.Queues.MessagesQueue)" | Should -Be 'Collapsed|0|0|'
            & $script:Open
            $script:Ui.CmbServer.Text = 'EX7'
            & $script:Connect
            "$(& $script:Keys 'GridQueues')$(& $script:Keys 'GridMessages')$(& $script:Keys 'GridErrors')" | Should -Be ''
            & $script:Head 'Queues' | Should -Be 'Queues|No data from EX7 yet||'
        }
    }

    Context 'Messages of the selected queue' {
        It 'a selected queue is read after a moment, under its name' {
            & $script:Connect
            & $script:Reply1 'Queues' (& $script:NewQueues)
            & $script:Pick 'GridQueues' 'EX1\4'
            & $script:Head 'Messages' | Should -Be 'Messages in EX1\4|Reading...||'
            Invoke-ShellTick
            (& $script:Reads 'Messages').Count | Should -Be 0
            & $script:Tick
            (& $script:Reads 'Messages').Count | Should -Be 1
            (& $script:Reads 'Messages')[0].Request.Parameters.Identity | Should -Be 'EX1\4'
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\4')
            & $script:Keys 'GridMessages' | Should -Be 'EX1\4\1 EX1\4\2 EX1\4\3'
            & $script:Head 'Messages' | Should -Match '^Messages in EX1\\4 \(3\)\|As of '
            Invoke-ShellTick
            (& $script:Reads 'Messages').Count | Should -Be 1
        }

        It 'says how many messages are selected, and Reading only once' {
            & $script:Connect
            & $script:Reply1 'Queues' (& $script:NewQueues)
            & $script:Pick 'GridQueues' 'EX1\4'
            & $script:Tick
            $script:Tab.LblMessagesBusy.Visibility | Should -Be 'Collapsed'
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\4')
            $script:Tab.LblPicked.Text | Should -Be ''
            & $script:Pick 'GridMessages' 'EX1\4\1', 'EX1\4\3'
            $script:Tab.LblPicked.Text | Should -Be '2 selected'
            & $script:Click 'BtnRefresh'
            & $script:Reply1 'Queues' (& $script:NewQueues)
            $script:Tab.LblMessagesBusy.Visibility | Should -Be 'Visible'
            & $script:Pick 'GridQueues' 'EX2\7'
            $script:Tab.LblPicked.Text | Should -Be ''
        }

        It 'another queue takes the messages away at once, and an answer on its way is out of date' {
            & $script:Open
            & $script:Click 'BtnRefresh'
            $number = $script:AppState.Requests['Messages']
            & $script:Pick 'GridQueues' 'EX2\7'
            & $script:Keys 'GridMessages' | Should -Be ''
            & $script:Head 'Messages' | Should -Be 'Messages in EX2\7|Reading...||'
            $script:AppState.Requests['Messages'] | Should -BeGreaterThan $number
            & $script:Enabled 'Msg' | Should -Be $false
        }

        It 'a refresh keeps the selected queue and messages; what is gone is not selected' {
            & $script:Open
            & $script:Pick 'GridMessages' 'EX1\3\1', 'EX1\3\2'
            & $script:Click 'BtnRefresh'
            & $script:Reply1 'Queues' (& $script:NewQueues 'EX1\3', 'EX1\9')
            $script:Tab.GridQueues.SelectedItem['Identity'] | Should -Be 'EX1\3'
            & $script:Keys 'GridMessages' | Should -Be 'EX1\3\1 EX1\3\2 EX1\3\3'
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\3' 2, 3, 4)
            @($script:Tab.GridMessages.SelectedItems | ForEach-Object { $_['Identity'] }) | Should -Be @('EX1\3\2')
            & $script:Enabled 'Msg' | Should -Be $true
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\3' 4)
            & $script:Enabled 'Msg' | Should -Be $false
            & $script:Reply1 'Queues' (& $script:NewQueues 'EX1\9')
            $script:Tab.GridQueues.SelectedItem | Should -BeNullOrEmpty
            & $script:Enabled 'Queue' | Should -Be $false
            & $script:Head 'Messages' | Should -Be 'Messages|Select a queue||'
            & $script:Keys 'GridMessages' | Should -Be ''
        }

        It 'a full page says that there may be more' {
            & $script:Open
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\3' 1, 2, 3 3)
            & $script:Head 'Messages' | Should -Match '^Messages in EX1\\3 \(3\)\|As of \S+\|\|Limit EX1: Only the first 3 messages of the queue were read, there may be more$'
        }

        It 'a failed read keeps the name of the queue and no rows' {
            & $script:Open
            & $script:Click 'BtnRefresh'
            & $script:Refuse 'Messages' 'no answer'
            & $script:Keys 'GridMessages' | Should -Be ''
            & $script:Head 'Messages' | Should -Match '^Messages in EX1\\3\|\|\|!Failed EX1: no answer$'
        }

        It 'a failed read is told of the server of the queue, not of the connected one' {
            & $script:Connect
            & $script:Reply1 'Queues' (& $script:NewQueues)
            & $script:Pick 'GridQueues' 'EX2\7'
            & $script:Tick
            & $script:Refuse 'Messages' 'no answer'
            & $script:Head 'Messages' | Should -Match '!Failed EX2: no answer$'
        }
    }

    Context 'Buttons and menus' {
        It 'follow the selection' {
            & $script:Open
            & $script:Enabled 'Queue' | Should -Be $true
            & $script:Enabled 'Msg' | Should -Be $false
            & $script:Pick 'GridMessages' 'EX1\3\2'
            & $script:Enabled 'Msg' | Should -Be $true
            & $script:Pick 'GridMessages'
            & $script:Enabled 'Msg' | Should -Be $false
            & $script:Pick 'GridQueues'
            & $script:Enabled 'Queue' | Should -Be $false
        }

        It 'a right click selects the row under the mouse, inside a selection it stays' {
            $row = [PSCustomObject]@{ IsSelected = $false }
            Mock Get-GridRowAt { $row }
            $grid = [PSCustomObject]@{ Cleared = 0 } | Add-Member ScriptMethod UnselectAll { $this.Cleared++ } -PassThru
            foreach ($i in 1, 2) { & $script:Handlers['GridMessages.PreviewMouseRightButtonDown'] $grid ([PSCustomObject]@{ OriginalSource = 'cell' }) }
            "$($grid.Cleared) $($row.IsSelected)" | Should -Be '1 True'
        }

        It 'copy takes the identity of the queue and the Message-ID of the messages' {
            & $script:Open
            & $script:Click 'MnuCopyQueue'
            $script:Clipboard | Should -Be 'EX1\3'
            & $script:Pick 'GridMessages' 'EX1\3\3', 'EX1\3\1'
            & $script:Click 'MnuCopyMsg'
            $script:Clipboard | Should -Be "<m1@x>`r`n<m3@x>"
            $script:Ui.LblStatus.Text | Should -Be 'Copied: <m1@x> and 1 more'
        }

        It 'Export writes the errors and Ctrl+E the queues, with the whole error text' {
            $script:SaveTo = Join-Path $TestDrive 'out.csv'
            & $script:Click 'BtnExportErrors'
            $script:Boxes | Should -Be @('|Export|No data to export.')
            & $script:Open
            & $script:Click 'BtnExportErrors'
            $rows = @(Import-Csv $script:SaveTo)
            "$($script:SaveName) $($rows.Count) $($rows[0].RecipientStatus)" | Should -Be "errors 2 $script:Led"
            $null = & $script:Press 'E' 'Control'
            $rows = @(Import-Csv $script:SaveTo)
            "$($script:SaveName) $($rows.Count) $($rows[0].Identity) $($rows[0].LastError)" | Should -Be "queues 3 EX1\3 $script:Led"
        }

        It 'the wheel over <Grid> moves the page' -TestCases @(@{ Grid = 'GridQueues' }, @{ Grid = 'GridMessages' }, @{ Grid = 'GridErrors' }) {
            $script:Tab.Page = [PSCustomObject]@{ VerticalOffset = 100 } | Add-Member ScriptMethod ScrollToVerticalOffset { param($y) $this.VerticalOffset = $y } -PassThru
            Mock Get-GridScroll { [PSCustomObject]@{ ScrollableHeight = 0 } }
            $wheel = [PSCustomObject]@{ Delta = 120; Handled = $false }
            & $script:Handlers["$Grid.PreviewMouseWheel"] 'grid' $wheel
            "$($script:Tab.Page.VerticalOffset) $($wheel.Handled)" | Should -Be '52 True'
        }
    }

    Context 'Jump to Message Tracking' {
        BeforeEach {
            # The tab itself has its own tests (Tracking.Tests.ps1)
            $script:Tracked = @()
            function script:Show-TrackedMessage { param($MessageId, $Time) $script:Tracked += "$MessageId $(([datetime]$Time).ToString('MM-dd HH:mm'))" }
            Mock Invoke-ShellLater { $script:Later += 1; & $Code $Argument }
            $script:Later = 0
            $script:DoubleClick = { param($Row, $Button = 'Left') Mock Get-GridRowAt { $Source }; & $script:Handlers['GridErrors.MouseDoubleClick'] $script:Tab.GridErrors ([PSCustomObject]@{ ChangedButton = $Button; OriginalSource = $(if ($Row) { [PSCustomObject]@{ Item = $Row } }) }) }
        }

        It 'the menu tracks the one selected message from the time it was received' {
            & $script:Open
            $script:Tab.MnuTrackMsg.IsEnabled | Should -BeFalse
            & $script:Click 'MnuTrackMsg'
            $script:Tracked.Count | Should -Be 0
            & $script:Pick 'GridMessages' 'EX1\3\2'
            $script:Tab.MnuTrackMsg.IsEnabled | Should -BeTrue
            & $script:Click 'MnuTrackMsg'
            $script:Tracked | Should -Be '<m2@x> 12-22 09:00'
            & $script:Pick 'GridMessages' 'EX1\3\2', 'EX1\3\3'
            $script:Tab.MnuTrackMsg.IsEnabled | Should -BeFalse
            & $script:Pick 'GridMessages' 'EX1\3\2'
            $script:Tab.GridMessages.SelectedItem['MessageId'] = ''
            & $script:Handlers['GridMessages.SelectionChanged']
            $script:Tab.MnuTrackMsg.IsEnabled | Should -BeFalse
        }

        It 'a double click on an error tracks the message of the row under the mouse' {
            & $script:Open
            $row = $script:Tab.GridErrors.Items[1]
            & $script:DoubleClick $row
            $script:Tracked | Should -Be '<e2@x> 12-22 09:02'
            # Within the click the grid would take the focus and with it this tab back
            $script:Later | Should -Be 1
            & $script:DoubleClick $row 'Right'
            # On a header or below the last row
            & $script:DoubleClick $null
            $script:Tracked.Count | Should -Be 1
            $row['MessageId'] = ''
            & $script:DoubleClick $row
            $script:Tracked.Count | Should -Be 1
            $script:Ui.LblStatus.Text | Should -Match 'no Message-ID'
        }
    }

    Context 'Actions' {
        It '<Item>: asks for <Verb> of the selected queue and runs <Action> on it' -TestCases $script:QueueActions {
            & $script:Open
            & $script:Pick 'GridQueues' 'EX2\7'
            & $script:Click $Item
            $script:Asked.Count | Should -Be 1
            $script:Asked[0].Text | Should -Match "^$Verb queue 'EX2\\7'\?\n\nServer: EX2\nQueue: EX2\\7\nConnected to: EX1\nNext hop: hop7\n"
            $script:Asked[0].Text | Should -Match 'At the last read at \d\d:\d\d:\d\d: Retry, 5 message'
            $script:Asked[0].Danger | Should -BeFalse
            (& $script:Acts).Count | Should -Be 1
            $p = (& $script:Acts)[0].Request.Parameters
            "$($p.Action) $($p.Identity)" | Should -Be "$Action EX2\7"
            & $script:Finish (& $script:Acts)[0] @([PSCustomObject]@{ Success = $true })
            $script:OpLog[-1] | Should -Be "$Action|EX2\7|OK"
        }

        It '<Item> with the NDR box <Ndr>: asks for <Verb> of the selected messages and runs <Log>' -TestCases $script:MessageActions {
            & $script:Open
            # Clicked from the bottom up, listed as the table does
            & $script:Pick 'GridMessages' 'EX1\3\3', 'EX1\3\1'
            $script:Tab.ChkNdr.IsChecked = $Ndr
            & $script:Click $Item
            $script:Asked.Count | Should -Be 1
            $text = $script:Asked[0].Text
            $text | Should -Match "^$Verb 2 message\(s\).*\?\n\nServer: EX1\nQueue: EX1\\3\nConnected to: EX1\n"
            $text | Should -Match 'EX1\\3\\1.*s1@x.*Subject 1.*\n(.*\n)*.*EX1\\3\\3.*s3@x.*Subject 3'
            $text | Should -Not -Match 'EX1\\3\\2'
            if ($Action -eq 'RemoveMessage') { $text | Should -Match $(if ($Ndr) { 'NDR: yes, the senders are told' } else { 'NDR: no, the senders are not told' }) } else { $text | Should -Not -Match 'NDR' }
            $script:Asked[0].Danger | Should -Be $Danger
            (& $script:Acts).Count | Should -Be 1
            $p = (& $script:Acts)[0].Request.Parameters
            "$($p.Action) $($p.MessageIds -join ' ')" | Should -Be "$Action EX1\3\1 EX1\3\3"
            if ($Action -eq 'RemoveMessage') { $p.WithNDR | Should -Be $Sent }
            & $script:Finish (& $script:Acts)[0] @('EX1\3\1', 'EX1\3\3' | ForEach-Object { [PSCustomObject]@{ Identity = $_; Success = $true; Error = $null } })
            $script:OpLog[-2, -1] | Should -Be @("$Log|EX1\3\1|OK", "$Log|EX1\3\3|OK")
        }

        It 'the answer No runs nothing' {
            & $script:Open
            & $script:Pick 'GridMessages' 'EX1\3\1'
            $script:Say = $false
            foreach ($name in 'BtnRetryQueue', 'BtnSuspendQueue', 'BtnResumeQueue', 'BtnRetryMsg', 'BtnSuspendMsg', 'BtnRemoveMsg') { & $script:Click $name }
            $script:Asked.Count | Should -Be 6
            (& $script:Acts).Count | Should -Be 0
            $script:Boxes.Count | Should -Be 0
        }

        It 'nothing selected: nothing is asked' {
            & $script:Connect
            & $script:Click 'BtnRetryQueue'
            $script:Ui.LblStatus.Text | Should -Be 'Retry queue: select a queue first'
            & $script:Click 'BtnRemoveMsg'
            $script:Ui.LblStatus.Text | Should -Be 'Remove messages: select messages first'
            & $script:Click 'BtnRetryMsg'
            $script:Ui.LblStatus.Text | Should -Be 'Resume messages: select messages first'
            "$($script:Asked.Count) $((& $script:Acts).Count)" | Should -Be '0 0'
        }

        It 'another selection, NDR, scope and rows while the question is open change nothing' {
            & $script:Open
            & $script:Pick 'GridMessages' 'EX1\3\1', 'EX1\3\2'
            $script:Tab.ChkNdr.IsChecked = $true
            $script:WhileOpen = {
                $script:Tab.ChkNdr.IsChecked = $false
                $script:Ui.CmbScope.SelectedItem = 'EX2'
                & $script:Click 'BtnRefresh'
                & $script:Reply1 'Queues' (& $script:NewQueues 'EX2\7', 'EX2\8')
                & $script:Pick 'GridQueues' 'EX2\8'
                & $script:Tick
                & $script:Reply1 'Messages' (& $script:NewMessages 'EX2\8')
                & $script:Pick 'GridMessages' 'EX2\8\3'
            }
            & $script:Click 'BtnRemoveMsg'
            $p = (& $script:Acts)[0].Request.Parameters
            "$($p.Action) $($p.MessageIds -join ' ') $($p.WithNDR)" | Should -Be 'RemoveMessage EX1\3\1 EX1\3\2 True'

            $script:WhileOpen = { & $script:Pick 'GridQueues' 'EX2\7' }
            & $script:Click 'BtnSuspendQueue'
            (& $script:Acts)[1].Request.Parameters.Identity | Should -Be 'EX2\8'
        }

        It '<What> while the question is open: the action does not run, the window says so' -TestCases @(
            @{ What = 'Disconnect'; Do = { & $script:Click 'BtnDisconnect' } }
            @{ What = 'another server'; Do = { $script:Ui.CmbServer.Text = 'EX7'; & $script:Connect } }
            @{ What = 'the same server again'; Do = { & $script:Connect } }
        ) {
            foreach ($name in 'BtnSuspendQueue', 'BtnRemoveMsg') {
                $script:Ui.CmbServer.Text = 'EX1'
                $script:WhileOpen = $null
                & $script:Open
                & $script:Pick 'GridMessages' 'EX1\3\1'
                $script:WhileOpen = $Do
                $script:Boxes = @()
                & $script:Click $name
                (& $script:Acts).Count | Should -Be 0
                $script:Boxes.Count | Should -Be 1
                $script:Boxes[0] | Should -Match '^Warning\|Connection changed\|.* not done: '
            }
        }

        It '<Outcome>: stays on the tab in its colour, is logged, and the tab is read again' -TestCases @(
            @{ Outcome = 'done'; Result = @(@{ Identity = 'EX1\3\1'; Success = $true }, @{ Identity = 'EX1\3\2'; Success = $true }); Fail = ''; Level = 'Ok'; Text = 'ResumeMessage: 2 resumed'; Log = 'OK', 'OK' }
            @{ Outcome = 'one was not suspended'; Result = @(@{ Identity = 'EX1\3\1'; Success = $true }, @{ Identity = 'EX1\3\2'; Success = $false; Skipped = $true; Status = 'Retry'; Error = 'not suspended (status Retry), left as it was' }); Fail = ''; Level = 'Warning'; Text = 'ResumeMessage: 1 resumed, 1 not suspended and left as they were. To try now what waits in the queue use Retry Queue'; Log = 'OK', 'SKIPPED: not suspended (status Retry), left as it was' }
            @{ Outcome = 'a part failed'; Result = @(@{ Identity = 'EX1\3\1'; Success = $true }, @{ Identity = 'EX1\3\2'; Success = $false; Error = 'gone' }); Fail = ''; Level = 'Error'; Text = 'ResumeMessage: 1 resumed, 1 failed - gone'; Log = 'OK', 'FAILED: gone' }
            @{ Outcome = 'the job failed'; Result = @(); Fail = 'lost'; Level = 'Error'; Text = 'ResumeMessage: job failed, outcome unknown for 2 message(s), refresh the queue - lost'; Log = 'UNKNOWN, the job failed: lost', 'UNKNOWN, the job failed: lost' }
        ) {
            & $script:Open
            & $script:Pick 'GridMessages' 'EX1\3\1', 'EX1\3\2'
            & $script:Click 'BtnRetryMsg'
            $act = (& $script:Acts)[0]
            "$($act.Request.Name)|$($script:Tab.LblAction.Text)" | Should -Match '^ResumeMessages \(2\)\|\d\d:\d\d:\d\d Resume 2 message\(s\): running\.\.\.$'
            $script:Started = @()
            & $script:Finish $act @($Result | ForEach-Object { [PSCustomObject]$_ }) $Fail
            $script:Tab.LblAction.Text | Should -Match "^\d\d:\d\d:\d\d $([regex]::Escape($Text))$"
            "$($script:Tab.LblAction.Tag) $($script:Tab.BoxAction.Visibility)" | Should -Be "$Level Visible"
            $script:Ui.LblStatus.Text | Should -Be $Text
            @($script:OpLog | Where-Object { $_ -like 'RetryMessage*' }) | Should -Be @("RetryMessage|EX1\3\1|$($Log[0])", "RetryMessage|EX1\3\2|$($Log[1])")
            @($script:Started | ForEach-Object { $_.Request.Slot }) | Should -Be @('Queues', 'Messages')
            # The reads that follow leave it alone
            & $script:Reply1 'Queues' (& $script:NewQueues)
            $script:Tab.LblAction.Text | Should -Match $([regex]::Escape($Text))
        }

        It 'a queue action that was skipped is a warning, one that failed an error' {
            & $script:Open
            & $script:Click 'BtnRetryQueue'
            & $script:Finish (& $script:Acts)[0] @([PSCustomObject]@{ Success = $false; Skipped = $true; Error = 'it is Suspended' })
            "$($script:Tab.LblAction.Tag) $($script:OpLog[-1])" | Should -Be 'Warning RetryQueue|EX1\3|SKIPPED: it is Suspended'
            & $script:Click 'BtnRetryQueue'
            & $script:Finish (& $script:Acts)[1] $null 'denied'
            "$($script:Tab.LblAction.Tag) $($script:OpLog[-1])" | Should -Be 'Error RetryQueue|EX1\3|FAILED: denied'
        }

        It 'an outcome for the earlier server is logged, but not shown on the tab of the new one' {
            & $script:Open
            & $script:Click 'BtnSuspendQueue'
            $act = (& $script:Acts)[0]
            $script:Ui.CmbServer.Text = 'EX7'
            & $script:Connect
            $script:Started = @()
            & $script:Finish $act @([PSCustomObject]@{ Success = $true })
            $script:OpLog[-1] | Should -Be 'SuspendQueue|EX1\3|OK'
            $script:Tab.BoxAction.Visibility | Should -Be 'Collapsed'
            $script:Started.Count | Should -Be 0
            $script:Ui.LblStatus.Text | Should -Match "SuspendQueue 'EX1\\3': done"
        }

        It 'after a reconnect to the same server the outcome is shown and the tab is read again' {
            & $script:Open
            & $script:Click 'BtnSuspendQueue'
            $act = (& $script:Acts)[0]
            $script:Ui.CmbServer.Text = 'EX1'
            & $script:Connect
            $script:Started = @()
            & $script:Finish $act @([PSCustomObject]@{ Success = $true })
            $script:OpLog[-1] | Should -Be 'SuspendQueue|EX1\3|OK'
            $script:Tab.LblAction.Text | Should -Match "SuspendQueue 'EX1\\3': done"
            @($script:Started | ForEach-Object { $_.Request.Slot }) | Should -Contain 'Queues'
        }

        It 'an outcome for the earlier server that is not good is said in a box' {
            & $script:Open
            & $script:Click 'BtnSuspendQueue'
            $act = (& $script:Acts)[0]
            $script:Ui.CmbServer.Text = 'EX7'
            & $script:Connect
            & $script:Finish $act $null 'denied'
            $script:OpLog[-1] | Should -Be 'SuspendQueue|EX1\3|FAILED: denied'
            $script:Boxes.Count | Should -Be 1
            $script:Boxes[0] | Should -Match 'Action on the earlier server\|On EX1: SuspendQueue error: denied'
        }

        It 'while an action runs the tab says so, in place of the outcome of the one before' {
            & $script:Open
            & $script:Click 'BtnRetryQueue'
            & $script:Finish (& $script:Acts)[0] @([PSCustomObject]@{ Success = $true })
            $script:Tab.LblAction.Tag | Should -Be 'Ok'
            & $script:Pick 'GridMessages' 'EX1\3\1', 'EX1\3\2'
            & $script:Click 'BtnRemoveMsg'
            $script:Tab.LblAction.Text | Should -Match '^\d\d:\d\d:\d\d Remove 2 message\(s\): running\.\.\.$'
            "$($script:Tab.LblAction.Tag)|$($script:Tab.BoxAction.Visibility)" | Should -Be '|Visible'
        }

        It 'a job that cannot start is said on the tab' {
            & $script:Open
            $script:StartFails = 'no runspace'
            & $script:Click 'BtnSuspendQueue'
            $script:Tab.LblAction.Text | Should -Match "Suspend queue 'EX1\\3' not started: no runspace"
            $script:Tab.LblAction.Tag | Should -Be 'Error'
        }
    }

    Context 'Layout' {
        It 'keeps the shares of the settings, without the heights of a tab nobody opened' {
            $settings = @{}
            Invoke-ShellTab -Action Save -Argument $settings
            "$($settings.WpfQueues.QueuesShare) $($settings.WpfQueues.ErrorsRatio) $($settings.WpfQueues.ErrorsShown)" | Should -Be '0.5 0.5 True'
            & $script:Reset @{ WpfQueues = @{ QueuesShare = 0.3; ErrorsRatio = 'x'; ErrorsShown = $false } }
            Initialize-QueuesTab -XamlRoot 'x'
            Invoke-ShellTab -Action Save -Argument $settings
            "$($settings.WpfQueues.QueuesShare) $($settings.WpfQueues.ErrorsRatio) $($settings.WpfQueues.ErrorsShown)" | Should -Be '0.3 0.5 False'
        }

        It 'the panels stay a pixel below the page of <Page>, and scroll only when three rows do not fit' -TestCases @(@{ Page = 570.4; Want = 569 }, @{ Page = 900; Want = 899 }, @{ Page = 400; Want = 410 }) {
            $keep = $script:App.Ui.Queues, $script:App.Queues
            try {
                $row = { [PSCustomObject]@{ MinHeight = 0; ActualHeight = 40 } }
                $script:App.Ui.Queues = [PSCustomObject]@{ Page = [PSCustomObject]@{ ActualHeight = $Page }; Panels = [PSCustomObject]@{ Height = 0 }
                    HeadQueues = & $row; HeadMessages = & $row; HeadErrors = & $row; RowQueues = & $row; RowMessages = & $row; RowErrors = & $row }
                $script:App.Queues = @{ Placed = $true; ErrorsShown = $false }
                Set-QueuesHeight
                $script:App.Ui.Queues.Panels.Height | Should -Be $Want
            } finally { $script:App.Ui.Queues, $script:App.Queues = $keep }
        }
    }
}

Describe 'Queues.xaml' {
    BeforeAll {
        $script:Xml = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Queues.xaml') -Raw)
    }

    It 'the columns of <Grid> are those of its table, bound so that a header click can sort' -TestCases @(@{ Grid = 'GridQueues' }, @{ Grid = 'GridMessages' }, @{ Grid = 'GridErrors' }) {
        $read = switch ($Grid) { 'GridQueues' { & $script:NewQueues } 'GridMessages' { & $script:NewMessages } 'GridErrors' { & $script:NewErrors } }
        $names = @($read.Table.Columns | ForEach-Object { $_.ColumnName })
        $columns = @($script:Xml.SelectNodes("//*[local-name()='DataGrid' and @*[local-name()='Name']='$Grid']//*[local-name()='DataGridTextColumn']"))
        $columns.Count | Should -BeGreaterThan 5
        foreach ($c in $columns) {
            $c.GetAttribute('Binding') | Should -Match '^\{Binding (\w+)[,}]'
            $null = $c.GetAttribute('Binding') -match '^\{Binding (\w+)[,}]'
            $names | Should -Contain $Matches[1]
            if ($c.GetAttribute('SortMemberPath')) { $names | Should -Contain $c.GetAttribute('SortMemberPath') }
            # What the tooltip of this column shows
            $tip = switch -Regex ($c.GetAttribute('ElementStyle')) { 'CellError' { 'FullError' } 'CellRow' { 'RowTip' } }
            if ($tip) { $names | Should -Contain $tip }
            if ($c.GetAttribute('CellStyle')) { $names | Should -Contain 'RowLevel' }
        }
        if ($Grid -eq 'GridMessages') { @($columns | Where-Object { $_.GetAttribute('Header') -eq 'Size' })[0].GetAttribute('SortMemberPath') | Should -Be 'SizeBytes' }
    }

    It 'every head shows title and info of its view, its table the text for the empty area' {
        $members = (Get-TablePanelView -Title 'x' -State ([PSCustomObject]@{ Text = ''; Level = '' })).PSObject.Properties.Name
        foreach ($head in 'HeadQueues', 'HeadMessages', 'HeadErrors') {
            $bound = @($script:Xml.SelectNodes("//*[@*[local-name()='Name']='$head']//@*") | ForEach-Object { if ($_.Value -match '^\{Binding (\w+)[,}]') { $Matches[1] } } | Select-Object -Unique)
            foreach ($b in $bound) { $members | Should -Contain $b }
            foreach ($b in 'Title', 'Info') { $bound | Should -Contain $b }
        }
    }

    It 'messages are resumed, the word Retry stands only on the queue' {
        $said = { param($n, $a) $script:Xml.SelectSingleNode("//*[@*[local-name()='Name']='$n']").GetAttribute($a) }
        "$(& $said 'BtnRetryMsg' 'Content')|$(& $said 'MnuRetryMsg' 'Header')" | Should -Be 'Resume Selected|Resume'
        @($script:Xml.SelectNodes('//@Content | //@Header') | Where-Object { $_.Value -cmatch 'Retry' -and $_.Value -ne 'Retry Queue' }).Count | Should -Be 0
    }

    It 'Remove looks different and stands apart, no table is in a page without a height' {
        $remove = $script:Xml.SelectSingleNode("//*[@*[local-name()='Name']='BtnRemoveMsg']")
        $remove.GetAttribute('Style') | Should -Match 'BtnDanger'
        $remove.ParentNode.GetAttribute('DockPanel.Dock') | Should -Be 'Right'
        $script:Xml.SelectSingleNode("//*[local-name()='MenuItem' and @*[local-name()='Name']='MnuRemoveMsg']").PreviousSibling.LocalName | Should -Be 'Separator'
        [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'tabs/Queues.ps1')) | Should -Match '\.Panels\.Height = '
    }
}

Describe 'The question itself' {
    It 'has Yes and No, and Enter means No' {
        [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'Dialogs.ps1')) | Should -Match "\`$Text, 'Confirm', 'YesNo', \`$icon, 'No'\)"
    }
}

Describe 'The real Queues tab' -Skip:(-not $script:OnWindows) {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $script:Keyed = { param($Rows) @($Rows | ForEach-Object { "$($_['RowKey'])" }) -join ' ' }
        $script:Raise = { param($Item) $Item.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
        # Open the window with the tab at a height, run the steps, close it
        $script:Run = {
            param([double]$Height, [scriptblock]$Steps, [hashtable]$Settings = @{})
            & $script:Reset
            $script:Asked = @(); $script:Say = $true; $script:WhileOpen = $null
            Initialize-Shell -Settings (@{ LastServer = 'EX1'; WpfWindow = @{ Width = 1280; Height = $Height } } + $Settings)
            New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
            Initialize-QueuesTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
            Mock Get-ShellScreen { @{ Left = 0; Top = 0; Width = 1920; Height = 1080 } }
            Set-AppConnected -Server 'EX1' -TransportServers @('EX1')
            $script:Tab = $script:App.Ui.Queues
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
        $script:Fill = {
            & $script:Raise $script:Tab.BtnRefresh
            & $script:Reply1 'Queues' (& $script:NewQueues @(1..40 | ForEach-Object { "EX1\$_" }))
            $script:App.Window.UpdateLayout()
        }
        $script:PickMessages = {
            param([string[]]$Key)
            $script:Tab.GridMessages.UnselectAll()
            foreach ($r in $script:Tab.GridMessages.Items) { if ($Key -contains $r['RowKey']) { [void]$script:Tab.GridMessages.SelectedItems.Add($r) } }
        }
    }

    It 'a refresh keeps sorting, selection and scrolling; the target of an action is that of the click' {
        & $script:Run 1000 {
            & $script:Fill
            $grid = $script:Tab.GridQueues
            # As a click on the header does it
            $sort = New-Object System.ComponentModel.SortDescription 'Identity', 'Descending'
            $grid.Items.SortDescriptions.Add($sort)
            $grid.Columns[0].SortDirection = 'Descending'
            $grid.SelectedItem = @($grid.Items | Where-Object { $_['Identity'] -eq 'EX1\20' })[0]
            $script:Seen.Queue = $script:App.Queues.MessagesQueue
            $scroll = Get-GridScroll -Grid $grid
            $scroll.ScrollToVerticalOffset(7)
            $script:App.Window.UpdateLayout()
            $script:Seen.Offset = $scroll.VerticalOffset
            & $script:Raise $script:Tab.BtnRefresh
            & $script:Reply1 'Queues' (& $script:NewQueues @(1..41 | ForEach-Object { "EX1\$_" }))
            $script:App.Window.UpdateLayout()
            $script:Seen.After = "$($grid.SelectedItem['Identity']) $($grid.Items[0]['Identity']) $($grid.Columns[0].SortDirection) $((Get-GridScroll -Grid $grid).VerticalOffset)"
            $script:Seen.QueueAfter = $script:App.Queues.MessagesQueue
            # No answer in between: the sorting comes back with the rows
            & $script:Refuse 'Queues' 'silent'
            $script:Seen.Gone = "$($grid.Items.Count) $($script:App.Queues.MessagesQueue)|$($script:Tab.BtnRetryQueue.IsEnabled)"
            & $script:Reply1 'Queues' (& $script:NewQueues)
            $script:Seen.Back = "$(& $script:Keyed $grid.Items) $($grid.Columns[0].SortDirection) $($null -eq $grid.SelectedItem)"

            $grid.SelectedItem = $grid.Items[1]
            Update-QueueMessages
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\4' @(1..60))
            $script:Seen.Head = $script:Tab.HeadMessages.DataContext.Title
            & $script:PickMessages 'EX1\4\30', 'EX1\4\2'
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\4' @(2..61))
            $script:Seen.Kept = & $script:Keyed (Get-SelectedRow -Grid $script:Tab.GridMessages)
            $script:Tab.ChkNdr.IsChecked = $true
            & $script:Raise $script:Tab.BtnRemoveMsg
            $p = (& $script:Acts)[0].Request.Parameters
            $script:Seen.Act = "$($p.Action) $($p.MessageIds -join ' ') $($p.WithNDR)"
            # All selected, then a new one arrives: it is not selected
            $script:Tab.GridMessages.SelectAll()
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\4' @(2..62))
            $script:Seen.All = "$($script:Tab.GridMessages.SelectedItems.Count) of $($script:Tab.GridMessages.Items.Count)"
            & $script:Reply1 'Messages' (& $script:NewMessages 'EX1\4' @(70))
            $script:Seen.None = "$($script:Tab.GridMessages.SelectedItems.Count) $($script:Tab.BtnRemoveMsg.IsEnabled)"
        }
        $script:Seen.Queue | Should -Be 'EX1\20'
        $script:Seen.Offset | Should -Be 7
        $script:Seen.After | Should -Be 'EX1\20 EX1\9 Descending 7'
        $script:Seen.QueueAfter | Should -Be 'EX1\20'
        $script:Seen.Gone | Should -Be '0 |False'
        $script:Seen.Back | Should -Be 'EX2\7 EX1\4 EX1\3 Descending True'
        $script:Seen.Head | Should -Be 'Messages in EX1\4 (60)'
        $script:Seen.Kept | Should -Be 'EX1\4\2 EX1\4\30'
        $script:Seen.Act | Should -Be 'RemoveMessage EX1\4\2 EX1\4\30 True'
        $script:Seen.All | Should -Be '60 of 61'
        $script:Seen.None | Should -Be '0 False'
    }

    It 'in a window of <Height> the errors are open: <Open>, and every table shows three rows' -TestCases @(@{ Height = 1000; Open = $true }, @{ Height = 720; Open = $false }) {
        $script:Rows = {
            foreach ($g in $script:Tab.GridQueues, $script:Tab.GridMessages, $script:Tab.GridErrors) { if ($g.IsVisible) { [math]::Floor(($g.ActualHeight - 30) / 28) } }
        }
        if ([System.Windows.SystemParameters]::PrimaryScreenHeight -lt $Height) { Set-ItResult -Skipped -Because 'Windows makes no window higher than the screen'; return }
        & $script:Run $Height {
            & $script:Fill
            $script:Seen.Open = $script:Tab.GridErrors.IsVisible
            $script:Seen.Rows = @(& $script:Rows)
            & $script:Raise $script:Tab.BtnErrors
            $script:App.Window.UpdateLayout()
            $script:Seen.Other = $script:Tab.GridErrors.IsVisible
            $script:Seen.OtherRows = @(& $script:Rows)
            $script:Seen.Saved = @{}
            Save-QueuesLayout -Settings $script:Seen.Saved
        }
        $script:Seen.Open | Should -Be $Open
        $script:Seen.Other | Should -Be (-not $Open)
        $script:Seen.Saved.WpfQueues.ErrorsShown | Should -Be (-not $Open)
        ($script:Seen.Rows + $script:Seen.OtherRows).Count | Should -Be 5
        foreach ($n in $script:Seen.Rows + $script:Seen.OtherRows) { $n | Should -BeGreaterOrEqual 3; $n | Should -BeLessThan 30 }
    }

    It 'a double click leads away from the tab after the click is over, also when the grid takes the focus' {
        function script:Show-TrackedMessage { param($MessageId, $Time) $script:Seen.Tracked = $MessageId; Show-ShellTab -Title 'Other' }
        & $script:Run 1000 {
            Add-ShellTab -Title 'Other' -Root (New-Object System.Windows.Controls.TextBox)
            Update-RecentErrors
            & $script:Reply1 'RecentErrors' (& $script:NewErrors)
            $script:App.Window.UpdateLayout()
            $grid = $script:Tab.GridErrors
            $cell = $grid.Columns[1].GetCellContent($grid.Items[1])
            $e = New-Object System.Windows.Input.MouseButtonEventArgs ([System.Windows.Input.Mouse]::PrimaryDevice), 0, 'Left'
            $e.RoutedEvent = [System.Windows.Controls.Control]::MouseDoubleClickEvent
            $e.Source = $cell
            $grid.RaiseEvent($e)
            [void]$cell.Parent.Focus()
            $script:Seen.During = $script:App.Ui.Shell.Tabs.SelectedIndex
            $script:App.Window.Dispatcher.Invoke([System.Action] {}, [System.Windows.Threading.DispatcherPriority]::Background)
            $script:Seen.After = $script:App.Ui.Shell.Tabs.SelectedIndex
        }
        "$($script:Seen.Tracked) $($script:Seen.During) $($script:Seen.After)" | Should -Be '<e2@x> 0 1'
    }

    It 'a tooltip comes on a cut cell and where it says more, not where it repeats the cell' {
        & $script:Run 1000 {
            & $script:Fill
            $grid = $script:Tab.GridQueues
            $cell = { param($Column) $grid.Columns[$Column].GetCellContent($grid.Items[0]) }
            $script:Seen.Short = Test-CellTip -Cell (& $cell 0)
            $script:Seen.Error = $null
            $script:Seen.More = Test-CellTip -Cell (& $cell 6)
            $script:Seen.Text = (& $cell 6).Text
            $script:Seen.Tip = "$((& $cell 6).ToolTip)"
            $grid.Columns[0].MinWidth = 20; $grid.Columns[0].Width = 30
            $script:App.Window.UpdateLayout()
            $script:Seen.Cut = Test-CellTip -Cell (& $cell 0)
        }
        "$($script:Seen.Short) $($script:Seen.More) $($script:Seen.Cut)" | Should -Be 'False True True'
        "$($script:Seen.Text)|$($script:Seen.Tip)" | Should -Be "451 4.4.0 no contact|$script:Led"
    }
}
