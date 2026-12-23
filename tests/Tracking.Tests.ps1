# Message Tracking tab of the WPF window (docs/gui-wpf.md, step 10): its real handlers on
# stand-ins of the controls, the bindings of its XAML, and on Windows the real tab. The
# shared functions behind it are tested in TrackingTables.Tests.ps1.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'ResultWindow', 'Shell', 'Follow', 'tabs/Tracking') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'tracking'

    $script:Led = '[{LED=550 5.1.1 not found};{MSG=};{FQDN=}]'
    $script:T0 = [datetime]'2026-12-22T09:00:00'
    # 'event message', as many events as given, all with the columns of Get-MessageTrackingRead
    $script:NewEvents = {
        param([string[]]$What)
        $n = 0
        foreach ($w in $What) {
            $id, $message = $w -split ' ', 2
            [PSCustomObject]@{
                Timestamp = $script:T0.AddSeconds($n++); ClientIp = '10.0.0.1'; ClientHostname = 'c1'; ServerIp = '10.0.0.2'; ServerHostname = 'EX1'; ConnectorId = 'C1'
                Source = 'SMTP'; EventId = $id; InternalMessageId = 7; MessageId = $message; Recipients = 'r@x'; RecipientStatus = $(if ($id -eq 'FAIL') { $script:Led } else { '' })
                Sender = "s$n@x"; ReturnPath = 's@x'; Directionality = 'Incoming'; Subject = "Subject $n"; TotalBytes = 100; RecipientCount = 1; RelatedRecipientAddress = ''; LoggedBy = 'EX1'
            }
        }
    }
    $script:NewRead = {
        param([string[]]$What = @('RECEIVE <a@x>', 'RECEIVE <b@x>', 'DELIVER <a@x>', 'FAIL <b@x>', 'DSN '), [array]$Errors = @(), [string[]]$Limited = @())
        $rows = @(& $script:NewEvents $What)
        [PSCustomObject]@{ Events = $rows; Errors = $Errors; LimitedServers = $Limited; ResultSize = 1000; Table = ConvertTo-TrackingTable $rows }
    }
    function Get-SavePath { param($DefaultName, [switch]$CsvOnly) $script:SaveName = "$DefaultName $CsvOnly"; $script:SaveTo }
    function Set-ClipboardText { param($Text) $script:Clipboard = $Text }
    function Clear-MouseCapture { $script:Released++ }

    $script:Reads = { param($Slot) , @($script:Started | Where-Object { $_.Request.Slot -eq $Slot }) }
    $script:Finish = { param($Job, $Result, [string]$Fail) $state = $Job.State + @{ Stamp = $Job.Stamp }; if ($Fail) { & $Job.OnError $Fail $state } else { & $Job.OnComplete $Result $state } }
    $script:Reply1 = { param($Slot, $Result) & $script:Finish (& $script:Reads $Slot)[-1] $Result }
    $script:Refuse = { param($Slot, $Text) & $script:Finish (& $script:Reads $Slot)[-1] $null $Text }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncExchangeModule -Path $null
    Set-AsyncUi
}

Describe 'Handlers of the Message Tracking tab' {
    BeforeEach {
        & $script:Reset
        $script:SaveTo = $null; $script:SaveName = $null; $script:Clipboard = $null; $script:Released = 0; $script:Windows = @()
        Mock Import-Xaml { [PSCustomObject]@{} | Add-Member ScriptMethod FindResource { param($k) $k } -PassThru }
        Mock Add-CellTip {}
        Mock Show-ResultWindow { $script:Windows += [PSCustomObject]@{ Title = $Title; Text = $Text; Table = $Table; State = $State } }
        Mock Get-XamlElement {
            $ui = @{}
            $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Tracking.xaml'))
            foreach ($node in $xml.SelectNodes("//*[@*[local-name()='Name' and namespace-uri()='http://schemas.microsoft.com/winfx/2006/xaml']]")) {
                $name = $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
                $ui[$name] = switch ($node.LocalName) {
                    'DataGrid' {
                        $at = 0
                        $columns = @($node.SelectNodes(".//*[local-name()='DataGridTextColumn']") | ForEach-Object {
                            [PSCustomObject]@{ Header = $_.GetAttribute('Header'); Visibility = $(if ($_.GetAttribute('Visibility')) { $_.GetAttribute('Visibility') } else { 'Visible' }); DisplayIndex = $at++ }
                        })
                        & $script:NewControl $name @{ Name = $name; Items = @(); SelectedItem = $null; SelectedItems = @(); Columns = $columns } 'SelectionChanged', 'PreviewMouseRightButtonDown'
                    }
                    'TextBox' {
                        # Tells of every change, also of those the code makes
                        $c = & $script:NewControl $name @{ Name = $name; Value = ''; Focused = $false } 'TextChanged', 'KeyDown'
                        $c | Add-Member ScriptProperty Text { $this.Value } { param($v) $this.Value = $v; $h = $script:Handlers["$($this.Name).TextChanged"]; if ($h) { & $h } }
                        $c | Add-Member ScriptMethod Focus { $this.Focused = $true }
                        $c
                    }
                    'ComboBox' {
                        [PSCustomObject]@{ Items = [System.Collections.ArrayList]@(); SelectedIndex = -1; IsDropDownOpen = $false } | Add-Member ScriptProperty SelectedItem { $this.Items[$this.SelectedIndex] } -PassThru
                    }
                    'ListBox' { & $script:NewControl $name @{ Items = [System.Collections.ArrayList]@(); SelectedItems = [System.Collections.ArrayList]@() } 'SelectionChanged' }
                    'Popup' { & $script:NewControl $name @{ IsOpen = $false } 'Opened' }
                    'Calendar' { & $script:NewControl $name @{ SelectedDate = $null; DisplayDate = $null } 'SelectedDatesChanged' }
                    'CheckBox' { & $script:NewCheck $name }
                    default { & $script:NewControl $name @{ Text = ''; Tag = ''; Visibility = 'Collapsed'; IsEnabled = $false; DataContext = $null; Content = '' } 'Click' }
                }
            }
            $ui
        }
        Mock Add-ShellTab {
            $script:App.Tabs.Add($Actions)
            [void]$script:Ui.Tabs.Items.Add([PSCustomObject]@{ Header = $Title })
            $script:Ui.Tabs.SelectedIndex = 0
        }
        # The real one needs WPF. Like the real one it reports an empty selection meanwhile
        Mock Set-GridTable {
            $keep = @($Grid.SelectedItems | ForEach-Object { "$($_['RowKey'])" })
            $script:App.FillingGrid = $true
            $Grid.SelectedItem = $null; $Grid.SelectedItems = @()
            if ($script:Handlers["$($Grid.Name).SelectionChanged"]) { & $script:Handlers["$($Grid.Name).SelectionChanged"] }
            $Grid.Items = @(if ($null -ne $Table) { $v = New-Object System.Data.DataView $Table; $v })
            $Grid.SelectedItems = @($Grid.Items | Where-Object { $keep -contains "$($_['RowKey'])" })
            $Grid.SelectedItem = if ($Grid.SelectedItems.Count) { $Grid.SelectedItems[0] }
            $script:App.FillingGrid = $false
        }
        Initialize-TrackingTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Tracking
        # The operator picks rows by their place, in this order
        $script:Pick = {
            param([int[]]$Row = @())
            $g = $script:Tab.GridTracking
            $g.SelectedItems = @(foreach ($r in $Row) { $g.Items[$r] })
            $g.SelectedItem = if ($g.SelectedItems.Count) { $g.SelectedItems[0] }
            & $script:Handlers['GridTracking.SelectionChanged']
        }
        $script:Connect = { & $script:Click 'BtnConnect'; & $script:Answer }
        $script:Open = { & $script:Connect; & $script:Click 'BtnSearch'; & $script:Reply1 'MessageTracking' (& $script:NewRead) }
        $script:Head = { $v = $script:Tab.HeadResults.DataContext; "$($v.Title)|$($v.Info)|$($v.Level)|$(& $script:Told 'Message Tracking' 'Results' $v.Empty)" }
        $script:Asked = { (& $script:Reads 'MessageTracking')[-1].Request.Parameters.Params }
        $script:Same = { @($script:Tab.GridTracking.Items | ForEach-Object { [int]$_['SameMessage'] }) -join '' }
        $script:Enabled = { @(foreach ($n in 'BtnPath', 'BtnTrace', 'MnuPath', 'MnuCopyId', 'MnuCopySender', 'MnuExport') { [int]$script:Tab[$n].IsEnabled }) -join '' }
    }

    Context 'Search' {
        It 'before Connect: texts, a period of one day, no rows, and nobody is asked' {
            & $script:Head | Should -Be 'Results|Not connected||'
            ((Get-Date) - (ConvertTo-TrackingTime $script:Tab.TxtStart.Text)).TotalHours | Should -BeGreaterThan 23.9
            ((Get-Date) - (ConvertTo-TrackingTime $script:Tab.TxtStart.Text)).TotalHours | Should -BeLessThan 24.1
            $script:Tab.CmbEvent.SelectedItem | Should -Be 'All'
            $script:Tab.LblPeriod.Text | Should -Be 'End follows clock'
            & $script:Enabled | Should -Be '000000'
            & $script:Click 'BtnSearch'; $null = & $script:Press 'F5'
            $script:Started.Count | Should -Be 0
            $script:Ui.LblStatus.Text | Should -Be 'Message Tracking: connect to a server first'
            & $script:Connect
            (& $script:Reads 'MessageTracking').Count | Should -Be 0
            & $script:Head | Should -Be 'Results|No data from EX1 yet||'
        }

        It '<Way> searches with every field and the scope' -TestCases @(@{ Way = 'Search' }, @{ Way = 'F5' }, @{ Way = 'Enter' }) {
            & $script:Connect
            $script:Tab.TxtMessageId.Text = ' <a@x> '; $script:Tab.TxtSender.Text = 's@x'; $script:Tab.TxtRecipient.Text = 'r@x'; $script:Tab.TxtSubject.Text = 'hi'
            $script:Tab.CmbEvent.SelectedIndex = 5
            $script:Tab.TxtStart.Text = '2026-12-01 08:00'; $script:Tab.TxtEnd.Text = '2026-12-02 09:30'
            switch ($Way) {
                'Search' { & $script:Click 'BtnSearch' }
                'F5' { $null = & $script:Press 'F5' }
                'Enter' { & $script:Handlers['TxtSubject.KeyDown'] $null ([PSCustomObject]@{ Key = 'A'; Handled = $false }); & $script:Handlers['TxtSubject.KeyDown'] $null ([PSCustomObject]@{ Key = 'Return'; Handled = $false }) }
            }
            (& $script:Reads 'MessageTracking').Count | Should -Be 1
            $p = & $script:Asked
            "$($p.MessageId)|$($p.Sender)|$($p.Recipient)|$($p.Subject)|$($p.EventId)|$($p.Server)" | Should -Be '<a@x>|s@x|r@x|hi|FAIL|EX1 EX2'
            $p.Start | Should -Be ([datetime]'2026-12-01T08:00:00')
            $p.End | Should -Be ([datetime]'2026-12-02T09:30:00')
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
        }

        It 'the answer fills the table and says which search it belongs to' {
            & $script:Connect
            $script:Tab.TxtStart.Text = '2026-12-01 08:00'; $script:Tab.TxtEnd.Text = '2026-12-02 09:30'; $script:Tab.TxtSender.Text = 's@x'
            & $script:Click 'BtnSearch'
            # The fields may be edited before the answer comes
            $script:Tab.TxtSender.Text = 'other'
            & $script:Reply1 'MessageTracking' (& $script:NewRead)
            $script:Tab.GridTracking.Items.Count | Should -Be 5
            & $script:Head | Should -Match '^Results \(5\)\|2026-12-01 08:00 - 2026-12-02 09:30, as of \S+ \| EX1, EX2 \| Sender: s@x\|\|$'
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            $script:Ui.LblStatus.Text | Should -Be 'Tracking: 5 results'
        }

        It 'what is missing stands over the rows and in the status line: <Case>' -TestCases @(
            @{ Case = 'silent server'; Errors = @('EX2: down'); Limited = @(); Note = 'INCOMPLETE, servers not read: EX2\. EX2: down'; Told = 'Incomplete EX2: down' }
            @{ Case = 'limit'; Errors = @(); Limited = @('EX1'); Note = 'LIMIT REACHED: only 1000 events were read from EX1, more may exist - narrow the period or the filter'; Told = 'Limit EX1: Only the first 1000 events were read, more may exist: narrow the period or the filter' }
            @{ Case = 'both'; Errors = @('EX2: down'); Limited = @('EX1'); Note = 'LIMIT REACHED: .* \| INCOMPLETE, servers not read: EX2\. EX2: down'; Told = 'Incomplete EX2: down; Limit EX1: Only .*' }
        ) {
            & $script:Connect
            & $script:Click 'BtnSearch'
            & $script:Reply1 'MessageTracking' (& $script:NewRead -Errors $Errors -Limited $Limited)
            & $script:Head | Should -Match "^Results \(5\)\|20.*\|\|$Told$"
            $script:Ui.LblStatus.Text | Should -Match "^Tracking: 5 results \| $Note$"
        }

        It 'an answer of the connection before is not taken' {
            & $script:Open
            & $script:Pick 0
            & $script:Click 'BtnTrace'
            foreach ($job in @($script:Started | Where-Object { $_.Request.Name -match '^(MessageTracking|CrossTrace)' })) { [bool]$job.Request.AnyConnection | Should -BeFalse -Because $job.Request.Name }
        }

        It 'Enter held down searches once' {
            & $script:Connect
            foreach ($repeat in $false, $true, $true) { & $script:Handlers['TxtSubject.KeyDown'] $null ([PSCustomObject]@{ Key = 'Return'; IsRepeat = $repeat; Handled = $false }) }
            (& $script:Reads 'MessageTracking').Count | Should -Be 1
        }

        It 'a failed search leaves no rows: <Case>' -TestCases @(@{ Case = 'error' }, @{ Case = 'no answer' }, @{ Case = 'cannot start' }) {
            & $script:Open
            & $script:Pick 0
            switch ($Case) {
                'error' { & $script:Click 'BtnSearch'; & $script:Refuse 'MessageTracking' 'service stopped' }
                'no answer' { & $script:Click 'BtnSearch'; & $script:Reply1 'MessageTracking' $null }
                'cannot start' { $script:StartFails = 'no runspace'; & $script:Click 'BtnSearch' }
            }
            & $script:Head | Should -Match '^Results\|\|\|!Failed EX1: (service stopped|the read returned no data|no runspace)$'
            "$($script:Tab.GridTracking.Items.Count) $($script:App.Tracking.Events.Count) $($script:Tab.LblBusy.Visibility) $(& $script:Enabled)" | Should -Be '0 0 Collapsed 000000'
        }

        It 'a search that cannot start leaves the mark of the one that still runs' {
            & $script:Open
            & $script:Click 'BtnSearch'
            $script:StartFails = 'no runspace'
            & $script:Click 'BtnSearch'
            & $script:Head | Should -Match '!Failed EX1: no runspace'
            $script:Tab.LblBusy.Visibility | Should -Be 'Visible'
            & $script:Refuse 'MessageTracking' 'down'
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
        }

        It 'Disconnect takes the rows, not the fields; Escape empties the four texts, Ctrl+F goes to the first' {
            & $script:Open
            foreach ($f in 'TxtMessageId', 'TxtSender', 'TxtRecipient', 'TxtSubject') { $script:Tab[$f].Text = 'x' }
            & $script:Click 'BtnDisconnect'
            "$($script:Tab.GridTracking.Items.Count) $($script:App.Tracking.Events.Count) $(& $script:Head)" | Should -Be '0 0 Results|Disconnected||'
            $script:Tab.TxtSender.Text | Should -Be 'x'
            $start = $script:Tab.TxtStart.Text
            $null = & $script:Press 'Escape'
            @(foreach ($f in 'TxtMessageId', 'TxtSender', 'TxtRecipient', 'TxtSubject') { $script:Tab[$f].Text }) -join '' | Should -Be ''
            $script:Tab.TxtStart.Text | Should -Be $start
            $null = & $script:Press 'F' 'Control'
            $script:Tab.TxtMessageId.Focused | Should -BeTrue
        }

        It 'Escape closes an open list before it empties anything' {
            $script:Tab.TxtSender.Text = 'x'
            $script:Tab.PopColumns.IsOpen = $true
            $null = & $script:Press 'Escape'
            "$($script:Tab.PopColumns.IsOpen) $($script:Tab.TxtSender.Text)" | Should -Be 'False x'
            $script:Tab.CmbEvent.IsDropDownOpen = $true
            $null = & $script:Press 'Escape'
            "$($script:Tab.CmbEvent.IsDropDownOpen) $($script:Tab.TxtSender.Text)" | Should -Be 'False x'
        }
    }

    Context 'Period' {
        It 'End follows the clock until it is edited, Now goes back' {
            & $script:Connect
            $script:Tab.BtnNow.IsEnabled | Should -BeFalse
            $script:Tab.TxtEnd.Value = '2026-01-01 00:00'
            $before = Get-Date
            & $script:Click 'BtnSearch'
            (& $script:Asked).End | Should -BeGreaterOrEqual $before
            $script:Tab.TxtEnd.Text | Should -Be (Format-TrackingTime (& $script:Asked).End)
            "$($script:Tab.LblPeriod.Text)|$($script:Tab.BtnNow.IsEnabled)" | Should -Be 'End follows clock|False'

            $script:Tab.TxtEnd.Text = '2026-12-22 10:00'
            $script:Tab.TxtStart.Text = '2026-12-22 09:00'
            "$($script:Tab.LblPeriod.Text)|$($script:Tab.LblPeriod.Tag)|$($script:Tab.BtnNow.IsEnabled)" | Should -Be 'End is fixed|Warning|True'
            & $script:Click 'BtnSearch'
            (& $script:Asked).End | Should -Be ([datetime]'2026-12-22T10:00:00')
            $script:Tab.TxtEnd.Text | Should -Be '2026-12-22 10:00'

            & $script:Click 'BtnNow'
            "$($script:Tab.LblPeriod.Text)|$($script:Tab.BtnNow.IsEnabled)" | Should -Be 'End follows clock|False'
            & $script:Click 'BtnSearch'
            (& $script:Asked).End | Should -BeGreaterOrEqual $before
        }

        It 'a wrong period is not searched, the reason stands beside it and the rows stay' {
            & $script:Open
            $script:Started = @()
            $script:Tab.TxtStart.Text = '22.12.2026'
            & $script:Click 'BtnSearch'
            $script:Started.Count | Should -Be 0
            "$($script:Tab.LblPeriod.Tag)|$($script:Tab.LblPeriod.Text)" | Should -BeLike 'Error|Start is not a time*'
            $script:Tab.GridTracking.Items.Count | Should -Be 5
            $script:Tab.LblBusy.Visibility | Should -Be 'Collapsed'
            $script:Tab.TxtStart.Text = '2026-12-22 09:00'
            $script:Tab.LblPeriod.Text | Should -Be 'End follows clock'
        }

        It 'the calendar opens at the date of <Field> and changes only the day' -TestCases @(@{ Field = 'Start' }, @{ Field = 'End' }) {
            $box = $script:Tab["Txt$Field"]; $cal = $script:Tab["Cal$Field"]; $pop = $script:Tab["Pop$Field"]
            $box.Text = '2026-12-22 09:15'
            # A real calendar tells of a date the code sets as well
            $cal | Add-Member ScriptProperty SelectedDate { $this.Day } { param($v) $this | Add-Member NoteProperty Day $v -Force; & $script:Handlers["$($this.Who).SelectedDatesChanged"] } -Force
            $cal | Add-Member NoteProperty Who "Cal$Field"
            $pop.IsOpen = $true
            & $script:Handlers["Pop$Field.Opened"]
            $cal.SelectedDate | Should -Be ([datetime]'2026-12-22')
            $cal.DisplayDate | Should -Be ([datetime]'2026-12-22')
            "$($pop.IsOpen) $($box.Text)" | Should -Be 'True 2026-12-22 09:15'
            $cal.SelectedDate = [datetime]'2026-12-05'
            "$($pop.IsOpen) $($box.Text) $script:Released" | Should -Be 'False 2026-12-05 09:15 1'
            $script:App.Tracking.EndFixed | Should -Be ($Field -eq 'End')
        }
    }

    Context 'Selected events' {
        It 'the events of the selected message are marked, another selection moves the mark' {
            & $script:Open
            & $script:Same | Should -Be '00000'
            & $script:Pick 0
            & $script:Same | Should -Be '10100'
            & $script:Pick 3, 0
            & $script:Same | Should -Be '01010'
            $script:Tab.LblPicked.Text | Should -Be '2 selected'
            # An event without a Message-ID is not the message of another one without
            & $script:Pick 4
            & $script:Same | Should -Be '00000'
            & $script:Enabled | Should -Be '000011'
            & $script:Pick 0
            & $script:Enabled | Should -Be '111111'
            & $script:Pick
            & $script:Same | Should -Be '00000'
            "$(& $script:Enabled)|$($script:Tab.LblPicked.Text)" | Should -Be '000000|'
        }

        It 'the same search again keeps selection and mark; the mark is drawn on the new rows' {
            & $script:Open
            & $script:Pick 1
            & $script:Click 'BtnSearch'
            & $script:Reply1 'MessageTracking' (& $script:NewRead)
            $script:Tab.GridTracking.SelectedItem['MessageId'] | Should -Be '<b@x>'
            & $script:Same | Should -Be '01010'
            & $script:Enabled | Should -Be '111111'
        }

        It "a Message-ID with an apostrophe is found" {
            & $script:Connect
            & $script:Click 'BtnSearch'
            & $script:Reply1 'MessageTracking' (& $script:NewRead @("RECEIVE <o'neil@x>", 'RECEIVE <b@x>', "SEND <o'neil@x>"))
            & $script:Pick 0
            & $script:Same | Should -Be '101'
        }

        It '<Item> shows the path of the selected message only' -TestCases @(@{ Item = 'BtnPath' }, @{ Item = 'MnuPath' }) {
            & $script:Click $Item
            $script:Windows.Count | Should -Be 0
            & $script:Open
            & $script:Pick 3
            & $script:Click $Item
            $script:Windows[0].Title | Should -Be 'Message Path: <b@x>'
            $about, $path = $script:Windows[0].Text -split "`r`n`r`n", 2
            $path | Should -Be (Format-MessagePath -MessageId '<b@x>' -Events $script:App.Tracking.Events)
            $about | Should -Match '^From the search 20\S+ \S+ - 20\S+ \S+, as of \S+ \| EX1, EX2$'
            $script:Windows[0].Text | Should -Match 'Step 2: \[FAIL\]'
        }

        It 'the path repeats what the search did not read: it stays open when the table is gone' {
            & $script:Connect
            & $script:Click 'BtnSearch'
            & $script:Reply1 'MessageTracking' (& $script:NewRead -Errors @('EX2: down'))
            & $script:Pick 0
            & $script:Click 'BtnPath'
            $script:Windows[0].Text | Should -Match '(?s)^From the search [^\r\n]+\r\nINCOMPLETE, servers not read: EX2\. EX2: down\r\n\r\nMessage Path'
        }

        It 'a server list that was not read is said in the trace, and traces of two messages do not replace each other' {
            & $script:Open
            $script:AppState.TransportServersError = 'denied'
            Mock Get-ShellScope { @{ Server = @('EX1'); ScopeError = 'denied' } }
            & $script:Pick 0
            & $script:Click 'BtnTrace'
            & $script:Pick 3
            & $script:Click 'BtnTrace'
            @($script:Started | Where-Object { $_.Request.Name -like 'CrossTrace*' } | ForEach-Object { $_.Request.Slot }) | Should -Be @('CrossTrace <a@x>', 'CrossTrace <b@x>')
            $rows = @(& $script:NewEvents 'RECEIVE <a@x>')
            & $script:Reply1 'CrossTrace <a@x>' ([PSCustomObject]@{ Rows = $rows; Table = ConvertTo-TrackingTable $rows })
            "$($script:Windows[0].State.Level)|$($script:Windows[0].State.Text)" | Should -Match '^Error\|As of \S+: 1 events \| INCOMPLETE, not read: server list\. server list: denied$'
        }

        It 'a trace asks the servers of the scope and shows events and silent servers' {
            & $script:Open
            & $script:Pick 0
            & $script:Click 'BtnTrace'
            $p = (& $script:Reads 'CrossTrace <a@x>')[0].Request.Parameters
            "$($p.MessageId) $($p.Servers)" | Should -Be '<a@x> EX1 EX2'
            # Another row meanwhile: the window is about the message of the click
            & $script:Pick 3
            $rows = @(& $script:NewEvents 'RECEIVE <a@x>') + [PSCustomObject]@{ EventId = 'QUERY_ERROR'; ServerHostname = 'EX2'; SourceContext = 'down' }
            & $script:Reply1 'CrossTrace <a@x>' ([PSCustomObject]@{ Rows = $rows; Table = ConvertTo-TrackingTable @($rows[0]) })
            $w = $script:Windows[0]
            "$($w.Title)|$($w.Table.Rows.Count)|$($w.State.Level)|$($w.State.Text)" | Should -Match '^Cross-Server Trace: <a@x> \(servers: EX1, EX2\)\|1\|Error\|As of \S+: 1 events \| INCOMPLETE, not read: EX2\. EX2: down$'
        }

        It 'a trace that fails says so in its window: <Case>' -TestCases @(@{ Case = 'error' }, @{ Case = 'no answer' }, @{ Case = 'cannot start' }) {
            & $script:Open
            & $script:Pick 0
            if ($Case -eq 'cannot start') { $script:StartFails = 'no runspace' }
            & $script:Click 'BtnTrace'
            switch ($Case) { 'error' { & $script:Refuse 'CrossTrace <a@x>' 'down' } 'no answer' { & $script:Reply1 'CrossTrace <a@x>' $null } }
            $script:Windows.Count | Should -Be 1
            $script:Windows[0].State.Text | Should -Match '^TRACE FAILED at \S+: (down|the trace returned no data|no runspace)$'
        }

        It 'the menu copies Message-ID and sender, and exports the selected events with the whole status' {
            & $script:Open
            & $script:Pick 3, 0
            & $script:Click 'MnuCopyId'
            $script:Clipboard | Should -Be "<a@x>`r`n<b@x>"
            & $script:Click 'MnuCopySender'
            $script:Clipboard | Should -Be "s1@x`r`ns4@x"
            $script:SaveTo = Join-Path $TestDrive 'picked.csv'
            & $script:Click 'MnuExport'
            $script:SaveName | Should -Be 'tracking-selected False'
            $rows = @(Import-Csv $script:SaveTo)
            @($rows | ForEach-Object { $_.EventId }) | Should -Be @('RECEIVE', 'FAIL')
            $rows[1].RecipientStatus | Should -Be $script:Led
            $rows[0].PSObject.Properties.Name | Should -Not -Contain 'RowKey'
        }

        It 'selected events of a sorted table are the ones on the screen' {
            & $script:Open
            $script:Tab.GridTracking.Items = @(foreach ($r in 4, 3, 2, 1, 0) { $script:Tab.GridTracking.Items[$r] })
            & $script:Pick 1, 4
            $script:SaveTo = Join-Path $TestDrive 'sorted.csv'
            & $script:Click 'MnuExport'
            @(Import-Csv $script:SaveTo | ForEach-Object { "$($_.EventId) $($_.MessageId)" } | Sort-Object) | Should -Be @('FAIL <b@x>', 'RECEIVE <a@x>')
        }

        It 'a right click selects the row under the mouse' {
            Mock Select-GridRowAt { $script:Clicked = "$($Grid.Name) $Source" }
            & $script:Handlers['GridTracking.PreviewMouseRightButtonDown'] $script:Tab.GridTracking ([PSCustomObject]@{ OriginalSource = 'cell' })
            $script:Clicked | Should -Be 'GridTracking cell'
        }
    }

    Context 'Columns and export' {
        BeforeEach {
            $script:Shown = { @($script:Tab.GridTracking.Columns | Where-Object { $_.Visibility -eq 'Visible' } | ForEach-Object { $_.Header }) -join ' ' }
            $script:Default = 'Timestamp EventId Source Sender Recipients Subject RecipientStatus ServerHostname'
        }

        It 'eight columns at first, a tick shows or hides one at once, and the three buttons work' {
            & $script:Shown | Should -Be $script:Default
            @($script:Tab.LstColumns.SelectedItems) -join ' ' | Should -Be $script:Default
            $script:Tab.LstColumns.SelectedItems.Remove('Source'); [void]$script:Tab.LstColumns.SelectedItems.Add('ConnectorId')
            & $script:Handlers['LstColumns.SelectionChanged']
            & $script:Shown | Should -Be 'Timestamp EventId Sender Recipients Subject RecipientStatus ServerHostname ConnectorId'
            & $script:Click 'BtnColumnsAll'
            (& $script:Shown).Split(' ').Count | Should -Be 19
            & $script:Click 'BtnColumnsNone'
            & $script:Shown | Should -Be ''
            & $script:Click 'BtnColumnsDefault'
            & $script:Shown | Should -Be $script:Default
        }

        It 'Export CSV writes every event with the shown columns in their order' {
            & $script:Open
            & $script:Pick 0
            $script:SaveTo = Join-Path $TestDrive 'shown.csv'
            $columns = $script:Tab.GridTracking.Columns
            foreach ($c in $columns) { $c.Visibility = if ($c.Header -in 'EventId', 'Sender') { 'Visible' } else { 'Collapsed' } }
            ($columns | Where-Object Header -EQ 'Sender').DisplayIndex = -5
            & $script:Click 'BtnCsv'
            $script:SaveName | Should -Be 'tracking True'
            $lines = @(Get-Content $script:SaveTo)
            "$($lines[0]) $($lines[1]) $($lines.Count)" | Should -Be '"Sender","EventId" "s1@x","RECEIVE" 6'
            & $script:Click 'BtnColumnsNone'
            & $script:Click 'BtnCsv'
            $script:Boxes[-1] | Should -Match 'No column is shown'
        }

        It '<Way> writes every event with all columns, in the format of the file' -TestCases @(@{ Way = 'Export' }, @{ Way = 'Ctrl+E' }) {
            if ($Way -eq 'Export') { & $script:Click 'BtnExport' } else { $null = & $script:Press 'E' 'Control' }
            $script:Boxes | Should -Match 'No data to export'
            & $script:Open
            $script:SaveTo = Join-Path $TestDrive 'all.json'
            if ($Way -eq 'Export') { & $script:Click 'BtnExport' } else { $null = & $script:Press 'E' 'Control' }
            $script:SaveName | Should -Be 'tracking False'
            $rows = Get-Content $script:SaveTo -Raw | ConvertFrom-Json
            "$(@($rows).Count) $(@($rows[0].PSObject.Properties).Count)" | Should -Be '5 20'
        }
    }

    Context 'Follow' {
        BeforeEach {
            Mock Set-GridTable { & $script:FillLive $Grid $Table $Filter; if (-not $script:App.FillingGrid -and $script:Handlers['GridTracking.SelectionChanged']) { & $script:Handlers['GridTracking.SelectionChanged'] } }
            Mock Get-GridScroll { $script:Scroll }
            $script:Scroll = & $script:NewScroll
            $script:Tab.GridTracking | Add-Member ScriptMethod UnselectAll { $this.SelectedItems = @(); $this.SelectedItem = $null }
            foreach ($c in $script:Tab.GridTracking.Columns) { $c | Add-Member NoteProperty SortDirection $null }
            $script:F = { $script:App.Tracking.Follow }
            $script:Due = { $f = & $script:F; if ($f.NextAt -ne [datetime]::MaxValue) { $f.NextAt = [datetime]::MinValue }; Invoke-ShellTab -Action Tick }
            # An answer of Read-TrackingFollow with these events
            $script:Brings = {
                param([string[]]$What = @(), [array]$Problems = @(), [array]$Notes = @(), [int]$Position = 1, [int]$Cut = 0)
                $rows = [System.Collections.Generic.List[PSObject]]::new()
                if ($What) { foreach ($e in & $script:NewEvents $What) { $rows.Add($e) } }
                $values = ConvertTo-TrackingFollowValue -Events $rows
                [PSCustomObject]@{ Rows = $rows; Values = $values; Fields = @(); Cut = $Cut; More = $false; Position = @{ P = $Position }; Begin = @{ P = 0 }; Files = 0; Problems = $Problems; Notes = $Notes }
            }
            $script:Next = { param($Read) & $script:Due; & $script:Reply1 'MessageTracking' $Read }
            $script:On = { param([string[]]$What = @('RECEIVE <a@x>', 'DELIVER <a@x>')) & $script:Tick 'ChkFollow'; & $script:Reply1 'MessageTracking' (& $script:Brings $What) }
            $script:Params = { (& $script:Reads 'MessageTracking')[-1].Request.Parameters.Params }
            $script:Ids = { @($script:Tab.GridTracking.Items | ForEach-Object { "$($_['EventId'])" }) -join ' ' }
        }

        It 'asks with the filters and the scope of the search, from a quarter of an hour ago, and goes on from the position' {
            & $script:Connect
            $script:Tab.TxtSender.Text = 's@x'; $script:Tab.CmbEvent.SelectedIndex = 5
            & $script:On
            $p = & $script:Params
            @($p.Search.Keys | Sort-Object | ForEach-Object { "$_=$($p.Search[$_])" }) -join ' ' | Should -Be 'EventId=FAIL Sender=s@x'
            "$($p.Server)" | Should -Be 'EX1 EX2'
            ((Get-Date) - $p.Begin).TotalMinutes | Should -BeGreaterThan 14.9
            ((Get-Date) - $p.Begin).TotalMinutes | Should -BeLessThan 16.1
            $p.Position | Should -BeNullOrEmpty
            & $script:Ids | Should -Be 'RECEIVE DELIVER'
            & $script:Due
            (& $script:Params).Position.P | Should -Be 1
            & $script:Reply1 'MessageTracking' (& $script:Brings @('FAIL <b@x>') -Position 2)
            & $script:Ids | Should -Be 'RECEIVE DELIVER FAIL'
            & $script:Due
            (& $script:Params).Position.P | Should -Be 2
            & $script:Head | Should -Match '^Results \(3\)\|FOLLOWING since \S+ \| .* EX1, EX2 \| .*Sender: s@x.*\|\|$'
            [regex]::Matches((& $script:Head), 'as of').Count | Should -Be 1
            "$($script:Tab.ChkFollow.IsChecked)|$($script:Ui.LblFollow.Text)|$($script:Tab.LblPeriod.Text)" | Should -Be 'True|Following: Message Tracking|End follows clock'
        }

        It 'a Start later than that is kept' {
            & $script:Connect
            $script:Tab.TxtStart.Text = Format-TrackingTime (Get-Date).AddMinutes(-3)
            & $script:Tick 'ChkFollow'
            (& $script:Params).Begin | Should -Be (ConvertTo-TrackingTime $script:Tab.TxtStart.Text)
        }

        It 'Search while it is on asks again from the same beginning with the filters of now' {
            & $script:Connect
            & $script:On
            $begin = (& $script:Params).Begin
            $script:Tab.TxtSender.Text = 'new@x'
            & $script:Click 'BtnSearch'
            $p = & $script:Params
            "$($p.Search.Sender) $($p.Position.P) $($p.Begin -eq $begin) $((& $script:F).On)" | Should -Be 'new@x 0 True True'
            $script:Tab.GridTracking.Items.Count | Should -Be 0
            & $script:Reply1 'MessageTracking' (& $script:Brings @('SEND <n@x>'))
            & $script:Ids | Should -Be 'SEND'
        }

        It 'goes on to the end when the selection is taken back while the end was shown' {
            & $script:Connect
            & $script:On
            & $script:Pick 0
            & $script:Next (& $script:Brings @('SEND <n@x>'))
            "$($script:Tab.BtnNew.Visibility) $($script:Scroll.Asked -contains 'end')" | Should -Be 'Visible True'
            $script:Scroll.Asked = @()
            $script:Tab.GridTracking.UnselectAll()
            Invoke-ShellTab -Action Tick
            "$($script:Tab.BtnNew.Visibility) $($script:Scroll.Asked -join ',')" | Should -Be 'Collapsed end'
        }

        It 'a search after Follow, and Follow after a search, have the table for themselves' {
            & $script:Open
            & $script:Tick 'ChkFollow'
            $script:Tab.GridTracking.Items.Count | Should -Be 0
            & $script:Reply1 'MessageTracking' (& $script:Brings @('SEND <n@x>'))
            & $script:Tick 'ChkFollow'
            & $script:Ids | Should -Be 'SEND'
            & $script:Click 'BtnSearch'
            & $script:Reply1 'MessageTracking' (& $script:NewRead)
            Invoke-ShellTab -Action Tick
            & $script:Head | Should -Match '^Results \(5\)\|\d'
            & $script:Pick 3
            (Get-PickedEvent).EventId | Should -Be 'FAIL'
        }

        It 'ends when <Why>' -TestCases @(
            @{ Why = 'the scope was changed'; Do = { $script:Ui.CmbScope.SelectedItem = 'EX2' } }
            @{ Why = 'End was fixed'; Do = { $script:Tab.TxtEnd.Text = '2026-12-22 09:01' } }
            @{ Why = 'the connection was changed'; Do = { Disconnect-Shell } }
            @{ Why = 'one message was asked for'; Do = { Show-TrackedMessage -MessageId '<q@x>' } }
        ) {
            param($Why, $Do)
            & $script:Connect
            & $script:On
            & $script:Due
            $job = (& $script:Reads 'MessageTracking')[-1]
            & $Do
            $rows = $script:Tab.GridTracking.Items.Count
            & $script:Finish $job (& $script:Brings @('SEND <n@x>'))
            Invoke-ShellTab -Action Tick
            "$((& $script:F).On)|$($script:Tab.ChkFollow.IsChecked)|$($script:Ui.LblFollow.Text)" | Should -Be 'False|False|'
            $script:Tab.GridTracking.Items.Count | Should -Be $rows
            if ($Why -eq 'End was fixed') { $script:Tab.TxtEnd.Text | Should -Be '2026-12-22 09:01' }
        }

        It 'does not start without a connection or with a wrong Start' {
            & $script:Tick 'ChkFollow'
            $script:Ui.LblStatus.Text | Should -Be 'Message Tracking, not followed: connect to a server first'
            & $script:Connect
            $script:Tab.TxtStart.Text = 'nonsense'
            & $script:Tick 'ChkFollow'
            "$($script:Tab.ChkFollow.IsChecked) $((& $script:Reads 'MessageTracking').Count)" | Should -Be 'False 0'
        }

        It 'highlight, details, path and export are about the right rows after older ones were cut off' {
            $script:FollowMaxRows = 3
            try {
                & $script:Connect
                & $script:On @('RECEIVE <a@x>', 'RECEIVE <b@x>', 'DELIVER <a@x>')
                & $script:Pick 2
                & $script:Same | Should -Be '101'
                & $script:Next (& $script:Brings @('SEND <a@x>', 'FAIL <b@x>'))
                & $script:Ids | Should -Be 'DELIVER SEND FAIL'
                & $script:Same | Should -Be '110'
                (Get-PickedEvent).EventId | Should -Be 'DELIVER'
                $script:Tab.BtnNew.Content | Should -Be '2 new rows, go to the end'
                & $script:Click 'BtnPath'
                $script:Windows[-1].Text | Should -Match 'SEND'
                $script:Windows[-1].Text | Should -Not -Match 'FAIL'
                @($script:App.Tracking.Events | ForEach-Object { $_.EventId }) -join ' ' | Should -Be 'DELIVER SEND FAIL'
                & $script:Head | Should -Match '2 older row\(s\) cut off'
            } finally { $script:FollowMaxRows = 5000 }
        }

        It 'a server that fails, a lost connection and a gap are told in Problems' {
            & $script:Connect
            & $script:On
            & $script:Next (& $script:Brings @() -Problems @(New-Problem -Kind Incomplete -Server 'EX2' -Text 'denied (no data since 09:00:00)'))
            & $script:Head | Should -Match 'EX2: denied \(no data since 09:00:00\)$'
            & $script:Due
            & $script:Refuse 'MessageTracking' 'no session'
            & $script:Head | Should -Match 'no session \(no data since \d\d:\d\d:\d\d\)'
            & $script:Ids | Should -Be 'RECEIVE DELIVER'
            & $script:Next (& $script:Brings @('SEND <n@x>') -Notes (New-Problem -Kind Incomplete -Server 'EX2' -Text 'a gap'))
            & $script:Head | Should -Match 'a gap'
            & $script:Head | Should -Not -Match 'no session|denied'
        }

        It 'reads on at once while more is waiting' {
            & $script:Connect
            & $script:On
            $read = & $script:Brings @('SEND <n@x>'); $read.More = $true
            $n = (& $script:Reads 'MessageTracking').Count
            & $script:Next $read
            Invoke-ShellTab -Action Tick
            (& $script:Reads 'MessageTracking').Count | Should -Be ($n + 2)
        }

        It 'ends when rows could not be shown: another read would bring a part of them twice' {
            & $script:Connect
            & $script:On
            & $script:Due
            Mock Add-FollowRow { throw 'broken' }
            { & $script:Reply1 'MessageTracking' (& $script:Brings @('SEND <n@x>')) } | Should -Throw 'broken'
            "$((& $script:F).On)|$($script:Tab.ChkFollow.IsChecked)" | Should -Be 'False|False'
            $script:Ui.LblStatus.Text | Should -BeLike '*the rows could not be shown: broken'
        }

        It 'tells that no read can begin while too many earlier ones wait, and goes on afterwards' {
            & $script:Connect
            & $script:On
            Mock Get-AsyncCleanupCount { 10 }
            & $script:Due
            & $script:Head | Should -Not -Match 'no read can begin'
            (& $script:F).ReadAt = (Get-Date).AddSeconds(-31)
            & $script:Due
            & $script:Head | Should -Match 'no read can begin.*no data since'
            Mock Get-AsyncCleanupCount { 0 }
            & $script:Next (& $script:Brings @('SEND <n@x>'))
            & $script:Head | Should -Not -Match 'no read can begin'
            & $script:Ids | Should -Be 'RECEIVE DELIVER SEND'
        }

        It 'a slow read is no problem any more once Follow is off' {
            & $script:Connect
            & $script:On
            & $script:Due
            (& $script:F).ReadAt = (Get-Date).AddSeconds(-31)
            Invoke-ShellTab -Action Tick
            & $script:Head | Should -Match 'has no answer yet'
            & $script:Tick 'ChkFollow'
            & $script:Head | Should -Not -Match 'has no answer yet'
        }

        It 'does not wait an hour when the clock was set back by one' {
            & $script:Connect
            & $script:On
            $n = (& $script:Reads 'MessageTracking').Count
            (& $script:F).NextAt = (Get-Date).AddSeconds(50)
            Invoke-ShellTab -Action Tick
            (& $script:Reads 'MessageTracking').Count | Should -Be $n
            (& $script:F).NextAt = (Get-Date).AddMinutes(60)
            Invoke-ShellTab -Action Tick
            (& $script:Reads 'MessageTracking').Count | Should -Be ($n + 1)
        }

        It 'a first read that fails is a failed search' {
            & $script:Connect
            & $script:Tick 'ChkFollow'
            & $script:Refuse 'MessageTracking' 'denied'
            "$((& $script:F).On)|$($script:Tab.ChkFollow.IsChecked)" | Should -Be 'False|False'
            & $script:Head | Should -Match '!Failed EX1: denied'
        }
    }

    Context 'Message of another tab' {
        It 'clears what was entered before, covers the time of the message, follows the clock and searches' {
            & $script:Open
            $script:Ui.Tabs.Items.Insert(0, [PSCustomObject]@{ Header = 'Queues' })
            $script:Ui.Tabs.SelectedIndex = 0
            foreach ($f in 'TxtMessageId', 'TxtSender', 'TxtRecipient', 'TxtSubject') { $script:Tab[$f].Text = 'old' }
            $script:Tab.CmbEvent.SelectedIndex = 5
            $script:Tab.TxtStart.Text = '2026-12-22 09:00'; $script:Tab.TxtEnd.Text = '2026-12-22 09:01'
            $script:Started = @()
            $before = Get-Date
            Show-TrackedMessage -MessageId '<q@x>' -Time ([datetime]'2026-12-20T07:30:40')
            $script:Started.Count | Should -Be 1
            $p = & $script:Asked
            @($p.Keys | Sort-Object) -join ' ' | Should -Be 'End MessageId ScopeError Server Start'
            $p.MessageId | Should -Be '<q@x>'
            $p.Start | Should -Be ([datetime]'2026-12-17T07:30:00')
            $p.End | Should -BeGreaterOrEqual $before
            $script:Tab.LblPeriod.Text | Should -Be 'End follows clock'
            $script:Ui.Tabs.SelectedIndex | Should -Be 1
            $script:Tab.GridTracking.Items.Count | Should -Be 0
        }
    }
}

Describe 'Tracking.xaml and ResultWindow.xaml' {
    It 'the columns of <File> are those of its table, named and bound alike' -TestCases @(@{ File = 'Tracking'; Count = 19 }, @{ File = 'ResultWindow'; Count = 18 }) {
        $xml = [xml](Get-Content (Join-Path $script:GuiRoot "xaml/$File.xaml") -Raw)
        $names = @((& $script:NewRead).Table.Columns | ForEach-Object { $_.ColumnName })
        $columns = @($xml.SelectNodes("//*[local-name()='DataGridTextColumn']"))
        $columns.Count | Should -Be $Count
        foreach ($c in $columns) {
            $c.GetAttribute('Binding') | Should -Match "^\{Binding $($c.GetAttribute('Header'))[,}]"
            $names | Should -Contain $c.GetAttribute('Header')
        }
        foreach ($name in 'RowLevel', 'SameMessage', 'FullError') { $names | Should -Contain $name }
        if ($File -eq 'Tracking') { foreach ($name in 'RowLevel', 'SameMessage', 'FullError') { $xml.OuterXml | Should -Match "\{Binding $name\}" } }
    }

    It 'every level of an event has a colour in both, and the table is in no scrolling page' {
        foreach ($file in 'Tracking', 'ResultWindow') {
            $text = [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot "xaml/$file.xaml"))
            foreach ($id in 'FAIL', 'DEFER', 'DSN', 'DELIVER') { $text | Should -Match "Binding RowLevel\}`" Value=`"$(Get-RowLevel -Kind Event -Value $id)`"" }
            $text | Should -Not -Match '<ScrollViewer'
        }
    }
}

Describe 'The real Message Tracking tab' -Skip:(-not $script:OnWindows) {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $script:Raise = { param($Item) $Item.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
        $script:Run = {
            param([scriptblock]$Steps)
            & $script:Reset
            Initialize-Shell -Settings @{ LastServer = 'EX1'; WpfWindow = @{ Width = 1280; Height = 720 } }
            New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
            Initialize-TrackingTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
            Mock Get-ShellScreen { @{ Left = 0; Top = 0; Width = 1920; Height = 1080 } }
            Set-AppConnected -Server 'EX1' -TransportServers @('EX1')
            $script:Tab = $script:App.Ui.Tracking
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
        $script:Search = { param($Read) & $script:Raise $script:Tab.BtnSearch; & $script:Reply1 'MessageTracking' $Read; $script:App.Window.UpdateLayout() }
        $script:Row = { param([int]$At) $script:Tab.GridTracking.ItemContainerGenerator.ContainerFromIndex($At) }
    }

    It 'Follow: the list goes on with new rows, stands still when used, and thousands of rows are quick' {
        & $script:Run {
            $ev = & $script:NewEvents 'RECEIVE <a@x>'
            $script:Many = {
                param([int]$From, [int]$Count)
                $rows = [System.Collections.Generic.List[PSObject]]::new()
                for ($i = $From; $i -lt $From + $Count; $i++) { $e = $ev.PSObject.Copy(); $e.Subject = "n$i"; $rows.Add($e) }
                $values = ConvertTo-TrackingFollowValue -Events $rows
                [PSCustomObject]@{ Rows = $rows; Values = $values; Fields = @(); Cut = 0; More = $false; Position = @{ P = 1 }; Begin = @{ P = 0 }; Files = 0; Problems = @(); Notes = @() }
            }
            $settle = { $script:App.Window.UpdateLayout(); $script:App.Window.Dispatcher.Invoke([System.Action] {}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle) }
            $f = $script:App.Tracking.Follow
            $next = { param($Read) $f.NextAt = [datetime]::MinValue; Update-Follow -Follow $f; & $script:Reply1 'MessageTracking' $Read; & $settle }
            $grid = $script:Tab.GridTracking
            $last = { $s = Get-GridScroll -Grid $grid; $grid.Items[[int]($s.VerticalOffset + $s.ViewportHeight) - 1]['Subject'] }
            $script:Tab.ChkFollow.IsChecked = $true
            & $script:Reply1 'MessageTracking' (& $script:Many 0 100); & $settle
            $script:Seen.End = & $last
            & $next (& $script:Many 100 5)
            $script:Seen.On = "$(& $last) $($script:Tab.BtnNew.Visibility)"
            $scroll = Get-GridScroll -Grid $grid
            $scroll.ScrollToVerticalOffset(20); & $settle
            & $next (& $script:Many 105 5)
            $script:Seen.Up = "$($scroll.VerticalOffset) $($script:Tab.BtnNew.Visibility) $($script:Tab.BtnNew.Content)"
            & $script:Raise $script:Tab.BtnNew; & $settle
            $script:Seen.Back = "$(& $last) $($script:Tab.BtnNew.Visibility)"
            $grid.SelectedItem = $grid.Items[100]; & $settle
            $before = $scroll.VerticalOffset
            & $next (& $script:Many 110 3)
            $script:Seen.Picked = "$($scroll.VerticalOffset -eq $before) $($grid.SelectedItem['Subject']) $($script:Tab.BtnNew.Content)"
            $grid.Items.SortDescriptions.Add((New-Object System.ComponentModel.SortDescription 'Subject', 'Descending'))
            & $next (& $script:Many 113 2)
            $script:Seen.Sorted = "$($grid.SelectedItem['Subject']) $($script:Tab.BtnNew.Content)"
            & $script:Raise $script:Tab.BtnNew; & $settle
            $script:Seen.Unsorted = "$(& $last) $($grid.Items.SortDescriptions.Count)"
            # The speed of this computer right now: 5000 rows without any code of the program,
            # before and after, because the load of the computer changes
            $script:Work = {
                [int](Measure-Command {
                    $t = New-Object System.Data.DataTable
                    foreach ($p in $ev.PSObject.Properties) { [void]$t.Columns.Add($p.Name) }
                    for ($i = 0; $i -lt 5000; $i++) { $e = $ev.PSObject.Copy(); $r = $t.NewRow(); foreach ($p in $e.PSObject.Properties) { $r[$p.Name] = "$($p.Value)" }; $t.Rows.Add($r) }
                }).TotalMilliseconds
            }
            $script:Seen.Work = @(& $script:Work)
            $script:Seen.Fill = [int](Measure-Command { & $next (& $script:Many 115 5000) }).TotalMilliseconds
            $script:Seen.Full = "$($grid.Items.Count) $(& $last)"
            $script:Seen.Slide = [int](Measure-Command { & $next (& $script:Many 5115 1000) }).TotalMilliseconds
            $script:Seen.Slid = "$($grid.Items.Count) $(& $last)"
            $grid.SelectedItem = $grid.Items[4000]; $scroll.ScrollToVerticalOffset(3990); & $settle
            $script:Seen.Hold = [int](Measure-Command { & $next (& $script:Many 6115 1000) }).TotalMilliseconds
            $script:Seen.Held = "$($scroll.VerticalOffset) $($grid.SelectedItem['Subject'])"
            $script:Seen.Work += & $script:Work
        }
        Write-Host "Follow in the real table, ms: 5000 rows $($script:Seen.Fill), 1000 on and off $($script:Seen.Slide), the same held $($script:Seen.Hold), own work $($script:Seen.Work -join ' and ')"
        $script:Seen.End | Should -Be 'n99'
        $script:Seen.On | Should -Be 'n104 Collapsed'
        $script:Seen.Up | Should -Be '20 Visible 5 new rows, go to the end'
        $script:Seen.Back | Should -Be 'n109 Collapsed'
        $script:Seen.Picked | Should -Be 'True n100 3 new rows, go to the end'
        $script:Seen.Sorted | Should -Be 'n100 5 new rows, go to the end'
        $script:Seen.Unsorted | Should -Be 'n114 0'
        $script:Seen.Full | Should -Be '5000 n5114'
        $script:Seen.Slid | Should -Be '5000 n6114'
        $script:Seen.Held | Should -Be '2990 n5115'
        # In the lab, idle and with twice the load its processors can take: 1.5 to 2.0 times the
        # own work for 5000 rows, 0.3 to 0.5 for 1000
        $work = ($script:Seen.Work | Measure-Object -Maximum).Maximum
        $script:Seen.Fill | Should -BeLessThan (4 * $work)
        foreach ($ms in $script:Seen.Slide, $script:Seen.Hold) { $ms | Should -BeLessThan (1.5 * $work) }
    }

    It 'marks one message, sorts, chooses columns and reads the fields' {
        & $script:Run {
            & $script:Search (& $script:NewRead)
            $grid = $script:Tab.GridTracking
            $grid.SelectedItem = $grid.Items[0]
            $script:App.Window.UpdateLayout()
            $script:Seen.Marked = @(0..4 | ForEach-Object { "$((& $script:Row $_).Background)" })
            $script:Seen.Theme = "$($script:App.Window.FindResource('BrushSameMessage'))"
            $grid.SelectedItem = $grid.Items[1]
            $script:App.Window.UpdateLayout()
            $script:Seen.Other = @(0..4 | ForEach-Object { [int]("$((& $script:Row $_).Background)" -eq $script:Seen.Theme) }) -join ''
            & $script:Raise $script:Tab.BtnColumnsAll
            $script:Seen.All = @($grid.Columns | Where-Object { "$($_.Visibility)" -eq 'Visible' }).Count
            [void]$script:Tab.LstColumns.SelectedItems.Remove('Timestamp')
            $script:Seen.First = "$($grid.Columns[0].Visibility)"
            & $script:Raise $script:Tab.BtnColumnsDefault
            $script:Seen.Sort = $grid.Columns[3].SortMemberPath
            # The code writes End itself: that must not fix it
            $script:Seen.Follows = $script:App.Tracking.EndFixed
            $script:Tab.TxtEnd.Text = '2026-12-22 10:00'
            $script:Seen.Fixed = $script:App.Tracking.EndFixed
            $script:Tab.PopEnd.IsOpen = $true
            $script:Seen.Day = "$($script:Tab.CalEnd.SelectedDate.ToString('yyyy-MM-dd')) $($script:Tab.PopEnd.IsOpen)"
            $script:Tab.CalEnd.SelectedDate = [datetime]'2026-12-20'
            $script:Seen.Picked = "$($script:Tab.TxtEnd.Text) $($script:Tab.PopEnd.IsOpen)"
        }
        $script:Seen.Marked[0] | Should -Be $script:Seen.Theme
        $script:Seen.Marked[2] | Should -Be $script:Seen.Theme
        $script:Seen.Marked[1] | Should -Not -Be $script:Seen.Theme
        $script:Seen.Other | Should -Be '01010'
        "$($script:Seen.All) $($script:Seen.First) $($script:Seen.Sort)" | Should -Be '19 Collapsed Sender'
        "$($script:Seen.Follows) $($script:Seen.Fixed)" | Should -Be 'False True'
        $script:Seen.Day | Should -Be '2026-12-22 True'
        $script:Seen.Picked | Should -Be '2026-12-20 10:00 False'
    }

    It 'path and trace open beside the window, Escape or the main window closes them' {
        & $script:Run {
            & $script:Search (& $script:NewRead)
            $script:Tab.GridTracking.SelectedItem = $script:Tab.GridTracking.Items[0]
            & $script:Raise $script:Tab.BtnPath
            & $script:Raise $script:Tab.BtnTrace
            $rows = @(& $script:NewEvents 'RECEIVE <a@x>', 'FAIL <a@x>')
            & $script:Reply1 'CrossTrace <a@x>' ([PSCustomObject]@{ Rows = $rows; Table = ConvertTo-TrackingTable $rows })
            $open = @($script:App.Window.OwnedWindows)
            $script:Seen.Open = $open.Count
            $script:Seen.Text = $open[0].FindName('TxtResult').Text
            $script:Seen.Font = "$($open[0].FontFamily)"
            $script:Seen.Rows = "$($open[1].FindName('GridResult').Items.Count) $($open[1].FindName('LblResult').Text) $($open[1].FindName('TxtResult').Visibility)"
            $source = [System.Windows.PresentationSource]::FromVisual($open[0])
            $key = New-Object System.Windows.Input.KeyEventArgs ([System.Windows.Input.Keyboard]::PrimaryDevice), $source, 0, 'Escape'
            $key.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
            $open[0].RaiseEvent($key)
            $script:Seen.Left = @($script:App.Window.OwnedWindows).Count
        }
        "$($script:Seen.Open) $($script:Seen.Left)" | Should -Be '2 1'
        $script:Seen.Text | Should -Match 'Message Path for: <a@x>'
        $script:Seen.Font | Should -Be 'Segoe UI'
        $script:Seen.Rows | Should -Match '^2 As of \S+: 2 events Collapsed$'
    }

    It 'thousands of selected rows of which some are gone: a new table keeps the others' {
        & $script:Run {
            $many = @(1..4000 | ForEach-Object { "RECEIVE <m$_@x>" })
            & $script:Search (& $script:NewRead $many)
            $script:Tab.GridTracking.SelectAll()
            $script:Seen.Before = $script:Tab.GridTracking.SelectedItems.Count
            $read = & $script:NewRead $many
            for ($i = 0; $i -lt 500; $i++) { $read.Table.Rows[$i]['RowKey'] = "new$i" }
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            Set-TrackingRows -Events $read.Events -Table $read.Table -Total 4000 -State ([PSCustomObject]@{ Text = ''; Level = '' })
            $script:Seen.Seconds = $watch.Elapsed.TotalSeconds
            $script:Seen.After = "$($script:Tab.GridTracking.SelectedItems.Count) $($script:Tab.GridTracking.Items.Count) $($script:Tab.LblPicked.Text)"
        }
        $script:Seen.Before | Should -Be 4000
        $script:Seen.After | Should -Be '3500 4000 3500 selected'
        # Selected one by one they took 7 s
        $script:Seen.Seconds | Should -BeLessThan 3
    }
}
