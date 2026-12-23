# Problems of the tabs (T-51): the store, the merging, the badge beside Jobs, the window.
# What each tab reports is tested with the tab.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Follow') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:At = [datetime]'2026-12-23T10:20:30'
    # A state of a read as the views give it
    $script:State = { param([string]$Kind, [string]$Text, [string]$Part) [PSCustomObject]@{ Text = 'x'; Level = 'Error'; At = $script:At; Problems = @(New-Problem -Kind $Kind -Text $Text -Part $Part) } }
    $script:Good = [PSCustomObject]@{ Text = 'As of 10:20:30'; Level = '' }
    $script:Said = { param([string]$Tab) @(Get-AppProblem -Tab $Tab | ForEach-Object { "$($_.Server)|$($_.Reason)|$($_.Tables -join ' + ')" }) }
}

AfterAll {
    Set-AsyncExchangeModule -Path $null
    Set-AsyncUi
}

Describe 'Servers in the text of a failure' {
    It '<Text>' -TestCases @(
        @{ Text = 'EX1: silent'; Want = 'EX1=silent' }
        @{ Text = 'EX1: silent; EX2: denied'; Want = 'EX1=silent', 'EX2=denied' }
        @{ Text = 'Failed to get queues: ex1: silent; EX2: denied'; Want = 'ex1=silent', 'EX2=denied' }
        @{ Text = 'Message tracking query failed: EX2: denied'; Want = 'EX2=denied' }
        @{ Text = 'Failed to get recent errors: local: denied'; Want = '=denied' }
        @{ Text = 'EX1: first; second: third'; Want = 'EX1=first; second: third' }
        # The name of a server inside a reason is no new entry
        @{ Text = "EX1: The call failed: EX2: refused"; Want = 'EX1=The call failed: EX2: refused' }
        @{ Text = 'EX10: silent; EX1: denied'; Want = 'EX10=silent', 'EX1=denied' }
        @{ Text = 'EX.1: silent'; Want = 'EX.1=silent' }
        @{ Text = 'EXA1: silent'; Want = '=EXA1: silent' }
        @{ Text = '(EX1 ERROR: no answer)'; Want = 'EX1=no answer' }
        @{ Text = '(INCOMPLETE, not read: EX1: no answer)'; Want = 'EX1=no answer' }
        @{ Text = 'INCOMPLETE, servers not read: EX1: a; EX2: b'; Want = 'EX1=a', 'EX2=b' }
        @{ Text = 'ERROR getting diagnostics (EX1): no answer'; Want = 'EX1=no answer' }
        @{ Text = 'ERROR getting agents: no answer'; Want = '=ERROR getting agents: no answer' }
        @{ Text = 'ERROR: no answer'; Want = '=no answer' }
        @{ Text = "two`r`n  lines"; Want = '=two lines' }
        @{ Text = 'Failed to get queues: nobody knows'; Want = '=Failed to get queues: nobody knows' }
        @{ Text = 'Failed to get transport rules: no connection to the server: gone'; Want = '=no connection to the server: gone' }
        @{ Text = 'ERROR getting agent logs: no connection to the server: gone'; Want = '=no connection to the server: gone' }
        @{ Text = 'EX1: silent; all but the connected server (the server list was not read: denied)'; Want = 'EX1=silent', 'All but the connected server=the server list was not read: denied' }
        @{ Text = 'internal (system DNS): timeout; external (8.8.8.8): refused'; Want = 'internal (system DNS)=timeout', 'external (8.8.8.8)=refused' }
    ) {
        @(Split-ServerReason -Text $Text -Server 'EX1', 'EX2', 'EX10', 'EX.1', $null | ForEach-Object { "$($_.Server)=$($_.Reason)" }) | Should -Be $Want
    }

    It 'nothing is known of the servers: the text stays whole' {
        (Split-ServerReason -Text 'EX1: a; EX2: b').Reason | Should -Be 'EX1: a; EX2: b'
    }
}

Describe 'The store' {
    BeforeEach {
        Reset-AppState
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
    }

    It 'the same server and reason is one entry with every table, another reason another one' {
        Set-AppProblem -Tab 'Queues' -Table 'Queues' -At $script:At -Problem @(New-Problem -Kind Incomplete -Text 'EX2: no answer')
        Set-AppProblem -Tab 'Queues' -Table 'Recent errors' -At $script:At.AddSeconds(5) -Problem @(New-Problem -Kind Failed -Text "Failed to get recent errors: ex2: No  answer.")
        Set-AppProblem -Tab 'Queues' -Table 'Messages' -At $script:At -Problem @((New-Problem -Kind Failed -Text 'access denied'), (New-Problem -Kind Limit -Text 'only 1000' -Server 'EX2'))
        & $script:Said 'Queues' | Should -Be @(
            'EX2|no answer|Queues: incomplete at 10:20:30 + Recent errors: not read at 10:20:35'
            'EX2|only 1000|Messages: limit reached at 10:20:30'
            'EX1|access denied|Messages: not read at 10:20:30'
        )
        & $script:Said 'Logs' | Should -BeNullOrEmpty
    }

    It 'a lost connection is one entry for all tables of the tab' {
        Set-AppProblem -Tab 'T' -Table 'Transport rules' -At $script:At -Problem @(New-Problem -Kind Failed -Text 'Failed to get transport rules: no connection to the server: gone')
        Set-AppProblem -Tab 'T' -Table 'Certificates' -At $script:At -Problem @(New-Problem -Kind Failed -Text 'Failed to get Exchange certificates: no connection to the server: gone')
        & $script:Said 'T' | Should -Be 'EX1|no connection to the server: gone|Transport rules: not read at 10:20:30 + Certificates: not read at 10:20:30'
    }

    It 'connected by <Server>, listed as <Listed>: <Want>' -TestCases @(
        @{ Server = 'ex1.lab.local'; Listed = 'EX1', 'EX2'; Want = 'EX1' }
        @{ Server = 'EX1'; Listed = 'ex1.lab.local', 'EX2'; Want = 'ex1.lab.local' }
        @{ Server = 'mail.lab.local'; Listed = 'EX1', 'EX2'; Want = 'mail.lab.local' }
        # Two servers of that name: nobody knows which
        @{ Server = 'ex1.lab.local'; Listed = 'ex1.a.local', 'ex1.b.local'; Want = 'ex1.lab.local' }
    ) {
        Set-AppConnected -Server $Server -TransportServers $Listed
        Set-AppProblem -Tab 'T' -Table 'A' -Problem @((New-Problem -Kind Failed -Text 'gone'), (New-Problem -Kind Failed -Text "${Server}: gone"), (New-Problem -Kind Failed -Text 'gone' -Server 'EX2'))
        @(Get-AppProblem -Tab 'T' | ForEach-Object { "$($_.Server) $($_.Reason)" }) | Should -Be "$Want gone", 'EX2 gone'
    }

    It 'the same reason of two servers is two entries; the same told twice is one line' {
        Set-AppProblem -Tab 'T' -Table 'A' -At $script:At -Problem @(New-Problem -Kind Incomplete -Text 'EX1: silent; EX2: silent; EX1: silent')
        & $script:Said 'T' | Should -Be 'EX1|silent|A: incomplete at 10:20:30', 'EX2|silent|A: incomplete at 10:20:30'
    }

    It 'a read takes the place of the one before it, of its own table only' {
        Set-AppProblem -Tab 'T' -Table 'A' -Problem @(New-Problem -Kind Failed -Text 'one')
        Set-AppProblem -Tab 'T' -Table 'B' -Problem @(New-Problem -Kind Failed -Text 'two')
        Set-AppProblem -Tab 'T' -Table 'A' -Problem @(New-Problem -Kind Failed -Text 'three')
        @(Get-AppProblem -Tab 'T' | ForEach-Object { $_.Reason }) | Should -Be 'three', 'two'
        Set-AppProblem -Tab 'T' -Table 'A'
        @(Get-AppProblem -Tab 'T' | ForEach-Object { $_.Reason }) | Should -Be 'two'
    }

    It '<Way> clears all but what asked no Exchange server' -TestCases @(
        @{ Way = 'Disconnect'; Do = { Set-AppDisconnected } }, @{ Way = 'another Connect'; Do = { Set-AppConnected -Server 'EX2' } }
    ) {
        Set-AppProblem -Tab 'A' -Table 'A' -Problem @(New-Problem -Kind Failed -Text 'one')
        Set-AppProblem -Tab 'B' -Table 'Dns' -AnyConnection -Problem @(New-Problem -Kind Failed -Text 'two')
        & $Do
        @(foreach ($t in 'A', 'B') { Get-AppProblem -Tab $t | ForEach-Object { $_.Reason } }) | Should -Be 'two'
    }

    It 'who a problem is about: the text, else what the tab says, else the connected server, else this computer' {
        Set-AppProblem -Tab 'T' -Table 'T' -Problem @((New-Problem -Kind Failed -Text 'EX2: a' -Server 'S'), (New-Problem -Kind Failed -Text 'b' -Server 'S'), (New-Problem -Kind Failed -Text 'c'))
        @(Get-AppProblem -Tab 'T' | ForEach-Object { "$($_.Server) $($_.Reason)" }) | Should -Be 'EX2 a', 'S b', 'EX1 c'
        Set-AppDisconnected
        Set-AppProblem -Tab 'T' -Table 'T' -Problem @(New-Problem -Kind Failed -Text '')
        @(Get-AppProblem -Tab 'T' | ForEach-Object { "$($_.Server) $($_.Reason)" }) | Should -Be 'This computer no reason was given'
    }
}

Describe 'Texts' {
    It 'the empty area says when nothing was read, or not everything of nothing' {
        Get-ProblemTableText -State (& $script:State 'Failed' 'x') | Should -Be 'Not read at 10:20:30, see Problems'
        # A limit too: the newest files had nothing, the older ones were not opened
        foreach ($k in 'Incomplete', 'Limit') { Get-ProblemTableText -State (& $script:State $k 'x') -Total 0 | Should -Be 'Nothing found at 10:20:30, but not everything was read, see Problems' }
        Get-ProblemTableText -State (& $script:State 'Incomplete' 'x') -Total 3 | Should -Be ''
        Get-ProblemTableText -State (& $script:State 'Limit' 'x') -Total 3 | Should -Be ''
        Get-ProblemTableText -State $script:Good -Total 0 | Should -Be ''
    }

    It 'the copy has the tab, and of every entry the server, the reason and the tables' {
        $view = Get-ProblemsView -Tab 'Queues' -Entry @(
            [PSCustomObject]@{ Server = 'EX2'; Reason = 'no answer'; Tables = @('Queues: incomplete at 10:20:30', 'Recent errors: not read at 10:20:35') }
            [PSCustomObject]@{ Server = 'EX1'; Reason = 'denied'; Tables = @('Messages: not read at 10:20:30') })
        "$($view.Count)|$($view.Badge)|$($view.Name)" | Should -Be '2|_Problems: 2|2 problems on the Queues tab'
        $view.Text -split "`r`n" | Should -Be @('ExchangeRetry, 2 problems on the Queues tab', '', 'EX2', '  no answer', '  - Queues: incomplete at 10:20:30', '  - Recent errors: not read at 10:20:35', '', 'EX1', '  denied', '  - Messages: not read at 10:20:30')
        $view.Note | Should -Not -Match 'Warnings'
        (Get-ProblemsView -Tab 'Dashboard' -Entry @([PSCustomObject]@{ Tables = @('Exchange servers: warning at 10:20:30') })).Note | Should -Match 'stay until the next connection'
        (Get-ProblemsView -Tab 'Queues' -Entry @($null)).Count | Should -Be 0
        (Get-ProblemsView -Tab 'Queues' -Entry @([PSCustomObject]@{ Tables = @() })).Name | Should -Be '1 problem on the Queues tab'
    }
}

Describe 'Every tab reports the same way' {
    It 'a table without an answer says so in its own area: <Table>' -TestCases @(
        @{ File = 'Queues'; Table = 'GridQueues'; Head = 'HeadQueues' }, @{ File = 'Queues'; Table = 'GridMessages'; Head = 'HeadMessages' }, @{ File = 'Queues'; Table = 'GridErrors'; Head = 'HeadErrors' }
        @{ File = 'Tracking'; Table = 'GridTracking'; Head = 'HeadResults' }
        @{ File = 'Logs'; Table = 'GridProtocol'; Head = 'HeadLogs' }, @{ File = 'Logs'; Table = 'GridConnectivity'; Head = 'HeadLogs' }, @{ File = 'Logs'; Table = 'GridSearch'; Head = 'HeadLogs' }
        @{ File = 'Diagnostics'; Table = 'TxtDns'; Head = 'HeadDns' }, @{ File = 'Diagnostics'; Table = 'GridRules'; Head = 'HeadRules' }, @{ File = 'Diagnostics'; Table = 'GridCerts'; Head = 'HeadCerts' }, @{ File = 'Diagnostics'; Table = 'TxtBindings'; Head = 'HeadCerts' }
        @{ File = 'Reports'; Table = 'TxtReport'; Head = 'HeadReport' }, @{ File = 'Reports'; Table = 'GridSender'; Head = 'HeadReport' }, @{ File = 'Reports'; Table = 'GridConnector'; Head = 'HeadReport' }
        @{ File = 'Headers'; Table = 'GridHops'; Head = 'HeadResult' }, @{ File = 'Headers'; Table = 'GridHeaders'; Head = 'HeadResult' }, @{ File = 'Headers'; Table = 'TxtSummary'; Head = 'HeadResult' }
    ) {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot "xaml/$File.xaml"))
        $at = $xml.SelectSingleNode("//*[@*[local-name()='Name']='$Table']")
        # In the same cell of the same Grid, after the table so that it is over it
        $note = @($at.SelectNodes("following-sibling::*[local-name()='TextBlock']") | Where-Object { $_.GetAttribute('Text') -eq "{Binding DataContext.Empty, ElementName=$Head}" -and $_.GetAttribute('Grid.Row') -eq $at.GetAttribute('Grid.Row') })
        $note.Count | Should -Be 1
        $note[0].GetAttribute('Style') | Should -Be '{DynamicResource EmptyNote}'
        $at.ParentNode.LocalName | Should -Be 'Grid'
        $xml.SelectNodes("//*[@*[local-name()='Name']='$Head']").Count | Should -Be 1
    }

    It 'every table a tab reports has its icon, and every icon its table' {
        $code = @{}
        foreach ($f in Get-ChildItem (Join-Path $script:GuiRoot 'tabs') -Filter '*.ps1') { $code[$f.BaseName] = [System.IO.File]::ReadAllText($f.FullName) }
        # Reported as a literal name, or as the title of a log mode or the type of a report
        $told = foreach ($text in $code.Values) { foreach ($m in [regex]::Matches($text, "Set-ShellProblem -Tab '([^']+)' -Table (?:'([^']+)'|`"(Report) \`$Type`"|\`$m\.(Title))")) { "$($m.Groups[1].Value)/$(@($m.Groups[2, 3, 4].Value | Where-Object { $_ })[0])" } }
        $all = @($code.Values | ForEach-Object { [regex]::Matches($_, 'Set-ShellProblem ').Count } | Measure-Object -Sum).Sum
        @($told).Count | Should -Be $all -Because 'every call must be understood here'
        $code.Keys | ForEach-Object { [regex]::Matches($code[$_], "Problems\[|Set-AppProblem|\bMark\w+\.(Visibility|Tag)").Count | Should -Be 0 -Because "$_ must leave the icons to the shell" }
        $script:Marked = @{}
        foreach ($f in Get-ChildItem (Join-Path $script:GuiRoot 'xaml') -Filter '*.xaml') {
            $xml = [xml][System.IO.File]::ReadAllText($f.FullName)
            foreach ($b in $xml.SelectNodes("//*[local-name()='Button' and @Style='{DynamicResource ProblemMark}']")) {
                $name = $b.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
                # Its style decides about these
                $b.Attributes.Count | Should -Be 2 -Because $name
                $code[$f.BaseName] | Should -Match "Button (= )?\`$ui\.$name\b" -Because "$name must be tied to a table"
                # Right after the title, so before every button of the head
                if ($name -notin 'MarkPaths', 'MarkDomains') { "$($b.PreviousSibling.PreviousSibling.LocalName) $($b.PreviousSibling.PreviousSibling.Style) $($b.PreviousSibling.Style)" | Should -Match 'BarTitle|TitleText|HeadLevelText' -Because $name }
                $script:Marked["$($f.BaseName)/$name"] = $true
            }
        }
        $ties = @($code.Values | ForEach-Object { [regex]::Matches($_, 'Button (= )?\$ui\.Mark\w+') }).Count
        $ties | Should -Be $script:Marked.Count
        foreach ($t in $told | Sort-Object -Unique) {
            $tab, $table = $t -split '/'
            $of = @($code.Values | Where-Object { $_ -match "Add-ProblemMark [^\n]*-Tab '$tab'" })
            $of.Count | Should -Be 1 -Because $t
            if ($table -eq 'Title') { $of[0] | Should -Match 'Add-ProblemMark [^\n]*Modes\[\$script:App\.Logs\.Mode\]\.Title' }
            else { $of[0] | Should -Match "(Add-ProblemMark [^\n]*|Table = )['`"{][^\n]*\b$table" -Because $t }
        }
    }

    It 'the icon keeps its place while it is hidden, and its tooltip is its name for a screen reader' {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Theme.xaml'))
        $style = $xml.SelectSingleNode("//*[local-name()='Style' and @*[local-name()='Key']='ProblemMark']")
        $set = @{}
        foreach ($s in $style.ChildNodes | Where-Object { $_.LocalName -eq 'Setter' }) { $set[$s.GetAttribute('Property')] = $s.GetAttribute('Value') }
        # Collapsed would move the buttons behind it
        $set['Visibility'] | Should -Be 'Hidden'
        [int]$set['Width'] | Should -BeGreaterThan 0
        foreach ($p in 'ToolTip', 'AutomationProperties.Name') { $set[$p] | Should -Be '{Binding Tag, RelativeSource={RelativeSource Self}}' -Because $p }
    }

    It 'no tab has a red line of its own, and every red state carries its problems' {
        foreach ($f in Get-ChildItem (Join-Path $script:GuiRoot 'xaml') -Filter '*.xaml') {
            [System.IO.File]::ReadAllText($f.FullName) | Should -Not -Match 'PanelNote|Binding (Has)?Note[,}].*PanelNote|HasNote' -Because $f.Name
        }
        $read = [PSCustomObject]@{ Errors = @('EX1: a'); LimitedServers = @('EX1 (FAIL)', 'local'); ResultSize = 5 }
        $states = @(
            Get-ReadFailureView -Label 'x' -Reason 'a'
            Get-QueueStateView -Errors 'EX1: a'
            Get-QueuesUnavailableView -Reason 'a'
            Get-TrackingResultView -Read $read
            Get-ServerReadView -Server 'EX1' -Missing 'x' -Failures 'a'
            Get-StatisticsStateView -Data ([PSCustomObject]@{ Complete = $false; Errors = @('EX1: a') })
            Get-ReportStateView -Failures 'S: a'
        )
        foreach ($s in $states) { "$($s.Level) $(@($s.Problems).Count -gt 0) $($s.At -is [datetime])" | Should -Be 'Error True True' }
        @((Get-TrackingResultView -Read $read).Problems | ForEach-Object { "$($_.Kind)|$($_.Server)|$($_.Text)" }) | Should -Be @(
            'Incomplete||EX1: a'
            'Limit|EX1|Only the first 5 FAIL events were read, more may exist: narrow the period or the filter'
            'Limit||Only the first 5 events were read, more may exist: narrow the period or the filter')
    }
}

Describe 'Badge and window' {
    BeforeEach {
        & $script:Reset
        foreach ($t in 'Queues', 'Logs') { [void]$script:Ui.Tabs.Items.Add([PSCustomObject]@{ Header = $t }); $script:App.Tabs.Add(@{}) }
        $script:Ui.Tabs.SelectedIndex = 0
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        $script:Badge = { "$($script:Ui.BtnProblems.Visibility)|$($script:Ui.BtnProblems.Content)|$($script:Ui.BtnProblems.Tag)" }
    }

    It 'the badge is of the open tab, and hidden without a problem' {
        Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State (& $script:State 'Failed' 'EX1: a; EX2: b')
        & $script:Badge | Should -Be 'Visible|_Problems: 2|2 problems on the Queues tab'
        Set-ShellProblem -Tab 'Logs' -Table 'Matches' -State (& $script:State 'Limit' 'more rows')
        & $script:Badge | Should -Match '^Visible\|_Problems: 2\|'
        $script:Ui.Tabs.SelectedIndex = 1
        # A row picked in a table of the tab is no change of the tab
        & $script:Handlers['Tabs.SelectionChanged'] $script:Ui.Tabs ([PSCustomObject]@{ OriginalSource = 'a table' })
        & $script:Badge | Should -Match '^Visible\|_Problems: 2\|'
        & $script:Handlers['Tabs.SelectionChanged'] $script:Ui.Tabs ([PSCustomObject]@{ OriginalSource = $script:Ui.Tabs })
        & $script:Badge | Should -Be 'Visible|_Problems: 1|1 problem on the Logs tab'
        Set-ShellProblem -Tab 'Logs' -Table 'Matches' -State $script:Good
        & $script:Badge | Should -Match '^Collapsed'
        $script:Ui.Tabs.SelectedIndex = 0
        Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State $script:Good
        & $script:Badge | Should -Be 'Collapsed|_Problems: 0|0 problems on the Queues tab'
    }

    It 'what asked no Exchange server stays on the badge over Disconnect' {
        Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State (& $script:State 'Failed' 'a')
        Set-ShellProblem -Tab 'Queues' -Table 'Dns' -State (& $script:State 'Failed' 'b') -AnyConnection
        & $script:Click 'BtnDisconnect'
        & $script:Badge | Should -Match '^Visible\|_Problems: 1\|'
        @(Get-AppProblem -Tab 'Queues' | ForEach-Object { $_.Reason }) | Should -Be 'b'
    }

    It 'Disconnect hides it, also when a tab cannot be cleared' {
        Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State (& $script:State 'Failed' 'a')
        $script:App.Tabs[0].Clear = { throw 'broken' }
        { & $script:Click 'BtnDisconnect' } | Should -Throw '*broken*'
        & $script:Badge | Should -Match '^Collapsed'
    }

    Context 'Icon in the head of a table' {
        BeforeEach {
            $script:Mark = { param([string]$Name) & $script:NewControl $Name @{ Tag = ''; Visibility = 'Hidden' } 'Click' }
            $script:One = & $script:Mark 'One'
            $script:Shared = & $script:Mark 'Shared'
            $script:Open = 'Protocol'
            Add-ProblemMark -Button $script:One -Tab 'Queues' -Table 'Queues'
            Add-ProblemMark -Button $script:Shared -Tab 'Logs' -Table { $script:Open }
            $script:Look = { "$($script:One.Visibility) '$($script:One.Tag)' $($script:Shared.Visibility) '$($script:Shared.Tag)'" }
        }

        It 'follows the reads of its own table, on every tab, and a good read takes it away' {
            Set-ShellProblem -Tab 'Queues' -Table 'Recent errors' -State (& $script:State 'Failed' 'a')
            & $script:Look | Should -Be "Hidden '' Hidden ''"
            Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State (& $script:State 'Incomplete' 'EX1: a; EX2: b')
            # Its tab is not the open one
            Set-ShellProblem -Tab 'Logs' -Table 'Protocol' -State (& $script:State 'Limit' 'more')
            & $script:Look | Should -Be "Visible 'Queues: 2 problems, open the list' Visible 'Protocol: 1 problem, open the list'"
            & $script:WrongMarks | Should -BeNullOrEmpty
            Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State $script:Good
            & $script:Look | Should -Be "Hidden '' Visible 'Protocol: 1 problem, open the list'"
            # The badge still counts the other table
            & $script:Badge | Should -Match '^Visible\|_Problems: 1\|'
        }

        It 'a head that several tables share has the icon of the table it shows' {
            Set-ShellProblem -Tab 'Logs' -Table 'Search' -State (& $script:State 'Failed' 'a')
            & $script:Look | Should -Be "Hidden '' Hidden ''"
            $script:Open = 'Search'
            Show-ShellProblems
            & $script:Look | Should -Be "Hidden '' Visible 'Search: 1 problem, open the list'"
        }

        It 'Disconnect takes it away, but not that of a table that asked no server' {
            Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State (& $script:State 'Failed' 'a')
            Set-ShellProblem -Tab 'Logs' -Table 'Protocol' -State (& $script:State 'Failed' 'b') -AnyConnection
            & $script:Click 'BtnDisconnect'
            & $script:Look | Should -Be "Hidden '' Visible 'Protocol: 1 problem, open the list'"
        }

        It 'a click opens the same window as the badge' {
            Mock Show-ProblemsWindow { $script:Windows++ }
            $script:Windows = 0
            & $script:Click 'One'; & $script:Click 'Shared'; & $script:Click 'BtnProblems'
            $script:Windows | Should -Be 3
        }
    }

    Context 'Window' {
        BeforeEach {
            $resources = [PSCustomObject]@{ MergedDictionaries = [System.Collections.ArrayList]@('theme') }
            $script:App.Window | Add-Member NoteProperty Resources $resources
            $script:Win = [PSCustomObject]@{ Resources = [PSCustomObject]@{ MergedDictionaries = [System.Collections.ArrayList]@() }; Owner = $null }
            $script:Win | Add-Member ScriptMethod ShowDialog { & $script:WhileOpen }
            $script:App.XamlRoot = 'x'
            Mock Import-Xaml { $script:Win }
            Mock Get-XamlElement { @{ Page = [PSCustomObject]@{ DataContext = $null }; LblCopied = [PSCustomObject]@{ Text = '' }; BtnCopy = & $script:NewControl 'BtnCopy' @{ IsEnabled = $true } 'Click' } }
            $script:Copied = @()
            Mock Set-ClipboardText { $script:Copied += $Text }
            Set-ShellProblem -Tab 'Queues' -Table 'Queues' -State (& $script:State 'Failed' 'EX2: b')
        }

        It 'follows the reads while it is open, and says when no problem is left' {
            $script:Seen = @()
            $script:WhileOpen = {
                $p = $script:App.Ui.Problems
                $look = { $script:Seen += "$($p.Page.DataContext.Entries.Count) $($p.BtnCopy.IsEnabled) $($p.Page.DataContext.Note)" }
                & $look
                & $script:Click 'BtnCopy'
                $script:Seen += $p.LblCopied.Text
                # The same again changes nothing, not even the word beside the button
                $same = $p.Page.DataContext
                Show-ShellProblems
                $script:Seen += [object]::ReferenceEquals($same, $p.Page.DataContext)
                Set-ShellProblem -Tab 'Queues' -Table 'Recent errors' -State (& $script:State 'Failed' 'EX1: c')
                & $look
                $script:Seen += "[$($p.LblCopied.Text)]"
                foreach ($t in 'Queues', 'Recent errors') { Set-ShellProblem -Tab 'Queues' -Table $t -State $script:Good }
                & $look
                Show-ProblemsWindow
            }
            & $script:Click 'BtnProblems'
            $script:Seen | Should -Be @(
                '1 True 1 problem on the Queues tab. A good read of the same table takes its problems away.', 'Copied', 'True'
                '2 True 2 problems on the Queues tab. A good read of the same table takes its problems away.', '[]'
                '0 False No problems on the Queues tab any more.')
            $script:Copied | Should -Be "ExchangeRetry, 1 problem on the Queues tab`r`n`r`nEX2`r`n  b`r`n  - Queues: not read at 10:20:30"
            Should -Invoke Import-Xaml -Times 1 -Exactly
            $script:App.Ui.Problems | Should -BeNullOrEmpty
            $script:Win.Resources.MergedDictionaries | Should -Be 'theme'
        }

        It 'a window that fails to open can be opened again; a clipboard in use is said' {
            $script:WhileOpen = { throw 'no screen' }
            { & $script:Click 'BtnProblems' } | Should -Throw '*no screen*'
            $script:App.Ui.Problems | Should -BeNullOrEmpty
            Mock Set-ClipboardText { throw 'in use' }
            $script:WhileOpen = { & $script:Click 'BtnCopy'; $script:Seen = $script:App.Ui.Problems.LblCopied.Text }
            & $script:Click 'BtnProblems'
            $script:Seen | Should -Be 'Copy error: in use'
        }
    }
}

Describe 'The real badge and window' -Skip:(-not $script:OnWindows) {
    It 'opens from the badge, scrolls when long, ticks go on, Escape closes it' {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        & $script:Reset
        Initialize-Shell -Settings @{ LastServer = 'EX1'; WpfWindow = @{ Width = 1280; Height = 720 } }
        New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        Mock Get-ShellScreen { @{ Left = 0; Top = 0; Width = 1280; Height = 720 } }
        $grid = New-Object System.Windows.Controls.DataGrid
        Add-ShellTab -Title 'Sample' -Root $grid -Actions @{ Tick = { $script:Seen.Ticks++; if ($script:Seen.Ticks -eq 5) { & $script:WhileOpen } } }
        Set-AppConnected -Server 'EX1' -TransportServers @('EX1')
        $script:Seen = @{ Ticks = 0 }
        $script:WhileOpen = {
            try {
                $p = $script:App.Ui.Problems
                $w = [System.Windows.Window]::GetWindow($p.Page)
                $w.UpdateLayout()
                $script:Seen.Title = $w.Title
                $script:Seen.Fits = $w.ActualHeight -le 720
                $page = @($p.Page.Children | Where-Object { $_ -is [System.Windows.Controls.ScrollViewer] })[0]
                $script:Seen.Scrolls = $page.ScrollableHeight -gt 0
                $key = New-Object System.Windows.Input.KeyEventArgs ([System.Windows.Input.Keyboard]::PrimaryDevice), ([System.Windows.PresentationSource]::FromVisual($w)), 0, ([System.Windows.Input.Key]::Escape)
                $key.RoutedEvent = [System.Windows.Input.Keyboard]::KeyDownEvent
                [void][System.Windows.Input.InputManager]::Current.ProcessInput($key)
            } catch { $script:Seen.Error = "$_" }
            $script:App.Closing = $true
            foreach ($o in @($script:App.Window.OwnedWindows)) { $script:Seen.Left = $true; $o.Close() }
        }
        $script:App.Window.Add_ContentRendered({
            try {
                $many = @(1..40 | ForEach-Object { New-Problem -Kind Failed -Text "reason $_" })
                Set-ShellProblem -Tab 'Sample' -Table 'Sample' -State ([PSCustomObject]@{ At = Get-Date; Problems = $many })
                $script:App.Window.UpdateLayout()
                $b = $script:App.Ui.Shell.BtnProblems
                $script:Seen.Badge = "$($b.IsVisible) $($b.Content) $([System.Windows.Automation.AutomationProperties]::GetName($b)) $($b.Background.Color)"
                $b.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
                $script:Seen.Closed = $null -eq $script:App.Ui.Problems
            } catch { $script:Seen.Error = "$_" }
            $script:App.Closing = $false
            $script:App.Window.Close()
        })
        Show-ShellWindow
        $script:App.Window.Dispatcher.Invoke([System.Action] {}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $script:Seen.Error | Should -BeNullOrEmpty
        $script:Seen.Badge | Should -Be 'True _Problems: 40 40 problems on the Sample tab #FFC00000'
        $script:Seen.Title | Should -Be 'Problems: Sample'
        $script:Seen.Fits | Should -BeTrue
        $script:Seen.Scrolls | Should -BeTrue
        $script:Seen.Left | Should -BeNullOrEmpty -Because 'Escape has closed it'
        $script:Seen.Closed | Should -BeTrue
    }
}
