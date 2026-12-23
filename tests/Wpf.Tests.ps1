# The WPF window (docs/gui-wpf.md, step 7). Its functions and the handlers it really
# adds run against stand-ins of the controls, so most of this needs no Windows. The
# last block loads the XAML and opens the window, on Windows only.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell', 'Follow', 'tabs/Dashboard') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false

    $script:XamlFiles = @(Get-ChildItem -Path (Join-Path $script:GuiRoot 'xaml') -Filter '*.xaml')
    $script:CodeFiles = @(Get-ChildItem -Path $script:GuiRoot -Recurse -Filter '*.ps1') + @(Get-Item (Join-Path $script:RepoRoot 'ExchangeRetry.ps1'))
    $script:ReadXml = { param($File) $x = New-Object System.Xml.XmlDocument; $x.LoadXml([System.IO.File]::ReadAllText($File.FullName)); , $x }
    $script:ReadAst = { param($File) [System.Management.Automation.Language.Parser]::ParseFile($File.FullName, [ref]$null, [ref]$null) }

    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
}

AfterAll {
    Set-AsyncExchangeModule -Path $null
    Set-AsyncUi
}

Describe 'XAML files' {
    It 'are valid XML, ASCII, without a class and without handlers' {
        $script:XamlFiles.Count | Should -BeGreaterThan 1
        $bad = foreach ($f in $script:XamlFiles) {
            if ([System.IO.File]::ReadAllText($f.FullName) -match '[^\x00-\x7F]') { "$($f.Name): not ASCII" }
            foreach ($a in (& $script:ReadXml $f).SelectNodes('//@*')) {
                if ($a.LocalName -eq 'Class' -or $a.LocalName -cmatch '^(Preview\w+|Click|DoubleClick|Checked|Unchecked|Loaded|Unloaded|Initialized|Closing|Closed|Activated|ContentRendered|Opened|\w*Changed|\w*(Key|Mouse|Got|Lost|Drag|Touch|Stylus)(Down|Up|Move|Enter|Leave|Focus|Wheel|Over)\w*|Scroll|Sorting|Handler)$') { "$($f.Name): $($a.Name)" }
            }
        }
        $bad | Should -BeNullOrEmpty
    }

    It 'have every element the code uses, and the code uses every named one' {
        # The shell with MainWindow.xaml, each tab with the file of its name
        $pairs = @(@{ Area = 'Shell'; Xaml = 'MainWindow.xaml'; Code = 'Shell.ps1' }, @{ Area = 'Result'; Xaml = 'ResultWindow.xaml'; Code = 'ResultWindow.ps1' }, @{ Area = 'Problems'; Xaml = 'Problems.xaml'; Code = 'Problems.ps1' }) + @(
            Get-ChildItem (Join-Path $script:GuiRoot 'tabs') -Filter '*.ps1' | ForEach-Object { @{ Area = $_.BaseName; Xaml = "$($_.BaseName).xaml"; Code = $_.Name } })
        $pairs.Count | Should -Be ($script:XamlFiles.Count - 1) -Because 'only Theme.xaml has no code'
        foreach ($p in $pairs) {
            $xml = & $script:ReadXml ($script:XamlFiles | Where-Object Name -EQ $p.Xaml)
            $names = @($xml.SelectNodes('//@*[local-name()="Name" and namespace-uri()="http://schemas.microsoft.com/winfx/2006/xaml"]') | ForEach-Object Value)
            $used = foreach ($f in $script:CodeFiles) {
                (& $script:ReadAst $f).FindAll({ param($n) $n -is [System.Management.Automation.Language.MemberExpressionAst] }, $true) |
                    Where-Object { "$($_.Expression)" -eq "`$script:App.Ui.$($p.Area)" -or ("$($_.Expression)" -eq '$ui' -and $f.Name -eq $p.Code) } | ForEach-Object { "$($_.Member)" }
            }
            $used = @($used | Select-Object -Unique)
            $used.Count | Should -BeGreaterThan 2 -Because $p.Area
            @($used | Where-Object { $names -cnotcontains $_ }) | Should -BeNullOrEmpty -Because "$($p.Code) asks for it"
            # BtnJobs and BtnColumns show and hide something by a binding
            @($names | Where-Object { $used -cnotcontains $_ -and $_ -notin 'BtnJobs', 'BtnColumns' }) | Should -BeNullOrEmpty -Because "nothing uses it in $($p.Xaml)"
        }
    }

    It 'take only keys that exist, and none by DynamicResource in a table column' {
        $theme = & $script:ReadXml ($script:XamlFiles | Where-Object Name -EQ 'Theme.xaml')
        $keyPath = '//@*[local-name()="Key"]'
        $keys = @($theme.SelectNodes($keyPath) | ForEach-Object Value)
        $bad = foreach ($f in $script:XamlFiles) {
            $xml = & $script:ReadXml $f
            $own = @($xml.SelectNodes($keyPath) | ForEach-Object Value)
            foreach ($a in $xml.SelectNodes('//@*')) {
                foreach ($m in [regex]::Matches($a.Value, '\{(Dynamic|Static)Resource (\w+)\}')) {
                    $known = if ($m.Groups[1].Value -eq 'Static') { $own } else { $own + $keys }
                    if ($known -cnotcontains $m.Groups[2].Value) { "$($f.Name): $($m.Value)" }
                    # Does nothing there, without a word (docs/gui-wpf.md, 2.2)
                    if ($m.Groups[1].Value -eq 'Dynamic' -and $a.OwnerElement.LocalName -match '^DataGrid\w*Column$') { "$($f.Name): $($m.Value) in a column" }
                }
            }
        }
        $bad | Should -BeNullOrEmpty
    }

    It 'give font sizes in points, only in the theme: 11 for the window, 10.5 for tables' {
        $sizes = foreach ($f in $script:XamlFiles) {
            $xml = & $script:ReadXml $f
            foreach ($a in $xml.SelectNodes('//@FontSize')) { "$($f.Name) $($a.Value)" }
            foreach ($s in $xml.SelectNodes('//*[local-name()="Setter" and @Property="FontSize"]')) { "$($f.Name) $($s.ParentNode.Attributes['TargetType'].Value) $($s.GetAttribute('Value'))" }
        }
        @($sizes | Where-Object { $_ -notmatch '^Theme\.xaml \w+ [\d.]+pt$' }) | Should -BeNullOrEmpty
        $sizes | Should -Contain 'Theme.xaml Window 11pt'
        $sizes | Should -Contain 'Theme.xaml DataGrid 10.5pt'
    }

    It 'give the rows of a table no room for a row header: it shifted rows made on a hidden tab' {
        $theme = & $script:ReadXml ($script:XamlFiles | Where-Object Name -EQ 'Theme.xaml')
        $theme.SelectSingleNode('//*[local-name()="Style" and @TargetType="DataGrid"]/*[@Property="RowHeaderWidth"]/@Value').Value | Should -Be '0'
    }
}

Describe 'Code of the window' {
    It 'uses no timer of the window, and a message box only in Dialogs.ps1 and before there is a window' {
        foreach ($f in $script:CodeFiles) {
            $text = [System.IO.File]::ReadAllText($f.FullName)
            $text | Should -Not -Match 'DispatcherTimer|Forms\.Timer|Timers\.Timer' -Because $f.Name
            # The start script may fail before Dialogs.ps1 is loaded
            if ($f.Name -eq 'ExchangeRetry.ps1') { $text = $text -replace '(?s)function Show-StartFailure \{.*?\n\}' }
            if ($f.Name -ne 'Dialogs.ps1') { $text | Should -Not -Match '\]::Show\(' -Because $f.Name }
        }
    }

    It 'handlers read no local variable of the function that added them' {
        $automatic = '_', 'true', 'false', 'null'
        $count = 0
        # The callbacks of lib/Connection.ps1 run just as late
        $bad = foreach ($f in $script:CodeFiles + @(Get-Item (Join-Path $script:RepoRoot 'lib/Connection.ps1'))) {
            foreach ($b in (& $script:ReadAst $f).FindAll({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true)) {
                # '$x = { ... }' is called by the same function while it still runs
                $p = $b.Parent
                if ($p -is [System.Management.Automation.Language.CommandExpressionAst] -and $p.Parent -is [System.Management.Automation.Language.AssignmentStatementAst]) { continue }
                $count++
                $own = @($b.ScriptBlock.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] }, $true) | ForEach-Object { $_.Name.VariablePath.UserPath })
                $own += @($b.ScriptBlock.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true) | ForEach-Object { "$($_.Left)".TrimStart('$') })
                foreach ($v in $b.ScriptBlock.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                    if ($v.VariablePath.IsScript -or $v.VariablePath.UserPath -in ($own + $automatic)) { continue }
                    "$($f.Name) line $($v.Extent.StartLineNumber): $v"
                }
            }
        }
        $count | Should -BeGreaterThan 15
        $bad | Should -BeNullOrEmpty
    }

    It 'the start script loads every file of gui/ and lib/ it needs' {
        $text = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'ExchangeRetry.ps1'))
        $loaded = @([regex]::Matches($text, "'((?:lib|gui)/[\w/]+\.ps1)'") | ForEach-Object { $_.Groups[1].Value })
        foreach ($rel in $loaded) { Join-Path $script:RepoRoot $rel | Should -Exist }
        $wanted = @(Get-ChildItem $script:GuiRoot -Recurse -Filter '*.ps1' | ForEach-Object { $_.FullName.Substring($script:RepoRoot.Length + 1).Replace('\', '/') }) +
            @(Get-ChildItem (Join-Path $script:RepoRoot 'lib') -Filter '*.ps1' | ForEach-Object { "lib/$($_.Name)" })
        @($wanted | Where-Object { $loaded -cnotcontains $_ }) | Should -BeNullOrEmpty
        foreach ($tab in Get-ChildItem (Join-Path $script:GuiRoot 'tabs') -Filter '*.ps1') { $text | Should -Match "\n    Initialize-$($tab.BaseName)Tab -XamlRoot" }
    }

    It 'the window, the CLI and every file show the same version' {
        $readme = [regex]::Match([System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'README.md')), '(?m)^\*\*(\d+\.\d+\.\d+)\*\*').Groups[1].Value
        $readme | Should -Match '^\d'
        $files = @(Get-ChildItem $script:RepoRoot -File -Filter '*.ps1') + @(Get-ChildItem (Join-Path $script:RepoRoot 'lib') -Filter '*.ps1') + @(Get-ChildItem $script:GuiRoot -Recurse -File)
        $seen = 0
        foreach ($f in $files) {
            foreach ($m in [regex]::Matches([System.IO.File]::ReadAllText($f.FullName), '(?:Version: |ExchangeRetry v)(\d+\.\d+\.\d+)')) { $seen++; $m.Groups[1].Value | Should -Be $readme -Because $f.Name }
        }
        $seen | Should -BeGreaterThan 14
    }
}

Describe 'The server field at the start' {
    It 'EXCHANGE_SERVER is <Env>, the last server <Last>: <Want>' -TestCases @(
        @{ Env = 'ex-env.x.test'; Last = 'last'; Want = 'ex-env.x.test' }, @{ Env = ''; Last = 'last'; Want = 'last' }, @{ Env = ''; Last = ''; Want = 'LOCAL' }
    ) {
        Mock Get-LocalExchangeServer { 'LOCAL' }
        $window = [PSCustomObject]@{ Resources = [PSCustomObject]@{ MergedDictionaries = [System.Collections.ArrayList]@() } }
        Mock Import-Xaml { $window }
        Mock Get-XamlElement { @{ CmbServer = & $script:NewCombo; CmbScope = & $script:NewCombo } }
        Initialize-Shell -Settings @{ LastServer = $Last; RecentServers = @('last', 'other') }
        $keep = $env:EXCHANGE_SERVER
        $env:EXCHANGE_SERVER = $Env
        try { New-ShellWindow -XamlRoot $script:GuiRoot } finally { $env:EXCHANGE_SERVER = $keep }
        $script:App.Ui.Shell.CmbServer.Text | Should -Be $Want
        $script:App.Ui.Shell.CmbServer.Items | Should -Be @('last', 'other')
    }
}

Describe 'Connect and Disconnect' {
    BeforeEach { & $script:Reset @{ LastScope = 'EX2' } }

    It 'Connect asks for the trimmed name and shows that it is on its way' {
        & $script:Click 'BtnConnect'
        $script:Started.Count | Should -Be 1
        $script:Started[0].Request.Parameters.Server | Should -Be 'EX1'
        & $script:Shown | Should -Be 'Connecting...|Busy|False|Visible'
        $script:Ui.LblStatus.Text | Should -Be 'Connecting to EX1...'
        $script:App.Ui.Shell.LblStatusTime.Text | Should -Match '^Last: \d\d:\d\d:\d\d$'
    }

    It 'an empty name only gives a message' {
        $script:Ui.CmbServer.Text = '  '
        & $script:Click 'BtnConnect'
        $script:Started.Count | Should -Be 0
        $script:Boxes | Should -Be @('Warning|Connect|Enter an Exchange server name.')
        & $script:Shown | Should -Be 'Not connected|Idle|True|Collapsed'
    }

    It 'in the shell: <Ems> and a snap-in: <Snapin> give the shell way: <Shell>' -TestCases @(
        @{ Ems = $true; Snapin = 'S'; Shell = $true }, @{ Ems = $true; Snapin = $null; Shell = $false }, @{ Ems = $false; Snapin = 'S'; Shell = $false }
    ) {
        $script:IsEMS = $Ems; $script:ExchangeSnapin = $Snapin
        try { & $script:Click 'BtnConnect' } finally { $script:IsEMS = $false; $script:ExchangeSnapin = $null }
        $script:Started[0].Request.Parameters.InShell | Should -Be $Shell
        $script:Started[0].Request.Parameters.AllowMissingModule | Should -Be ([bool]$Snapin)
    }

    It 'a good answer: state, module, scope, operator log, and the reads after them' {
        $script:Cleared = $null; $script:Reads = 0
        $script:App.Tabs.Add(@{ Clear = { param($t) $script:Cleared = $t; $script:Order += 'clear' }; Connected = { $script:Reads++; $script:Order += 'tabs' } })
        & $script:Click 'BtnConnect'
        & $script:Answer
        & $script:Shown | Should -Be 'Connected: EX1|Ok|True|Visible'
        $script:Ui.LblStatus.Text | Should -Be 'Connected to EX1'
        Get-AsyncExchangeModule | Should -Be 'mod1'
        $script:Recent | Should -Be 'EX1'
        $script:Ui.CmbScope.Items | Should -Be @('(All Servers)', 'EX1', 'EX2')
        $script:Ui.CmbScope.SelectedItem | Should -Be 'EX2'
        (Get-ShellScope).Server | Should -Be @('EX2')
        $script:Cleared | Should -Be 'No data from EX1 yet'
        $script:Order | Should -Be @('Connect EX1', 'clear', 'log Connect EX1', 'LogPaths', 'AcceptedDomains', 'tabs')
        $script:Boxes.Count | Should -Be 0
    }

    It 'a damaged server object is one entry on the Dashboard, gone with the next connection' {
        $script:Reply | Add-Member ServerWarnings @([PSCustomObject]@{ Server = 'BAD-1'; Text = 'The object BAD-1 has been corrupted' }) -Force
        $null = $script:App.Ui.Shell.Tabs.Items.Add([PSCustomObject]@{ Header = 'Dashboard' })
        $script:App.Ui.Shell.Tabs.SelectedIndex = 0
        & $script:Click 'BtnConnect'; & $script:Answer
        $e = @(Get-AppProblem -Tab 'Dashboard')
        "$($e.Count) $($e[0].Server)|$($e[0].Reason)" | Should -Be '1 BAD-1|The object BAD-1 has been corrupted'
        "$((Get-ProblemsView -Tab 'Dashboard' -Entry $e).Text)" | Should -Match 'Exchange servers: warning at'
        $script:App.Ui.Shell.BtnProblems.Visibility | Should -Be 'Visible'
        $script:Reply.ServerWarnings = @(); $script:Started = @()
        & $script:Click 'BtnConnect'; & $script:Answer
        $script:App.Ui.Shell.BtnProblems.Visibility | Should -Be 'Collapsed'
    }

    It 'an unread server list is said on the label and in Jobs, the scope keeps the reason' {
        & $script:Click 'BtnConnect'
        $script:Reply.TransportServers = @(); $script:Reply.TransportServersError = 'denied'
        & $script:Answer
        & $script:Shown | Should -Be 'Connected: EX1 (server list not read)|Warning|True|Visible'
        $script:JobLog | Should -Contain 'WARN Transport server list not read, (All Servers) covers EX1 only: denied'
        (Get-ShellScope).ScopeError | Should -Be 'denied'
        (Get-ShellScope).Server | Should -Be @('EX1')
    }

    It 'a refused first Connect: Connection failed, a message, no Disconnect' {
        & $script:Click 'BtnConnect'
        & $script:Started[0].OnError 'no answer' $script:Started[0].State
        & $script:Shown | Should -Be 'Connection failed|Error|True|Collapsed'
        $script:Ui.LblStatus.Text | Should -Be 'Connection to EX1 failed: no answer'
        $script:Boxes | Should -Be @('Error|Connection Error|Failed to connect to EX1: no answer')
        $script:AppState.Connected | Should -BeFalse
    }

    It 'a refused second Connect keeps the first connection and its name in the field' {
        & $script:Click 'BtnConnect'; & $script:Answer
        $script:Ui.CmbServer.Text = 'bad'
        & $script:Click 'BtnConnect'
        & $script:Started[-1].OnError 'unknown' $script:Started[-1].State
        & $script:Shown | Should -Be 'Connected: EX1 (connect to bad failed)|Warning|True|Visible'
        $script:Ui.CmbServer.Text | Should -Be 'EX1'
        Get-AsyncExchangeModule | Should -Be 'mod1'
        $script:Removed.Count | Should -Be 0
    }

    It 'a Connect job that cannot start is a failed Connect, without a message box' {
        $script:StartFails = 'no runspace'
        & $script:Click 'BtnConnect'
        & $script:Shown | Should -Be 'Connection failed|Error|True|Collapsed'
        $script:Boxes.Count | Should -Be 0
    }

    It 'a window that cannot finish after the switch says so: the jobs go to the new server' {
        $script:App.Tabs.Add(@{ Clear = { throw 'no grid' } })
        & $script:Click 'BtnConnect'; & $script:Answer
        & $script:Shown | Should -Be 'Connected: EX1 (setup incomplete: no grid)|Warning|True|Visible'
        $script:AppState.SetupError | Should -Be 'no grid' -Because 'the mark says it again when a lost server is back'
        $script:AppState.Server | Should -Be 'EX1'
    }

    It 'a failing tab does not leave the earlier server in the others, nor in the scope' {
        $script:Did = @()
        $script:App.Tabs.Add(@{ Clear = { throw 'no grid' }; Auto = { throw 'no read' }; Connected = { throw 'no first read' } })
        $script:App.Tabs.Add(@{ Clear = { param($t) $script:Did += "clear $t" }; Auto = { $script:Did += 'auto' }; Connected = { $script:Did += 'first read' } })
        & $script:Click 'BtnConnect'; & $script:Answer
        $script:Did | Should -Be @('clear No data from EX1 yet', 'first read')
        $script:Ui.CmbScope.Items | Should -Be @('(All Servers)', 'EX1', 'EX2')
        @($script:Started | ForEach-Object { $_.Request.Name }) | Should -Contain 'LogPaths'
        $script:Ui.LblConn.Text | Should -Be 'Connected: EX1 (setup incomplete: no grid; no first read)'

        $script:App.NextRefresh = [datetime]::MinValue
        Invoke-ShellTick
        $script:Did[-1] | Should -Be 'auto'
        $script:JobLog[-1] | Should -Be 'ERROR auto-refresh: no read'

        { & $script:Click 'BtnDisconnect' } | Should -Throw 'no grid'
        $script:Did[-1] | Should -Be 'clear Disconnected'
        $script:Ui.CmbScope.Items | Should -Be @('(All Servers)')
        & $script:Shown | Should -Be 'Disconnected|Idle|True|Collapsed'
    }

    It 'the module in use stays when a second Connect brings the same one; its warning is logged' {
        $script:ExchangeSnapin = 'Snap'
        try {
            foreach ($i in 1, 2) { & $script:Click 'BtnConnect'; $script:Reply.ModuleWarning = 'no export'; & $script:Answer }
        } finally { $script:ExchangeSnapin = $null }
        $script:Removed | Should -BeNullOrEmpty
        $script:JobLog | Should -Contain 'WARN no export; jobs use snap-in Snap'
    }

    It 'a second Connect removes the module of the first one' {
        foreach ($m in 'mod1', 'mod2') { & $script:Click 'BtnConnect'; $script:Reply.ModulePath = $m; & $script:Answer }
        $script:Removed | Should -Be @('mod1')
        Get-AsyncExchangeModule | Should -Be 'mod2'
    }

    It 'Disconnect cancels the first Connect, its late module is removed' {
        & $script:Click 'BtnConnect'
        & $script:Click 'BtnDisconnect'
        & $script:Shown | Should -Be 'Disconnected|Idle|True|Collapsed'
        Get-StaleReason -Stamp @{ Slot = 'Connect'; Number = 0; AnyConnection = $true } | Should -Be 'cancelled by Disconnect'
        & $script:Started[0].OnStale $script:Reply $script:Started[0].State
        $script:Removed | Should -Be @('mod1')
        $script:AppState.Connected | Should -BeFalse
    }

    It 'Disconnect forgets the server, its module, scope, paths and domains, and empties the tabs' {
        $script:App.Tabs.Add(@{ Clear = { param($t) $script:Cleared = $t } })
        & $script:Click 'BtnConnect'; & $script:Answer
        $paths = @($script:Started | Where-Object { $_.Request.Slot -eq 'LogPaths' })[0]
        & $paths.OnComplete ([PSCustomObject]@{ ServerName = 'EX1'; SendProtocolLog = 'D:\log' }) $paths.State
        $script:App.LogPaths['SendProtocolLog'] | Should -Be 'D:\log'
        $script:Ui.LblStatus.Text | Should -Be 'Log paths loaded from EX1'
        $domains = @($script:Started | Where-Object { $_.Request.Slot -eq 'AcceptedDomains' })[0]
        & $domains.OnComplete @([PSCustomObject]@{ DomainName = 'x.test' }) $domains.State
        $script:App.AcceptedDomains[0].DomainName | Should -Be 'x.test'

        & $script:Click 'BtnDisconnect'
        $script:App.LogPaths | Should -BeNullOrEmpty
        $script:App.AcceptedDomains.Count | Should -Be 0
        $script:Cleared | Should -Be 'Disconnected'
        $script:Ui.CmbScope.Items | Should -Be @('(All Servers)')
        $script:Ui.CmbScope.SelectedIndex | Should -Be 0
        $script:Removed | Should -Be @('mod1')
        Get-AsyncExchangeModule | Should -BeNullOrEmpty
        $script:Ui.LblStatus.Text | Should -Be 'Disconnected'
    }

    It 'log paths without a server are a failure, not empty paths' {
        & $script:Click 'BtnConnect'; & $script:Answer
        $paths = @($script:Started | Where-Object { $_.Request.Slot -eq 'LogPaths' })[0]
        & $paths.OnComplete ([PSCustomObject]@{ ServerName = '' }) $paths.State
        $script:App.LogPaths | Should -BeNullOrEmpty
        $script:Ui.LblStatus.Text | Should -Match '^Log paths: the server returned no'
    }

    It 'inside the shell the window connects as soon as it is shown, elsewhere it waits' {
        & $script:Handlers['Window.ContentRendered']
        $script:Started.Count | Should -Be 0
        $script:IsEMS = $true
        try { & $script:Handlers['Window.ContentRendered'] } finally { $script:IsEMS = $false }
        $script:Started.Count | Should -Be 1
    }
}

Describe 'Polling and auto-refresh' {
    BeforeEach { & $script:Reset @{ RefreshIntervalSec = 45 } }

    It 'the poller posts a tick only after the last one was worked off, and ends on Stop' {
        $script:Posted = 0; $script:Waits = 0
        $op = [PSCustomObject]@{ Status = 'Pending' }
        $dispatcher = [PSCustomObject]@{ HasShutdownStarted = $false }
        $dispatcher | Add-Member ScriptMethod BeginInvoke { param($t) $script:Posted++; $op }
        $stop = [PSCustomObject]@{}
        # Five waits: the first tick stays pending for two of them, then it is done
        $stop | Add-Member ScriptMethod WaitOne { param($ms) $script:Waits++; if ($script:Waits -eq 4) { $op.Status = 'Completed' }; $script:Waits -gt 5 }
        & ([scriptblock]::Create($script:PollerScript)) $dispatcher $null $stop 200
        $script:Waits | Should -Be 6
        $script:Posted | Should -Be 3
    }

    It 'a tick hands over the answer of a finished job; after closing it does nothing' {
        $script:Got = $null
        $wait = { $until = (Get-Date).AddSeconds(30); while (-not $script:AsyncJobs[-1].AsyncResult.IsCompleted -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 50 } }
        $null = Start-AsyncJob -Name 'a' -ScriptBlock { 'one' } -OnComplete { param($r) $script:Got = "$r" }
        & $wait
        Invoke-ShellTick
        $script:Got | Should -Be 'one'
        $null = Start-AsyncJob -Name 'b' -ScriptBlock { 'two' } -OnComplete { param($r) $script:Got = "$r" }
        & $wait
        $script:App.Closing = $true
        Invoke-ShellTick
        $script:Got | Should -Be 'one'
    }

    It 'a failed poll is reported once and the next tick runs' {
        Mock Update-AsyncJobs { throw 'boom' }
        Invoke-ShellTick; Invoke-ShellTick
        @($script:JobLog | Where-Object { $_ -match 'job polling: boom' }).Count | Should -Be 1
    }

    It 'auto-refresh: a whole interval after the box is ticked, only connected, not while an answer is awaited' {
        $script:Autos = 0
        $script:App.Tabs.Add(@{ Auto = { $script:Autos++ } })
        $due = { $script:App.NextRefresh = (Get-Date).AddSeconds(-1) }
        Set-AppConnected -Server 'EX1'

        Invoke-ShellTick
        $script:Autos | Should -Be 0 -Because 'the box is not ticked'

        & $script:Handlers['ChkAuto.Checked']
        $script:Ui.LblStatus.Text | Should -Be 'Auto-refresh enabled'
        ($script:App.NextRefresh - (Get-Date)).TotalSeconds | Should -BeGreaterThan 40
        Invoke-ShellTick
        $script:Autos | Should -Be 0 -Because 'the interval is not over'

        & $due; Invoke-ShellTick; Invoke-ShellTick
        $script:Autos | Should -Be 1

        Mock Get-AwaitedJobCount { 1 }
        & $due; Invoke-ShellTick
        $script:Autos | Should -Be 1 -Because 'an answer is awaited'
        Mock Get-AwaitedJobCount { 0 }

        Mock Get-AsyncCleanupCount { 10 }
        & $due; Invoke-ShellTick
        $script:Autos | Should -Be 1 -Because 'ten sessions still close: a silent server must not collect more'
        $script:Ui.LblStatus.Text | Should -Be 'Auto-refresh waits: 10 finished jobs still close their connection'
        Mock Get-AsyncCleanupCount { 9 }
        & $due; Invoke-ShellTick
        $script:Autos | Should -Be 2
        $script:Autos = 1

        Set-AppDisconnected
        & $due; Invoke-ShellTick
        $script:Autos | Should -Be 1 -Because 'there is no connection'

        Set-AppConnected -Server 'EX1'
        & $script:Handlers['ChkAuto.Unchecked']
        $script:Ui.LblStatus.Text | Should -Be 'Auto-refresh disabled'
        $script:App.NextRefresh | Should -Be ([datetime]::MaxValue)
    }

    It 'a tab that fails to refresh does not stop the next ticks' {
        $script:App.Tabs.Add(@{ Auto = { throw 'bad tab' } })
        Set-AppConnected -Server 'EX1'
        $script:App.NextRefresh = (Get-Date).AddSeconds(-1)
        { Invoke-ShellTick } | Should -Not -Throw
        $script:JobLog | Should -Contain 'ERROR auto-refresh: bad tab'
        $script:App.NextRefresh | Should -BeGreaterThan (Get-Date)
    }

    It 'an interval of <Value> in the settings means 30 s' -TestCases @(@{ Value = 0 }, @{ Value = -5 }, @{ Value = 'x' }, @{ Value = $null }) {
        Initialize-Shell -Settings @{ RefreshIntervalSec = $Value }
        $script:App.RefreshInterval.TotalSeconds | Should -Be 30
    }
}

Describe 'Status line, Jobs and keys' {
    BeforeEach { & $script:Reset }

    It 'the job runner writes to the panel and to the counter, Clear empties the panel' {
        Connect-ShellJobs
        try {
            & $script:AsyncWriteLog 'a line'
            & $script:AsyncShowRunning 2
            $script:Ui.TxtJobs.Text | Should -Be "a line`r`n"
            $script:Ui.LblRunning.Text | Should -Be 'Running: 2 job(s)'
            & $script:AsyncShowRunning 0
            $script:Ui.LblRunning.Text | Should -Be ''
            & $script:Click 'BtnJobsClear'
            $script:Ui.TxtJobs.Text | Should -Be ''
        } finally { Set-AsyncUi }
    }

    It 'without a tab F5 and Ctrl+E say so' {
        & $script:Press 'F5' | Should -BeTrue
        $script:Ui.LblStatus.Text | Should -Be 'F5: No refresh action for this tab'
        & $script:Press 'E' 'Control' | Should -BeTrue
        $script:Ui.LblStatus.Text | Should -Be 'Ctrl+E: No export for this tab'
    }

    It '<Key> with <Modifiers> runs <Action> of the open tab only' -TestCases @(
        @{ Key = 'F5'; Modifiers = 'None'; Action = 'Refresh'; Used = $true }
        @{ Key = 'E'; Modifiers = 'Control'; Action = 'Export'; Used = $true }
        @{ Key = 'F'; Modifiers = 'Control'; Action = 'Find'; Used = $true }
        # The key goes on: it also closes an open drop-down list
        @{ Key = 'Escape'; Modifiers = 'None'; Action = 'Reset'; Used = $false }
        @{ Key = 'E'; Modifiers = 'None'; Action = ''; Used = $false }
        @{ Key = 'E'; Modifiers = 'Alt, Control'; Action = ''; Used = $false }
        @{ Key = 'A'; Modifiers = 'Control'; Action = ''; Used = $false }
    ) {
        $script:Ran = @()
        foreach ($t in 'one', 'two') {
            $script:App.Tabs.Add(@{})
            foreach ($a in 'Refresh', 'Export', 'Find', 'Reset') { $script:App.Tabs[-1][$a] = [scriptblock]::Create("`$script:Ran += '$t $a'") }
        }
        $script:Ui.Tabs.SelectedIndex = 1
        & $script:Press $Key $Modifiers | Should -Be $Used
        $script:Ran | Should -Be @(if ($Action) { "two $Action" })
        # Held down: F5 and Ctrl+E would start a job per repetition
        $script:Ran = @()
        & $script:Press $Key $Modifiers $true | Should -Be $Used
        $script:Ran | Should -Be @(if ($Action -in 'Find', 'Reset') { "two $Action" })
    }

    It 'an error of several lines takes one line of the status bar and of the label' {
        Set-ShellStatus "first`r`n   second`n"
        $script:Ui.LblStatus.Text | Should -Be 'first second'
        Show-ShellConnection -View (Get-ConnectionView -Step SetupFailed -Server 'EX1' -Reason "a`r`nb")
        $script:Ui.LblConn.Text | Should -Be 'Connected: EX1 (setup incomplete: a b)'
    }

    It 'a tab replaces the note about missing tabs' {
        Mock New-Object { [PSCustomObject]@{ Header = ''; Content = $null } } -ParameterFilter { $TypeName -eq 'System.Windows.Controls.TabItem' }
        Add-ShellTab -Title 'T' -Root 'page' -Actions @{ Refresh = {} }
        $script:Ui.Tabs.Items[0].Header | Should -Be 'T'
        $script:Ui.Tabs.Items[0].Content | Should -Be 'page'
        "$($script:Ui.Tabs.Visibility) $($script:Ui.LblNoTabs.Visibility) $($script:Ui.Tabs.SelectedIndex) $($script:App.Tabs.Count)" | Should -Be 'Visible Collapsed 0 1'
    }
}

Describe 'Message box' {
    It 'is posted, never opened by the caller, and not after closing' {
        . (Join-Path $script:GuiRoot 'Dialogs.ps1')
        & $script:NewShell
        $script:PostedBox = $null
        $dispatcher = [PSCustomObject]@{}
        $dispatcher | Add-Member ScriptMethod BeginInvoke { param($code, $arguments) $script:PostedBox = @{ Code = $code; Arguments = $arguments } }
        $script:App.Window | Add-Member NoteProperty Dispatcher $dispatcher
        Show-Message -Text 'text' -Title 'title' -Icon Error
        $script:PostedBox.Code | Should -BeOfType ([System.Action[object]])
        $sent = @($script:PostedBox.Arguments)[0]
        "$($sent.Text) $($sent.Title) $($sent.Icon)" | Should -Be 'text title Error'
        # [System.Windows.MessageBox] does not exist on the Mac: running it would throw
        $script:App.Closing = $true
        { $script:PostedBox.Code.Invoke($sent) } | Should -Not -Throw
    }
}

Describe 'Closing' {
    BeforeAll {
        # The settings of whoever runs the tests stay as they are
        $script:KeepAppData = $script:AppDataPath
        $script:AppDataPath = Join-Path $TestDrive 'close'
    }
    AfterAll { $script:AppDataPath = $script:KeepAppData }
    BeforeEach { & $script:Reset }

    It 'polling ends before the jobs are stopped; a running action is noted, its module removed' {
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1'
        Set-AsyncExchangeModule -Path 'mod1'
        Set-ShellScope -LastScope 'EX1'
        $null = & $script:RealStartRequest -Request @{ Name = 'RetryQueue'; ScriptBlock = { Start-Sleep 60 }; Parameters = @{} } -Stamp (New-RequestStamp) -State @{ Action = 'RetryQueue'; Identity = 'EX1\3' }
        $job = $script:AsyncJobs[-1]
        Mock Stop-ShellPoller { $script:JobRanAtStop = [bool]$job.Runspace -and "$($job.Runspace.RunspaceStateInfo.State)" -eq 'Opened' }
        & $script:Handlers['Window.Closing']
        $script:App.Closing | Should -BeTrue
        $script:JobRanAtStop | Should -BeTrue
        $script:OpLog.Count | Should -Be 1
        $script:OpLog[0] | Should -Match '^RetryQueue\|EX1\\3\|UNKNOWN'
        (Get-AppSettings).LastScope | Should -Be 'EX1'
        # The end of Show-ShellWindow
        Close-Shell
        $script:OpLog.Count | Should -Be 1
        $script:Removed.Count | Should -Be 0 -Because 'the window is still there, and a job may read the folder'
        Wait-AppJobs
        "$($job.Runspace.RunspaceStateInfo.State)" | Should -Be 'Closed'
        $script:Removed | Should -Be @('mod1')
    }

    It 'settings that cannot be saved do not keep the jobs and the module alive' {
        Set-AsyncExchangeModule -Path 'mod1'
        Mock Save-ShellSettings { throw 'disk full' }
        { & $script:Handlers['Window.Closing'] } | Should -Not -Throw
        Wait-AppJobs
        $script:Removed | Should -Be @('mod1')
    }

    It 'a job that cannot be interrupted does not hold up the closing; the others are stopped, leftovers removed' {
        Mock Remove-StaleExchangeRemoteModules {}
        $null = & $script:RealStartRequest -Request @{ Name = 'silent'; ScriptBlock = { [System.Threading.Thread]::Sleep(8000) }; Parameters = @{} } -Stamp (New-RequestStamp)
        $null = & $script:RealStartRequest -Request @{ Name = 'other'; ScriptBlock = { Start-Sleep 60 }; Parameters = @{} } -Stamp (New-RequestStamp)
        Start-Sleep -Milliseconds 500
        (Measure-Command { Close-Shell }).TotalSeconds | Should -BeLessThan 1 -Because 'the window is still on the screen'
        $took = Measure-Command { Wait-AppJobs -WaitSec 2 }
        $took.TotalSeconds | Should -BeLessThan 4
        "$($script:AsyncJobs[-1].Runspace.RunspaceStateInfo.State)" | Should -Be 'Closed'
        Get-AsyncCleanupCount | Should -Be 1 -Because 'the silent one goes with the process'
        $script:AsyncCleaner | Should -Not -BeNullOrEmpty -Because 'closing it would wait for the silent one'
        Should -Invoke Remove-StaleExchangeRemoteModules -Times 1 -Exactly -ParameterFilter { $IncludeCurrentProcess }
    }
}

Describe 'Size and position' {
    BeforeAll {
        $script:Place = { param($Saved, $W = 1920, $H = 1040) Get-WindowPlacement -Saved $Saved -Screens @{ Left = 0; Top = 0; Width = $W; Height = $H } }
        $script:Size = { param($p) "$($p.Width)x$($p.Height) min $($p.MinWidth)x$($p.MinHeight) max $($p.Maximized) at $($p.Left),$($p.Top)" }
        $script:KeepAppData = $script:AppDataPath
    }
    AfterAll { $script:AppDataPath = $script:KeepAppData }

    It 'first start on a work area of <W>x<H>: <Want>' -TestCases @(
        @{ W = 1920; H = 1040; Want = '1680x1000 min 1280x720 max False at ,' }
        @{ W = 1600; H = 860; Want = '1600x860 min 1280x720 max True at ,' }
        # 1280x720 with a task bar, and 150% on Full HD
        @{ W = 1280; H = 680; Want = '1280x680 min 1280x680 max True at ,' }
        @{ W = 1024; H = 728; Want = '1024x728 min 1024x720 max True at ,' }
    ) {
        & $script:Size (& $script:Place $null $W $H) | Should -Be $Want
    }

    It 'saved <Saved>: <Want>' -TestCases @(
        @{ Saved = @{ Width = 1400.5; Height = 800; Left = 30; Top = 40; Maximized = $false }; Want = '1400.5x800 min 1280x720 max False at 30,40' }
        @{ Saved = @{ Width = 1400; Height = 800; Left = 30; Top = 40; Maximized = $true }; Want = '1400x800 min 1280x720 max True at 30,40' }
        @{ Saved = @{ Width = 1400; Height = 800; Left = 2500; Top = 40 }; Want = '1400x800 min 1280x720 max False at ,' }
        @{ Saved = @{ Width = 1400; Height = 800; Left = 30; Top = -900 }; Want = '1400x800 min 1280x720 max False at ,' }
        # Snapped to the left half: its invisible borders reach over the work area
        @{ Saved = @{ Width = 1294; Height = 1047; Left = -7; Top = 0 }; Want = '1294x1040 min 1280x720 max False at -7,0' }
        @{ Saved = @{ Width = 2200; Height = 1200; Left = 30; Top = 40 }; Want = '1920x1040 min 1280x720 max True at 30,40' }
        @{ Saved = @{ Width = 900; Height = 300; Left = 30; Top = 40 }; Want = '1280x720 min 1280x720 max False at 30,40' }
        @{ Saved = @{ Width = 'x'; Height = $null; Left = 'y'; Top = 40 }; Want = '1680x1000 min 1280x720 max False at ,' }
        @{ Saved = 'spoiled'; Want = '1680x1000 min 1280x720 max False at ,' }
    ) {
        & $script:Size (& $script:Place $Saved) | Should -Be $Want
    }

    It 'a position on a monitor left of the main one is kept' {
        $p = Get-WindowPlacement -Saved @{ Width = 1400; Height = 800; Left = -1900; Top = 40 } -Screens @{ Left = 0; Top = 0; Width = 1920; Height = 1040 }, @{ Left = -1920; Top = 0; Width = 1920; Height = 1080 }
        $p.Left | Should -Be -1900
    }

    It 'on a second, larger monitor its work area counts; <Left>,<Top> of <Width>x<Height>: <Want>' -TestCases @(
        @{ Left = 2000; Top = 10; Width = 2200; Height = 1200; Want = '2200x1200 min 1280x720 max False at 2000,10' }
        @{ Left = 1800; Top = 10; Width = 2200; Height = 1200; Want = '2200x1200 min 1280x720 max False at 1800,10' }
        # Below the main monitor, left of the other: on neither
        @{ Left = 100; Top = 1250; Width = 1400; Height = 800; Want = '1400x800 min 1280x720 max False at ,' }
    ) {
        & $script:Size (Get-WindowPlacement -Saved @{ Width = $Width; Height = $Height; Left = $Left; Top = $Top } -Screens @{ Left = 0; Top = 0; Width = 1920; Height = 1040 }, @{ Left = 1920; Top = 0; Width = 2560; Height = 1400 }) | Should -Be $Want
    }

    It 'the window gets the values, in the middle without a position' {
        & $script:Reset
        Set-ShellPlacement -Placement (& $script:Place $null 1600 860)
        "$($script:App.Window.Width) $($script:App.Window.MinHeight) $($script:App.Window.WindowStartupLocation) $($script:App.Window.WindowState)" | Should -Be '1600 720 CenterScreen Maximized'
        & $script:Reset
        Set-ShellPlacement -Placement (& $script:Place @{ Width = 1400; Height = 800; Left = 30; Top = 40 })
        "$($script:App.Window.Left) $($script:App.Window.Top) $($script:App.Window.WindowStartupLocation) $($script:App.Window.WindowState)" | Should -Be '30 40 Manual Normal'
    }

    It 'the next start gets what was saved; of a maximized window its normal size' {
        $script:AppDataPath = Join-Path $TestDrive 'size'
        & $script:Reset
        Save-ShellSettings
        & $script:Size (& $script:Place (Get-AppSettings).WpfWindow) | Should -Be '1500x900 min 1280x720 max False at 10.5,20'
        $script:App.Window.WindowState = 'Maximized'
        $script:App.Window.RestoreBounds = [PSCustomObject]@{ Left = 5; Top = 6; Width = 1300; Height = 750 }
        Save-ShellSettings
        & $script:Size (& $script:Place (Get-AppSettings).WpfWindow) | Should -Be '1300x750 min 1280x720 max True at 5,6'
        # RestoreBounds of a window that was never shown
        $script:App.Window.RestoreBounds = [PSCustomObject]@{ Left = [double]::PositiveInfinity; Top = [double]::PositiveInfinity; Width = [double]::NegativeInfinity; Height = [double]::NegativeInfinity }
        Save-ShellSettings
        (Get-AppSettings).WpfWindow.Width | Should -Be 1300
    }

    It 'the server is saved, the scope only when connected; another process that saves keeps the size' {
        $script:AppDataPath = Join-Path $TestDrive 'both'
        & $script:Reset
        $other = Get-AppSettings
        $other.LastScope = 'EX9'
        Save-AppSettings -Settings $other

        $script:Ui.CmbServer.Text = 'EX1'
        Save-ShellSettings
        $s = Get-AppSettings
        "$($s.LastServer) $($s.LastScope)" | Should -Be 'EX1 EX9' -Because 'disconnected, the scope stays'

        $other = Get-AppSettings
        $other.LastScope = 'EX8'
        Save-AppSettings -Settings $other
        (Get-AppSettings).WpfWindow.Width | Should -Be 1500
    }

    It 'settings of v0.9.0 are read, what only the old window used is left out' {
        $script:AppDataPath = Join-Path $TestDrive 'v090'
        $null = New-Item -ItemType Directory -Path $script:AppDataPath -Force
        $text = '{"AlertSoundEnabled":true,"AlertThresholds":{"MinDeliveryRate":95,"MaxQueueDepth":100,"MaxRetryQueues":0},"LastScope":"EX2","LastServer":"ex1.x.test","RecentServers":["ex1.x.test","ex2.x.test"],"RefreshIntervalSec":45,"SplitterPositions":{"Detail":400,"Main":300},"Theme":"Light","WindowHeight":777,"WindowWidth":1111,"WpfQueues":{"ErrorsRatio":0.4,"ErrorsShown":false,"QueuesShare":0.6},"WpfWindow":{"Height":800,"Left":30,"Maximized":false,"Top":40,"Width":1400}}'
        [System.IO.File]::WriteAllText((Join-Path $script:AppDataPath 'settings.json'), $text)
        $s = Get-AppSettings
        "$($s.LastServer) $($s.LastScope) $($s.RecentServers -join ',') $($s.RefreshIntervalSec) $($s.WpfQueues.QueuesShare)" | Should -Be 'ex1.x.test EX2 ex1.x.test,ex2.x.test 45 0.6'
        @($s.Keys | Where-Object { $_ -in 'WindowWidth', 'WindowHeight', 'SplitterPositions' }) | Should -BeNullOrEmpty
        & $script:Size (& $script:Place $s.WpfWindow) | Should -Be '1400x800 min 1280x720 max False at 30,40'
    }

    It 'a damaged settings file is kept beside the new one' {
        $script:AppDataPath = Join-Path $TestDrive 'bad'
        $null = New-Item -ItemType Directory -Path $script:AppDataPath -Force
        $file = Join-Path $script:AppDataPath 'settings.json'
        Set-Content -Path $file -Value '{ "RefreshIntervalSec": 77, ' -Encoding ASCII
        $s = Get-AppSettings
        $s.RefreshIntervalSec | Should -Be (Get-DefaultSettings).RefreshIntervalSec
        Save-AppSettings -Settings $s
        Get-Content -Path "$file.bad" -Raw | Should -Match '77'
        (Get-AppSettings).LastServer | Should -Be $s.LastServer
    }

    It 'two processes that read and save at the same time do not reset the settings' {
        $script:AppDataPath = Join-Path $TestDrive 'race'
        $s = Get-AppSettings
        $s.RefreshIntervalSec = 77
        Save-AppSettings -Settings $s
        $loop = {
            param($Root, $Data)
            . (Join-Path $Root 'lib/Monitoring.ps1')
            $script:AppDataPath = $Data
            1..60 | ForEach-Object { $x = Get-AppSettings; if ($x.RefreshIntervalSec -ne 77) { 'reset' }; Save-AppSettings -Settings $x }
        }
        $jobs = foreach ($i in 1, 2) { Start-Job -ScriptBlock $loop -ArgumentList $script:RepoRoot, $script:AppDataPath }
        $out = $jobs | Wait-Job -Timeout 60 | Receive-Job
        $jobs | Remove-Job -Force
        $out | Should -BeNullOrEmpty
        (Get-AppSettings).RefreshIntervalSec | Should -Be 77
    }
}

Describe 'Show-ShellWindow on stand-ins of the WPF types' -Skip:$script:OnWindows {
    # The block below opens the real window, on Windows only
    BeforeAll {
        Add-Type -IgnoreWarnings -WarningAction SilentlyContinue -TypeDefinition @'
using System; using System.Collections.Generic; using System.Threading;
namespace System.Windows.Threading {
  public class DispatcherOperation { public string Status = "Pending"; public Action Code; }
  public class DispatcherUnhandledExceptionEventArgs : EventArgs { public Exception Exception { get; set; } public bool Handled { get; set; } }
  public delegate void DispatcherUnhandledExceptionEventHandler(object s, DispatcherUnhandledExceptionEventArgs e);
  public class Dispatcher {
    readonly Queue<DispatcherOperation> queue = new Queue<DispatcherOperation>();
    public bool HasShutdownStarted { get { return false; } }
    public event DispatcherUnhandledExceptionEventHandler UnhandledException;
    public bool HasHandler { get { return UnhandledException != null; } }
    public DispatcherOperation BeginInvoke(Action code) { var o = new DispatcherOperation { Code = code }; lock (queue) queue.Enqueue(o); return o; }
    public void Pump() {
      DispatcherOperation o = null; lock (queue) { if (queue.Count > 0) o = queue.Dequeue(); }
      if (o == null) { Thread.Sleep(5); return; }
      o.Status = "Executing"; try { Call(o.Code); } finally { o.Status = "Completed"; }
    }
    public void Call(Action code) {
      try { code(); } catch (Exception ex) {
        if (UnhandledException == null) throw;
        var e = new DispatcherUnhandledExceptionEventArgs { Exception = ex }; UnhandledException(this, e); if (!e.Handled) throw;
      }
    }
  }
}
public class StandInWindow {
  readonly System.Windows.Threading.Dispatcher dispatcher = new System.Windows.Threading.Dispatcher();
  public System.Windows.Threading.Dispatcher Dispatcher { get { return dispatcher; } }
  public double MinWidth { get; set; } public double MinHeight { get; set; } public double Width { get; set; } public double Height { get; set; }
  public double Left { get; set; } public double Top { get; set; } public object RestoreBounds { get; set; }
  public string WindowState { get; set; } public string WindowStartupLocation { get; set; }
  public bool Open; public DateTime Until;
  public event EventHandler Closing; public event EventHandler ContentRendered; public event EventHandler PreviewKeyDown;
  public void Key() { PreviewKeyDown(this, EventArgs.Empty); }
  public bool ShowDialog() {
    Open = true; WindowState = WindowState ?? "Normal"; Until = DateTime.Now.AddSeconds(20);
    dispatcher.Call(() => { if (ContentRendered != null) ContentRendered(this, EventArgs.Empty); });
    while (Open && DateTime.Now < Until) dispatcher.Pump();
    return false;
  }
  public void Close() { if (!Open) return; if (Closing != null) Closing(this, EventArgs.Empty); Open = false; }
}
'@
        $script:KeepAppData = $script:AppDataPath
        $script:AppDataPath = Join-Path $TestDrive 'standin'
        function Get-ShellScreen { @{ Left = 0; Top = 0; Width = 1920; Height = 1040 } }
        $script:ShowStandIn = {
            & $script:Reset @{ WpfWindow = @{ Width = 1400; Height = 800; Left = 30; Top = 40 } }
            $script:App.Window = New-Object StandInWindow
            Mock Clear-LeftoverModule { $script:Leftovers++ }
            $script:Leftovers = 0
            Set-AsyncUi
        }
    }
    AfterAll { $script:AppDataPath = $script:KeepAppData }

    It 'places the window, polls, survives errors, closes and cleans up' {
        & $script:ShowStandIn
        $w = $script:App.Window
        $script:WasOpened = "$($script:App.Opened)"
        $script:Ticks = 0
        Mock Invoke-AsyncPoll {
            $script:Ticks++
            if ($script:Ticks -eq 1) { $script:WasOpened += " $($script:App.Opened)"; $script:Width = $script:App.Window.Width; Show-RunnerLine; throw 'broken tick' }
            if ($script:Ticks -eq 3) { $script:App.Window.Close() }
        }
        # Through the runner, not through Write-AsyncLog: that is noted by the test
        function Show-RunnerLine { & $script:AsyncWriteLog 'a line' }
        Mock Wait-AppJobs { $script:WaitedOpen = $script:App.Window.Open }
        $script:WaitedOpen = 'not waited'
        Show-ShellWindow
        $script:WaitedOpen | Should -BeFalse -Because 'the jobs are waited for only when the window is gone'
        $script:Ticks | Should -BeGreaterOrEqual 3 -Because 'an error in a handler must not end the window or the polling'
        $script:Width | Should -Be 1400
        $script:WasOpened | Should -Be 'False True' -Because 'only an open window can leave an action unfinished'
        $script:Ui.TxtJobs.Text | Should -Match 'a line'
        ($script:JobLog -join '|') | Should -Match 'ERROR window: .*broken tick'
        $script:Ui.LblStatus.Text | Should -Match '^Error: .*broken tick'
        $script:Leftovers | Should -Be 1
        $w.Open | Should -BeFalse
        $w.Dispatcher.HasHandler | Should -BeFalse
        $script:App.Poller | Should -BeNullOrEmpty
    }

    It 'when ShowDialog ends with the window still there, as after Ctrl+C, the window is closed' {
        & $script:ShowStandIn
        $w = $script:App.Window
        Mock Invoke-AsyncPoll { $script:App.Window.Until = [datetime]::MinValue }
        Show-ShellWindow
        $w.Open | Should -BeFalse
        $script:App.Closing | Should -BeTrue
        $script:App.Poller | Should -BeNullOrEmpty
    }
}

Describe 'The real window' -Skip:(-not $script:OnWindows) {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $script:KeepAppData = $script:AppDataPath
        $script:AppDataPath = Join-Path $TestDrive 'real'
    }
    AfterAll { $script:AppDataPath = $script:KeepAppData }

    It 'every XAML file loads' {
        foreach ($f in $script:XamlFiles) { Import-Xaml -Path $f.FullName | Should -Not -BeNullOrEmpty -Because $f.Name }
    }

    It 'an error names the file and the line' {
        $bad = Join-Path $TestDrive 'bad.xaml'
        Set-Content -Path $bad -Encoding ASCII -Value "<Grid xmlns=`"http://schemas.microsoft.com/winfx/2006/xaml/presentation`">`r`n  <Button Nonsense=`"1`"/>`r`n</Grid>"
        { Import-Xaml -Path $bad } | Should -Throw '*bad.xaml, line 2:*Nonsense*'
    }

    It 'opens with 11 pt, shows the answer of a job, answers a click and closes' {
        # The functions of the window, not the stand-ins from above
        & $script:Reset
        Initialize-Shell -Settings @{ LastServer = 'EX1'; RecentServers = @('EX1', 'EX2') }
        New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        $ui = $script:App.Ui.Shell
        $ui.CmbServer.Text | Should -Be 'EX1'
        $ui.CmbServer.Items.Count | Should -Be 2
        $ui.CmbScope.SelectedIndex | Should -Be 0

        $grid = New-Object System.Windows.Controls.DataGrid
        $grid.SetResourceReference([System.Windows.FrameworkElement]::StyleProperty, 'Table')
        Add-ShellTab -Title 'Sample' -Root $grid -Actions @{}
        $script:Seen = @{}
        $script:SampleGrid = $grid
        $script:App.Window.Add_ContentRendered({
            $null = Start-AsyncJob -Name 'sample' -ScriptBlock { 'answer' } -OnComplete {
                param($r)
                $u = $script:App.Ui.Shell
                $script:Seen.Answer = "$r"
                $script:Seen.Font = [math]::Round($script:App.Window.FontSize * 0.75, 2)
                $script:Seen.TableFont = [math]::Round($script:SampleGrid.FontSize * 0.75, 2)
                $script:Seen.Row = $script:SampleGrid.RowHeight
                Show-ShellConnection -View (Get-ConnectionView -Step Failed -Server 'bad' -Reason 'r')
                $script:Seen.Color = "$($u.LblConn.Foreground.Color)"
                $u.BtnDisconnect.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
                $script:Seen.Label = $u.LblConn.Text
                $script:App.Window.Close()
            }
        })
        # A window that never answers must not hold up the test run
        $guard = New-Object System.Windows.Threading.DispatcherTimer
        $guard.Interval = [timespan]::FromSeconds(60)
        $guard.Add_Tick({ $script:App.Window.Close() })
        $guard.Start()
        try { Show-ShellWindow } finally { $guard.Stop() }
        $script:Seen.Answer | Should -Be 'answer'
        $script:Seen.Font | Should -Be 11
        $script:Seen.TableFont | Should -Be 10.5
        $script:Seen.Row | Should -Be 28
        $script:Seen.Color | Should -Be '#FFC00000'
        $script:Seen.Label | Should -Be 'Disconnected'
        $script:App.Poller | Should -BeNullOrEmpty
        (Get-AppSettings).WpfWindow.Width | Should -BeGreaterThan 0
    }
}
