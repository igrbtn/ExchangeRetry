# The handlers of ExchangeRetry.WinForms.ps1 themselves, run without controls: which action
# goes to which object with which options, and what Connect and Disconnect change
# (independent review of T-39)

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'ExchangeRetry.WinForms.ps1'), [ref]$null, [ref]$null)

    # Code of the window as a scriptblock of this file. The message box is a fake,
    # colours exist on Windows only
    $script:ToBlock = {
        param($BlockAst)
        $code = $BlockAst.Extent.Text.Trim()
        $code = $code.Substring(1, $code.Length - 2)
        $code = $code -replace '\[System\.Windows\.Forms\.MessageBox\]::Show', '$script:Box.Show'
        [scriptblock]::Create(($code -replace '\[System\.Drawing\.Color\]::(FromArgb\([^)]*\)|\w+)', "''"))
    }
    $script:Assigned = {
        param([string]$Name)
        $a = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($n.Left)" -eq "`$$Name" -and
            $n.Right -is [System.Management.Automation.Language.CommandExpressionAst] -and $n.Right.Expression -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true)
        & $script:ToBlock $a.Right.Expression.ScriptBlock
    }
    $script:Handler = {
        param([string]$Control, [string]$Event = 'Add_Click')
        $call = @($script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Expression)" -eq "`$$Control" -and "$($n.Member)" -eq $Event }, $true))
        if ($call.Count -ne 1) { throw "$($call.Count) handlers $Control.$Event" }
        & $script:ToBlock $call[0].Arguments[0].ScriptBlock
    }
    # The operator answers Yes; WhileOpen is what happens while the question is open
    $script:Box = New-Object PSObject
    $script:Box | Add-Member -MemberType ScriptMethod -Name Show -Value {
        $script:Questions += "$($args[0])"
        if ($script:WhileOpen) { & $script:WhileOpen }
        $script:Answer
    }
    # Not script: functions, those of lib above would win over them
    function Update-StatusBar { param($Text) $script:Status = $Text }
    function Write-OperatorLog { param($Action, $Target, $Details) $script:Log += "$Action|$Target|$Details" }
    function Remove-RemoteModuleFolder { param($Path) if ($Path) { $script:Removed += $Path } }
    function Start-Request {
        param($Request, $OnComplete, $OnError, $OnStale, $State = @{}, $Stamp)
        $script:Started += [PSCustomObject]@{ Request = $Request; OnComplete = $OnComplete; OnError = $OnError; OnStale = $OnStale; State = $State + @{ Stamp = $Stamp }; Stamp = $Stamp }
    }
}

Describe 'Actions of the Queues tab' {
    BeforeEach {
        Reset-AppState
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1'
        $script:Questions = @(); $script:Log = @(); $script:Started = @(); $script:Status = ''; $script:Refreshed = 0
        $script:WhileOpen = $null; $script:Answer = 'Yes'
        $row = [PSCustomObject]@{ Cells = @{ Identity = [PSCustomObject]@{ Value = 'EX1\3' } } }
        $dgvQueues = [PSCustomObject]@{ SelectedRows = @($row) }
        $lblQueueState = [PSCustomObject]@{ Text = ''; ForeColor = '' }
        $chkNDR = [PSCustomObject]@{ Checked = $false }
        $refreshQueues = { $script:Refreshed++ }
        $getSelectedMessages = { foreach ($i in 1, 2) { [PSCustomObject]@{ Identity = "EX1\3\$i"; Subject = "s$i"; FromAddress = 'a@x'; Recipients = 'b@x'; Status = 'Ready' } } }
        foreach ($n in 'testSameConnection', 'runQueueAction', 'runMessageAction') { Set-Variable -Name $n -Value (& $script:Assigned $n) }
    }

    It '<Control> runs <Calls> on the selected queue and logs it' -TestCases @(
        @{ Control = 'btnRetryQueue'; Calls = 'Invoke-QueueRetry'; Action = 'RetryQueue' }
        @{ Control = 'ctxQueueSuspend'; Calls = 'Invoke-QueueSuspend'; Action = 'SuspendQueue' }
        @{ Control = 'ctxQueueResume'; Calls = 'Invoke-QueueResume'; Action = 'ResumeQueue' }
    ) {
        & (& $script:Handler $Control)
        $script:Started.Count | Should -Be 1 -Because $script:Status
        $s = $script:Started[0]
        "$($s.Request.ScriptBlock)" | Should -Match $Calls
        $s.Request.Parameters.Values | Should -Contain 'EX1\3'
        $script:Questions[0] | Should -Match ([regex]::Escape("'EX1\3'"))
        & $s.OnError 'gone' $s.State
        & $s.OnComplete ([PSCustomObject]@{ Success = $true; Skipped = $false; Error = $null }) $s.State
        $script:Log[0] | Should -Be "$Action|EX1\3|FAILED: gone"
        $script:Log[1] | Should -BeLike "$Action|EX1\3|OK*"
        $script:Status | Should -Be "$Action 'EX1\3': done"
        $script:Refreshed | Should -Be 1
    }

    It '<Control> with NDR box <Box> runs <Calls>, NDR <NDR>' -TestCases @(
        @{ Control = 'btnMsgRetry'; Box = $true; Calls = 'Invoke-MessageRetry'; NDR = $null; Action = 'RetryMessage' }
        @{ Control = 'btnMsgSuspend'; Box = $true; Calls = 'Suspend-QueueMessages'; NDR = $null; Action = 'SuspendMessage' }
        @{ Control = 'btnMsgRemove'; Box = $true; Calls = 'Remove-QueueMessages'; NDR = $true; Action = 'RemoveMessage(NDR=True)' }
        @{ Control = 'btnMsgRemove'; Box = $false; Calls = 'Remove-QueueMessages'; NDR = $false; Action = 'RemoveMessage(NDR=False)' }
    ) {
        $chkNDR.Checked = $Box
        & (& $script:Handler $Control)
        $script:Started.Count | Should -Be 1 -Because $script:Status
        $s = $script:Started[0]
        "$($s.Request.ScriptBlock)" | Should -Match $Calls
        @($s.Request.Parameters.Values | ForEach-Object { $_ }) | Should -Contain 'EX1\3\2'
        if ($null -ne $NDR) { $s.Request.Parameters.WithNDR | Should -Be $NDR }
        & $s.OnComplete @('EX1\3\1', 'EX1\3\2' | ForEach-Object { [PSCustomObject]@{ Identity = $_; Success = $true; Error = $null } }) $s.State
        $script:Log | Should -Be @("$Action|EX1\3\1|OK", "$Action|EX1\3\2|OK")
    }

    It 'Retry Selected says how many messages were not suspended and left as they were' {
        & (& $script:Handler 'btnMsgRetry')
        $s = $script:Started[0]
        & $s.OnComplete @([PSCustomObject]@{ Identity = 'EX1\3\1'; Success = $true }, [PSCustomObject]@{ Identity = 'EX1\3\2'; Success = $false; Skipped = $true; Status = 'Ready'; Error = 'not suspended (status Ready), left as it was' }) $s.State
        $script:Status | Should -Be 'RetryMessage: 1 resumed, 1 not suspended and left as they were. To try now what waits in the queue use Retry Queue'
        $script:Log | Should -Be 'RetryMessage|EX1\3\1|OK', 'RetryMessage|EX1\3\2|SKIPPED: not suspended (status Ready), left as it was'
    }

    It 'nothing runs after No, or when the connection changed while the question was open' {
        $script:Answer = 'No'
        & (& $script:Handler 'btnRetryQueue'); & (& $script:Handler 'btnMsgRemove')
        $script:Questions.Count | Should -Be 2
        $script:Answer = 'Yes'
        $script:WhileOpen = { $script:WhileOpen = $null; Set-AppConnected -Server 'EX2' }
        & (& $script:Handler 'btnRetryQueue')
        $script:Status | Should -Match "Retry queue 'EX1\\3' not done: .*EX2"
        $script:WhileOpen = { $script:WhileOpen = $null; Set-AppDisconnected }
        & (& $script:Handler 'btnMsgRemove')
        $script:Status | Should -Match 'not done: .*disconnected'
        $script:Started.Count | Should -Be 0
    }

    It 'the queues are read again after a reconnect to the same server, not to another one' {
        & (& $script:Handler 'btnRetryQueue')
        $s = $script:Started[0]
        $ok = [PSCustomObject]@{ Success = $true; Skipped = $false; Error = $null }
        Set-AppConnected -Server 'EX1'
        & $s.OnComplete $ok $s.State
        $script:Refreshed | Should -Be 1
        Set-AppConnected -Server 'EX2'
        & $s.OnComplete $ok $s.State
        Set-AppDisconnected
        & $s.OnComplete $ok $s.State
        $script:Refreshed | Should -Be 1
        $script:Log.Count | Should -Be 3
    }
}

Describe 'Connect and Disconnect' {
    BeforeEach {
        Reset-AppState
        Set-AsyncExchangeModule -Path $null
        $script:Questions = @(); $script:Started = @(); $script:Removed = @(); $script:Completed = 0; $script:Status = ''; $script:WhileOpen = $null
        $btnConnect = [PSCustomObject]@{ Enabled = $true }
        $btnDisconnect = [PSCustomObject]@{ Visible = $false }
        $txtServer = [PSCustomObject]@{ Text = ' EX1 ' }
        $lblConnStatus = [PSCustomObject]@{ Text = ''; ForeColor = '' }
        $script:ScopeCombo = [PSCustomObject]@{ Items = [System.Collections.ArrayList]@('(All Servers)', 'EX1'); SelectedItem = 'EX1' }
        $completeConnect = { $script:Completed++ }
        $clearServerTabs = { param($Text) $script:Cleared = $Text }
        foreach ($n in 'showConnection', 'showScope') { Set-Variable -Name $n -Value (& $script:Assigned $n) }
        $script:Connect = & $script:Handler 'btnConnect'
        $script:Disconnect = & $script:Handler 'btnDisconnect'
        $script:Reply = [PSCustomObject]@{ ModulePath = 'mod1'; ModuleWarning = $null; TransportServers = @('EX1', 'EX2'); TransportServersError = $null }
    }
    AfterEach { Set-AsyncExchangeModule -Path $null }

    It 'Connect registers the server, its transport servers and its module' {
        & $script:Connect
        $s = $script:Started[0]
        $s.Request.Parameters.Server | Should -Be 'EX1'
        $s.Request.Parameters.InShell | Should -BeFalse
        $btnConnect.Enabled | Should -BeFalse
        & $s.OnComplete $script:Reply $s.State
        $script:AppState.Connected | Should -BeTrue
        $script:AppState.Server | Should -Be 'EX1'
        $script:AppState.TransportServers | Should -Be @('EX1', 'EX2')
        Get-AsyncExchangeModule | Should -Be 'mod1'
        $script:Completed | Should -Be 1
    }

    It 'the reason of an unread server list is kept' {
        & $script:Connect
        $script:Reply.TransportServers = @(); $script:Reply.TransportServersError = 'denied'
        & $script:Started[0].OnComplete $script:Reply $script:Started[0].State
        (Get-AppScope).ScopeError | Should -Be 'denied'
    }

    It 'in the shell: <Ems> and a snap-in: <Snapin> give the shell way: <Shell>' -TestCases @(
        @{ Ems = $true; Snapin = 'S'; Shell = $true }, @{ Ems = $true; Snapin = $null; Shell = $false }, @{ Ems = $false; Snapin = 'S'; Shell = $false }
    ) {
        $script:IsEMS = $Ems; $script:ExchangeSnapin = $Snapin
        try { & $script:Connect } finally { $script:IsEMS = $false; $script:ExchangeSnapin = $null }
        $script:Started[0].Request.Parameters.InShell | Should -Be $Shell
    }

    It 'a second Connect removes the module of the first one' {
        foreach ($m in 'mod1', 'mod2') {
            & $script:Connect
            $script:Reply.ModulePath = $m
            & $script:Started[-1].OnComplete $script:Reply $script:Started[-1].State
        }
        $script:Removed | Should -Be @('mod1')
        Get-AsyncExchangeModule | Should -Be 'mod2'
    }

    It 'Disconnect forgets the server, its module and its scope' {
        & $script:Connect
        & $script:Started[0].OnComplete $script:Reply $script:Started[0].State
        & $script:Disconnect
        $script:AppState.Connected | Should -BeFalse
        Get-AsyncExchangeModule | Should -BeNullOrEmpty
        $script:Removed | Should -Be @('mod1')
        $script:Cleared | Should -Be 'Disconnected'
        $script:ScopeCombo.Items | Should -Be @('(All Servers)')
        $script:ScopeCombo.SelectedItem | Should -Be '(All Servers)'
        $btnDisconnect.Visible | Should -BeFalse
    }

    It 'the first Connect can be cancelled, its late module is removed' {
        & $script:Connect
        $btnDisconnect.Visible | Should -BeTrue
        & $script:Disconnect
        $btnConnect.Enabled | Should -BeTrue
        & $script:Started[0].OnStale $script:Reply $script:Started[0].State
        $script:Removed | Should -Be @('mod1')
        $script:AppState.Connected | Should -BeFalse
    }

    It 'a failed first Connect hides Disconnect again' {
        & $script:Connect
        & $script:Started[0].OnError 'no answer' $script:Started[0].State
        $btnDisconnect.Visible | Should -BeFalse
        $lblConnStatus.Text | Should -Be 'Connection failed'
        $script:Questions[0] | Should -Match 'EX1: no answer'
    }

    It 'after Connect the Scope box has the servers and the scope used last' {
        $script:Settings = @{ LastScope = 'EX2' }
        $script:ScopeCombo = [PSCustomObject]@{ Items = [System.Collections.ArrayList]@('old'); SelectedItem = 'old' }
        $showScope = & $script:Assigned 'showScope'
        & (& $script:Assigned 'showConnection') (Get-ConnectionView -Step Failed -Server 'x' -Reason 'r')
        $lblConnStatus.Text | Should -Be 'Connection failed'
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        & $showScope "$($script:Settings.LastScope)"
        $script:ScopeCombo.Items | Should -Be @('(All Servers)', 'EX1', 'EX2')
        $script:ScopeCombo.SelectedItem | Should -Be 'EX2'
        (& $script:Assigned 'completeConnect').ToString() | Should -Match '& \$showScope "\$\(\$script:Settings\.LastScope\)"'
    }

    It 'a failed state is red, a connected one green' {
        $code = ($script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($n.Left)" -eq '$showConnection' }, $true)).Extent.Text
        $code | Should -Match "'Error'\s*\{ \[System\.Drawing\.Color\]::Red \}"
        $code | Should -Match "'Ok'\s*\{ \[System\.Drawing\.Color\]::Green \}"
    }

    It 'the server field starts with Get-InitialServer' {
        $script:Ast.Extent.Text | Should -Match '\$txtServer\.Text = .*Get-InitialServer'
    }
}

Describe 'Message Tracking of the old window' {
    BeforeEach {
        Reset-AppState
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        $script:Started = @(); $script:Status = ''; $script:Questions = @(); $script:WhileOpen = $null; $script:Shown = $null
        $script:TrackEndUserSet = $true
        $script:LastTrackingResults = @()
        $dtpStart = [PSCustomObject]@{ Value = [datetime]'2026-12-21' }
        $dtpEnd = [PSCustomObject]@{ Value = [datetime]'2026-12-22' }
        $txtTrackMsgId, $txtTrackSender, $txtTrackRecip, $txtTrackSubject = '<a@x>', 's@x', 'r@x', 'hi' | ForEach-Object { [PSCustomObject]@{ Text = $_ } }
        $cmbEventId = [PSCustomObject]@{ SelectedItem = 'FAIL' }
        $lblTrackCount = [PSCustomObject]@{ Text = ''; ForeColor = '' }
        $dgvTracking = [PSCustomObject]@{ SelectedRows = @([PSCustomObject]@{ Cells = @{ MessageId = [PSCustomObject]@{ Value = '<a@x>' } } }); Columns = @() }
        function Get-RequestScope { @{ Server = @('EX1', 'EX2'); ScopeError = '' } }
        function Set-DGVData { param($DGV, $Data, $KeyColumns) $script:Shown = @($Data) }
        function Get-LevelColor { param($Level) $Level }
        $showTrackFailure = & $script:Assigned 'showTrackFailure'
        $script:Events = @(foreach ($id in 'RECEIVE', 'FAIL') { [PSCustomObject]@{ Timestamp = [datetime]'2026-12-22'; EventId = $id; Sender = 's@x'; Subject = 'hi' } })
    }

    It 'searches with every field in its place and shows the answer' {
        & (& $script:Assigned 'doTrackSearch')
        $p = $script:Started[0].Request.Parameters.Params
        "$($p.MessageId)|$($p.Sender)|$($p.Recipient)|$($p.Subject)|$($p.EventId)|$($p.Server)" | Should -Be '<a@x>|s@x|r@x|hi|FAIL|EX1 EX2'
        "$($p.Start.ToString('yyyy-MM-dd')) $($p.End.ToString('yyyy-MM-dd')) $($script:Started[0].Request.Parameters.WithTable)" | Should -Be '2026-12-21 2026-12-22 False'
        & $script:Started[0].OnComplete ([PSCustomObject]@{ Events = $script:Events; Errors = @('EX2: down'); LimitedServers = @(); ResultSize = 1000 }) @{}
        "$($script:Shown.Count) $($lblTrackCount.ForeColor) $($lblTrackCount.Text)" | Should -Be '2 Error 2 results | INCOMPLETE, servers not read: EX2: down'
        & $script:Started[0].OnError 'stopped' @{}
        "$($script:Shown.Count) $($script:LastTrackingResults.Count)" | Should -Be '0 0'
        $lblTrackCount.Text | Should -Match '^SEARCH FAILED at .*stopped$'
    }

    It 'a trace asks every server of the scope for the selected message' {
        & (& $script:Handler 'btnCrossTrace')
        $p = $script:Started[0].Request.Parameters
        "$($p.MessageId) $($p.Servers -join ' ') $($p.WithTable)" | Should -Be '<a@x> EX1 EX2 False'
        $script:Started[0].State.Servers | Should -Be 'EX1, EX2'
    }

    It 'Export CSV writes the visible columns' {
        $script:LastTrackingResults = $script:Events
        $dgvTracking.Columns = @(foreach ($c in 'EventId', 'Sender', 'Subject') { [PSCustomObject]@{ Name = $c; Visible = $c -ne 'Sender' } })
        $script:File = Join-Path $TestDrive 'old.csv'
        Mock New-Object { [PSCustomObject]@{ Filter = ''; FileName = '' } | Add-Member ScriptMethod ShowDialog { $this.FileName = $script:File; 'OK' } -PassThru } -ParameterFilter { $TypeName -eq 'System.Windows.Forms.SaveFileDialog' }
        & (& $script:Handler 'btnTrackCSV')
        $script:Status | Should -Be "Exported to $($script:File)"
        @(Get-Content $script:File) | Should -Be @('"EventId","Subject"', '"RECEIVE","hi"', '"FAIL","hi"')
    }
}

Describe 'The three log tabs' {
    It '<Control> asks for the rows as before, not for the table and the limits of the new window' -TestCases @(
        @{ Control = 'btnProtoLoad'; Name = 'ProtocolLogs'; Calls = 'Parse-SmtpProtocolLog'; Gets = 'Filter=[a*;LogPath=P;MaxFiles=7' }
        @{ Control = 'btnConnLogLoad'; Name = 'ConnectivityLogs'; Calls = 'Parse-ConnectivityLog'; Gets = 'LogPath=P;MaxFiles=7' }
        @{ Control = 'btnLogSearch'; Name = 'LogSearch'; Calls = 'Search-TransportLogs'; Gets = 'LogPath=P;Pattern=x' }
    ) {
        $script:Started = @()
        $txtProtoPath = $txtConnLogPath = $txtLogPath = [PSCustomObject]@{ Text = 'P' }
        $nudProtoMax = $nudConnLogMax = [PSCustomObject]@{ Value = 7 }
        $txtProtoFilter = [PSCustomObject]@{ Text = '[a*' }
        $txtLogPattern = [PSCustomObject]@{ Text = 'x' }
        & (& $script:Handler $Control)
        $script:Started.Count | Should -Be 1
        $request = $script:Started[0].Request
        $request.Name | Should -Be $Name
        $request.Parameters.WithTable | Should -BeFalse
        # What reaches the parser
        foreach ($n in 'Parse-SmtpProtocolLog', 'Parse-ConnectivityLog', 'Search-TransportLogs') {
            Mock $n { $script:Bound = @{} + $PesterBoundParameters; [PSCustomObject]@{ a = 1 } }
        }
        $p = $request.Parameters
        $read = & $request.ScriptBlock @p
        $read.PSObject.Properties.Name -join ',' | Should -Be 'Rows,Unread'
        Should -Invoke $Calls -Times 1 -Exactly
        @($script:Bound.Keys | Where-Object { $_ -ne 'Unread' } | Sort-Object | ForEach-Object { "$_=$($script:Bound[$_])" }) -join ';' | Should -Be $Gets
    }
}

Describe 'DNS check' {
    It 'a domain of spaces starts nothing, others are trimmed' {
        $script:Started = @()
        $txtDnsExternal = [PSCustomObject]@{ Text = ' 8.8.8.8 ' }
        $txtDnsDomain = [PSCustomObject]@{ Text = '  ' }
        $click = & $script:Handler 'btnDnsCheck'
        & $click
        $script:Started.Count | Should -Be 0
        $txtDnsDomain.Text = ' x.test '
        & $click
        $script:Started[0].Request.Parameters.Domain | Should -Be 'x.test'
    }
}

Describe 'Requests of the old window' {
    It '<Button> asks without the additions of the new window' -TestCases @(
        @{ Button = 'btnDnsCheck'; Flag = 'WithProbe' }, @{ Button = 'btnLoadRules'; Flag = 'WithTable' }, @{ Button = 'btnLoadCerts'; Flag = 'WithTable' }
        @{ Button = 'btnLoadStats'; Flag = 'WithTable' }, @{ Button = 'btnRunReport'; Flag = 'WithFailures' }
    ) {
        $script:Started = @()
        $txtDnsDomain = [PSCustomObject]@{ Text = 'x.test' }
        $txtDnsExternal = [PSCustomObject]@{ Text = '' }
        $cmbStatsPeriod = [PSCustomObject]@{ SelectedItem = 'Last 24h' }
        $cmbReportType = [PSCustomObject]@{ SelectedItem = 'Queues' }
        function Get-RequestScope { @{ Server = @('EX1'); ScopeError = '' } }
        & (& $script:Handler $Button)
        $script:Started.Count | Should -Be 1
        $p = $script:Started[0].Request.Parameters
        $p.ContainsKey($Flag) | Should -BeTrue
        $p[$Flag] | Should -BeFalse
        if ($Button -eq 'btnLoadCerts') { "$($p.Server)" | Should -Be '' }
    }
}

Describe 'Running jobs' {
    BeforeAll { . (Join-Path $script:RepoRoot 'lib/Requests.ps1') }
    BeforeEach { Reset-AppState }

    It 'an action cut off by closing the window is logged as unknown, reads are not' {
        $act = New-RequestStamp
        $jobs = @(
            @{ Status = 'Running'; State = @{ Stamp = $act; Action = 'RemoveMessage(NDR=False)'; Ids = @('Q\1', 'Q\2') } }
            @{ Status = 'Running'; State = @{ Stamp = $act; Action = 'RetryQueue'; Identity = 'Q' } }
            @{ Status = 'Running'; State = @{ Stamp = $act; Action = 'EnableSendLogging'; Target = 'organization' } }
            @{ Status = 'Completed'; State = @{ Stamp = $act; Action = 'RetryQueue'; Identity = 'done' } }
            @{ Status = 'Running'; State = @{ Stamp = (New-RequestStamp -Slot 'Queues'); Identity = 'read' } }
        )
        $e = @(Get-UnfinishedActionEntry -Jobs $jobs)
        @($e | ForEach-Object { "$($_.Action) $($_.Target)" }) | Should -Be @('RemoveMessage(NDR=False) Q\1', 'RemoveMessage(NDR=False) Q\2', 'RetryQueue Q', 'EnableSendLogging organization')
        $e[0].Details | Should -Match '^UNKNOWN'
    }

    It 'closing the window notes the action that is cut off, stops the jobs and removes the module' {
        $script:Log = @(); $script:Removed = @()
        $null = Start-Request -Request @{ Name = 'act'; ScriptBlock = { Start-Sleep 60 }; Parameters = @{} } -Stamp (New-RequestStamp) -State @{ Action = 'RetryQueue'; Identity = 'Q' }
        $job = $script:AsyncJobs[-1]
        Set-AsyncExchangeModule -Path 'mod1'
        try { Stop-AppJobs } finally { Set-AsyncExchangeModule -Path $null; [void]$script:AsyncJobs.Remove($job) }
        $script:Log.Count | Should -Be 1
        $script:Log[0] | Should -Match '^RetryQueue\|Q\|UNKNOWN'
        "$($job.Runspace.RunspaceStateInfo.State)" | Should -Be 'Closed'
        $script:Removed | Should -Be @('mod1')
        # The polling must have ended before, or it would report the stopped jobs
        $close = (& $script:Handler 'form' 'Add_FormClosing').ToString()
        $close.IndexOf('$asyncPoller.Stop()') | Should -BeGreaterThan 0
        $close.IndexOf('$asyncPoller.Stop()') | Should -BeLessThan $close.IndexOf('Stop-AppJobs')
    }

    It 'closing saves the size, the server and, only when connected, the scope' {
        $form = [PSCustomObject]@{ Width = 1111; Height = 777 }
        $txtServer = [PSCustomObject]@{ Text = 'EX1' }
        $script:ScopeCombo = [PSCustomObject]@{ SelectedItem = 'EX2' }
        $queueSplitOuter = $queueSplitInner = [PSCustomObject]@{ SplitterDistance = 5 }
        function Get-AppSettings { @{ LastScope = 'before' } }
        function Save-AppSettings { param($Settings) $script:Saved = $Settings }
        function Stop-AppJobs { $script:JobsStopped = $true }
        $script:Saved = $null; $script:JobsStopped = $false
        $close = & $script:Handler 'form' 'Add_FormClosing'
        & $close
        "$($script:Saved.WindowWidth)x$($script:Saved.WindowHeight) $($script:Saved.LastServer) $($script:Saved.LastScope) $($script:JobsStopped)" | Should -Be '1111x777 EX1 before True'
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        & $close
        $script:Saved.LastScope | Should -Be 'EX2'
    }

    It 'auto-refresh reads only when connected and nothing is awaited' {
        $script:Read = 0
        $refreshDashboard = $refreshQueues = $refreshErrors = { $script:Read++ }
        function Get-AwaitedJobCount { $script:Awaited }
        $script:Awaited = 0
        $tick = & $script:Handler 'autoRefreshTimer' 'Add_Tick'
        & $tick
        $script:Read | Should -Be 0
        Set-AppConnected -Server 'EX1'
        & $tick
        $script:Read | Should -Be 3
        $script:Awaited = 1
        & $tick
        $script:Read | Should -Be 3
    }

    It 'the window polls its jobs, removes leftovers and connects at once inside the shell' {
        $timer = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'lib/AsyncRunnerWinForms.ps1'), [ref]$null, [ref]$null)
        $timer.Extent.Text | Should -Match '\$timer\.Add_Tick\(\{ Invoke-AsyncPoll \}\)\s+\$timer\.Start\(\)'
        @($script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Clear-LeftoverModule' }, $true)).Count | Should -Be 1
        $script:Clicks = 0
        $btnConnect = New-Object PSObject
        $btnConnect | Add-Member ScriptMethod PerformClick { $script:Clicks++ }
        $txtServer = [PSCustomObject]@{ Text = 'EX1' }
        $shown = & $script:Handler 'form' 'Add_Shown'
        & $shown
        $script:Clicks | Should -Be 0
        $script:IsEMS = $true
        try { & $shown } finally { $script:IsEMS = $false }
        $script:Clicks | Should -Be 1
    }

    It 'a dropped answer does not hold up the auto-refresh' {
        $wait = @{ Name = 'slow'; Slot = 'Queues'; ScriptBlock = { Start-Sleep -Milliseconds 700 }; Parameters = @{} }
        $null = Start-Request -Request $wait
        Get-AwaitedJobCount | Should -Be 1
        Set-AppConnected -Server 'EX1'
        Get-AwaitedJobCount | Should -Be 0
        Get-RunningJobCount | Should -Be 1
        $until = (Get-Date).AddSeconds(30)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
        (& $script:Handler 'autoRefreshTimer' 'Add_Tick').ToString() | Should -Match 'Get-AwaitedJobCount'
    }

    It 'a job that could not start leaves the earlier request current' {
        $first = New-RequestStamp -Slot 'Queues'
        Mock Start-AsyncJob { throw 'no runspace' }
        { Start-Request -Request @{ Name = 'q'; Slot = 'Queues'; ScriptBlock = {}; Parameters = @{} } } | Should -Throw '*no runspace*'
        Get-StaleReason -Stamp $first | Should -BeNullOrEmpty
    }

    It 'a job runspace has every function the requests call' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'lib/Requests.ps1'), [ref]$null, [ref]$null)
        $names = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.HashtableAst] }, $true) | ForEach-Object {
            foreach ($pair in $_.KeyValuePairs) { if ("$($pair.Item1)" -eq 'ScriptBlock') { $pair.Item2.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } } }
        } | Where-Object { $_ } | Select-Object -Unique)
        $names.Count | Should -BeGreaterThan 20
        $ps = [powershell]::Create()
        try {
            Invoke-AsyncInitScript -PowerShell $ps -Init (New-AsyncInitScript -ScriptRoot (Join-Path $script:RepoRoot 'lib') -WorkingDirectory $script:RepoRoot) | Should -BeNullOrEmpty
            $null = $ps.AddScript({ param($Names) $Names | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) } }).AddParameter('Names', $names)
            @($ps.Invoke()) | Should -BeNullOrEmpty
        } finally { $ps.Dispose() }
    }
}

Describe 'Operator log that cannot be written' {
    It 'is reported' {
        . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
        $script:AppDataPath = Join-Path $TestDrive 'log'
        # A folder in place of the file: no program can write to it
        $null = New-Item -ItemType Directory -Path (Join-Path $script:AppDataPath 'operator-log.csv') -Force
        Mock Write-AsyncLog {}
        Write-OperatorLog -Action 'RetryQueue' -Target 'Q' -Details 'OK'
        Should -Invoke Write-AsyncLog -Times 1 -Exactly -ParameterFilter { $Level -eq 'ERROR' -and $Text -match 'not written .RetryQueue Q OK' }
    }
}
