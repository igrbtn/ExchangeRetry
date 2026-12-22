# A failed source is seen on its tab: error and an empty table, never the rows of
# the earlier request (T-38, step 2 of docs/gui-wpf.md)

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    . (Join-Path $script:RepoRoot 'lib/Views.ps1')
    . (Join-Path $script:RepoRoot 'lib/Requests.ps1')

    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'ExchangeRetry.ps1'), [ref]$null, [ref]$null)
    # Scriptblock assigned to a variable of the window, as code of this file
    $script:Assigned = {
        param([string]$Name)
        $a = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($n.Left)" -eq "`$$Name" -and
            $n.Right -is [System.Management.Automation.Language.CommandExpressionAst] -and $n.Right.Expression -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true)
        [scriptblock]::Create($a.Right.Expression.ScriptBlock.Extent.Text.Trim().TrimStart('{').TrimEnd('}'))
    }
    # OnComplete or OnError of the request made by New-<Job>Request; the request is an
    # argument of Start-Request or a variable assigned right before it
    $script:Callback = {
        param([string]$Job, [string]$Kind)
        $call = @($script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-Request' }, $true) | Where-Object {
            $arg = $_.CommandElements[2]
            if ($arg -is [System.Management.Automation.Language.VariableExpressionAst]) {
                $block = $_.Parent
                while ($block -isnot [System.Management.Automation.Language.NamedBlockAst]) { $block = $block.Parent }
                $arg = $block.Statements | Where-Object { $_ -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($_.Left)" -eq '$request' } | Select-Object -Last 1
            }
            $arg.Extent.Text -match "New-${Job}Request\b"
        })
        if ($call.Count -ne 1) { throw "$($call.Count) requests New-${Job}Request" }
        $els = $call[0].CommandElements
        for ($i = 0; $i -lt $els.Count; $i++) {
            if ($els[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $els[$i].ParameterName -eq $Kind) {
                return [scriptblock]::Create($els[$i + 1].ScriptBlock.Extent.Text.Trim().TrimStart('{').TrimEnd('}'))
            }
        }
    }

    # The window without controls: a grid is its name, a label is an object
    function script:Set-DGVData {
        param($DGV, $Data, $KeyColumns)
        if ($script:BreakGrid -and @($Data).Count -gt 0) { throw 'cannot bind' }
        $script:Grids[$DGV] = @($Data).Count
    }
    function script:Get-LevelColor { param($Level, $Default) $Level }
    function script:Update-StatusBar { param($Text) $script:Status = $Text }
    function script:Write-OperatorLog { param($Action, $Target, $Details) }
    function script:Show-ReadState {
        param($Counter, $Bar, $View)
        $Counter.Text = $View.Short; $Bar.Text = $View.Text
    }
    function script:New-FakeLabel { [PSCustomObject]@{ Text = 'old'; ForeColor = ''; Visible = $false } }

    $script:NewLogDir = {
        param([string[]]$Good, [string[]]$Bad)
        $dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        foreach ($f in @($Good) + @($Bad) | Where-Object { $_ }) {
            Set-Content -Path (Join-Path $dir $f) -Value '#Fields: date-time,session,event', "2026-12-22T10:00:00Z,$f,needle"
        }
        $dir
    }
}

Describe 'A failed job empties its tab' {
    BeforeEach {
        $script:Grids = @{}
        $script:BreakGrid = $false
        $script:Status = ''
        $script:LastQueueTime = $null
        foreach ($n in 'dgvQueues', 'dgvMessages', 'dgvErrors', 'dgvProtocol', 'dgvLogSearch', 'dgvRules', 'dgvCerts', 'dgvConnLog') { Set-Variable -Name $n -Value $n }
        foreach ($n in 'lblQueueState', 'lblMsgState', 'lblErrorSummary', 'lblProtoCount', 'barProtoState', 'lblLogCount', 'barLogState',
            'txtLogContext', 'lblRulesState', 'lblCertsState', 'txtCertBindings', 'lblConnLogCount', 'barConnLogState', 'txtConnLogFilter', 'txtReport', 'txtQueueFilter') {
            Set-Variable -Name $n -Value (New-FakeLabel)
        }
        $txtConnLogFilter.Text = ''
        $txtQueueFilter.Text = ''
        foreach ($n in 'showQueueFailure', 'showMessagesFailure', 'showErrorsFailure', 'showProtoFailure', 'showLogSearchFailure', 'showRulesFailure',
            'showCertsFailure', 'showConnLogFailure', 'getConnLogFiltered', 'applyConnLogFilter', 'showReportFailure') {
            Set-Variable -Name $n -Value (& $script:Assigned $n)
        }
        $script:ConnLogFailed = $false
    }

    It '<Job>: the error is on the tab, the grid and the export data are empty' -TestCases @(
        @{ Job = 'Queues'; Grid = 'dgvQueues'; Data = 'LastQueueData'; Label = 'lblQueueState' }
        @{ Job = 'QueueMessages'; Grid = 'dgvMessages'; Data = 'LastMessageData'; Label = 'lblMsgState' }
        @{ Job = 'RecentErrors'; Grid = 'dgvErrors'; Data = 'LastErrorData'; Label = 'lblErrorSummary' }
        @{ Job = 'ProtocolLog'; Grid = 'dgvProtocol'; Data = 'LastProtocolData'; Label = 'barProtoState' }
        @{ Job = 'LogSearch'; Grid = 'dgvLogSearch'; Data = 'LastLogSearchResults'; Label = 'barLogState' }
        @{ Job = 'TransportRules'; Grid = 'dgvRules'; Data = 'LastRulesData'; Label = 'lblRulesState' }
        @{ Job = 'Certificates'; Grid = 'dgvCerts'; Data = 'LastCertData'; Label = 'lblCertsState' }
        @{ Job = 'ConnectivityLog'; Grid = 'dgvConnLog'; Data = 'LastConnLogData'; Label = 'barConnLogState' }
    ) {
        Set-Variable -Scope Script -Name $Data -Value @(1, 2)
        & (& $script:Callback $Job 'OnError') 'no answer' @{}
        $script:Grids[$Grid] | Should -Be 0
        # The list itself, not wrapped: an empty list would count as one object
        (Get-Variable -Scope Script -Name $Data -ValueOnly).Count | Should -Be 0
        (Get-Variable -Name $Label -ValueOnly).Text | Should -Match '^[A-Z ]+ at \d\d:\d\d:\d\d.*: no answer$'
    }

    It '<Job>: the same when the rows arrived but could not be shown' -TestCases @(
        @{ Job = 'Queues'; Data = 'LastQueueData'; Label = 'lblQueueState'; Result = @{ Queues = @([PSCustomObject]@{ Identity = 'q' }); Errors = @() } }
        @{ Job = 'QueueMessages'; Data = 'LastMessageData'; Label = 'lblMsgState'; Result = @{ Identity = 'm' } }
        @{ Job = 'RecentErrors'; Data = 'LastErrorData'; Label = 'lblErrorSummary'; Result = @{ Events = @(1); Errors = @() } }
        @{ Job = 'ProtocolLog'; Data = 'LastProtocolData'; Label = 'barProtoState'; Result = @{ Rows = @(1); Unread = @() } }
        @{ Job = 'LogSearch'; Data = 'LastLogSearchResults'; Label = 'barLogState'; Result = @{ Rows = @(1); Unread = @() } }
        @{ Job = 'TransportRules'; Data = 'LastRulesData'; Label = 'lblRulesState'; Result = @{ Name = 'r' } }
        @{ Job = 'Certificates'; Data = 'LastCertData'; Label = 'lblCertsState'; Result = @{ Certs = @([PSCustomObject]@{ Subject = 'c' }); Bindings = @(); Failures = @() } }
        @{ Job = 'ConnectivityLog'; Data = 'LastConnLogData'; Label = 'barConnLogState'; Result = @{ Rows = @([PSCustomObject]@{ a = 1 }); Unread = @() } }
    ) {
        $script:BreakGrid = $true
        & (& $script:Callback $Job 'OnComplete') ([PSCustomObject]$Result) @{}
        # The list itself, not wrapped: an empty list would count as one object
        (Get-Variable -Scope Script -Name $Data -ValueOnly).Count | Should -Be 0
        (Get-Variable -Name $Label -ValueOnly).Text | Should -Match 'cannot bind$'
    }

    It 'a good read after a failed one takes the error away' {
        $row = [PSCustomObject]@{ a = 1 }
        foreach ($t in @{ Job = 'ProtocolLog'; Counter = 'lblProtoCount'; Bar = 'barProtoState'; Text = '1 entries' },
            @{ Job = 'LogSearch'; Counter = 'lblLogCount'; Bar = 'barLogState'; Text = '1 entries' },
            @{ Job = 'ConnectivityLog'; Counter = 'lblConnLogCount'; Bar = 'barConnLogState'; Text = '1 / 1 entries' }) {
            & (& $script:Callback $t.Job 'OnError') 'no answer' @{}
            & (& $script:Callback $t.Job 'OnComplete') ([PSCustomObject]@{ Rows = @($row); Unread = @() }) @{}
            (Get-Variable -Name $t.Counter -ValueOnly).Text | Should -Be $t.Text
            (Get-Variable -Name $t.Bar -ValueOnly).Text | Should -Be ''
        }
    }

    It 'the filter keeps the reason why there is no path, a good read takes it away' {
        $script:LastConnLogData = @(); $script:ConnLogUnread = @()
        $barConnLogState.Text = 'LOG PATHS UNAVAILABLE at 10:00:00: no answer'
        & $applyConnLogFilter
        $barConnLogState.Text | Should -Match '^LOG PATHS'
        & (& $script:Callback 'ConnectivityLog' 'OnComplete') ([PSCustomObject]@{ Rows = @(); Unread = @() }) @{}
        $barConnLogState.Text | Should -Be ''
    }

    It 'the <Job> job fails when its command is not there, instead of returning no rows' -TestCases @(@{ Job = 'ProtocolLog'; More = @{ LogPath = 'x' } }, @{ Job = 'LogSearch'; More = @{ LogPath = 'x'; Pattern = 'y' } }, @{ Job = 'ConnectivityLog'; More = @{ LogPath = 'x' } }) {
        $ps = [powershell]::Create()
        try {
            $null = $ps.AddScript((& "New-${Job}Request" @More).ScriptBlock.ToString()).AddParameter('LogPath', 'x')
            { $ps.Invoke() } | Should -Throw '*is not recognized*'
        } finally { $ps.Dispose() }
    }

    It 'headers without hops and X-headers empty the tables of the earlier message' {
        $code = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Expression)" -eq '$btnHeaderAnalyze' }, $true).Arguments[0].ScriptBlock.Extent.Text
        $dgvHops = 'dgvHops'; $dgvXHeaders = 'dgvXHeaders'; $txtHeaderInfo = New-FakeLabel
        $showHeaderFailure = { param($l, $r) throw "$l $r" }
        $click = [scriptblock]::Create($code.Trim().TrimStart('{').TrimEnd('}'))
        $txtHeaderInput = [PSCustomObject]@{ Text = "Received: from a.example by b.example; Tue, 22 Dec 2026 10:00:00 +0000`r`nX-Test: 1`r`nFrom: a@b.c" }
        & $click
        $script:Grids['dgvHops'], $script:Grids['dgvXHeaders'] | Should -Be @(1, 1)
        $txtHeaderInput.Text = "From: a@b.c`r`nSubject: second"
        & $click
        $script:Grids['dgvHops'], $script:Grids['dgvXHeaders'] | Should -Be @(0, 0)
    }

    It 'a file that was not read is named, also after the filter changes' {
        $read = [PSCustomObject]@{ Rows = @([PSCustomObject]@{ a = 'x' }, [PSCustomObject]@{ a = 'y' }); Unread = @([PSCustomObject]@{ File = 'B.LOG'; Reason = 'locked' }) }
        & (& $script:Callback 'ConnectivityLog' 'OnComplete') $read @{}
        $txtConnLogFilter.Text = 'x'
        & $applyConnLogFilter
        $lblConnLogCount.Text | Should -Be '1 / 2 entries, INCOMPLETE'
        $barConnLogState.Text | Should -Match 'B\.LOG'
    }

    It 'typing in the filter keeps a failed load failed' {
        & (& $script:Callback 'ConnectivityLog' 'OnError') 'no answer' @{}
        & $applyConnLogFilter
        $lblConnLogCount.Text | Should -Match '^LOAD FAILED'
    }

    It 'a failed report cannot be saved as the earlier one' {
        $script:LastReportText = 'earlier report'
        & (& $script:Callback 'Report' 'OnError') 'no answer' @{}
        $script:LastReportText | Should -BeNullOrEmpty
        $txtReport.Text | Should -Match '^REPORT FAILED at .*: no answer$'
    }

    It 'the header analyzer drops the earlier message' {
        $dgvHops = 'dgvHops'; $dgvXHeaders = 'dgvXHeaders'; $txtHeaderInfo = New-FakeLabel
        $script:LastHeaderResult = 'old'
        & (& $script:Assigned 'showHeaderFailure') 'ANALYSIS FAILED' 'bad text'
        $script:Grids['dgvHops'] | Should -Be 0
        $script:Grids['dgvXHeaders'] | Should -Be 0
        $script:LastHeaderResult | Should -BeNullOrEmpty
        $txtHeaderInfo.Text | Should -Match '^ANALYSIS FAILED at .*: bad text$'
    }

    It 'a dashboard refresh without data is not All clear' {
        $txtDashboard = New-FakeLabel; $txtAlerts = New-FakeLabel; $lblAlerts = New-FakeLabel
        & (& $script:Callback 'Dashboard' 'OnComplete') $null @{}
        $lblAlerts.Text | Should -Be 'ALERTS: UNAVAILABLE'
        $txtDashboard.Text | Should -Match '^Error'
    }
}

Describe 'Set-DGVData' {
    It 'tells its caller that the rows were not shown' {
        $f = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Set-DGVData' }, $true)
        $catch = $f.Find({ param($n) $n -is [System.Management.Automation.Language.CatchClauseAst] }, $true).Extent.Text
        $catch | Should -Match 'DataSource = \$null'
        $catch | Should -Match 'throw \$msg'
    }
}

Describe 'Log paths of the connected server' {
    BeforeAll {
        # The check of the window itself, not a copy
        $f = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-ConnectedTo' }, $true)
        Set-Item -Path function:script:Test-ConnectedTo -Value ([scriptblock]::Create($f.Body.Extent.Text.Trim().TrimStart('{').TrimEnd('}')))
    }
    BeforeEach {
        $script:Connected = $true
        $script:ConnectedServer = 'EX1'
        foreach ($n in 'txtProtoPath', 'txtLogPath', 'txtConnLogPath', 'barProtoState', 'barLogState', 'barConnLogState') { Set-Variable -Name $n -Value (New-FakeLabel); (Get-Variable -Name $n -ValueOnly).Text = '' }
        $cmbProtoType = [PSCustomObject]@{ SelectedItem = 'Receive Protocol' }
        $cmbLogType = [PSCustomObject]@{ SelectedItem = 'Message Tracking' }
        $setLogPaths = & $script:Assigned 'setLogPaths'
        $showLogPathsFailure = & $script:Assigned 'showLogPathsFailure'
        $script:Paths = [PSCustomObject]@{ SendProtocolLog = 'S'; ReceiveProtocolLog = 'R'; MessageTrackingLog = 'T'; ConnectivityLog = 'C'; ServerName = 'EX1' }
    }

    It 'follow the selected log type' {
        & (& $script:Callback 'LogPaths' 'OnComplete') $script:Paths @{ Server = 'EX1' }
        $txtProtoPath.Text, $txtLogPath.Text, $txtConnLogPath.Text | Should -Be @('R', 'T', 'C')
    }

    It 'are emptied when they could not be read, and the tabs say so; a good read takes that away' {
        # Connect does this before it starts the job
        & $setLogPaths $null
        & (& $script:Callback 'LogPaths' 'OnError') 'no answer' @{ Server = 'EX1' }
        "$($txtProtoPath.Text)$($txtLogPath.Text)$($txtConnLogPath.Text)" | Should -Be ''
        $script:LogPaths | Should -BeNullOrEmpty
        foreach ($b in $barProtoState, $barLogState, $barConnLogState) { $b.Text | Should -Match '^LOG PATHS UNAVAILABLE at .*: no answer$'; $b.Visible | Should -BeTrue }
        & (& $script:Callback 'LogPaths' 'OnComplete') $script:Paths @{ Server = 'EX1' }
        $barProtoState.Visible | Should -BeFalse
    }

    It 'an answer of the server connected before changes nothing: <Kind>' -TestCases @(@{ Kind = 'OnError' }, @{ Kind = 'OnComplete' }) {
        & (& $script:Callback 'LogPaths' 'OnComplete') $script:Paths @{ Server = 'EX1' }
        $late = if ($Kind -eq 'OnError') { 'timed out' } else { [PSCustomObject]@{ SendProtocolLog = 'S0'; ReceiveProtocolLog = 'R0'; MessageTrackingLog = 'T0'; ConnectivityLog = 'C0'; ServerName = 'EX0' } }
        & (& $script:Callback 'LogPaths' $Kind) $late @{ Server = 'EX0' }
        $txtProtoPath.Text, $txtLogPath.Text, $txtConnLogPath.Text | Should -Be @('R', 'T', 'C')
        $barProtoState.Text | Should -Be ''
    }

    It 'the job tells its callbacks the server' {
        (& $script:Assigned 'completeConnect').ToString() | Should -Match 'New-LogPathsRequest -Server \$server\) -State @\{ Server = \$server \} -OnComplete'
    }

    It 'a failure keeps a path typed meanwhile and the unread files named on a tab' {
        $txtProtoPath.Text = 'typed'
        $barLogState.Text = 'INCOMPLETE, 1 log file(s) not read: b.LOG'
        & (& $script:Callback 'LogPaths' 'OnError') 'no answer' @{ Server = 'EX1' }
        $txtProtoPath.Text | Should -Be 'typed'
        $barLogState.Text | Should -Match '^INCOMPLETE'
        $barProtoState.Text | Should -Match '^LOG PATHS'
    }

    It 'an answer without a server is a failure' {
        & (& $script:Callback 'LogPaths' 'OnComplete') ([PSCustomObject]@{ ServerName = '' }) @{ Server = 'EX1' }
        $barProtoState.Text | Should -Match '^LOG PATHS UNAVAILABLE'
    }

    It 'leave a custom path alone' {
        $cmbLogType.SelectedItem = 'Custom...'
        $txtLogPath.Text = 'old'
        & $setLogPaths $null
        $txtLogPath.Text | Should -Be 'old'
        $txtProtoPath.Text | Should -Be ''
    }

    It 'are dropped at once on Connect' {
        $text = (& $script:Assigned 'completeConnect').ToString()
        $text.IndexOf('& $setLogPaths $null') | Should -BeGreaterThan 0
        $text.IndexOf('& $setLogPaths $null') | Should -BeLessThan $text.IndexOf('New-LogPathsRequest')
    }
}

Describe 'Log files that cannot be read' {
    BeforeAll {
        Mock Read-LogLines { throw [System.IO.IOException]::new('used by another process') } -ParameterFilter { $Path -like '*bad*' }
    }

    It '<Name>: rows of the others, the file by name, nothing in the error stream' -TestCases @(
        @{ Name = 'Parse-SmtpProtocolLog'; More = @{} }
        @{ Name = 'Parse-ConnectivityLog'; More = @{} }
        @{ Name = 'Search-TransportLogs'; More = @{ Pattern = 'needle' } }
    ) {
        $dir = & $script:NewLogDir @('good.LOG') @('bad.LOG')
        $unread = New-Object System.Collections.ArrayList
        $rows = @(& $Name -LogPath $dir -Unread $unread @More -ErrorAction Stop)
        $rows.Count | Should -Be 1
        $unread.Count | Should -Be 1
        $unread[0].File | Should -Be 'bad.LOG'
        $unread[0].Reason | Should -Be 'used by another process'
    }

    It 'a file in a subfolder is named with its folder' {
        $dir = & $script:NewLogDir @('good.LOG') @()
        $null = New-Item -ItemType Directory -Path (Join-Path $dir 'EX2')
        Set-Content -Path (Join-Path (Join-Path $dir 'EX2') 'bad.LOG') -Value 'x'
        $unread = New-Object System.Collections.ArrayList
        $null = Search-TransportLogs -LogPath $dir -Pattern 'needle' -Unread $unread
        $unread[0].File | Should -Be (Join-Path 'EX2' 'bad.LOG')
    }

    It '<Name>: no readable file at all is a failure, not an empty table' -TestCases @(
        @{ Name = 'Parse-SmtpProtocolLog'; More = @{} }
        @{ Name = 'Parse-ConnectivityLog'; More = @{} }
        @{ Name = 'Search-TransportLogs'; More = @{ Pattern = 'needle' } }
    ) {
        $dir = & $script:NewLogDir @() @('bad1.LOG', 'bad2.LOG')
        { & $Name -LogPath $dir -Unread (New-Object System.Collections.ArrayList) @More } | Should -Throw '*none of the 2 log file(s)*used by another process*'
    }

    It 'without -Unread the error stream names the file, as before (CLI)' {
        $dir = & $script:NewLogDir @('good.LOG') @('bad.LOG')
        $rows = @(Search-TransportLogs -LogPath $dir -Pattern 'needle' -ErrorAction SilentlyContinue -ErrorVariable e)
        $rows.Count | Should -Be 1
        "$e" | Should -Match 'Cannot read .*bad\.LOG'
    }

    It 'the counter and the text' {
        $v = Get-LogReadView -Count 7
        $v.Short, $v.Text, $v.Level | Should -Be @('7 entries', '', '')
        $files = 1..7 | ForEach-Object { [PSCustomObject]@{ File = "$_.LOG"; Reason = "r$_" } }
        $v = Get-LogReadView -Count 7 -Shown 0 -Unread $files
        $v.Short | Should -Be '0 / 7 entries, INCOMPLETE'
        $v.Text | Should -Be 'INCOMPLETE, 7 log file(s) not read: 1.LOG, 2.LOG, 3.LOG, 4.LOG, 5.LOG and 2 more. First reason: r1'
        $v.Level | Should -Be 'Error'
    }
}

Describe 'Get-ReadFailureView' {
    It 'names the time and the reason' {
        $at = [datetime]'2026-12-22T10:20:30'
        $v = Get-ReadFailureView -Label 'LOAD FAILED' -At $at -Reason 'Log path not found: "C:\x"'
        $v.Short | Should -Be 'LOAD FAILED at 10:20:30'
        $v.Text | Should -Be 'LOAD FAILED at 10:20:30: Log path not found: "C:\x"'
    }
}

Describe 'Cross-Server Trace with a server that did not answer' {
    BeforeAll {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($MessageId, $Server, $ResultSize, $Start, $End)
            if ($Server -like 'BAD*') { throw 'RPC server is unavailable' }
            [PSCustomObject]@{ Timestamp = [datetime]'2026-12-22'; EventId = 'RECEIVE'; Source = 'SMTP'; ServerHostname = $Server; MessageId = $MessageId; MessageSubject = 'Invoice' }
        }
    }

    It 'keeps the Subject column and names the server' {
        $rows = @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'BAD1', 'EX2')
        $rows[0].Subject | Should -Be 'Invoice'
        (ConvertTo-DataTable -Data $rows).Columns['Subject'] | Should -Not -BeNullOrEmpty
        $v = Get-CrossTraceView -Rows $rows
        @($v.Events).Count | Should -Be 1
        $v.Text | Should -Be '1 events | INCOMPLETE, not read: BAD1. BAD1: RPC server is unavailable'
        $v.Level | Should -Be 'Error'
    }

    It 'the failure row has the columns of an event' {
        $event, $failure = @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'BAD1', 'EX2')
        foreach ($p in $event.PSObject.Properties.Name) { $failure.PSObject.Properties[$p] | Should -Not -BeNullOrEmpty -Because $p }
    }

    It 'nobody answered, and a server list that was not read' {
        $v = Get-CrossTraceView -Rows @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'BAD1', 'BAD2')
        $v.Text | Should -Match '^0 events \| INCOMPLETE, not read: BAD1, BAD2\. BAD1: RPC'
        (Get-CrossTraceView -Rows @() -ScopeError 'denied').Text | Should -Be '0 events | INCOMPLETE, not read: server list. server list: denied'
        (Get-CrossTraceView -Rows @()).Level | Should -Be ''
    }
}

Describe 'Alerts that could not be evaluated' {
    It 'throw instead of returning an empty list' {
        Mock Get-DeliveryRate { throw 'bad figures' }
        { Test-TransportAlerts -DeliveryStats @{} } | Should -Throw '*Alerts not evaluated*bad figures*'
    }
}
