# What a job runs: lib/Requests.ps1 (T-39, step 4 of docs/gui-wpf.md)

BeforeDiscovery {
    # Request function, its arguments, the lib function it must call and with what.
    # Values are compared as text; a switch is 'True' or 'False'
    $script:Cases = @(
        @{ Fn = 'New-DashboardRequest'; With = @{ Server = 'EX1', 'EX2'; ScopeError = 'denied' }; Name = 'Dashboard'; Calls = 'Get-DashboardData'; Gets = @{ Server = 'EX1 EX2'; ScopeError = 'denied' } }
        @{ Fn = 'New-QueuesRequest'; With = @{ Server = 'EX1', 'EX2'; ScopeError = 'denied' }; Name = 'Queues'; Calls = 'Get-QueueRead'; Gets = @{ Server = 'EX1 EX2'; ScopeError = 'denied' } }
        @{ Fn = 'New-RecentErrorsRequest'; With = @{ Server = 'EX1'; ScopeError = 'denied' }; Name = 'RecentErrors'; Calls = 'Get-RecentErrorRead'; Gets = @{ Server = 'EX1'; ScopeError = 'denied' } }
        @{ Fn = 'New-QueueMessagesRequest'; With = @{ Identity = 'EX1\3' }; Name = 'Messages EX1\3'; Calls = 'Get-QueueMessages'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-QueueActionRequest'; With = @{ Action = 'RetryQueue'; Identity = 'EX1\3' }; Name = 'RetryQueue EX1\3'; Calls = 'Invoke-QueueRetry'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-QueueActionRequest'; With = @{ Action = 'SuspendQueue'; Identity = 'EX1\3' }; Name = 'SuspendQueue EX1\3'; Calls = 'Invoke-QueueSuspend'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-QueueActionRequest'; With = @{ Action = 'ResumeQueue'; Identity = 'EX1\3' }; Name = 'ResumeQueue EX1\3'; Calls = 'Invoke-QueueResume'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'RetryMessage'; Identity = 'EX1\3\1', 'EX1\3\2' }; Name = 'RetryMessages (2)'; Calls = 'Invoke-MessageRetry'; Gets = @{ MessageIdentities = 'EX1\3\1 EX1\3\2' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'SuspendMessage'; Identity = 'EX1\3\1' }; Name = 'SuspendMessages (1)'; Calls = 'Suspend-QueueMessages'; Gets = @{ MessageIdentities = 'EX1\3\1' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'RemoveMessage'; Identity = 'EX1\3\1'; WithNDR = $true }; Name = 'RemoveMessages (1)'; Calls = 'Remove-QueueMessages'; Gets = @{ MessageIdentities = 'EX1\3\1'; WithNDR = 'True' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'RemoveMessage'; Identity = 'EX1\3\1'; WithNDR = $false }; Name = 'RemoveMessages (1)'; Calls = 'Remove-QueueMessages'; Gets = @{ MessageIdentities = 'EX1\3\1'; WithNDR = 'False' } }
        @{ Fn = 'New-MessageTrackingRequest'; With = @{ Start = [datetime]'2026-12-21'; End = [datetime]'2026-12-22'; MessageId = ' <a> '; Sender = 's@x'; Recipient = 'r@x'; Subject = 'hi'; EventId = 'FAIL'; Server = 'EX1', 'EX2'; ScopeError = 'denied' }
            Name = 'MessageTracking'; Calls = 'Get-MessageTrackingRead'; Gets = @{ MessageId = '<a>'; Sender = 's@x'; Recipient = 'r@x'; Subject = 'hi'; EventId = 'FAIL'; Server = 'EX1 EX2'; ScopeError = 'denied'; Start = "$([datetime]'2026-12-21')"; End = "$([datetime]'2026-12-22')" } }
        @{ Fn = 'New-CrossTraceRequest'; With = @{ MessageId = '<a>'; Server = 'EX1', 'EX2' }; Name = 'CrossTrace <a>'; Calls = 'Trace-CrossServerMessage'; Gets = @{ MessageId = '<a>'; Servers = 'EX1 EX2' } }
        @{ Fn = 'New-ProtocolLogRequest'; With = @{ LogPath = 'p'; MaxFiles = 7; Filter = 'f' }; Name = 'ProtocolLogs'; Calls = 'Parse-SmtpProtocolLog'; Gets = @{ LogPath = 'p'; MaxFiles = '7'; Filter = 'f' } }
        @{ Fn = 'New-LogSearchRequest'; With = @{ LogPath = 'p'; Pattern = 'x' }; Name = 'LogSearch'; Calls = 'Search-TransportLogs'; Gets = @{ LogPath = 'p'; Pattern = 'x' } }
        @{ Fn = 'New-ConnectivityLogRequest'; With = @{ LogPath = 'p'; MaxFiles = 7 }; Name = 'ConnectivityLogs'; Calls = 'Parse-ConnectivityLog'; Gets = @{ LogPath = 'p'; MaxFiles = '7' } }
        @{ Fn = 'New-LoggingStatusRequest'; With = @{ Server = 'EX1' }; Name = 'CheckLogging'; Calls = 'Get-TransportLoggingStatus'; Gets = @{ Server = 'EX1' } }
        @{ Fn = 'New-LoggingChangeRequest'; With = @{ Server = 'EX1'; LogType = 'ReceiveProtocol'; View = [PSCustomObject]@{ Action = 'Disable'; NewState = $false; Connectors = @('A', 'B') } }
            Name = 'Disable ReceiveProtocol'; Calls = 'Set-TransportLogging'; Gets = @{ Server = 'EX1'; LogType = 'ReceiveProtocol'; Enabled = 'False'; Connector = 'A B' } }
        @{ Fn = 'New-DnsHealthRequest'; With = @{ Domain = 'x.test'; ExternalDns = '' }; Name = 'DNS x.test'; Calls = 'Test-DomainMailHealth'; Gets = @{ Domain = 'x.test' } }
        @{ Fn = 'New-TransportRulesRequest'; With = @{}; Name = 'TransportRules'; Calls = 'Get-ExchangeTransportRules'; Gets = @{} }
        @{ Fn = 'New-CertificatesRequest'; With = @{}; Name = 'Certificates'; Calls = 'Get-ExchangeCertificates'; Gets = @{} }
        @{ Fn = 'New-StatisticsRequest'; With = @{ Period = 'Last 7d'; Now = [datetime]'2026-12-22'; Server = 'EX1', 'EX2'; ScopeError = 'denied' }
            Name = 'Statistics (Last 7d)'; Calls = 'Get-StatisticsData'; Gets = @{ Start = "$([datetime]'2026-12-15')"; End = "$([datetime]'2026-12-22')"; Server = 'EX1 EX2'; ScopeError = 'denied' } }
        @{ Fn = 'New-ReportRequest'; With = @{ ReportType = 'DSN'; Server = 'EX1', 'EX2'; ScopeError = 'denied' }; Name = 'Report: DSN'; Calls = 'Get-TransportReportData'; Gets = @{ ReportType = 'DSN'; Server = 'EX1 EX2'; ScopeError = 'denied' } }
        @{ Fn = 'New-ConnectRequest'; With = @{ Server = 'EX1'; AllowMissingModule = $true }; Name = 'Connect EX1'; Calls = 'Open-ExchangeRemoteModule'; Gets = @{ Server = 'EX1'; AllowMissingModule = 'True' } }
        @{ Fn = 'New-LogPathsRequest'; With = @{ Server = 'EX1' }; Name = 'LogPaths'; Calls = 'Get-TransportLogPaths'; Gets = @{ Server = 'EX1' } }
        @{ Fn = 'New-AcceptedDomainsRequest'; With = @{}; Name = 'AcceptedDomains'; Calls = 'Get-ExchangeAcceptedDomains'; Gets = @{} }
    )
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$f.ps1") }
    $script:RequestsAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'lib/Requests.ps1'), [ref]$null, [ref]$null)
    $script:GuiText = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'ExchangeRetry.ps1'))
    $script:ConnectionText = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Connection.ps1'))
    $script:RequestNames = @($script:RequestsAst.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -like 'New-*Request' }, $true) | ForEach-Object { $_.Name })

    # Run the scriptblock of a request where the lib function it calls is replaced by
    # one with the same param block that only notes what it got. A parameter the real
    # function does not have fails here, also when it arrives by splatting.
    function script:Invoke-RequestWithStub {
        param([hashtable]$Request, [string]$Stub)
        $real = (Get-Command $Stub -CommandType Function).ScriptBlock.Ast.Body
        $attributes = ($real.ParamBlock.Attributes | ForEach-Object { $_.Extent.Text }) -join "`n"
        $ps = [powershell]::Create()
        try {
            $null = $ps.AddScript("function $Stub { $attributes $($real.ParamBlock.Extent.Text)`n `$global:Got = @{} + `$PSBoundParameters }
                function Get-ConnectorCertificateBindings { param(`$Failures) }").Invoke()
            $ps.Commands.Clear()
            $null = $ps.AddScript("`$ErrorActionPreference = 'Stop'").Invoke()
            $ps.Commands.Clear()
            $null = $ps.AddScript($Request.ScriptBlock)
            foreach ($k in $Request.Parameters.Keys) { $null = $ps.AddParameter($k, $Request.Parameters[$k]) }
            $null = $ps.Invoke()
            if ($ps.Streams.Error.Count -gt 0) { throw "$($ps.Streams.Error[0])" }
            $ps.Runspace.SessionStateProxy.GetVariable('Got')
        } finally { $ps.Dispose() }
    }
}

Describe 'Every request runs its lib function with the values it was given' {
    It '<Fn> <Name> -> <Calls>' -ForEach $script:Cases {
        $request = & $Fn @With
        $request.Name | Should -Be $Name
        $got = Invoke-RequestWithStub -Request $request -Stub $Calls
$null -ne $got | Should -BeTrue -Because "$Calls must be called"
        foreach ($k in $Gets.Keys) { "$($got[$k])" | Should -Be $Gets[$k] -Because $k }
        # Nothing more than expected, apart from the list the unread files come back in
        @($got.Keys | Where-Object { $_ -ne 'Unread' } | Sort-Object) | Should -Be @($Gets.Keys | Sort-Object)
    }

    It 'the parameters of a request are those of its scriptblock' -ForEach $script:Cases {
        $request = & $Fn @With
        $declared = @(if ($request.ScriptBlock.Ast.ParamBlock) { $request.ScriptBlock.Ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath } })
        @($request.Parameters.Keys | Sort-Object) | Should -Be @($declared | Sort-Object) -Because $Fn
    }

    It 'the check itself finds a wrong parameter that arrives by splatting' {
        $bad = @{ ScriptBlock = { param($Params) Get-StatisticsData @Params }; Parameters = @{ Params = @{ Start = Get-Date; End = Get-Date; Servers = 'EX1' } } }
        { Invoke-RequestWithStub -Request $bad -Stub 'Get-StatisticsData' } | Should -Throw '*Servers*'
    }

    It 'no request function is without a case here, and the window uses every one' -ForEach @(@{ Tested = @($script:Cases | ForEach-Object { $_.Fn }) }) {
        $script:RequestNames.Count | Should -BeGreaterThan 20
        foreach ($n in $script:RequestNames) {
            $Tested | Should -Contain $n
            ($script:GuiText + $script:ConnectionText) | Should -Match "\b$n\b"
        }
    }

    It 'the window starts jobs only through Start-Request' {
        ($script:GuiText + $script:ConnectionText) | Should -Not -Match 'Start-AsyncJob'
        $script:GuiText | Should -Match "'Requests\.ps1'"
    }
}

Describe 'Values of a request' {
    It 'empty fields set no filter' {
        $p = (New-MessageTrackingRequest -Start (Get-Date) -End (Get-Date) -MessageId ' ' -EventId 'All').Parameters.Params
        foreach ($k in 'MessageId', 'Sender', 'Recipient', 'Subject', 'EventId') { $p.ContainsKey($k) | Should -BeFalse -Because $k }
        (New-ReportRequest -ReportType 'Full').Parameters.Params.ContainsKey('Server') | Should -BeFalse
    }

    It 'the period <Period> is <Hours> h' -TestCases @(@{ Period = 'Last 1h'; Hours = 1 }, @{ Period = 'Last 6h'; Hours = 6 }, @{ Period = 'Last 24h'; Hours = 24 }, @{ Period = 'Last 7d'; Hours = 168 }) {
        $p = (New-StatisticsRequest -Period $Period).Parameters.Params
        ($p.End - $p.Start).TotalHours | Should -Be $Hours
    }

    It 'a request runs in a job and the state reaches the callback' {
        $script:ExchangeSnapin = $null
        $script:Seen = $null
        $null = Start-Request -Request @{ Name = 'x'; ScriptBlock = { param($A) "got $A" }; Parameters = @{ A = 1 } } -Stamp (New-RequestStamp) -State @{ B = 2 } -OnComplete { param($r, $state) $script:Seen = "$r $($state.B)" }
        $until = (Get-Date).AddSeconds(60)
        while (-not $script:Seen -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
        $script:Seen | Should -Be 'got 1 2'
    }
}

Describe 'R5: a message action whose job failed is in the operator log' {
    BeforeAll {
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($script:GuiText, [ref]$null, [ref]$null)
        $script:Block = {
            param([string]$Name)
            $a = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($n.Left)" -eq "`$$Name" }, $true)
            [scriptblock]::Create($a.Right.Expression.ScriptBlock.Extent.Text.Trim().TrimStart('{').TrimEnd('}'))
        }
        $call = [scriptblock]::Create((& $script:Block 'runMessageAction')).Ast.Find({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-Request' }, $true)
        $els = $call.CommandElements
        for ($i = 0; $i -lt $els.Count; $i++) {
            if ($els[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $els[$i].ParameterName -in 'OnError', 'OnComplete') {
                Set-Variable -Scope Script -Name $els[$i].ParameterName -Value ([scriptblock]::Create($els[$i + 1].ScriptBlock.Extent.Text.Trim().TrimStart('{').TrimEnd('}')))
            }
        }
        function script:Update-StatusBar { param($Text) $script:Status = $Text }
    }
    BeforeEach {
        $script:Log = @()
        Mock Write-OperatorLog { $script:Log += "$Action|$Target|$Details" }
        $reportMessageAction = & $script:Block 'reportMessageAction'
    }

    It 'one entry per selected message, with the reason' {
        & $script:OnError 'Resume-Message is not recognized' @{ Action = 'RetryMessage'; Ids = @('EX1\3\1', 'EX1\3\2') }
        $script:Log | Should -Be @('RetryMessage|EX1\3\1|UNKNOWN, the job failed: Resume-Message is not recognized', 'RetryMessage|EX1\3\2|UNKNOWN, the job failed: Resume-Message is not recognized')
        $script:Status | Should -Be 'RetryMessage: job failed, outcome unknown for 2 message(s), refresh the queue - Resume-Message is not recognized'
    }

    It 'a finished job is logged by message as before' {
        $r = @([PSCustomObject]@{ Identity = 'EX1\3\1'; Success = $true; Error = $null }, [PSCustomObject]@{ Identity = 'EX1\3\2'; Success = $false; Error = 'gone' })
        & $script:OnComplete $r @{ Action = 'RemoveMessage(NDR=True)'; Ids = @('EX1\3\1', 'EX1\3\2') }
        $script:Log | Should -Be @('RemoveMessage(NDR=True)|EX1\3\1|OK', 'RemoveMessage(NDR=True)|EX1\3\2|FAILED: gone')
        $script:Status | Should -Match '1 ok, 1 failed - gone'
    }
}
