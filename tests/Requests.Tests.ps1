# What a job runs: lib/Requests.ps1 (T-39, step 4 of docs/gui-wpf.md)

BeforeDiscovery {
    # Request function, its arguments, the lib function it must call and with what.
    # Values are compared as text; a switch is 'True' or 'False'
    $script:Cases = @(
        @{ Fn = 'New-DashboardRequest'; With = @{ Server = 'EX1', 'EX2'; ScopeError = 'denied' }; Name = 'Dashboard'; Calls = 'Get-DashboardData'; Gets = @{ Server = 'EX1 EX2'; ScopeError = 'denied' } }
        @{ Fn = 'New-QueuesRequest'; With = @{ Server = 'EX1', 'EX2'; ScopeError = 'denied' }; Name = 'Queues'; Calls = 'Get-QueueRead'; Gets = @{ Server = 'EX1 EX2'; ScopeError = 'denied' } }
        @{ Fn = 'New-RecentErrorsRequest'; With = @{ Server = 'EX1'; ScopeError = 'denied' }; Name = 'RecentErrors'; Calls = 'Get-RecentErrorRead'; Gets = @{ Server = 'EX1'; ScopeError = 'denied' } }
        @{ Fn = 'New-QueueMessagesRequest'; With = @{ Identity = 'EX1\3' }; Name = 'Messages EX1\3'; Calls = 'Get-QueueMessages'; Gets = @{ QueueIdentity = 'EX1\3'; ResultSize = '500' } }
        @{ Fn = 'New-QueueActionRequest'; With = @{ Action = 'RetryQueue'; Identity = 'EX1\3' }; Name = 'RetryQueue EX1\3'; Calls = 'Invoke-QueueRetry'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-QueueActionRequest'; With = @{ Action = 'SuspendQueue'; Identity = 'EX1\3' }; Name = 'SuspendQueue EX1\3'; Calls = 'Invoke-QueueSuspend'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-QueueActionRequest'; With = @{ Action = 'ResumeQueue'; Identity = 'EX1\3' }; Name = 'ResumeQueue EX1\3'; Calls = 'Invoke-QueueResume'; Gets = @{ QueueIdentity = 'EX1\3' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'RetryMessage'; Identity = 'EX1\3\1', 'EX1\3\2' }; Name = 'RetryMessages (2)'; Calls = 'Invoke-MessageRetry'; Gets = @{ MessageIdentities = 'EX1\3\1 EX1\3\2' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'SuspendMessage'; Identity = 'EX1\3\1' }; Name = 'SuspendMessages (1)'; Calls = 'Suspend-QueueMessages'; Gets = @{ MessageIdentities = 'EX1\3\1' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'RemoveMessage'; Identity = 'EX1\3\1'; WithNDR = $true }; Name = 'RemoveMessages (1)'; Calls = 'Remove-QueueMessages'; Gets = @{ MessageIdentities = 'EX1\3\1'; WithNDR = 'True' } }
        @{ Fn = 'New-MessageActionRequest'; With = @{ Action = 'RemoveMessage'; Identity = 'EX1\3\1'; WithNDR = $false }; Name = 'RemoveMessages (1)'; Calls = 'Remove-QueueMessages'; Gets = @{ MessageIdentities = 'EX1\3\1'; WithNDR = 'False' } }
        @{ Fn = 'New-MessageTrackingRequest'; With = @{ Start = [datetime]'2026-12-21'; End = [datetime]'2026-12-22'; MessageId = ' <a> '; Sender = 's@x'; Recipient = 'r@x'; Subject = 'hi'; EventId = 'FAIL'; Server = 'EX1', 'EX2'; ScopeError = 'denied' }
            Name = 'MessageTracking'; Calls = 'Get-MessageTrackingRead'; Gets = @{ MessageId = '<a>'; Sender = 's@x'; Recipient = 'r@x'; Subject = 'hi'; EventId = 'FAIL'; Server = 'EX1 EX2'; ScopeError = 'denied'; Start = "$([datetime]'2026-12-21')"; End = "$([datetime]'2026-12-22')" } }
        @{ Fn = 'New-TrackingFollowRequest'; With = @{ Search = @{ Sender = 's@x' }; Begin = [datetime]'2026-12-21'; Server = 'EX1', 'EX2'; ScopeError = 'denied'; Position = @{ a = 1 } }
            Name = 'FollowTracking'; Calls = 'Read-TrackingFollow'; Gets = @{ Search = 'System.Collections.Hashtable'; Begin = "$([datetime]'2026-12-21')"; Server = 'EX1 EX2'; ScopeError = 'denied'; Position = 'System.Collections.Hashtable' } }
        @{ Fn = 'New-CrossTraceRequest'; With = @{ MessageId = '<a>'; Server = 'EX1', 'EX2' }; Name = 'CrossTrace <a>'; Calls = 'Trace-CrossServerMessage'; Gets = @{ MessageId = '<a>'; Servers = 'EX1 EX2' } }
        @{ Fn = 'New-ProtocolLogRequest'; With = @{ LogPath = 'p'; MaxFiles = 7; Filter = 'f' }; Name = 'ProtocolLogs'; Calls = 'Parse-SmtpProtocolLog'; Gets = @{ LogPath = 'p'; MaxFiles = '7'; Filter = 'f'; MaxRows = '50000' } }
        @{ Fn = 'New-LogSearchRequest'; With = @{ LogPath = 'p'; Pattern = 'x' }; Name = 'LogSearch'; Calls = 'Search-TransportLogs'; Gets = @{ LogPath = 'p'; Pattern = 'x'; MaxFiles = '50'; MaxRows = '50000' } }
        @{ Fn = 'New-ConnectivityLogRequest'; With = @{ LogPath = 'p'; MaxFiles = 7 }; Name = 'ConnectivityLogs'; Calls = 'Parse-ConnectivityLog'; Gets = @{ LogPath = 'p'; MaxFiles = '7'; MaxRows = '50000' } }
        @{ Fn = 'New-LogFollowRequest'; With = @{ Slot = 'ProtocolLogs'; LogPath = 'p'; Filter = 'f'; Position = @{ a = 1 }; Field = 'x', 'y' }; Name = 'FollowProtocolLogs'; Calls = 'Read-LogFollow'; Gets = @{ LogPath = 'p'; Filter = 'f'; Position = 'System.Collections.Hashtable'; Field = 'x y' } }
        @{ Fn = 'New-LoggingStatusRequest'; With = @{ Server = 'EX1' }; Name = 'CheckLogging'; Calls = 'Get-TransportLoggingStatus'; Gets = @{ Server = 'EX1' } }
        @{ Fn = 'New-LoggingChangeRequest'; With = @{ Server = 'EX1'; LogType = 'ReceiveProtocol'; View = [PSCustomObject]@{ Action = 'Disable'; NewState = $false; Connectors = @('A', 'B') } }
            Name = 'Disable ReceiveProtocol'; Calls = 'Set-TransportLogging'; Gets = @{ Server = 'EX1'; LogType = 'ReceiveProtocol'; Enabled = 'False'; Connector = 'A B' } }
        @{ Fn = 'New-DnsHealthRequest'; With = @{ Domain = 'x.test'; ExternalDns = '' }; Name = 'DNS x.test'; Calls = 'Get-DomainMailRead'; Gets = @{ Domain = 'x.test' } }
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
    foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$f.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:RequestsAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'lib/Requests.ps1'), [ref]$null, [ref]$null)
    $script:ExchangeSnapin = $null
    $script:GuiText = @(Get-ChildItem (Join-Path $script:RepoRoot 'gui') -Recurse -Filter '*.ps1' | ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) }) -join "`n"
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
            # What builds the table of the answer is the real one
            foreach ($f in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow') { $null = $ps.AddScript(". '$(Join-Path $script:RepoRoot "lib/$f.ps1")'").Invoke(); $ps.Commands.Clear() }
            $null = $ps.AddScript("`$script:AppDataPath = '$(Join-Path $TestDrive 'appdata')'").Invoke(); $ps.Commands.Clear()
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
        # Nothing more than expected, apart from the lists the function fills
        @($got.Keys | Where-Object { $_ -notin 'Unread', 'Info', 'Failures' } | Sort-Object) | Should -Be @($Gets.Keys | Sort-Object)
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
        $script:GuiText | Should -Match 'Start-Request'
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

Describe 'Running jobs' {
    BeforeEach { Reset-AppState }

    It 'an action cut off by closing the window is logged as unknown, reads are not' {
        $act = New-RequestStamp
        $jobs = @(
            @{ Status = 'Running'; State = @{ Stamp = $act; Action = 'RemoveMessage(NDR=False)'; Ids = @('Q\1', 'Q\2') } }
            @{ Status = 'Running'; State = @{ Stamp = $act; Action = 'RetryQueue'; Identity = 'Q' } }
            @{ Status = 'Running'; State = @{ Stamp = $act; Action = 'EnableSendLogging'; Target = 'organization' } }
            @{ Status = 'Completed'; State = @{ Stamp = $act; Action = 'RetryQueue'; Identity = 'done' } }
            @{ Status = 'Running'; State = @{ Stamp = (New-RequestStamp -Slot 'Queues'); Identity = 'read' } }
            # The read before a logging change knows the action too
            @{ Status = 'Running'; State = @{ Stamp = (New-RequestStamp -Slot 'LoggingChange'); Action = 'Enable'; Target = 'read' } }
        )
        $e = @(Get-UnfinishedActionEntry -Jobs $jobs)
        @($e | ForEach-Object { "$($_.Action) $($_.Target)" }) | Should -Be @('RemoveMessage(NDR=False) Q\1', 'RemoveMessage(NDR=False) Q\2', 'RetryQueue Q', 'EnableSendLogging organization')
        $e[0].Details | Should -Match '^UNKNOWN'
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
    }

    It 'the reads of Follow are quiet: no hold-up of the auto-refresh, and only failures in the job log' {
        (New-TrackingFollowRequest -Begin (Get-Date)).Quiet | Should -BeTrue
        (New-LogFollowRequest -Slot 'ProtocolLogs' -LogPath 'p').Quiet | Should -BeTrue
        $null = Start-Request -Request @{ Name = 'quiet'; Slot = 'MessageTracking'; Quiet = $true; ScriptBlock = { Start-Sleep -Milliseconds 300 }; Parameters = @{} }
        Get-AwaitedJobCount | Should -Be 0
        Get-RunningJobCount | Should -Be 1
        $until = (Get-Date).AddSeconds(30)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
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
        $keep = $script:AppDataPath
        $script:AppDataPath = Join-Path $TestDrive 'log'
        # A folder in place of the file: no program can write to it
        $null = New-Item -ItemType Directory -Path (Join-Path $script:AppDataPath 'operator-log.csv') -Force
        Mock Write-AsyncLog {}
        try { Write-OperatorLog -Action 'RetryQueue' -Target 'Q' -Details 'OK' } finally { $script:AppDataPath = $keep }
        Should -Invoke Write-AsyncLog -Times 1 -Exactly -ParameterFilter { $Level -eq 'ERROR' -and $Text -match 'not written .RetryQueue Q OK' }
    }
}
