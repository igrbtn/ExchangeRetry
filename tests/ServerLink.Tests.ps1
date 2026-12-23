# A server that goes silent (T-49): clean-up of finished jobs outside the thread of the
# window, the real reason of a lost connection, the mark of the window, the operator log

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'Dialogs', 'Shell') { . (Join-Path $script:RepoRoot "gui/$n.ps1") }
    $script:ExchangeSnapin = $null

    # A folder like the one Export-PSSession makes
    $script:Module = Join-Path $TestDrive 'ExchangeRetryRemote-test'
    $null = New-Item -ItemType Directory -Path $script:Module
    Copy-Item (Join-Path $PSScriptRoot 'fixtures/implicit-remoting.psm1') (Join-Path $script:Module 'ExchangeRetryRemote-test.psm1')

    # Run a job to its end against the played server; the job, with Answer, Failure and Link
    function script:Invoke-Played {
        param([scriptblock]$Code, [hashtable]$Server, [hashtable]$State = @{})
        $script:Out = @{ Answer = $null; Failure = $null; Link = $null }
        Set-AsyncUi -JobEnded { param($Job, $Link) $script:Out.Link = $Link }
        $fake = [hashtable]::Synchronized(@{ Opened = 0; Commands = '' } + $Server)
        $code = [scriptblock]::Create('param($Fake) $global:FakeServer = $Fake; ' + $Code)
        $null = Start-AsyncJob -Name 'played' -ScriptBlock $code -Parameters @{ Fake = $fake } -State $State -OnComplete { param($r) $script:Out.Answer = @($r) } -OnError { param($e) $script:Out.Failure = "$e" }
        $until = (Get-Date).AddSeconds(30)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        $script:Out.Server = $fake
        [PSCustomObject]$script:Out
    }
    function script:Wait-Cleanup {
        $until = (Get-Date).AddSeconds(30)
        while ((Get-AsyncCleanupCount) -gt 0 -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 20 }
    }
}

AfterAll {
    Set-AsyncUi
    Set-AsyncExchangeModule -Path $null
}

Describe 'Clean-up of a finished job' {
    BeforeEach {
        Wait-Cleanup
        $script:AsyncJobs.Clear()
        $script:Seen = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        # The session of the job takes 3 s to close, as with a server that is gone
        $script:Slow = {
            param($Seen, $End)
            $global:Seen = $Seen
            function global:Get-PSSession { [PSCustomObject]@{ Name = 'one' } }
            function global:Remove-PSSession { process { Start-Sleep 3; [void]$global:Seen.Add("removed $($_.Name) in $([runspace]::DefaultRunspace.RunspaceStateInfo.State)") } }
            & ([scriptblock]::Create($End))
        }
    }

    It 'does not hold up the thread of the window after <Case>: callback at once, not running, closed later' -TestCases @(
        @{ Case = 'an answer'; End = '1'; Want = 'answer 1' }, @{ Case = 'a failure'; End = 'throw "boom"'; Want = 'error boom' }
    ) {
        $job = Start-AsyncJob -Name 'A' -ScriptBlock $script:Slow -Parameters @{ Seen = $script:Seen; End = $End } -OnComplete { param($r) [void]$script:Seen.Add("answer $r") } -OnError { param($e) [void]$script:Seen.Add("error $e") }
        $runspace = $job.Runspace
        while (-not $job.AsyncResult.IsCompleted) { Start-Sleep -Milliseconds 20 }
        (Measure-Command { Update-AsyncJobs }).TotalSeconds | Should -BeLessThan 1
        @($script:Seen) | Should -Be @($Want)
        Get-RunningJobCount | Should -Be 0
        Get-AwaitedJobCount | Should -Be 0
        (Measure-Command { $script:Left = Get-AsyncCleanupCount }).TotalSeconds | Should -BeLessThan 1
        $script:Left | Should -Be 1
        # Nobody asks meanwhile: it goes on by itself, also when the window is gone
        Start-Sleep 4
        @($script:Seen)[1] | Should -Be 'removed one in Opened'
        "$($runspace.RunspaceStateInfo.State)" | Should -Be 'Closed'
        Get-AsyncCleanupCount | Should -Be 0
    }

    It 'a job cut off in the middle closes its session as well, after it has stopped' {
        Mock Get-UnfinishedActionEntry {}
        $null = Start-AsyncJob -Name 'A' -ScriptBlock $script:Slow -Parameters @{ Seen = $script:Seen; End = 'try { [void]$global:Seen.Add("runs"); Start-Sleep 60 } finally { [System.Threading.Thread]::Sleep(1500) }' }
        $until = (Get-Date).AddSeconds(20)
        while ($script:Seen.Count -eq 0 -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 20 }
        (Measure-Command { Stop-AppJobs }).TotalSeconds | Should -BeLessThan 1
        Get-RunningJobCount | Should -Be 0
        Stop-AppJobs
        Get-AsyncCleanupCount | Should -Be 1 -Because 'a second call finds nothing to stop'
        Wait-Cleanup
        @($script:Seen) | Should -Be @('runs', 'removed one in Opened')
    }

    It 'the polling drops what is done, a finished job keeps nothing, and the runspaces go at the end' {
        $job = Start-AsyncJob -Name 'A' -ScriptBlock { 1 }
        $until = (Get-Date).AddSeconds(20)
        while (($job.Status -eq 'Running' -or $script:AsyncCleanups.Count -gt 0) -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        $script:AsyncCleanups.Count | Should -Be 0
        foreach ($part in 'Link', 'PowerShell', 'Runspace', 'Result') { $null -eq $job[$part] | Should -BeTrue -Because "$part holds memory" }
        $pool = $script:AsyncCleaner
        Close-AsyncCleaner
        "$($pool.RunspacePoolStateInfo.State)" | Should -Be 'Closed'
        $script:AsyncCleaner | Should -BeNullOrEmpty
        # A later job gets new ones
        $null = Start-AsyncJob -Name 'B' -ScriptBlock { 1 }
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        Wait-Cleanup
        Get-AsyncCleanupCount | Should -Be 0
        Mock Remove-StaleExchangeRemoteModules {}
        Wait-AppJobs
        $script:AsyncCleaner | Should -BeNullOrEmpty -Because 'the end of the window closes them'
    }

    It 'several of them close side by side' {
        foreach ($i in 1..4) { $null = Start-AsyncJob -Name "A$i" -ScriptBlock $script:Slow -Parameters @{ Seen = $script:Seen; End = '1' } }
        $until = (Get-Date).AddSeconds(20)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        (Measure-Command { Wait-Cleanup }).TotalSeconds | Should -BeLessThan 9
        $script:Seen.Count | Should -Be 4
    }

    It 'at the limit no read and no action starts and the reason is told; a Connect and DNS go on' {
        Reset-AppState; Set-AppConnected -Server 'EX1'
        Mock Start-AsyncJob { 'started' }
        Mock Write-OperatorLog { $script:Logged = "$Action|$Target|$Details" }
        $read = @{ Name = 'Queues'; Slot = 'Queues'; ScriptBlock = {}; Parameters = @{} }
        $act = @{ Name = 'Suspend'; ScriptBlock = {}; Parameters = @{} }
        Mock Get-AsyncCleanupCount { 29 }
        Start-Request -Request $read | Should -Be 'started'
        Mock Get-AsyncCleanupCount { 30 }
        { Start-Request -Request $read } | Should -Throw '30 finished jobs still close*'
        $script:AppState.Requests['Queues'] | Should -Be 1 -Because 'the earlier read is still the current one'
        { Start-Request -Request $act -Stamp (New-RequestStamp) -State @{ Action = 'SuspendQueue'; Identity = 'EX1\3' } } | Should -Throw '30 finished jobs*'
        $script:Logged | Should -BeLike 'SuspendQueue|EX1\3|FAILED, not started: 30 finished jobs*'
        Start-Request -Request @{ Name = 'Connect'; Slot = 'Connect'; AnyConnection = $true; ScriptBlock = {}; Parameters = @{} } | Should -Be 'started'
        $script:AsyncCleanupLimit | Should -Be 30
    }
}

Describe 'Why there is no connection' {
    BeforeAll { Set-AsyncExchangeModule -Path $script:Module }
    AfterAll { Set-AsyncExchangeModule -Path $null }

    It 'a server that answers: one session for all commands, nothing sent besides them' {
        $r = Invoke-Played { Get-Queue; $null = Get-Queue -Server EX1 -ErrorAction Stop; Get-Queue } @{}
        $r.Failure | Should -BeNullOrEmpty
        $r.Answer.Count | Should -Be 2
        $r.Server.Opened | Should -Be 1
        $r.Server.Commands | Should -Be 'Get-Queue Get-Queue Get-Queue '
        "$($r.Link.Answered)|$($r.Link.Reason)" | Should -Be 'True|'
    }

    It 'no session: the tab gets the reason of New-PSSession, not that of the module' {
        $r = Invoke-Played { try { Get-QueueRead -Server 'EX1' } catch { throw } } @{ Silent = $true }
        $r.Failure | Should -Be 'Failed to get queues: EX1: no connection to the server: [ex1] Connecting to remote server ex1 failed: WinRM cannot complete the operation.'
        $r.Link.Answered | Should -BeFalse
        $r.Link.Reason | Should -BeLike 'no connection to the server:*WinRM*'
    }

    It 'an older transport error is not given as the reason' {
        $r = Invoke-Played {
            Write-Error -ErrorAction SilentlyContinue -ErrorRecord (New-Object System.Management.Automation.ErrorRecord (New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'an older cut'), 'x', 'OpenError', $null)
            Get-Queue
        } @{ Quiet = $true }
        $r.Failure | Should -BeLike '*no connection to the server: No session has been associated*'
        $r.Link.Reason | Should -Not -BeLike '*older*'
    }

    It 'the time of the command that got no answer is known, not that of the later ones' {
        $r = Invoke-Played { Start-Sleep -Milliseconds 700; try { Get-Queue } catch {}; Start-Sleep -Milliseconds 700; Get-Date; try { Get-Queue } catch {} } @{ Silent = $true }
        $r.Link.Asked | Should -BeGreaterThan $script:AsyncJobs[-1].StartTime.AddMilliseconds(600)
        $r.Link.Asked | Should -BeLessThan ([datetime]$r.Answer[0]).AddMilliseconds(-600)
    }

    It 'a job waits for the silent server once, not at every command' {
        $r = Invoke-Played { foreach ($i in 1..5) { try { Get-Queue } catch { "$_" } } } @{ Silent = $true; OpenMs = 700 }
        $r.Answer.Count | Should -Be 5
        @($r.Answer | Select-Object -Unique).Count | Should -Be 1
        $job = $script:AsyncJobs[-1]
        $job.Duration.TotalMilliseconds | Should -BeLessThan 2000
    }

    It 'cut during a command, the session <State> after it: not answered, with the reason' -TestCases @(
        @{ State = 'broken'; Breaks = $true }, @{ State = 'seems open'; Breaks = $false }
    ) {
        $r = Invoke-Played { try { Get-QueueRead -Server 'EX1' } catch { throw } } @{ Cut = $true; Breaks = $Breaks }
        $r.Failure | Should -BeLike 'Failed to get queues: EX1: *Processing data from remote server*'
        $r.Link.Answered | Should -BeFalse
        $r.Link.Reason | Should -Match 'Processing data from remote server|Broken'
    }

    It 'cut, then answered again in the same job: the last command counts' {
        $r = Invoke-Played { try { Get-Queue } catch {}; Get-Queue } @{ Cut = $true; Breaks = $true }
        $r.Server.Opened | Should -Be 2
        $r.Link.Answered | Should -BeTrue
    }

    It 'an error the server sends is an answer' {
        $r = Invoke-Played { Get-Queue } @{ Refuse = $true }
        $r.Failure | Should -BeLike '*the queue does not exist*'
        $r.Link.Answered | Should -BeTrue
    }

    It 'a job that asks no server says nothing about it, with the module and with the snap-in' {
        (Invoke-Played { 1 } @{}).Link | Should -BeNullOrEmpty
        Set-AsyncExchangeModule -Path $null
        try { (Invoke-Played { throw 'The RPC server is unavailable' } @{}).Link | Should -BeNullOrEmpty }
        finally { Set-AsyncExchangeModule -Path $script:Module }
    }

    It 'a module without the functions of Export-PSSession stays as it is' {
        $m = New-Module -ScriptBlock { function Get-Thing { 'thing' } }
        $link = @{}
        { Add-ServerSessionCheck -Module $m -Link $link } | Should -Not -Throw
        & $m { Get-Thing } | Should -Be 'thing'
        & $m { Test-Path function:Get-PSImplicitRemotingClientSideParameters } | Should -BeFalse
        Get-ServerLink -Link $link | Should -BeNullOrEmpty
    }
}

Describe 'What a job learned about the server' {
    It 'a session that is <State>, no error noted: <Want>' -TestCases @(@{ State = 'Opened'; Want = 'True|' }, @{ State = 'Broken'; Want = 'False|the session is Broken' }) {
        $r = Get-ServerLink -Link @{ Session = [PSCustomObject]@{ State = $State }; Errors = @() }
        "$($r.Answered)|$($r.Reason)" | Should -Be $Want
    }

    It 'a broken connection is found in <Name>' -TestCases @(
        @{ Name = 'the exception'; Wrap = { param($x) $x } }
        @{ Name = 'a record'; Wrap = { param($x) New-Object System.Management.Automation.ErrorRecord $x, 'JobFailure', 'OpenError', $null } }
        @{ Name = 'the id of a session that could not be disconnected'; Wrap = { param($x) New-Object System.Management.Automation.ErrorRecord (New-Object System.Management.Automation.RuntimeException "$x"), $(if ("$x" -like '*cut*') { 'PowerShellNetworkFailedStartDisconnect,Suspend-Message' } else { 'Other' }), 'OperationStopped', $null } }
        @{ Name = 'the same id inside the exception'; Wrap = { param($x) New-Object System.Management.Automation.RuntimeException 'stopped', $null, (New-Object System.Management.Automation.ErrorRecord (New-Object System.Exception 'stopped'), $(if ("$x" -like '*cut*') { 'PowerShellNetworkFailedStartDisconnect' } else { 'Other' }), 'OperationStopped', $null) } }
        @{ Name = 'an inner exception'; Wrap = { param($x) New-Object System.Exception 'outer', $x } }
        @{ Name = 'the stop of -ErrorAction Stop'; Wrap = { param($x)
            # Its own ErrorRecord carries the cause, its InnerException nothing
            $e = New-Object System.Management.Automation.ActionPreferenceStopException 'stopped'
            $e | Add-Member -NotePropertyName ErrorRecord -NotePropertyValue (New-Object System.Management.Automation.ErrorRecord $x, 'JobFailure', 'OpenError', $null) -Force -PassThru
        } }
    ) {
        Test-ConnectionCut (& $Wrap (New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'cut')) | Should -BeTrue
        Test-ConnectionCut (& $Wrap (New-Object System.InvalidOperationException 'refused')) | Should -BeFalse
    }
}

Describe 'Actions cut off by a silent server' {
    BeforeAll {
        Set-AsyncExchangeModule -Path $script:Module
        $script:Log = [System.Collections.Generic.List[string]]::new()
        $script:Act = { param($Server)
            $script:Log.Clear()
            $q = New-MessageActionRequest -Action SuspendMessage -Identity 'EX1\3\1', 'EX1\3\2'
            $r = Invoke-Played ([scriptblock]::Create('Suspend-QueueMessages -MessageIdentities "EX1\3\1", "EX1\3\2"')) $Server
            Complete-QueueAction -State ($q.State + @{ Stamp = @{} }) -Result $r.Answer
        }
    }
    BeforeEach { Mock Write-OperatorLog { $script:Log.Add("$Target $Details") } }
    AfterAll { Set-AsyncExchangeModule -Path $null }

    It 'cut while the command ran: UNKNOWN, the server may have done it; the next message goes through' {
        $v = & $script:Act @{ Cut = $true; Breaks = $true }
        $script:Log[0] | Should -BeLike 'EX1\3\1 UNKNOWN: *Processing data*'
        $script:Log[1] | Should -Be 'EX1\3\2 OK'
        $v.Status | Should -BeLike 'SuspendMessage: 1 ok, 0 failed, 1 unknown*'
    }

    It 'no session: FAILED for each, nothing was sent' {
        $v = & $script:Act @{ Silent = $true }
        $script:Log.Count | Should -Be 2
        foreach ($line in $script:Log) { $line | Should -BeLike 'EX1\3\? FAILED: no connection to the server:*' }
        $v.Level | Should -Be 'Error'
    }

    It '<Name>: a broken connection is unknown, a refusal of the server is not' -TestCases @(
        @{ Name = 'Suspend-Queue'; Code = { Invoke-QueueSuspend -QueueIdentity 'EX1\3' } }
        @{ Name = 'Resume-Queue'; Code = { Invoke-QueueResume -QueueIdentity 'EX1\3' } }
        @{ Name = 'Retry-Queue'; Code = { Invoke-QueueRetry -QueueIdentity 'EX1\3' } }
        @{ Name = 'Resume-Message'; Code = { Invoke-MessageRetry -MessageIdentities 'EX1\3\1' } }
        @{ Name = 'Remove-Message'; Code = { Remove-QueueMessages -MessageIdentities 'EX1\3\1' } }
        @{ Name = 'Set-SendConnector'; Code = { Set-TransportLogging -Server EX1 -LogType SendProtocol -Enabled $true -Connector 'C1' } }
        @{ Name = 'Set-ReceiveConnector'; Code = { Set-TransportLogging -Server EX1 -LogType ReceiveProtocol -Enabled $true -Connector 'C1' } }
        @{ Name = 'Set-ReceiveConnector'; Code = { Set-TransportLogging -Server EX1 -LogType FrontendReceiveProtocol -Enabled $true -Connector 'F1' } }
    ) {
        function script:Get-Queue { [PSCustomObject]@{ Status = 'Ready' } }
        function script:Get-Message { [PSCustomObject]@{ Status = 'Suspended' } }
        function script:Get-SendConnector { [PSCustomObject]@{ Name = 'C1'; Identity = 'C1' } }
        function script:Get-ReceiveConnector {
            [PSCustomObject]@{ Name = 'C1'; Identity = 'EX1\C1'; TransportRole = 'HubTransport' }
            [PSCustomObject]@{ Name = 'F1'; Identity = 'EX1\F1'; TransportRole = 'FrontendTransport' }
        }
        Set-Item "function:script:$Name" { throw $script:Error1 }
        try {
            $script:Error1 = New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'cut'
            $r = & $Code
            "$($r.Success) $($r.Unknown) $($r.Error)" | Should -Be 'False True cut'
            $script:Error1 = 'refused'
            $r = & $Code
            "$($r.Success) $($r.Unknown) $($r.Error)" | Should -Be 'False False refused'
        } finally { foreach ($n in $Name, 'Get-Queue', 'Get-Message', 'Get-SendConnector', 'Get-ReceiveConnector') { Remove-Item "function:$n" -ErrorAction SilentlyContinue } }
    }

    It 'Retry-Queue: cut before it was sent is FAILED, cut in the check after it is done' {
        $cut = New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'cut'
        $script:Asked = 0; $script:CutAt = 1; $script:Cut = $cut
        function script:Get-Queue { $script:Asked++; if ($script:Asked -eq $script:CutAt) { throw $script:Cut }; [PSCustomObject]@{ Status = 'Retry' } }
        function script:Retry-Queue { }
        try {
            $r = Invoke-QueueRetry -QueueIdentity 'EX1\3'
            "$($r.Success) $($r.Unknown)" | Should -Be 'False False'
            $script:Asked = 0; $script:CutAt = 2
            (Invoke-QueueRetry -QueueIdentity 'EX1\3').Success | Should -BeTrue
        } finally { Remove-Item function:Get-Queue, function:Retry-Queue }
    }

    It 'a queue action with an unknown outcome is logged as such' {
        $v = Complete-QueueAction -State @{ Action = 'SuspendQueue'; Identity = 'EX1\3' } -Result @([PSCustomObject]@{ Success = $false; Skipped = $false; Unknown = $true; Error = 'cut' })
        $script:Log | Select-Object -Last 1 | Should -Be 'EX1\3 UNKNOWN: cut'
        "$($v.Level) $($v.Status)" | Should -Be "Error SuspendQueue 'EX1\3': outcome unknown, refresh the queues - cut"
    }
}

Describe 'The mark of the connection' {
    BeforeEach {
        Reset-AppState
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1'
        $script:App = @{ Ui = @{ Shell = @{
            LblConn = [PSCustomObject]@{ Text = 'Connected: EX1'; Tag = 'Ok' }; LblStatus = [PSCustomObject]@{ Text = '' }; LblStatusTime = [PSCustomObject]@{ Text = '' }
            BtnConnect = [PSCustomObject]@{ IsEnabled = $true }; BtnDisconnect = [PSCustomObject]@{ Visibility = 'Visible' }; CmbServer = [PSCustomObject]@{ Text = 'typed' }
            LblRunning = [PSCustomObject]@{ Text = '' }
        } } }
        $script:Ui = $script:App.Ui.Shell
        $script:No = [PSCustomObject]@{ Answered = $false; Reason = "no`r`nanswer" }
        $script:Yes = [PSCustomObject]@{ Answered = $true; Reason = '' }
        $script:NewJob = { param([int]$Sec) @{ StartTime = (Get-Date).AddSeconds($Sec); State = @{ Stamp = New-RequestStamp -Slot 'x' } } }
        $script:Mark = { "$($script:Ui.LblConn.Tag) $($script:Ui.LblConn.Text -replace '\d\d:\d\d:\d\d', 'T')" }
    }

    It 'red when a job got no answer, green after the answer to a later job' {
        $early = & $script:NewJob -30
        Update-ShellLink -Job $early -Link $script:Yes
        & $script:Mark | Should -Be 'Ok Connected: EX1'
        Update-ShellLink -Job (& $script:NewJob -20) -Link $script:No
        & $script:Mark | Should -Be 'Error No connection: EX1 (since T)'
        $script:Ui.LblStatus.Text | Should -Be 'No connection to EX1: no answer'
        # Started before the loss was found: its answer may be older
        Update-ShellLink -Job (& $script:NewJob -1) -Link $script:Yes
        & $script:Mark | Should -BeLike 'Error No connection*'
        # Tells nothing about the server
        Update-ShellLink -Job (& $script:NewJob 1) -Link $null
        & $script:Mark | Should -BeLike 'Error No connection*'
        $since = $script:AppState.LostSince
        Update-ShellLink -Job (& $script:NewJob 1) -Link $script:No
        $script:AppState.LostSince | Should -Be $since -Because 'it is the time of the first failure'
        Update-ShellLink -Job (& $script:NewJob 2) -Link $script:Yes
        & $script:Mark | Should -Be 'Ok Connected: EX1'
        $script:Ui.LblStatus.Text | Should -Be 'The connection to EX1 is back'
        $script:Ui.CmbServer.Text | Should -Be 'typed'
        # A read from before the return that times out only now
        Update-ShellLink -Job $early -Link $script:No
        & $script:Mark | Should -Be 'Ok Connected: EX1'
    }

    It 'a short cut: a read that hung and fails after a later one was answered does not turn it red' {
        $hung = & $script:NewJob -60
        Update-ShellLink -Job (& $script:NewJob -20) -Link $script:Yes
        # An answer to an older job does not move the time back
        Update-ShellLink -Job (& $script:NewJob -90) -Link $script:Yes
        Update-ShellLink -Job $hung -Link $script:No
        & $script:Mark | Should -Be 'Ok Connected: EX1'
        # The same job, but its last command was sent after the answered one began
        Update-ShellLink -Job $hung -Link ([PSCustomObject]@{ Answered = $false; Reason = 'cut'; Asked = (Get-Date).AddSeconds(-10) })
        & $script:Mark | Should -Be 'Error No connection: EX1 (since T)'
    }

    It 'a refused session is no silent server: the words fit both, the reason tells' {
        Update-ShellLink -Job (& $script:NewJob 0) -Link ([PSCustomObject]@{ Answered = $false; Reason = 'no connection to the server: Access is denied.' })
        & $script:Mark | Should -Be 'Error No connection: EX1 (since T)'
        $script:Ui.LblStatus.Text | Should -Be 'No connection to EX1: Access is denied.'
    }

    It 'a job of another connection, and one that needs none, leave the mark alone' {
        $old = & $script:NewJob 0
        Set-AppConnected -Server 'EX2'
        Update-ShellLink -Job $old -Link $script:No
        Update-ShellLink -Job @{ StartTime = Get-Date; State = @{ Stamp = New-RequestStamp -Slot 'Dns' -AnyConnection } } -Link $script:No
        $script:AppState.LostSince | Should -BeNullOrEmpty
        Set-AppDisconnected
        Update-ShellLink -Job (& $script:NewJob 0) -Link $script:No
        $script:AppState.LostSince | Should -BeNullOrEmpty
    }

    It 'while a Connect runs its label stays, and its failure knows of the loss' {
        $script:Ui.BtnConnect.IsEnabled = $false; $script:Ui.LblConn.Text = 'Connecting...'
        Update-ShellLink -Job (& $script:NewJob 0) -Link $script:No
        $script:Ui.LblConn.Text | Should -Be 'Connecting...'
        $v = Get-ConnectionView -Step Failed -Server 'bad' -Reason 'r'
        "$($v.Level) $($v.Text)" | Should -Be 'Error No connection: EX1 (connect to bad failed)'
        $script:AppState.SetupError = 'no grid'
        Set-AppConnected -Server 'EX1'
        $script:AppState.LostSince | Should -BeNullOrEmpty
        $script:AppState.SetupError | Should -BeNullOrEmpty -Because 'it belongs to the connection before'
    }

    It 'after the return the label keeps what was incomplete before' {
        $script:AppState.SetupError = 'no grid'
        $v = Get-ConnectionView -Step Back
        "$($v.Level) $($v.Text)" | Should -Be 'Warning Connected: EX1 (setup incomplete: no grid)'
        $v.Server | Should -BeNullOrEmpty -Because 'the operator may be typing another name'
        $script:AppState.SetupError = ''; $script:AppState.TransportServersError = 'denied'
        (Get-ConnectionView -Step Back).Text | Should -Be 'Connected: EX1 (server list not read)'
    }

    It 'the runner tells the window before the callback, so the reason of the tab is the last word' {
        Set-AsyncExchangeModule -Path $script:Module
        try {
            Connect-ShellJobs
            $script:App.Ui.Shell.TxtJobs = [PSCustomObject]@{}
            $null = Start-AsyncJob -Name 'q' -ScriptBlock { $global:FakeServer = @{ Silent = $true }; Get-Queue } -State @{ Stamp = New-RequestStamp -Slot 'Queues' } -OnError {
                param($e) $script:AtCallback = $script:Ui.LblConn.Text; Set-ShellStatus "Queue error: $e"
            }
            $until = (Get-Date).AddSeconds(20)
            while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
            $script:AtCallback | Should -BeLike 'No connection: EX1*'
            $script:Ui.LblStatus.Text | Should -BeLike 'Queue error: no connection to the server:*'
        } finally { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }
    }
}
