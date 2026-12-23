# Connection state and stale answers (T-39, step 5 of docs/gui-wpf.md)

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:ExchangeSnapin = $null
    $script:Read = { param($Value, $Slot = 'Queues') @{ Name = "read $Value"; Slot = $Slot; ScriptBlock = { param($V) $V }; Parameters = @{ V = $Value } } }
    $script:Finish = {
        $until = (Get-Date).AddSeconds(60)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
        Get-RunningJobCount | Should -Be 0
    }
}

Describe 'Connection state' {
    BeforeEach { Reset-AppState }

    It 'Connect, a second Connect and Disconnect each start a new generation' {
        $script:AppState.Connected | Should -BeFalse
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        $script:AppState.Connected | Should -BeTrue
        $script:AppState.Server | Should -Be 'EX1'
        $first = $script:AppState.Generation
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1'
        $script:AppState.Generation | Should -BeGreaterThan $first
        $second = $script:AppState.Generation
        Set-AppDisconnected
        $script:AppState.Generation | Should -BeGreaterThan $second
        $script:AppState.Connected | Should -BeFalse
        $script:AppState.Server | Should -BeNullOrEmpty
        $script:AppState.TransportServers.Count | Should -Be 0
    }

    It 'a stamp is current until the connection changes, also to the same server' {
        Set-AppConnected -Server 'EX1'
        $stamp = New-RequestStamp
        Get-StaleReason -Stamp $stamp | Should -BeNullOrEmpty
        Set-AppConnected -Server 'EX1'
        Get-StaleReason -Stamp $stamp | Should -Be 'the window has connected to EX1 again since'
        Set-AppConnected -Server 'EX2'
        Get-StaleReason -Stamp $stamp | Should -Match 'asked for EX1.*connected to EX2$'
        Set-AppDisconnected
        Get-StaleReason -Stamp $stamp | Should -Match 'disconnected'
    }

    It 'a later request replaces the earlier one of its slot only' {
        $a = New-RequestStamp -Slot 'Queues'
        $other = New-RequestStamp -Slot 'Report'
        $b = New-RequestStamp -Slot 'Queues'
        Get-StaleReason -Stamp $a | Should -Match 'later request'
        Get-StaleReason -Stamp $b | Should -BeNullOrEmpty
        Get-StaleReason -Stamp $other | Should -BeNullOrEmpty
    }

    It 'DNS outlives a connection change; Disconnect cancels a running Connect' {
        $dns = New-RequestStamp -Slot 'Dns' -AnyConnection
        $connect = New-RequestStamp -Slot 'Connect' -AnyConnection
        Set-AppConnected -Server 'EX1'
        Get-StaleReason -Stamp $dns | Should -BeNullOrEmpty
        Get-StaleReason -Stamp $connect | Should -BeNullOrEmpty
        Set-AppDisconnected
        Get-StaleReason -Stamp $dns | Should -BeNullOrEmpty
        Get-StaleReason -Stamp $connect | Should -Be 'cancelled by Disconnect'
    }

    It 'the scope is the chosen server, all known servers, or none with the reason' {
        (Get-AppScope).ScopeError | Should -Be 'not connected yet'
        (Get-AppScope).Server.Count | Should -Be 0
        Set-AppConnected -Server 'EX1' -TransportServersError 'access denied'
        (Get-AppScope).ScopeError | Should -Be 'access denied'
        # Named, or the Exchange shell would read the local server
        (Get-AppScope).Server | Should -Be @('EX1')
        $one = Get-AppScope -Selected 'EX9'
        $one.Server | Should -Be @('EX9')
        $one.ScopeError | Should -BeNullOrEmpty
        Set-AppConnected -Server 'EX1' -TransportServers 'EX1', 'EX2'
        (Get-AppScope).Server | Should -Be @('EX1', 'EX2')
        (Get-AppScope).ScopeError | Should -BeNullOrEmpty
        Set-AppConnected -Server 'EX1'
        (Get-AppScope).ScopeError | Should -Not -BeNullOrEmpty
    }
}

Describe 'B14: the server offered at start' {
    BeforeEach { $script:SavedEnv = $env:EXCHANGE_SERVER; Mock Get-LocalExchangeServer { 'LOCAL' } }
    AfterEach { $env:EXCHANGE_SERVER = $script:SavedEnv }

    It 'EXCHANGE_SERVER, then the last server, then the local one' {
        $env:EXCHANGE_SERVER = ' ex-env.x.test '
        Get-InitialServer -LastServer 'last' | Should -Be 'ex-env.x.test'
        $env:EXCHANGE_SERVER = ''
        Get-InitialServer -LastServer 'last' | Should -Be 'last'
        Get-InitialServer -LastServer '' | Should -Be 'LOCAL'
    }
}

Describe 'Late answers' {
    BeforeEach { Reset-AppState; $script:Seen = @() }

    It 'of an earlier search is not shown, the last one is' {
        $done = { param($r, $state) $script:Seen += "$r" }
        $null = Start-Request -Request (& $script:Read 'first') -OnComplete $done
        $null = Start-Request -Request (& $script:Read 'second') -OnComplete $done
        & $script:Finish
        $script:Seen | Should -Be @('second')
    }

    It 'of the server connected before is not shown, nor its error; OnStale gets the result' {
        Set-AppConnected -Server 'EX1'
        Mock Write-AsyncLog {}
        $show = { param($r, $state) $script:Seen += "shown $r" }
        $null = Start-Request -Request (& $script:Read 'rows') -OnComplete $show -OnStale { param($r, $state) $script:Seen += "dropped $r" }
        $null = Start-Request -Request @{ Name = 'bad'; Slot = 'Report'; ScriptBlock = { throw 'timed out' }; Parameters = @{} } -OnComplete $show -OnError $show
        Set-AppConnected -Server 'EX2'
        & $script:Finish
        $script:Seen | Should -Be @('dropped rows')
        Should -Invoke Write-AsyncLog -Times 2 -Exactly -ParameterFilter { $Level -eq 'STALE' }
    }

    It 'of an action always reaches its callback' {
        Set-AppConnected -Server 'EX1'
        $null = Start-Request -Request @{ Name = 'act'; ScriptBlock = { 'OK' }; Parameters = @{} } -Stamp (New-RequestStamp) -OnComplete { param($r, $state) $script:Seen += "$r $(Get-StaleReason -Stamp $state.Stamp)" }
        Set-AppDisconnected
        & $script:Finish
        $script:Seen | Should -BeLike 'OK *disconnected'
    }

    It 'an action confirmed for an earlier connection does not start' {
        Mock Start-AsyncJob {}
        $act = @{ Name = 'act'; ScriptBlock = { 'OK' }; Parameters = @{} }
        Set-AppConnected -Server 'EX1'
        $stamp = New-RequestStamp
        Set-AppConnected -Server 'EX2'
        { Start-Request -Request $act -Stamp $stamp } | Should -Throw '*not done*EX1*EX2*'
        { Start-Request -Request $act } | Should -Throw '*stamp*'
        Should -Invoke Start-AsyncJob -Times 0 -Exactly
    }

    It 'every read has a slot of its own, every action has none' {
        $text = Get-Content (Join-Path $script:RepoRoot 'lib/Requests.ps1') -Raw
        $functions = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$null).FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -like 'New-*Request' }, $true)
        $slots = @()
        foreach ($f in $functions) {
            $has = $f.Extent.Text -match "(?m)^\s+Slot\s+= (.+)$"
            $has | Should -Be ($f.Name -notin 'New-QueueActionRequest', 'New-MessageActionRequest', 'New-LoggingChangeRequest') -Because $f.Name
            # Follow takes the place of the search or load in its slot
            if ($f.Name -like 'New-*FollowRequest') { continue }
            if ($has) { $slots += $Matches[1] }
        }
        @($slots | Select-Object -Unique).Count | Should -Be $slots.Count
        (New-TrackingFollowRequest -Begin (Get-Date)).Slot | Should -Be (New-MessageTrackingRequest -Start (Get-Date) -End (Get-Date)).Slot
    }
}

Describe 'Connect' {
    BeforeEach { Reset-AppState }

    It 'inside the Exchange shell checks the server and returns what the remote way does' {
        function script:Get-ExchangeServer { [CmdletBinding()] param($Identity) if ($Identity -ne 'EX1') { throw "$Identity not found" } }
        Mock Get-TransportServerList { [PSCustomObject]@{ Servers = @('EX1'); Error = $null } }
        $r = Open-ExchangeShellConnection -Server 'EX1'
        $r.ModulePath | Should -BeNullOrEmpty
        $r.TransportServers | Should -Be @('EX1')
        { Open-ExchangeShellConnection -Server 'nosuch' } | Should -Throw "*'nosuch'*not found*"
        $remote = (Get-Command Open-ExchangeRemoteModule).ScriptBlock.ToString()
        foreach ($p in $r.PSObject.Properties.Name) { $remote | Should -Match "\b$p\b" -Because $p }
    }

    It 'warnings about damaged servers come as one text per object, and nothing goes to the console' {
        $script:Damaged = 'The object {0} has been corrupted. The following validation errors happened:'
        function script:Get-ExchangeServer {
            [CmdletBinding()] param($Identity)
            foreach ($n in 'EX1', 'EX10', 'BAD-1') { if (-not $Identity -or $Identity -eq $n) { [PSCustomObject]@{ Name = $n } } }
            Write-Warning ($script:Damaged -f 'BAD-1')
            foreach ($i in 1..17) { Write-Warning 'You must provide a value for this property.' }
            Write-Warning ($script:Damaged -f 'EX10')
            Write-Warning 'You must provide a value for this property.'
        }
        Mock Get-TransportServerList { [PSCustomObject]@{ Servers = @('EX1'); Error = $null } }
        $all = @(Open-ExchangeShellConnection -Server 'EX1' 3>&1)
        $all.Count | Should -Be 1 -Because 'a warning that is left would go to the console'
        @($all[0].ServerWarnings | ForEach-Object { "$($_.Server)=$($_.Text)" }) | Should -Be @(
            'BAD-1=The object BAD-1 has been corrupted. The following validation errors happened: You must provide a value for this property.'
            'EX10=The object EX10 has been corrupted. The following validation errors happened: You must provide a value for this property.')

        $env:COMPUTERNAME, $saved = 'EX1', $env:COMPUTERNAME
        try { $start = @(Get-LocalExchangeServer 3>&1) } finally { $env:COMPUTERNAME = $saved }
        "$($start.Count) $start" | Should -Be '1 EX1'
    }

    It 'a warning without a known name is kept, and a list that cannot be read does not stop the connection' {
        "$(ConvertTo-ObjectWarning -Line 'a', 'a', '', 'b' -Name 'EX1' | ForEach-Object { "$($_.Server)|$($_.Text)" })" | Should -Be '|a b'
        @(ConvertTo-ObjectWarning -Line @() -Name 'EX1').Count | Should -Be 0
        function script:Get-ExchangeServer { [CmdletBinding()] param($Identity) if (-not $Identity) { throw 'no list' } }
        Mock Get-TransportServerList { [PSCustomObject]@{ Servers = @('EX1'); Error = $null } }
        (Open-ExchangeShellConnection -Server 'EX1').ServerWarnings.Text | Should -Be 'The list of Exchange servers was not read: no list'
    }

    It 'the job takes the way it is told' {
        Mock Open-ExchangeShellConnection { 'shell' }
        Mock Open-ExchangeRemoteModule { 'remote' }
        foreach ($shell in $true, $false) {
            $q = New-ConnectRequest -Server 'EX1' -InShell $shell
            $p = $q.Parameters
            & $q.ScriptBlock @p | Should -Be $(if ($shell) { 'shell' } else { 'remote' })
        }
    }

    It 'a failure keeps the earlier connection, and says Connection failed without one' {
        . (Join-Path $script:RepoRoot 'lib/Connection.ps1')
        $v = Get-ConnectionView -Step Failed -Server 'bad' -Reason 'no answer'
        "$($v.Text)|$($v.CanConnect)" | Should -Be 'Connection failed|True'
        Set-AppConnected -Server 'EX1'
        $generation = $script:AppState.Generation
        $v = Get-ConnectionView -Step Failed -Server 'bad' -Reason 'no answer'
        "$($v.Text)|$($v.Server)" | Should -Be 'Connected: EX1 (connect to bad failed)|EX1'
        $script:AppState.Generation | Should -Be $generation
    }
}
