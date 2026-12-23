#Requires -Version 5.1
<#
.SYNOPSIS
    Connecting, disconnecting and closing, the same for both windows.
.DESCRIPTION
    No controls here. A window gives Start-Connect the scriptblocks that show a
    state, and draws the views of Get-ConnectionView with its own controls and
    colours. Callbacks run after the function that started the job has returned, so
    everything they need travels in the state of the job.
.NOTES
    Version: 0.9.0
#>

function Get-ConnectionView {
    <#
    .SYNOPSIS
        What a window shows for a step of the connection.
    .DESCRIPTION
        Text and Level (Idle, Busy, Ok, Warning, Error) of the connection label,
        Status for the status line, CanConnect and CanDisconnect for the buttons.
        Server is the name to put into the server field, or nothing to leave it.
    .PARAMETER Step
        Connecting, Connected, Failed, SetupFailed (the jobs already go to the new
        server, but the window could not finish) or Disconnected.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Connecting', 'Connected', 'Failed', 'SetupFailed', 'Disconnected')][string]$Step,
        [string]$Server,
        [string]$Reason
    )

    $s = $script:AppState
    $view = @{ Text = ''; Level = 'Idle'; Status = ''; CanConnect = $true; CanDisconnect = $true; Server = '' }
    switch ($Step) {
        'Connecting' {
            $view.Text = 'Connecting...'
            $view.Level = 'Busy'
            $view.Status = "Connecting to $Server..."
            # Disconnect is there also before the first connection: it cancels a
            # Connect that hangs
            $view.CanConnect = $false
        }
        'Connected' {
            $view.Text = "Connected: $($s.Server)"
            $view.Level = 'Ok'
            if ($s.TransportServersError) {
                $view.Text += ' (server list not read)'
                $view.Level = 'Warning'
            }
            $view.Status = "Connected to $($s.Server)"
        }
        'Failed' {
            # An earlier connection, if any, still works (its module stays
            # registered), so say so instead of 'Connection failed' (V2)
            if ($s.Connected) {
                $view.Text = "Connected: $($s.Server) (connect to $Server failed)"
                $view.Level = 'Warning'
                $view.Server = $s.Server
            } else {
                $view.Text = 'Connection failed'
                $view.Level = 'Error'
                $view.CanDisconnect = $false
            }
            $view.Status = "Connection to $Server failed: $Reason"
        }
        'SetupFailed' {
            # The label follows the module: 'connected to the old one' would be wrong (W6)
            $view.Text = "Connected: $Server (setup incomplete: $Reason)"
            $view.Level = 'Warning'
            $view.Server = $Server
            $view.Status = "Connected to $Server, setup incomplete: $Reason"
        }
        'Disconnected' {
            $view.Text = 'Disconnected'
            $view.CanDisconnect = $false
            $view.Status = 'Disconnected'
        }
    }
    $view
}

function Start-Connect {
    <#
    .SYNOPSIS
        Connect to a server in a job and tell the window how it went.
    .PARAMETER InShell
        The window runs inside the Exchange Management Shell. With a registered
        snap-in the job then only checks the server, elsewhere it exports a module.
    .PARAMETER Show
        param($view): draw a view of Get-ConnectionView.
    .PARAMETER OnConnected
        The jobs go to the new server from now on: empty the tabs of the earlier one,
        show the Connected view and read.
    .PARAMETER OnRefused
        param($text): the job itself failed, for a message box.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [bool]$InShell,
        [Parameter(Mandatory)][scriptblock]$Show,
        [Parameter(Mandatory)][scriptblock]$OnConnected,
        [Parameter(Mandatory)][scriptblock]$OnRefused
    )

    & $Show (Get-ConnectionView -Step Connecting -Server $Server)
    $request = New-ConnectRequest -Server $Server -InShell ([bool]($InShell -and $script:ExchangeSnapin)) `
        -AllowMissingModule ([bool]$script:ExchangeSnapin)
    try {
        $null = Start-Request -Request $request -State @{ Server = $Server; Show = $Show; OnConnected = $OnConnected; OnRefused = $OnRefused } -OnStale {
            param($result, $state)
            # Disconnect was pressed meanwhile; nobody else knows this module folder
            Remove-RemoteModuleFolder -Path "$($result.ModulePath)"
        } -OnComplete {
            param($result, $state)
            Complete-Connect -Answer (@($result) | Select-Object -First 1) -State $state
        } -OnError {
            param($err, $state)
            & $state.Show (Get-ConnectionView -Step Failed -Server $state.Server -Reason "$err")
            & $state.OnRefused "Failed to connect to $($state.Server): $err"
        }
    } catch {
        & $Show (Get-ConnectionView -Step Failed -Server $Server -Reason "$_")
    }
}

function Complete-Connect {
    # The Connect job has succeeded: switch the jobs to the new server, then the window
    [CmdletBinding()]
    param($Answer, [Parameter(Mandatory)][hashtable]$State)

    $switched = $false
    try {
        if ($Answer.ModuleWarning) { Write-AsyncLog WARN "$($Answer.ModuleWarning); jobs use snap-in $($script:ExchangeSnapin)" }
        # The module was exported in the runspace of the Connect job; register it
        # before OnConnected starts the first background jobs
        $oldModule = Get-AsyncExchangeModule
        Set-AsyncExchangeModule -Path $Answer.ModulePath
        Set-AppConnected -Server $State.Server -TransportServers $Answer.TransportServers -TransportServersError $Answer.TransportServersError
        $switched = $true
        if ($oldModule -and $oldModule -ne $Answer.ModulePath) { Remove-RemoteModuleFolder -Path $oldModule }
        if ($Answer.TransportServersError) {
            Write-AsyncLog WARN "Transport server list not read, (All Servers) covers $($State.Server) only: $($Answer.TransportServersError)"
        }
        & $State.OnConnected
    } catch {
        $view = if ($switched) { Get-ConnectionView -Step SetupFailed -Server $State.Server -Reason "$_" }
            else { Get-ConnectionView -Step Failed -Server $State.Server -Reason "setup error: $_" }
        & $State.Show $view
    }
}

function Stop-Connection {
    # Disconnect: no server and no module any more, a Connect that still runs is cancelled
    [CmdletBinding()]
    param()
    Set-AppDisconnected
    $module = Get-AsyncExchangeModule
    Set-AsyncExchangeModule -Path $null
    Remove-RemoteModuleFolder -Path $module
}

function Get-ScopeChoice {
    <#
    .SYNOPSIS
        Entries of the Scope box for the current connection and the one to select:
        the scope used last when the server still exists, otherwise all of them.
    #>
    [CmdletBinding()]
    param([string]$LastScope)

    $all = '(All Servers)'
    $items = @($all) + @($script:AppState.TransportServers)
    @{ Items = $items; Selected = if ($LastScope -and $items -ccontains $LastScope) { $LastScope } else { $all } }
}

function Remove-RemoteModuleFolder {
    # Delete a remoting module folder; a failure is shown, not fatal
    [CmdletBinding()]
    param([string]$Path)
    if (-not $Path) { return }
    try { Remove-ExchangeRemoteModule -Path $Path }
    catch { Write-AsyncLog WARN "$_" }
}

function Clear-LeftoverModule {
    # Folders of instances that crashed or closed during Connect (V3)
    [CmdletBinding()]
    param()
    try {
        $stale = Remove-StaleExchangeRemoteModules
        foreach ($f in @($stale.Failed)) { Write-AsyncLog WARN "$f" }
    } catch {}
}

function Stop-AppJobs {
    <#
    .SYNOPSIS
        The window closes: note the actions that are cut off, stop the jobs, delete
        the module folders. The window must have stopped its polling before.
    .PARAMETER WaitSec
        For all jobs together. A job inside a call that cannot be interrupted, such as a
        Connect to a server that is silent, is left behind then: the window must not
        hang with it.
    #>
    [CmdletBinding()]
    param([int]$WaitSec = 5)

    # An action cut off here must not go without a trace
    try {
        foreach ($e in @(Get-UnfinishedActionEntry -Jobs $script:AsyncJobs)) { Write-OperatorLog -Action $e.Action -Target $e.Target -Details $e.Details }
    } catch {}

    $stopping = foreach ($job in @($script:AsyncJobs)) {
        if ($job.Status -ne 'Running') { continue }
        try { @{ Job = $job; Handle = $job.PowerShell.BeginStop($null, $null) } } catch {}
    }
    $until = (Get-Date).AddSeconds($WaitSec)
    foreach ($s in @($stopping)) {
        $job = $s.Job
        $left = [math]::Max(0, [int]($until - (Get-Date)).TotalMilliseconds)
        # Dispose and Close would wait for the call as well
        if (-not $s.Handle.AsyncWaitHandle.WaitOne($left)) { continue }
        try { $job.PowerShell.EndStop($s.Handle) } catch {}
        try { $job.PowerShell.Dispose() } catch {}
        try { $job.Runspace.Close(); $job.Runspace.Dispose() } catch {}
    }

    # The jobs are stopped; their module folders are no longer needed, including one
    # that a still-running Connect job had just exported (V3)
    Remove-RemoteModuleFolder -Path (Get-AsyncExchangeModule)
    try { [void](Remove-StaleExchangeRemoteModules -IncludeCurrentProcess) } catch {}
}
