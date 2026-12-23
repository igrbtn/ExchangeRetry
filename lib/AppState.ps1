#Requires -Version 5.1
<#
.SYNOPSIS
    State of the window without controls: the connection and which requests are current.
.DESCRIPTION
    Every connect and disconnect starts a new generation. A request takes a stamp:
    the generation, and the number of the request in its slot (a slot is one place
    on the screen that shows one answer). An answer whose stamp is not current any
    more belongs to an earlier connection or an earlier request and must not be
    shown (B2). An action takes a stamp when the operator clicks, so it cannot
    reach a server connected while its confirmation was open.
.NOTES
    Version: 0.9.2
#>

$script:AppState = $null

function Reset-AppState {
    [CmdletBinding()]
    param()
    $script:AppState = @{
        Connected             = $false
        Server                = $null
        Generation            = 0
        TransportServers      = @()
        # Why TransportServers is empty (S4)
        TransportServersError = 'not connected yet'
        # When a job found that the server does not answer, or nothing; and the start of the
        # first job that got an answer again (Set-AppLink)
        LostSince             = $null
        BackSince             = $null
        # What the window could not finish after the Connect
        SetupError            = ''
        # Number of the last request by slot
        Requests              = @{}
    }
}
Reset-AppState

function Set-AppConnected {
    # The jobs started from now on go to this server
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server, [array]$TransportServers = @(), [string]$TransportServersError)

    $s = $script:AppState
    $s.Connected = $true
    $s.Server = $Server
    $s.Generation++
    $s.TransportServers = @($TransportServers | Where-Object { $_ } | ForEach-Object { "$_" })
    $s.TransportServersError = $TransportServersError
    $s.LostSince = $s.BackSince = $null
    $s.SetupError = ''
}

function Set-AppLink {
    <#
    .SYNOPSIS
        A job has ended: note whether the connected server still answers. Returns Lost or
        Back when that has changed.
    .DESCRIPTION
        Back needs an answer to a job that was started after the loss was found: an
        earlier one may have had its answer before. For the same reason a job from before
        the server came back says nothing about it any more.
    .PARAMETER Link
        Result of Get-ServerLink.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Job, $Link)

    $s = $script:AppState
    $stamp = $Job.State.Stamp
    if (-not $Link -or -not $s.Connected -or -not $stamp -or $stamp.AnyConnection -or $stamp.Generation -ne $s.Generation) { return }
    if ($Link.Answered) {
        if ($s.LostSince -and $Job.StartTime -gt $s.LostSince) {
            $s.LostSince = $null
            $s.BackSince = $Job.StartTime
            'Back'
        }
    } elseif (-not $s.LostSince -and -not ($s.BackSince -and $Job.StartTime -lt $s.BackSince)) {
        $s.LostSince = Get-Date
        'Lost'
    }
}

function Set-AppDisconnected {
    # Also cancels a connect that still runs: its late answer must not connect the
    # window again after the operator pressed Disconnect
    [CmdletBinding()]
    param()

    $s = $script:AppState
    $s.Connected = $false
    $s.Server = $null
    $s.Generation++
    $s.TransportServers = @()
    $s.TransportServersError = 'not connected'
    $s.LostSince = $s.BackSince = $null
    $s.SetupError = ''
    $null = New-RequestStamp -Slot 'Connect' -AnyConnection
}

function New-RequestStamp {
    <#
    .SYNOPSIS
        Stamp of a request made now. With -Slot it replaces the earlier request of
        that slot; without, it only remembers the connection (actions).
    .PARAMETER AnyConnection
        The answer does not depend on the Exchange connection (DNS, Connect itself).
    #>
    [CmdletBinding()]
    param([string]$Slot, [switch]$AnyConnection)

    $s = $script:AppState
    if ($Slot) { $s.Requests[$Slot] = 1 + [int]$s.Requests[$Slot] }
    @{
        Slot          = $Slot
        Number        = if ($Slot) { $s.Requests[$Slot] } else { 0 }
        Generation    = $s.Generation
        Server        = $s.Server
        AnyConnection = [bool]$AnyConnection
    }
}

function Undo-RequestStamp {
    # The request of this stamp was never started
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Stamp)
    if ($script:AppState.Requests[$Stamp.Slot] -eq $Stamp.Number) { $script:AppState.Requests[$Stamp.Slot]-- }
}

function Get-StaleReason {
    <#
    .SYNOPSIS
        Why the stamp is not current any more, or nothing when it is.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Stamp)

    $s = $script:AppState
    if (-not $Stamp.AnyConnection -and $Stamp.Generation -ne $s.Generation) {
        if ($s.Connected -and $s.Server -eq $Stamp.Server) { return "the window has connected to $($s.Server) again since" }
        $asked = if ($Stamp.Server) { "asked for $($Stamp.Server)" } else { 'asked before the connect' }
        $now = if ($s.Connected) { "connected to $($s.Server)" } else { 'disconnected' }
        return "$asked, but the window is now $now"
    }
    if ($Stamp.Slot -and $Stamp.Number -ne $s.Requests[$Stamp.Slot]) {
        # The Connect button is disabled while a connect runs, only Disconnect ends it
        if ($Stamp.Slot -eq 'Connect') { 'cancelled by Disconnect' } else { 'replaced by a later request' }
    }
}

function Test-ShownServer {
    # Whether the window shows the server of the stamp now, also after a reconnect to
    # it. For reading again after an action; whether an action may run is a matter of
    # Get-StaleReason.
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Stamp)
    [bool]($script:AppState.Connected -and $script:AppState.Server -eq $Stamp.Server)
}

function Get-AppScope {
    <#
    .SYNOPSIS
        Server and ScopeError of a request for the selected scope, for splatting.
    .DESCRIPTION
        "(All Servers)" expands to every transport server: Get-Queue and
        Get-MessageTrackingLog without -Server read only the local one. ScopeError
        tells why the scope covers the connected server only, or nothing (S4).
    .PARAMETER Selected
        One server, or empty for all of them.
    #>
    [CmdletBinding()]
    param([string]$Selected)

    if ($Selected) { return @{ Server = @($Selected); ScopeError = '' } }
    $s = $script:AppState
    $reason = if ($s.TransportServers.Count -gt 0) { '' }
        elseif ($s.TransportServersError) { $s.TransportServersError }
        else { 'no transport server is known' }
    # Without a list name the connected server: inside the Exchange shell a read
    # without -Server takes the local one, which may be another
    $servers = if ($s.TransportServers.Count -gt 0) { $s.TransportServers } elseif ($s.Connected) { $s.Server }
    @{ Server = @($servers | Where-Object { $_ }); ScopeError = $reason }
}

function Get-TraceServer {
    <#
    .SYNOPSIS
        Servers a cross-server trace asks: those of the scope, without any the connected
        one. Nothing when there is no connection either.
    .PARAMETER Scope
        Of Get-AppScope.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Scope)
    $servers = @($Scope.Server | Where-Object { $_ })
    if ($servers.Count -gt 0) { return $servers }
    if ($script:AppState.Connected) { $script:AppState.Server }
}

function Get-InitialServer {
    <#
    .SYNOPSIS
        Server the window offers at start: EXCHANGE_SERVER (B14), the server of the
        last run, the local server inside the Exchange Management Shell.
    #>
    [CmdletBinding()]
    param([string]$LastServer)

    foreach ($name in "$env:EXCHANGE_SERVER".Trim(), $LastServer) { if ($name) { return $name } }
    "$(Get-LocalExchangeServer)"
}
