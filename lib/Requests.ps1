#Requires -Version 5.1
<#
.SYNOPSIS
    Requests of the GUI: what a job runs.
.DESCRIPTION
    No controls here. A New-...Request function turns the values read from the
    fields of a tab into the job name, its scriptblock and the parameters of that
    scriptblock. The window passes the result to Start-Request with its callbacks.
    The scriptblocks run in a job runspace: they see lib/*.ps1 and Exchange
    cmdlets, nothing of the window.
    Slot names the place on the screen that shows the answer; a later request of
    the same slot replaces an earlier one (AppState.ps1). A request without Slot is
    an action: it changes something on the server, so its outcome always reaches
    the callbacks, and it runs only on the connection it was confirmed for.
.NOTES
    Version: 0.7.12
#>

function Start-Request {
    <#
    .SYNOPSIS
        Run a request in a job. The callbacks of a request with a slot run only when
        its answer is still current, those of an action always.
    .PARAMETER State
        Values the callbacks need from the caller, their second argument. Stamp is
        added to them.
    .PARAMETER Stamp
        For an action: New-RequestStamp from the moment of the click. Throws when the
        connection has changed since.
    .PARAMETER OnStale
        Runs instead of the other callbacks when the answer is not current any more.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Request,
        [scriptblock]$OnComplete,
        [scriptblock]$OnError,
        [scriptblock]$OnStale,
        [hashtable]$State = @{},
        [hashtable]$Stamp
    )

    $job = @{ Name = $Request.Name; ScriptBlock = $Request.ScriptBlock; Parameters = $Request.Parameters; OnComplete = $OnComplete; OnError = $OnError }
    if ($Request.Slot) {
        $Stamp = New-RequestStamp -Slot $Request.Slot -AnyConnection:([bool]$Request.AnyConnection)
        $job['StaleReason'] = { param($state) Get-StaleReason -Stamp $state.Stamp }
        $job['OnStale'] = $OnStale
    } else {
        if (-not $Stamp) { throw "$($Request.Name): an action needs the stamp of its click" }
        $reason = Get-StaleReason -Stamp $Stamp
        if ($reason) { throw "$($Request.Name) not done: $reason" }
    }
    $job['State'] = $State + @{ Stamp = $Stamp }
    try { Start-AsyncJob @job }
    catch {
        # No job, no answer: the earlier request of the slot is still the current one
        if ($Request.Slot) { Undo-RequestStamp -Stamp $Stamp }
        throw
    }
}

function Get-UnfinishedActionEntry {
    <#
    .SYNOPSIS
        Operator log entries (Action, Target, Details) for the actions that still run
        when the window closes: their jobs are stopped, how far they got is not known.
    #>
    [CmdletBinding()]
    param([array]$Jobs = @())

    foreach ($job in $Jobs) {
        if ($job.Status -ne 'Running' -or -not $job.State.Stamp -or $job.State.Stamp.Slot) { continue }
        # Messages, a queue, or the server of a logging change
        $targets = foreach ($key in 'Ids', 'Identity', 'Target') { $job.State[$key] }
        foreach ($t in @($targets | Where-Object { $_ })) {
            [PSCustomObject]@{ Action = $job.State.Action; Target = "$t"; Details = 'UNKNOWN: the window was closed while the action ran' }
        }
    }
}

# --- Dashboard, queues, messages ---------------------------------------------

function New-DashboardRequest {
    [CmdletBinding()]
    param([string[]]$Server = @(), [string]$ScopeError)

    @{
        Name        = 'Dashboard'
        Slot        = 'Dashboard'
        ScriptBlock = {
            param($Server, $ScopeError)
            return Get-DashboardData -Server $Server -ScopeError $ScopeError
        }
        Parameters  = @{ Server = $Server; ScopeError = $ScopeError }
    }
}

function New-QueuesRequest {
    [CmdletBinding()]
    param([string[]]$Server = @(), [string]$ScopeError)

    @{
        Name        = 'Queues'
        Slot        = 'Queues'
        ScriptBlock = {
            param($Server, $ScopeError)
            return Get-QueueRead -Server $Server -ScopeError $ScopeError
        }
        Parameters  = @{ Server = $Server; ScopeError = $ScopeError }
    }
}

function New-RecentErrorsRequest {
    [CmdletBinding()]
    param([string[]]$Server = @(), [string]$ScopeError)

    @{
        Name        = 'RecentErrors'
        Slot        = 'RecentErrors'
        ScriptBlock = {
            param($Server, $ScopeError)
            return Get-RecentErrorRead -Server $Server -ScopeError $ScopeError
        }
        Parameters  = @{ Server = $Server; ScopeError = $ScopeError }
    }
}

function New-QueueMessagesRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Identity)

    @{
        Name        = "Messages $Identity"
        Slot        = 'Messages'
        ScriptBlock = {
            param($Identity)
            return @(Get-QueueMessages -QueueIdentity $Identity)
        }
        Parameters  = @{ Identity = $Identity }
    }
}

function New-QueueActionRequest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('RetryQueue', 'SuspendQueue', 'ResumeQueue')][string]$Action,
        [Parameter(Mandatory)][string]$Identity
    )

    @{
        Name        = "$Action $Identity"
        ScriptBlock = {
            param($Action, $Identity)
            switch ($Action) {
                'RetryQueue'   { Invoke-QueueRetry -QueueIdentity $Identity }
                'SuspendQueue' { Invoke-QueueSuspend -QueueIdentity $Identity }
                'ResumeQueue'  { Invoke-QueueResume -QueueIdentity $Identity }
            }
        }
        Parameters  = @{ Action = $Action; Identity = $Identity }
    }
}

function New-MessageActionRequest {
    <#
    .SYNOPSIS
        Retry, suspend or remove queue messages.
    .PARAMETER Identity
        Queue message identities (Server\Queue\Sequence): the message cmdlets do
        not take the Internet MessageId.
    .PARAMETER WithNDR
        Only for RemoveMessage: tell the sender.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('RetryMessage', 'SuspendMessage', 'RemoveMessage')][string]$Action,
        [Parameter(Mandatory)][string[]]$Identity,
        [bool]$WithNDR
    )

    @{
        Name        = "${Action}s ($($Identity.Count))"
        ScriptBlock = {
            param($Action, $MessageIds, $WithNDR)
            switch ($Action) {
                'RetryMessage'   { Invoke-MessageRetry -MessageIdentities $MessageIds }
                'SuspendMessage' { Suspend-QueueMessages -MessageIdentities $MessageIds }
                'RemoveMessage'  { Remove-QueueMessages -MessageIdentities $MessageIds -WithNDR:$WithNDR }
            }
        }
        Parameters  = @{ Action = $Action; MessageIds = $Identity; WithNDR = $WithNDR }
    }
}

# --- Message Tracking --------------------------------------------------------

function New-MessageTrackingRequest {
    <#
    .SYNOPSIS
        Tracking search from the fields of the tab; empty fields set no filter.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][datetime]$Start, [Parameter(Mandatory)][datetime]$End,
        [string]$MessageId, [string]$Sender, [string]$Recipient, [string]$Subject, [string]$EventId,
        [string[]]$Server = @(), [string]$ScopeError
    )

    $search = New-TrackingSearchParams -Start $Start -End $End -MessageId $MessageId -Sender $Sender `
        -Recipient $Recipient -Subject $Subject -EventId $EventId -Server $Server
    $search['ScopeError'] = $ScopeError
    @{
        Name        = 'MessageTracking'
        Slot        = 'MessageTracking'
        ScriptBlock = {
            param($Params)
            return Get-MessageTrackingRead @Params
        }
        Parameters  = @{ Params = $search }
    }
}

function New-CrossTraceRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$MessageId, [Parameter(Mandatory)][string[]]$Server)

    @{
        Name        = "CrossTrace $MessageId"
        Slot        = 'CrossTrace'
        ScriptBlock = {
            param($MessageId, $Servers)
            return @(Trace-CrossServerMessage -MessageId $MessageId -Servers $Servers)
        }
        Parameters  = @{ MessageId = $MessageId; Servers = $Server }
    }
}

# --- Transport logs ----------------------------------------------------------

# In the three log requests a missing command or parameter would end only its own
# statement: without the rethrow the tab would show 0 entries as if the logs were read

function New-ProtocolLogRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath, [int]$MaxFiles = 50, [string]$Filter)

    @{
        Name        = 'ProtocolLogs'
        Slot        = 'ProtocolLogs'
        ScriptBlock = {
            param($LogPath, $MaxFiles, $Filter)
            $unread = New-Object System.Collections.ArrayList
            $p = @{ LogPath = $LogPath; MaxFiles = $MaxFiles; Unread = $unread }
            if ($Filter) { $p['Filter'] = $Filter }
            try { $rows = @(Parse-SmtpProtocolLog @p) } catch { throw }
            return [PSCustomObject]@{ Rows = $rows; Unread = @($unread) }
        }
        Parameters  = @{ LogPath = $LogPath; MaxFiles = $MaxFiles; Filter = $Filter }
    }
}

function New-LogSearchRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath, [Parameter(Mandatory)][string]$Pattern)

    @{
        Name        = 'LogSearch'
        Slot        = 'LogSearch'
        ScriptBlock = {
            param($LogPath, $Pattern)
            $unread = New-Object System.Collections.ArrayList
            try { $rows = @(Search-TransportLogs -LogPath $LogPath -Pattern $Pattern -Unread $unread) } catch { throw }
            return [PSCustomObject]@{ Rows = $rows; Unread = @($unread) }
        }
        Parameters  = @{ LogPath = $LogPath; Pattern = $Pattern }
    }
}

function New-ConnectivityLogRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath, [int]$MaxFiles = 50)

    @{
        Name        = 'ConnectivityLogs'
        Slot        = 'ConnectivityLogs'
        ScriptBlock = {
            param($LogPath, $MaxFiles)
            $unread = New-Object System.Collections.ArrayList
            try { $rows = @(Parse-ConnectivityLog -LogPath $LogPath -MaxFiles $MaxFiles -Unread $unread) } catch { throw }
            return [PSCustomObject]@{ Rows = $rows; Unread = @($unread) }
        }
        Parameters  = @{ LogPath = $LogPath; MaxFiles = $MaxFiles }
    }
}

function New-LoggingStatusRequest {
    <#
    .SYNOPSIS
        Read what the server logs now.
    .PARAMETER ForChange
        The read before a change of the logging. It has its own slot: a plain check
        started meanwhile must not cancel the question to the operator.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server, [switch]$ForChange)

    @{
        Name        = 'CheckLogging'
        Slot        = if ($ForChange) { 'LoggingChange' } else { 'LoggingStatus' }
        ScriptBlock = {
            param($Server)
            return Get-TransportLoggingStatus -Server $Server
        }
        Parameters  = @{ Server = $Server }
    }
}

function New-LoggingChangeRequest {
    <#
    .SYNOPSIS
        Switch protocol logging for the connectors the operator confirmed.
    .PARAMETER View
        Result of Get-ProtocolLoggingView the confirmation was made from.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][ValidateSet('SendProtocol', 'ReceiveProtocol')][string]$LogType,
        [Parameter(Mandatory)]$View
    )

    @{
        Name        = "$($View.Action) $LogType"
        ScriptBlock = {
            param($Server, $LogType, $Enabled, $Connector)
            Set-TransportLogging -Server $Server -LogType $LogType -Enabled $Enabled -Connector $Connector
        }
        Parameters  = @{ Server = $Server; LogType = $LogType; Enabled = $View.NewState; Connector = $View.Connectors }
    }
}

# --- Diagnostics -------------------------------------------------------------

function New-DnsHealthRequest {
    <#
    .SYNOPSIS
        Mail records of a domain in two views: the system resolver (usually AD DNS
        with the internal zone) and a public resolver, what the rest of the world sees.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Domain, [string]$ExternalDns)

    @{
        Name        = "DNS $Domain"
        Slot        = 'Dns'
        AnyConnection = $true
        ScriptBlock = {
            param($Domain, $ExternalDns)
            $internal = Test-DomainMailHealth -Domain $Domain
            $external = $null
            $externalError = $null
            if ($ExternalDns) {
                try { $external = Test-DomainMailHealth -Domain $Domain -DnsServer $ExternalDns }
                catch { $externalError = "$_" }
            }
            return @{
                Internal      = $internal
                External      = $external
                ExternalDns   = $ExternalDns
                ExternalError = $externalError
            }
        }
        Parameters  = @{ Domain = $Domain; ExternalDns = $ExternalDns }
    }
}

function New-TransportRulesRequest {
    [CmdletBinding()]
    param()

    @{
        Name        = 'TransportRules'
        Slot        = 'TransportRules'
        ScriptBlock = { return @(Get-ExchangeTransportRules) }
        Parameters  = @{}
    }
}

function New-CertificatesRequest {
    [CmdletBinding()]
    param()

    @{
        Name        = 'Certificates'
        Slot        = 'Certificates'
        ScriptBlock = {
            $certs = @(Get-ExchangeCertificates)
            $failures = New-Object System.Collections.ArrayList
            $bindings = @(Get-ConnectorCertificateBindings -Failures $failures)
            return @{ Certs = $certs; Bindings = $bindings; Failures = @($failures) }
        }
        Parameters  = @{}
    }
}

# --- Statistics and reports --------------------------------------------------

function New-StatisticsRequest {
    <#
    .SYNOPSIS
        The five statistics tables for a period that ends now.
    .PARAMETER Period
        As the window names it: Last 1h, Last 6h, Last 24h, Last 7d.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Period, [string[]]$Server = @(), [string]$ScopeError, [datetime]$Now = (Get-Date))

    $hours = switch ($Period) {
        'Last 1h' { 1 }
        'Last 6h' { 6 }
        'Last 7d' { 168 }
        default   { 24 }
    }
    $p = @{ Start = $Now.AddHours(-$hours); End = $Now; ScopeError = $ScopeError }
    if ($Server.Count -gt 0) { $p['Server'] = $Server }
    # Every event of the period, the same reader as the Dashboard and Summary (W1)
    @{
        Name        = "Statistics ($Period)"
        Slot        = 'Statistics'
        ScriptBlock = {
            param($Params)
            return Get-StatisticsData @Params
        }
        Parameters  = @{ Params = $p }
    }
}

function New-ReportRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ReportType, [string[]]$Server = @(), [string]$ScopeError)

    $p = @{ ReportType = $ReportType; ScopeError = $ScopeError }
    if ($Server.Count -gt 0) { $p['Server'] = $Server }
    @{
        Name        = "Report: $ReportType"
        Slot        = 'Report'
        ScriptBlock = {
            param($Params)
            return (Get-TransportReportData @Params)
        }
        Parameters  = @{ Params = $p }
    }
}

# --- Connection --------------------------------------------------------------

function New-ConnectRequest {
    <#
    .SYNOPSIS
        Connect to a server: both ways return the same object, and both throw with
        the reason, so nothing is marked connected when it did not work.
    .PARAMETER InShell
        Inside the Exchange Management Shell: the jobs load the Exchange snap-in, a
        remoting module is not needed.
    .PARAMETER AllowMissingModule
        The jobs load Exchange cmdlets from a registered snap-in, so a failed
        export is only a warning (V4).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server, [bool]$InShell, [bool]$AllowMissingModule)

    @{
        Name        = "Connect $Server"
        Slot        = 'Connect'
        AnyConnection = $true
        ScriptBlock = {
            param($Server, $InShell, $AllowMissingModule)
            if ($InShell) { return Open-ExchangeShellConnection -Server $Server }
            return Open-ExchangeRemoteModule -Server $Server -AllowMissingModule:$AllowMissingModule
        }
        Parameters  = @{ Server = $Server; InShell = $InShell; AllowMissingModule = $AllowMissingModule }
    }
}

function New-LogPathsRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)

    @{
        Name        = 'LogPaths'
        Slot        = 'LogPaths'
        ScriptBlock = {
            param($Server)
            return Get-TransportLogPaths -Server $Server
        }
        Parameters  = @{ Server = $Server }
    }
}

function New-AcceptedDomainsRequest {
    [CmdletBinding()]
    param()

    @{
        Name        = 'AcceptedDomains'
        Slot        = 'AcceptedDomains'
        ScriptBlock = { return @(Get-ExchangeAcceptedDomains) }
        Parameters  = @{}
    }
}
