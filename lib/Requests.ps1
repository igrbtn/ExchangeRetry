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
    Version: 0.11.0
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
    if ($Request.Quiet) { $job['Quiet'] = $true }
    $job['State'] = $State + @{ Stamp = $Stamp }
    try {
        # Each of them holds memory until the silent server is given up. A Connect must stay possible
        if (-not $Request.AnyConnection -and (Get-AsyncCleanupCount) -ge $script:AsyncCleanupLimit) {
            throw "$script:AsyncCleanupLimit finished jobs still close their connection to a server that does not answer; try again in a minute"
        }
        Start-AsyncJob @job
    }
    catch {
        # No job, no answer: the earlier request of the slot is still the current one
        if ($Request.Slot) { Undo-RequestStamp -Stamp $Stamp }
        else {
            # Confirmed by the operator all the same
            $more = if ($job.State.Connectors) { " (connectors: $($job.State.Connectors))" }
            foreach ($t in Get-ActionTarget -State $job.State) { Write-OperatorLog -Action $job.State.Action -Target $t -Details "FAILED, not started: $_$more" }
        }
        throw
    }
}

function Get-ActionTarget {
    # What the action of a job goes to: messages, a queue, or the server of a logging change
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State)
    if (-not $State.Action) { return }
    foreach ($key in 'Ids', 'Identity', 'Target') { foreach ($t in $State[$key]) { if ($t) { "$t" } } }
}

function Complete-QueueAction {
    <#
    .SYNOPSIS
        The job of a queue or message action has ended: write the operator log, one
        entry per queue or message, and return the view of the outcome.
    .PARAMETER State
        State of the job, with the values of the click: Action and Identity (a queue)
        or Ids (messages, or what Noun says).
    .PARAMETER Failed
        The job failed as a whole, Reason says why. How many messages it reached is
        not known then (R5).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$State, [array]$Result = @(), [switch]$Failed, [string]$Reason)

    if ($State.Ids) {
        $view = if ($Failed) { Get-MessageActionFailureView -Action $State.Action -ShownAs "$($State.ShownAs)" -Identity $State.Ids -Reason $Reason -Noun "$($State.Noun)" }
            else {
                # Every message of the click has an entry, also one the job said nothing about.
                # What names no message is not a result
                $known = @($Result | Where-Object { "$($_.Identity)" })
                $told = @($known | ForEach-Object { "$($_.Identity)" })
                $silent = @($State.Ids | Where-Object { $told -notcontains $_ } | ForEach-Object { [PSCustomObject]@{ Identity = $_; Success = $false; Unknown = $true; Error = 'no result returned' } })
                Get-MessageActionView -Action $State.Action -ShownAs "$($State.ShownAs)" -Results ($known + $silent) -Noun "$($State.Noun)"
            }
        $entries = $view.LogEntries
    } else {
        $view = if ($Failed) { [PSCustomObject]@{ Outcome = 'Failed'; LogDetails = "FAILED: $Reason"; Label = ''; Status = "$($State.Action) error: $Reason"; Level = 'Error' } }
            else { Get-QueueActionView -Action $State.Action -Identity $State.Identity -Result $Result }
        $entries = @([PSCustomObject]@{ Target = $State.Identity; Details = $view.LogDetails })
    }
    $script:OperatorLogMissed = 0
    foreach ($e in $entries) {
        # One entry that cannot be written must not cost the others
        try { $null = Write-OperatorLog -Action $State.Action -Target $e.Target -Details $e.Details }
        catch { $script:OperatorLogMissed++; Write-AsyncLog ERROR "operator log not written ($($State.Action) $($e.Target) $($e.Details)): $_" }
    }
    if ($script:OperatorLogMissed) {
        $view.Status += ". Operator log NOT written for $script:OperatorLogMissed of $(@($entries).Count), see Jobs"
        if ($view.Level -eq 'Ok') { $view.Level = 'Warning' }
    }
    $view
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
        foreach ($t in Get-ActionTarget -State $job.State) {
            [PSCustomObject]@{ Action = $job.State.Action; Target = $t; Details = 'UNKNOWN: the window was closed while the action ran' }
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

# The job also builds the table of the tab (Table): 500 rows would hold up the thread of
# the window. The rethrow: without it a missing command ends only its own
# statement, and an empty table would read as 'no queues'.

function New-QueuesRequest {
    [CmdletBinding()]
    param([string[]]$Server = @(), [string]$ScopeError)

    @{
        Name        = 'Queues'
        Slot        = 'Queues'
        ScriptBlock = {
            param($Server, $ScopeError)
            try {
                $read = Get-QueueRead -Server $Server -ScopeError $ScopeError
                return [PSCustomObject]@{ Queues = $read.Queues; Errors = $read.Errors; Table = ConvertTo-QueueTable $read.Queues }
            } catch { throw }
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
            try {
                $read = Get-RecentErrorRead -Server $Server -ScopeError $ScopeError
                return [PSCustomObject]@{
                    Events = $read.Events; Errors = $read.Errors; LimitedServers = $read.LimitedServers; ResultSize = $read.ResultSize
                    Table = ConvertTo-ErrorTable $read.Events
                }
            } catch { throw }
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
            param($Identity, $ResultSize)
            try {
                $messages = @(Get-QueueMessages -QueueIdentity $Identity -ResultSize $ResultSize)
                return [PSCustomObject]@{ Count = $messages.Count; ResultSize = $ResultSize; Table = ConvertTo-MessageTable $messages }
            } catch { throw }
        }
        Parameters  = @{ Identity = $Identity; ResultSize = 500 }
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
        # For Complete-QueueAction
        State       = @{ Action = $Action; Identity = $Identity }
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
    .PARAMETER ShownAs
        Name of the action on the screen, when it is not the one of the operator log.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('RetryMessage', 'SuspendMessage', 'RemoveMessage')][string]$Action,
        [Parameter(Mandatory)][string[]]$Identity,
        [bool]$WithNDR,
        [string]$ShownAs
    )

    @{
        Name        = "$(if ($ShownAs) { $ShownAs } else { $Action })s ($($Identity.Count))"
        ScriptBlock = {
            param($Action, $MessageIds, $WithNDR)
            switch ($Action) {
                'RetryMessage'   { Invoke-MessageRetry -MessageIdentities $MessageIds }
                'SuspendMessage' { Suspend-QueueMessages -MessageIdentities $MessageIds }
                'RemoveMessage'  { Remove-QueueMessages -MessageIdentities $MessageIds -WithNDR:$WithNDR }
            }
        }
        Parameters  = @{ Action = $Action; MessageIds = $Identity; WithNDR = $WithNDR }
        # For Complete-QueueAction; the operator log keeps the choice about the NDR
        State       = @{ Action = $(if ($Action -eq 'RemoveMessage') { "RemoveMessage(NDR=$WithNDR)" } else { $Action }); Ids = $Identity; ShownAs = $ShownAs }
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
            try {
                $read = Get-MessageTrackingRead @Params
                return [PSCustomObject]@{
                    Events = $read.Events; Errors = $read.Errors; LimitedServers = $read.LimitedServers; ResultSize = $read.ResultSize
                    Table = ConvertTo-TrackingTable $read.Events
                }
            } catch { throw }
        }
        Parameters  = @{ Params = $search }
    }
}

function New-TrackingFollowRequest {
    <#
    .SYNOPSIS
        The next read of Follow, in the slot of the search it takes the place of.
    .PARAMETER Search
        Filters only (New-TrackingSearchParams without the period and the servers).
    #>
    [CmdletBinding()]
    param([hashtable]$Search = @{}, [string[]]$Server = @(), [string]$ScopeError, [Parameter(Mandatory)][datetime]$Begin, [hashtable]$Position)

    @{
        Name        = 'FollowTracking'
        Slot        = 'MessageTracking'
        Quiet       = $true
        ScriptBlock = {
            param($Params)
            try { return Read-TrackingFollow @Params } catch { throw }
        }
        Parameters  = @{ Params = @{ Search = $Search; Server = $Server; ScopeError = $ScopeError; Begin = $Begin; Position = $Position } }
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
            try {
                $rows = @(Trace-CrossServerMessage -MessageId $MessageId -Servers $Servers)
                return [PSCustomObject]@{ Rows = $rows; Table = ConvertTo-TrackingTable (Get-CrossTraceView -Rows $rows).Events }
            } catch { throw }
        }
        Parameters  = @{ MessageId = $MessageId; Servers = $Server }
    }
}

# --- Transport logs ----------------------------------------------------------

# In the three log requests a missing command or parameter would end only its own
# statement: without the rethrow the tab would show 0 entries as if the logs were read.
# Get-LogTableRead builds the table in the job, stops at MaxRows and tells which limits were
# reached.

function New-ProtocolLogRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath, [int]$MaxFiles = 50, [string]$Filter, [int]$MaxRows = 50000)

    @{
        Name        = 'ProtocolLogs'
        Slot        = 'ProtocolLogs'
        ScriptBlock = {
            param($LogPath, $MaxFiles, $Filter, $MaxRows)
            $p = @{ LogPath = $LogPath; MaxFiles = $MaxFiles }
            if ($Filter) { $p['Filter'] = $Filter }
            try { return Get-LogTableRead -Reader 'Parse-SmtpProtocolLog' -Arguments $p -MaxRows $MaxRows } catch { throw }
        }
        Parameters  = @{ LogPath = $LogPath; MaxFiles = $MaxFiles; Filter = $Filter; MaxRows = $MaxRows }
    }
}

function New-LogSearchRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath, [Parameter(Mandatory)][string]$Pattern, [int]$MaxFiles = 50, [int]$MaxRows = 50000)

    @{
        Name        = 'LogSearch'
        Slot        = 'LogSearch'
        ScriptBlock = {
            param($LogPath, $Pattern, $MaxFiles, $MaxRows)
            $p = @{ LogPath = $LogPath; Pattern = $Pattern; MaxFiles = $MaxFiles }
            try { return Get-LogTableRead -Reader 'Search-TransportLogs' -Arguments $p -MaxRows $MaxRows -Field 'File', 'LineNumber', 'MatchLine', 'FilePath' } catch { throw }
        }
        Parameters  = @{ LogPath = $LogPath; Pattern = $Pattern; MaxFiles = $MaxFiles; MaxRows = $MaxRows }
    }
}

function New-ConnectivityLogRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath, [int]$MaxFiles = 50, [int]$MaxRows = 50000)

    @{
        Name        = 'ConnectivityLogs'
        Slot        = 'ConnectivityLogs'
        ScriptBlock = {
            param($LogPath, $MaxFiles, $MaxRows)
            try { return Get-LogTableRead -Reader 'Parse-ConnectivityLog' -Arguments @{ LogPath = $LogPath; MaxFiles = $MaxFiles } -MaxRows $MaxRows } catch { throw }
        }
        Parameters  = @{ LogPath = $LogPath; MaxFiles = $MaxFiles; MaxRows = $MaxRows }
    }
}

function New-LogFollowRequest {
    <#
    .SYNOPSIS
        The next read of Follow, in the slot of the load it takes the place of.
    .PARAMETER Field
        Fields the table has already.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('ProtocolLogs', 'ConnectivityLogs')][string]$Slot, [Parameter(Mandatory)][string]$LogPath, [string]$Filter, [hashtable]$Position, [string[]]$Field = @())

    @{
        Name        = "Follow$Slot"
        Slot        = $Slot
        Quiet       = $true
        ScriptBlock = {
            param($Params)
            try { return Read-LogFollow @Params } catch { throw }
        }
        Parameters  = @{ Params = @{ LogPath = $LogPath; Filter = $Filter; Position = $Position; Field = $Field } }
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
        Switch protocol logging for the connectors the operator confirmed. The result and
        the operator log (State, for Complete-QueueAction) have an entry for each.
    .PARAMETER View
        Result of Get-ProtocolLoggingView the confirmation was made from.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][ValidateSet('SendProtocol', 'ReceiveProtocol', 'FrontendReceiveProtocol')][string]$LogType,
        [Parameter(Mandatory)]$View
    )

    # Send connectors belong to the organization, receive connectors to the server
    $owner = if ($LogType -eq 'SendProtocol') { 'organization' } else { $Server }
    @{
        Name        = "$($View.Action) $LogType"
        ScriptBlock = {
            param($Server, $LogType, $Enabled, $Connector, $Owner)
            try {
                foreach ($r in Set-TransportLogging -Server $Server -LogType $LogType -Enabled $Enabled -Connector $Connector) {
                    $r.Identity = "$Owner\$($r.Identity)"
                    $r
                }
            } catch { throw }
        }
        Parameters  = @{ Server = $Server; LogType = $LogType; Enabled = $View.NewState; Connector = $View.Connectors; Owner = $owner }
        State       = @{ Action = "$($View.Action)${LogType}Logging"; Ids = @($View.Connectors | ForEach-Object { "$owner\$_" }); Noun = 'connector(s)' }
    }
}

# --- Diagnostics -------------------------------------------------------------

function New-DnsHealthRequest {
    <#
    .SYNOPSIS
        Mail records of a domain in two views: the system resolver (usually AD DNS
        with the internal zone) and a public resolver, what the rest of the world sees.
        A silent resolver gives InternalError or ExternalError instead of a view without
        any record (Get-DomainMailRead).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Domain, [string]$ExternalDns)

    @{
        Name        = "DNS $Domain"
        Slot        = 'Dns'
        AnyConnection = $true
        ScriptBlock = {
            param($Domain, $ExternalDns)
            $read = Get-DomainMailRead -Domain $Domain
            $internal = $read.Result
            $internalError = $read.Error
            $external = $null
            $externalError = $null
            $externalReached = $false
            if ($ExternalDns) {
                try {
                    $read = Get-DomainMailRead -Domain $Domain -DnsServer $ExternalDns
                    $external = $read.Result
                    $externalError = $read.Error
                    $externalReached = [bool]$read.Reached
                } catch { $externalError = "$_" }
            }
            return @{
                Internal      = $internal
                InternalError = $internalError
                External      = $external
                ExternalDns   = $ExternalDns
                ExternalError = $externalError
                ExternalReached = $externalReached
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
        ScriptBlock = {
            try {
                $rules = @(Get-ExchangeTransportRules)
                return [PSCustomObject]@{ Rules = $rules; Table = ConvertTo-RuleTable $rules }
            } catch { throw }
        }
        Parameters  = @{}
    }
}

function New-CertificatesRequest {
    <#
    .PARAMETER Server
        Whose certificates. Without it those of the server the session runs on, which
        in the Exchange Management Shell need not be the connected one.
    #>
    [CmdletBinding()]
    param([string]$Server)

    @{
        Name        = 'Certificates'
        Slot        = 'Certificates'
        ScriptBlock = {
            param($Server)
            try {
                $from = @{}
                if ($Server) { $from['Server'] = $Server }
                $certs = @(Get-ExchangeCertificates @from)
                $failures = New-Object System.Collections.ArrayList
                $bindings = @(Get-ConnectorCertificateBindings -Failures $failures @from)
                return @{ Certs = $certs; Bindings = $bindings; Failures = @($failures); Table = ConvertTo-CertificateTable $certs }
            } catch { throw }
        }
        Parameters  = @{ Server = $Server }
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
            try {
                $data = Get-StatisticsData @Params
                $tables = @{}
                foreach ($name in 'Sender', 'Recipient', 'Domain', 'Hourly', 'Connector') { $tables[$name] = ConvertTo-StatisticsTable $data.$name }
                return [PSCustomObject]@{ Data = $data; Tables = $tables }
            } catch { throw }
        }
        Parameters  = @{ Params = $p }
    }
}

function New-ReportRequest {
    <#
    .SYNOPSIS
        One report: Text, and Failures, the parts that could not be read. In a long
        text they are easily overlooked.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ReportType, [string[]]$Server = @(), [string]$ScopeError)

    $p = @{ ReportType = $ReportType; ScopeError = $ScopeError }
    if ($Server.Count -gt 0) { $p['Server'] = $Server }
    @{
        Name        = "Report: $ReportType"
        Slot        = 'Report'
        ScriptBlock = {
            param($Params)
            try {
                $failures = New-Object System.Collections.ArrayList
                $text = Get-TransportReportData @Params -Failures $failures
                return [PSCustomObject]@{ Text = "$text"; Failures = @($failures) }
            } catch { throw }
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
