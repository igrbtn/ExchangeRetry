#Requires -Version 5.1
<#
.SYNOPSIS
    Core Exchange transport functions library.
.DESCRIPTION
    Dot-sourced by ExchangeRetry.ps1 (GUI) and ExchangeTrace.ps1 (CLI).
    All functions return data only - no Write-Host.
#>

# ------------------------------------------------------------------------------
# Connection
# ------------------------------------------------------------------------------

function Test-ExchangeManagementShell {
    <#
    .SYNOPSIS
        Returns $true if Exchange Management Shell cmdlets are already loaded
        (i.e. script is running inside EMS or snap-in is loaded).
    #>
    [CmdletBinding()]
    param()
    try {
        $cmd = Get-Command Get-ExchangeServer -ErrorAction SilentlyContinue
        return ($null -ne $cmd)
    } catch {
        return $false
    }
}

function Get-LocalExchangeServer {
    <#
    .SYNOPSIS
        Auto-detect the local Exchange server name.
        Works inside EMS where Get-ExchangeServer is available.
    #>
    [CmdletBinding()]
    param()
    try {
        # Try to find the local server by hostname match
        $hostname = $env:COMPUTERNAME
        $servers = @(Get-ExchangeServer -ErrorAction Stop)
        # First: exact match on short name
        $local = $servers | Where-Object { $_.Name -eq $hostname }
        if ($local) { return $local.Name }
        # Second: FQDN starts with hostname
        $local = $servers | Where-Object { $_.Fqdn -like "$hostname.*" }
        if ($local) { return $local.Fqdn }
        # Fallback: return the first server
        if ($servers.Count -gt 0) { return $servers[0].Name }
    } catch {}
    return $null
}

function Connect-ExchangeRemote {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Server,

        [PSCredential]$Credential,

        [string]$ConfigurationName = 'Microsoft.Exchange'
    )

    $session = $null
    try {
        $sessionParams = @{
            ConfigurationName = $ConfigurationName
            ConnectionUri     = "http://$Server/PowerShell/"
            Authentication    = 'Kerberos'
            ErrorAction       = 'Stop'
        }
        if ($Credential) {
            $sessionParams['Credential'] = $Credential
        }

        $session = New-PSSession @sessionParams

        $null = Import-PSSession -Session $session -DisableNameChecking -AllowClobber -ErrorAction Stop

        # Export an implicit-remoting module for async runspaces: without Exchange
        # installed locally they cannot Add-PSSnapin, and the session imported above
        # only exists in this runspace. The exported module reconnects on demand.
        # The GUI runs this inside an async job, so the caller must hand the result
        # of Get-ExchangeRemoteModule back to the UI runspace (Set-AsyncExchangeModule).
        $script:ExchangeRemoteModule = $null
        $script:ExchangeRemoteModuleError = $null
        # One folder per process and connection: a second GUI instance connected to
        # another server must not overwrite the module the first one uses.
        $modPath = Join-Path ([System.IO.Path]::GetTempPath()) (
            'ExchangeRetryRemote-{0}-{1}' -f $PID, [guid]::NewGuid().ToString('N').Substring(0, 12))
        try {
            $cmdNames = @(
                'Get-ExchangeServer', 'Get-TransportService', 'Set-TransportService',
                'Get-Queue', 'Get-Message', 'Retry-Queue', 'Suspend-Queue',
                'Resume-Message', 'Suspend-Message', 'Remove-Message',
                'Get-MessageTrackingLog', 'Get-SendConnector', 'Set-SendConnector',
                'Get-ReceiveConnector', 'Set-ReceiveConnector', 'Get-TransportConfig',
                'Get-TransportRule', 'Get-TransportAgent', 'Get-AgentLog',
                'Get-ExchangeCertificate', 'Get-ExchangeDiagnosticInfo', 'Get-AcceptedDomain'
            )
            $null = Export-PSSession -Session $session -OutputModule $modPath -CommandName $cmdNames `
                -AllowClobber -Force -ErrorAction Stop
            $script:ExchangeRemoteModule = $modPath
        }
        catch {
            $script:ExchangeRemoteModuleError = "Export-PSSession failed, background jobs will not have Exchange cmdlets: $_"
            try { Remove-ExchangeRemoteModule -Path $modPath } catch {}
        }

        return $session
    }
    catch {
        # The caller never gets a session it could close
        if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
        throw "Failed to connect to Exchange server '$Server': $_"
    }
}

function Open-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        Remote connect for the GUI Connect job: exports the implicit-remoting module
        for background jobs, lists transport servers, then closes its own session
        (the job runspace is disposed right after, so a session handed to the UI
        would be dead). Throws with the reason when the module was not exported:
        without it no background job has Exchange cmdlets.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server
    )

    $session = Connect-ExchangeRemote -Server $Server
    try {
        $module = Get-ExchangeRemoteModule
        if (-not $module.Path) { throw $module.Error }
        $transportServers = @()
        try { $transportServers = @(Get-ExchangeTransportServers) } catch {}
        [PSCustomObject]@{
            ModulePath       = $module.Path
            TransportServers = $transportServers
        }
    }
    finally {
        Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    }
}

function Remove-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        Delete a module folder made by Connect-ExchangeRemote. Refuses any path that
        is not an ExchangeRetryRemote-* folder directly in %TEMP%.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path
    )

    $temp = [System.IO.Path]::GetFullPath([System.IO.Path]::GetTempPath()).TrimEnd('\', '/')
    $full = [System.IO.Path]::GetFullPath($Path).TrimEnd('\', '/')
    $parent = [System.IO.Path]::GetDirectoryName($full)
    $leaf = [System.IO.Path]::GetFileName($full)
    if ($parent -ne $temp -or $leaf -notlike 'ExchangeRetryRemote-*') {
        throw "Refusing to remove '$Path': not an ExchangeRetry module folder in $temp"
    }
    if (Test-Path -LiteralPath $full) {
        try { Remove-Item -LiteralPath $full -Recurse -Force -ErrorAction Stop }
        catch { throw "Failed to remove Exchange module folder '$full': $_" }
    }
}

function Get-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        Result of the last Connect-ExchangeRemote in this runspace: path of the
        exported implicit-remoting module (Path) or why it was not exported (Error).
    #>
    [CmdletBinding()]
    param()

    [PSCustomObject]@{
        Path  = $script:ExchangeRemoteModule
        Error = $script:ExchangeRemoteModuleError
    }
}

function Disconnect-ExchangeRemote {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Management.Automation.Runspaces.PSSession]$Session
    )

    try {
        Remove-PSSession -Session $Session -ErrorAction Stop
    }
    catch {
        throw "Failed to disconnect Exchange session: $_"
    }
}

function Get-ExchangeTransportServers {
    [CmdletBinding()]
    param()

    try {
        $servers = Get-TransportService -ErrorAction Stop |
            Select-Object -ExpandProperty Name
        return $servers
    }
    catch {
        throw "Failed to retrieve transport servers: $_"
    }
}

function Get-ExchangeAcceptedDomains {
    <#
    .SYNOPSIS
        Accepted domains of the organization (for DNS check suggestions).
    #>
    [CmdletBinding()]
    param()

    try {
        return @(Get-AcceptedDomain -ErrorAction Stop | ForEach-Object {
            [PSCustomObject]@{
                Name       = "$($_.Name)"
                DomainName = "$($_.DomainName)"
                DomainType = "$($_.DomainType)"
                Default    = [bool]$_.Default
            }
        })
    }
    catch {
        throw "Failed to get accepted domains: $_"
    }
}

function Get-TransportLogPaths {
    <#
    .SYNOPSIS
        Get configured log paths from Exchange transport service.
        Converts local paths to UNC when querying a remote server.
        Returns PSCustomObject for reliable cross-runspace serialization.
    #>
    [CmdletBinding()]
    param(
        [string]$Server
    )

    try {
        $params = @{ ErrorAction = 'Stop' }
        if ($Server) { $params['Identity'] = $Server }
        $ts = Get-TransportService @params | Select-Object -First 1

        # Extract paths as plain strings
        $sendProto    = if ($ts.SendProtocolLogPath)    { $ts.SendProtocolLogPath.ToString() } else { '' }
        $recvProto    = if ($ts.ReceiveProtocolLogPath) { $ts.ReceiveProtocolLogPath.ToString() } else { '' }
        $msgTracking  = if ($ts.MessageTrackingLogPath) { $ts.MessageTrackingLogPath.ToString() } else { '' }
        $connectivity = if ($ts.ConnectivityLogPath)    { $ts.ConnectivityLogPath.ToString() } else { '' }
        $routingTable = if ($ts.RoutingTableLogPath)    { $ts.RoutingTableLogPath.ToString() } else { '' }
        $pipeline     = if ($ts.PipelineTracingPath)    { $ts.PipelineTracingPath.ToString() } else { '' }
        $serverName   = "$($ts.Name)"

        # Convert local paths (C:\...) to UNC (\\server\C$\...) for remote access
        $isLocal = ($serverName -eq $env:COMPUTERNAME) -or ($serverName -eq 'localhost')

        if (-not $isLocal -and $serverName) {
            $toUNC = {
                param($p)
                if ($p -and $p -match '^([A-Za-z]):\\(.+)$') {
                    return "\\$serverName\$($Matches[1])`$\$($Matches[2])"
                }
                return $p
            }
            $sendProto    = & $toUNC $sendProto
            $recvProto    = & $toUNC $recvProto
            $msgTracking  = & $toUNC $msgTracking
            $connectivity = & $toUNC $connectivity
            $routingTable = & $toUNC $routingTable
            $pipeline     = & $toUNC $pipeline
        }

        # Return as PSCustomObject (serializes reliably across runspaces)
        return [PSCustomObject]@{
            SendProtocolLog    = [string]$sendProto
            ReceiveProtocolLog = [string]$recvProto
            MessageTrackingLog = [string]$msgTracking
            ConnectivityLog    = [string]$connectivity
            RoutingTableLog    = [string]$routingTable
            PipelineTracingPath = [string]$pipeline
            ServerName         = [string]$serverName
        }
    }
    catch {
        throw "Failed to get transport log paths: $_"
    }
}

function Get-TransportLoggingStatus {
    <#
    .SYNOPSIS
        Check which transport logs are enabled/disabled on a server.
    #>
    [CmdletBinding()]
    param([string]$Server)

    try {
        $params = @{ ErrorAction = 'Stop' }
        if ($Server) { $params['Identity'] = $Server }
        $ts = Get-TransportService @params | Select-Object -First 1

        return [PSCustomObject]@{
            ServerName                  = "$($ts.Name)"
            IntraOrgProtocolLoggingLevel = "$($ts.IntraOrgConnectorProtocolLoggingLevel)"
            ConnectivityLogEnabled      = [bool]$ts.ConnectivityLogEnabled
            MessageTrackingLogEnabled   = [bool]$ts.MessageTrackingLogEnabled
            PipelineTracingEnabled      = [bool]$ts.PipelineTracingEnabled
            # Send connectors logging
            SendConnectors = @(
                try {
                    Get-SendConnector -ErrorAction Stop | ForEach-Object {
                        [PSCustomObject]@{
                            Name = $_.Name
                            ProtocolLoggingLevel = "$($_.ProtocolLoggingLevel)"
                        }
                    }
                } catch { }
            )
            # Receive connectors logging
            ReceiveConnectors = @(
                try {
                    $srvParam = @{ ErrorAction = 'Stop' }
                    if ($Server) { $srvParam['Server'] = $Server }
                    Get-ReceiveConnector @srvParam | ForEach-Object {
                        [PSCustomObject]@{
                            Name = $_.Name
                            ProtocolLoggingLevel = "$($_.ProtocolLoggingLevel)"
                        }
                    }
                } catch { }
            )
        }
    }
    catch {
        throw "Failed to get logging status: $_"
    }
}

function Set-TransportLogging {
    <#
    .SYNOPSIS
        Enable or disable transport logging on a server.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][ValidateSet('SendProtocol','ReceiveProtocol','Connectivity','MessageTracking','PipelineTracing')]
        [string]$LogType,
        [Parameter(Mandatory)][bool]$Enabled
    )

    try {
        switch ($LogType) {
            'Connectivity' {
                Set-TransportService -Identity $Server -ConnectivityLogEnabled $Enabled -ErrorAction Stop
            }
            'MessageTracking' {
                Set-TransportService -Identity $Server -MessageTrackingLogEnabled $Enabled -ErrorAction Stop
            }
            'PipelineTracing' {
                Set-TransportService -Identity $Server -PipelineTracingEnabled $Enabled -ErrorAction Stop
            }
            'SendProtocol' {
                # Enable/disable on all send connectors
                $level = if ($Enabled) { 'Verbose' } else { 'None' }
                Get-SendConnector -ErrorAction Stop | ForEach-Object {
                    Set-SendConnector -Identity $_.Identity -ProtocolLoggingLevel $level -ErrorAction Stop
                }
            }
            'ReceiveProtocol' {
                # Enable/disable on all receive connectors for this server
                $level = if ($Enabled) { 'Verbose' } else { 'None' }
                Get-ReceiveConnector -Server $Server -ErrorAction Stop | ForEach-Object {
                    Set-ReceiveConnector -Identity $_.Identity -ProtocolLoggingLevel $level -ErrorAction Stop
                }
            }
        }
        return "OK"
    }
    catch {
        throw "Failed to set $LogType logging: $_"
    }
}

# ------------------------------------------------------------------------------
# Queue Operations
# ------------------------------------------------------------------------------

function Get-ExchangeQueues {
    <#
    .SYNOPSIS
        Get queues from one, several or the local server.
        Get-Queue without -Server only reads the local server, so an "all servers"
        scope must iterate the transport servers and aggregate.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [string]$Filter
    )

    $targets = @($Server | Where-Object { $_ })
    if ($targets.Count -eq 0) { $targets = @($null) }

    $all = [System.Collections.Generic.List[PSObject]]::new()
    $failures = @()

    foreach ($srv in $targets) {
        try {
            $params = @{ ErrorAction = 'Stop' }
            if ($srv)    { $params['Server'] = $srv }
            if ($Filter) { $params['Filter'] = $Filter }

            Get-Queue @params |
                Select-Object Identity, DeliveryType, Status, MessageCount,
                              NextHopDomain, LastError, NextRetryTime |
                ForEach-Object { $all.Add($_) }
        }
        catch {
            $failures += "$(if ($srv) { $srv } else { 'local' }): $_"
        }
    }

    if ($failures.Count -gt 0) {
        if ($all.Count -eq 0) {
            throw "Failed to get queues: $($failures -join '; ')"
        }
        # Partial result: surface as non-terminating so callers still get data
        Write-Error "Some servers failed: $($failures -join '; ')"
    }

    return $all
}

function Get-QueueMessages {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$QueueIdentity,

        [int]$ResultSize = 500
    )

    try {
        $messages = Get-Message -Queue $QueueIdentity -ResultSize $ResultSize -ErrorAction Stop |
            Select-Object Identity, InternetMessageId, FromAddress, Status, Size, Subject,
                          DateReceived, LastError, SourceIP, SCL, RetryCount

        return $messages
    }
    catch {
        throw "Failed to get messages from queue '$QueueIdentity': $_"
    }
}

function Invoke-QueueRetry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$QueueIdentity
    )

    try {
        Retry-Queue -Identity $QueueIdentity -Confirm:$false -ErrorAction Stop
        return [PSCustomObject]@{
            Queue   = $QueueIdentity
            Success = $true
            Error   = $null
        }
    }
    catch {
        return [PSCustomObject]@{
            Queue   = $QueueIdentity
            Success = $false
            Error   = $_.Exception.Message
        }
    }
}

function Invoke-MessageRetry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$MessageIdentities
    )

    $results = foreach ($id in $MessageIdentities) {
        try {
            Resume-Message -Identity $id -Confirm:$false -ErrorAction Stop
            [PSCustomObject]@{
                Identity = $id
                Success  = $true
                Error    = $null
            }
        }
        catch {
            [PSCustomObject]@{
                Identity = $id
                Success  = $false
                Error    = $_.Exception.Message
            }
        }
    }

    return $results
}

function Suspend-QueueMessages {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$MessageIdentities
    )

    $results = foreach ($id in $MessageIdentities) {
        try {
            Suspend-Message -Identity $id -Confirm:$false -ErrorAction Stop
            [PSCustomObject]@{
                Identity = $id
                Success  = $true
                Error    = $null
            }
        }
        catch {
            [PSCustomObject]@{
                Identity = $id
                Success  = $false
                Error    = $_.Exception.Message
            }
        }
    }

    return $results
}

function Remove-QueueMessages {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$MessageIdentities,

        [switch]$WithNDR
    )

    $results = foreach ($id in $MessageIdentities) {
        try {
            $removeParams = @{
                Identity    = $id
                WithNDR     = $WithNDR.IsPresent
                Confirm     = $false
                ErrorAction = 'Stop'
            }
            Remove-Message @removeParams
            [PSCustomObject]@{
                Identity = $id
                Success  = $true
                Error    = $null
            }
        }
        catch {
            [PSCustomObject]@{
                Identity = $id
                Success  = $false
                Error    = $_.Exception.Message
            }
        }
    }

    return $results
}

# ------------------------------------------------------------------------------
# Message Tracking
# ------------------------------------------------------------------------------

function Trace-ExchangeMessage {
    <#
    .SYNOPSIS
        Message tracking query. Accepts multiple servers: Get-MessageTrackingLog
        only reads one server's logs per call, so an "all servers" scope iterates
        and aggregates.
    #>
    [CmdletBinding()]
    param(
        [string]$MessageId,
        [string]$Sender,
        [string]$Recipient,
        [string[]]$Server,
        [string]$EventId,
        [string]$ConnectorId,
        [string]$Source,
        [string]$Subject,
        [datetime]$Start,
        [datetime]$End,
        [int]$ResultSize = 1000
    )

    $baseParams = @{
        ResultSize  = $ResultSize
        ErrorAction = 'Stop'
    }

    if ($MessageId)   { $baseParams['MessageId']   = $MessageId }
    if ($Sender)      { $baseParams['Sender']      = $Sender }
    if ($Recipient)   { $baseParams['Recipients']   = $Recipient }
    if ($EventId)     { $baseParams['EventId']     = $EventId }
    if ($Source)       { $baseParams['Source']      = $Source }
    if ($Start)        { $baseParams['Start']      = $Start }
    if ($End)          { $baseParams['End']        = $End }
    # MessageSubject may not exist on all Exchange versions
    if ($Subject) {
        $cmd = Get-Command Get-MessageTrackingLog -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Parameters.ContainsKey('MessageSubject')) {
            $baseParams['MessageSubject'] = $Subject
        }
    }

    $targets = @($Server | Where-Object { $_ })
    if ($targets.Count -eq 0) { $targets = @($null) }

    $all = [System.Collections.Generic.List[PSObject]]::new()
    $failures = @()

    foreach ($srv in $targets) {
        try {
            $params = $baseParams.Clone()
            if ($srv) { $params['Server'] = $srv }

            Get-MessageTrackingLog @params |
                Select-Object Timestamp, ClientIp, ClientHostname,
                              ServerIp, ServerHostname, ConnectorId,
                              Source, EventId, InternalMessageId, MessageId,
                              @{N='Recipients';E={($_.Recipients -join '; ')}},
                              @{N='RecipientStatus';E={($_.RecipientStatus -join '; ')}},
                              Sender, ReturnPath, Directionality,
                              @{N='Subject';E={$_.MessageSubject}},
                              TotalBytes, RecipientCount |
                ForEach-Object { $all.Add($_) }
        }
        catch {
            $failures += "$(if ($srv) { $srv } else { 'local' }): $_"
        }
    }

    if ($failures.Count -gt 0 -and $all.Count -eq 0) {
        throw "Message tracking query failed: $($failures -join '; ')"
    }
    if ($failures.Count -gt 0) {
        Write-Error "Some servers failed: $($failures -join '; ')"
    }

    $logs = $all | Sort-Object Timestamp

    # Get-MessageTrackingLog has no -ConnectorId parameter (Exchange 2013-2019/SE): filter client-side
    if ($ConnectorId) {
        $logs = $logs | Where-Object { "$($_.ConnectorId)" -like "*$ConnectorId*" }
    }

    return $logs
}

function Trace-CrossServerMessage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$MessageId,

        [Parameter(Mandatory)]
        [string[]]$Servers,

        [datetime]$Start,
        [datetime]$End,
        [int]$ResultSize = 1000
    )

    $allResults = [System.Collections.Generic.List[PSObject]]::new()

    foreach ($srv in $Servers) {
        try {
            $params = @{
                MessageId   = $MessageId
                Server      = $srv
                ResultSize  = $ResultSize
                ErrorAction = 'Stop'
            }
            if ($Start) { $params['Start'] = $Start }
            if ($End)   { $params['End']   = $End }

            $logs = Get-MessageTrackingLog @params |
                Select-Object Timestamp, ClientIp, ClientHostname,
                              ServerIp, ServerHostname, ConnectorId,
                              Source, EventId, InternalMessageId, MessageId,
                              @{N='Recipients';E={($_.Recipients -join '; ')}},
                              Sender, ReturnPath, Directionality,
                              @{N='Subject';E={$_.MessageSubject}},
                              TotalBytes, RecipientCount

            foreach ($entry in $logs) {
                $allResults.Add($entry)
            }
        }
        catch {
            # Skip servers that error; include a diagnostic entry
            $allResults.Add([PSCustomObject]@{
                Timestamp       = [datetime]::MinValue
                ServerHostname  = $srv
                EventId         = 'QUERY_ERROR'
                Source           = 'CrossServerTrace'
                SourceContext    = $_.Exception.Message
                ClientIp        = $null; ClientHostname = $null; OriginalClientIp = $null
                ServerIp        = $null; ConnectorId = $null
                InternalMessageId = $null; MessageId = $MessageId
                Recipients      = $null; RecipientStatus = $null
                Sender          = $null; ReturnPath = $null; Directionality = $null
                MessageSubject  = $null; TotalBytes = $null; RecipientCount = $null
                MessageLatency  = $null; MessageLatencyType = $null
            })
        }
    }

    # Deduplicate by Timestamp + ServerHostname + EventId + Source
    $unique = $allResults |
        Sort-Object Timestamp, ServerHostname, EventId, Source -Unique

    return ($unique | Sort-Object Timestamp)
}

function Get-RecentErrors {
    <#
    .SYNOPSIS
        FAIL/DEFER/DSN tracking events. Accepts multiple servers because
        Get-MessageTrackingLog only reads one server's logs per call.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [int]$HoursBack = 24,
        [int]$ResultSize = 1000
    )

    $since = (Get-Date).AddHours(-$HoursBack)
    $allResults = [System.Collections.Generic.List[PSObject]]::new()

    $targets = @($Server | Where-Object { $_ })
    if ($targets.Count -eq 0) { $targets = @($null) }

    foreach ($srv in $targets) {
        foreach ($eventType in @('FAIL', 'DEFER', 'DSN')) {
            try {
                $params = @{
                    EventId     = $eventType
                    Start       = $since
                    ResultSize  = $ResultSize
                    ErrorAction = 'Stop'
                }
                if ($srv) { $params['Server'] = $srv }

                $logs = Get-MessageTrackingLog @params |
                    Select-Object Timestamp, ClientIp, ClientHostname, OriginalClientIp,
                                  ServerHostname, ConnectorId, Source, EventId,
                                  MessageId, Sender,
                                  @{N='Recipients';E={($_.Recipients -join '; ')}},
                                  @{N='RecipientStatus';E={($_.RecipientStatus -join '; ')}},
                                  MessageSubject, SourceContext, TotalBytes

                foreach ($entry in $logs) {
                    $allResults.Add($entry)
                }
            }
            catch {
                # Continue to next event type / server
            }
        }
    }

    return ($allResults | Sort-Object Timestamp -Descending)
}

# ------------------------------------------------------------------------------
# Header Parsing
# ------------------------------------------------------------------------------

function Parse-EmailHeaders {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [Alias('HeaderText')]
        [string]$RawHeaders
    )

    try {
        # Unfold continuation lines (lines starting with whitespace are continuations)
        $unfolded = $RawHeaders -replace "(\r?\n)[ \t]+", ' '
        $lines = $unfolded -split "\r?\n" | Where-Object { $_ -match '\S' }

        # Build header dictionary (multi-value aware)
        $headers = [ordered]@{}
        foreach ($line in $lines) {
            if ($line -match '^([A-Za-z0-9\-]+):\s*(.*)$') {
                $name  = $Matches[1]
                $value = $Matches[2].Trim()
                if ($headers.Contains($name)) {
                    if ($headers[$name] -is [System.Collections.Generic.List[string]]) {
                        $headers[$name].Add($value)
                    } else {
                        $prev = $headers[$name]
                        $headers[$name] = [System.Collections.Generic.List[string]]::new()
                        $headers[$name].Add($prev)
                        $headers[$name].Add($value)
                    }
                } else {
                    $headers[$name] = $value
                }
            }
        }

        # Helper to get single value
        $getFirst = {
            param($key)
            $v = $headers[$key]
            if ($null -eq $v) { return $null }
            if ($v -is [System.Collections.Generic.List[string]]) { return $v[0] }
            return $v
        }

        # Parse Received headers into hops
        $receivedRaw = @()
        if ($headers.Contains('Received')) {
            $rv = $headers['Received']
            if ($rv -is [System.Collections.Generic.List[string]]) {
                $receivedRaw = $rv
            } else {
                $receivedRaw = @($rv)
            }
        }

        $hops = [System.Collections.Generic.List[PSObject]]::new()
        foreach ($rec in $receivedRaw) {
            $hop = [ordered]@{
                Raw       = $rec
                From      = $null
                By        = $null
                With      = $null
                For       = $null
                TLS       = $false
                Timestamp = $null
            }

            if ($rec -match 'from\s+(\S+)') {
                $hop['From'] = $Matches[1]
            }
            if ($rec -match 'by\s+(\S+)') {
                $hop['By'] = $Matches[1]
            }
            if ($rec -match 'with\s+([A-Za-z0-9]+)') {
                $hop['With'] = $Matches[1]
            }
            if ($rec -match 'for\s+(<[^>]+>|\S+)') {
                $hop['For'] = $Matches[1]
            }
            # TLS detection
            if ($rec -match '(?i)(TLS|STARTTLS|ESMTPS)') {
                $hop['TLS'] = $true
            }
            # Timestamp - typically after a semicolon
            if ($rec -match ';\s*(.+)$') {
                $tsString = $Matches[1].Trim()
                $parsed = [datetime]::MinValue
                try {
                    if ([datetime]::TryParse($tsString, [ref]$parsed)) {
                        $hop['Timestamp'] = $parsed
                    } else {
                        $hop['Timestamp'] = $tsString
                    }
                } catch {
                    $hop['Timestamp'] = $tsString
                }
            }

            $hops.Add([PSCustomObject]$hop)
        }

        # Calculate delays between hops (Received headers are in reverse order)
        $reversedHops = [System.Collections.Generic.List[PSObject]]::new($hops)
        $reversedHops.Reverse()
        for ($i = 1; $i -lt $reversedHops.Count; $i++) {
            $prev = $reversedHops[$i - 1].Timestamp
            $curr = $reversedHops[$i].Timestamp
            if ($prev -is [datetime] -and $curr -is [datetime]) {
                $delay = $curr - $prev
                $reversedHops[$i] | Add-Member -NotePropertyName 'Delay' -NotePropertyValue $delay -Force
            } else {
                $reversedHops[$i] | Add-Member -NotePropertyName 'Delay' -NotePropertyValue $null -Force
            }
        }
        if ($reversedHops.Count -gt 0) {
            $reversedHops[0] | Add-Member -NotePropertyName 'Delay' -NotePropertyValue ([TimeSpan]::Zero) -Force
        }

        # Extract X-* headers
        $xHeaders = [ordered]@{}
        foreach ($key in $headers.Keys) {
            if ($key -match '^X-') {
                $xHeaders[$key] = $headers[$key]
            }
        }

        # Extract auth results
        $authResults = & $getFirst 'Authentication-Results'
        $spf = $null; $dkim = $null; $dmarc = $null

        if ($authResults) {
            if ($authResults -match '(?i)spf=([a-zA-Z]+)') { $spf = $Matches[1] }
            if ($authResults -match '(?i)dkim=(\S+)') { $dkim = $Matches[1] }
            if ($authResults -match '(?i)dmarc=(\S+)') { $dmarc = $Matches[1] }
        }
        # Also check dedicated headers
        $spfHeader = & $getFirst 'Received-SPF'
        if ($spfHeader -and -not $spf) {
            if ($spfHeader -match '^(\S+)') { $spf = $Matches[1] }
        }

        # Extract DKIM signatures
        $dkimSigs = @()
        if ($headers.Contains('Dkim-Signature') -or $headers.Contains('DKIM-Signature')) {
            $dkimKey = if ($headers.Contains('DKIM-Signature')) { 'DKIM-Signature' } else { 'Dkim-Signature' }
            $dkimRaw = $headers[$dkimKey]
            if ($dkimRaw -is [System.Collections.Generic.List[string]]) { $dkimSigs = @($dkimRaw) }
            else { $dkimSigs = @($dkimRaw) }
        }
        $dkimParsed = @()
        foreach ($sig in $dkimSigs) {
            $d = ''; $s = ''; $a = ''
            if ($sig -match '(?i)\bd=([^;\s]+)') { $d = $Matches[1] }
            if ($sig -match '(?i)\bs=([^;\s]+)') { $s = $Matches[1] }
            if ($sig -match '(?i)\ba=([^;\s]+)') { $a = $Matches[1] }
            $dkimParsed += [PSCustomObject]@{ Domain = $d; Selector = $s; Algorithm = $a }
        }

        # Extract ARC headers
        $arcSeal = & $getFirst 'Arc-Seal'
        $arcAuthResults = & $getFirst 'Arc-Authentication-Results'
        $arcMsgSig = & $getFirst 'Arc-Message-Signature'
        $arcInfo = $null
        if ($arcSeal -or $arcAuthResults -or $arcMsgSig) {
            $arcCV = ''
            if ($arcSeal -match '(?i)\bcv=([^;\s]+)') { $arcCV = $Matches[1] }
            $arcI = ''
            if ($arcSeal -match '(?i)\bi=(\d+)') { $arcI = $Matches[1] }
            $arcD = ''
            if ($arcSeal -match '(?i)\bd=([^;\s]+)') { $arcD = $Matches[1] }
            $arcInfo = [PSCustomObject]@{
                Instance  = $arcI
                Domain    = $arcD
                CV        = $arcCV
                AuthResults = $arcAuthResults
            }
        }

        $result = [PSCustomObject]@{
            MessageId       = & $getFirst 'Message-ID'
            From            = & $getFirst 'From'
            To              = & $getFirst 'To'
            Subject         = & $getFirst 'Subject'
            Date            = & $getFirst 'Date'
            ReturnPath      = & $getFirst 'Return-Path'
            ContentType     = & $getFirst 'Content-Type'
            AuthResults     = $authResults
            SPF             = $spf
            DKIM            = $dkim
            DMARC           = $dmarc
            DKIMSignatures  = $dkimParsed
            ARC             = $arcInfo
            Hops            = $reversedHops
            XHeaders        = $xHeaders
            AllHeaders      = $headers
        }

        return $result
    }
    catch {
        throw "Failed to parse email headers: $_"
    }
}

# ------------------------------------------------------------------------------
# Log Parsing
# ------------------------------------------------------------------------------

function Split-LogLine {
    <#
    .SYNOPSIS
        Split a CSV log line honoring double-quoted fields.
        Exchange quotes fields that contain commas (e.g. SMTP banners in protocol logs).
    #>
    [CmdletBinding()]
    param([string]$Line)

    if ($Line.IndexOf('"') -lt 0) {
        return ,($Line -split ',')
    }

    $fields = [System.Collections.Generic.List[string]]::new()
    $sb = [System.Text.StringBuilder]::new()
    $inQuotes = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($ch -eq '"') {
            if ($inQuotes -and ($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                [void]$sb.Append('"')
                $i++
            } else {
                $inQuotes = -not $inQuotes
            }
        }
        elseif ($ch -eq ',' -and -not $inQuotes) {
            $fields.Add($sb.ToString())
            [void]$sb.Clear()
        }
        else {
            [void]$sb.Append($ch)
        }
    }
    $fields.Add($sb.ToString())
    return ,$fields.ToArray()
}

function Read-LogLines {
    <#
    .SYNOPSIS
        Read all lines of a log file, sharing the handle with the writer.
        The transport service keeps the current .LOG open, so File.ReadLines /
        Get-Content fail with "file is being used by another process".
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    $fs = [System.IO.File]::Open(
        $Path,
        [System.IO.FileMode]::Open,
        [System.IO.FileAccess]::Read,
        ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    try {
        $sr = New-Object System.IO.StreamReader($fs)
        try {
            $lines = [System.Collections.Generic.List[string]]::new()
            while ($null -ne ($line = $sr.ReadLine())) {
                $lines.Add($line)
            }
            return ,$lines
        }
        finally { $sr.Dispose() }
    }
    finally { $fs.Dispose() }
}

function Parse-SmtpProtocolLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$LogPath,

        [string]$Filter,

        [int]$MaxFiles = 50
    )

    try {
        if (-not (Test-Path $LogPath)) {
            throw "Log path not found: $LogPath"
        }

        $files = @(
            if ((Get-Item $LogPath).PSIsContainer) {
                Get-ChildItem -Path "$LogPath\*" -Include '*.log','*.LOG','*.csv' -File -Recurse -ErrorAction Stop |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First $MaxFiles
            } else {
                Get-Item $LogPath -ErrorAction Stop
            }
        )
        if ($files.Count -eq 0) {
            throw "No log files found in '$LogPath' (searched recursively)"
        }

        $results = [System.Collections.Generic.List[PSObject]]::new()

        foreach ($file in $files) {
            $fieldNames = $null

            $lines = $null
            try { $lines = Read-LogLines -Path $file.FullName }
            catch {
                # Active log may be exclusively locked; skip it, surface as warning
                Write-Error "Cannot read '$($file.FullName)': $($_.Exception.Message)"
                continue
            }

            foreach ($line in $lines) {
                # Skip empty lines
                if ([string]::IsNullOrWhiteSpace($line)) { continue }

                # Parse #Fields header
                if ($line -match '^#Fields:\s*(.+)$') {
                    $fieldNames = ($Matches[1] -split ',') | ForEach-Object { $_.Trim() }
                    continue
                }

                # Skip other comment lines
                if ($line.StartsWith('#')) { continue }

                if ($null -eq $fieldNames) { continue }

                $values = Split-LogLine -Line $line
                $entry = [ordered]@{
                    _SourceFile = $file.Name
                }
                for ($i = 0; $i -lt $fieldNames.Count; $i++) {
                    $val = if ($i -lt $values.Count) { $values[$i].Trim() } else { $null }
                    $entry[$fieldNames[$i]] = $val
                }

                $obj = [PSCustomObject]$entry

                if ($Filter) {
                    $matchFound = $false
                    foreach ($prop in $obj.PSObject.Properties) {
                        if ($prop.Value -and $prop.Value.ToString() -like "*$Filter*") {
                            $matchFound = $true
                            break
                        }
                    }
                    if (-not $matchFound) { continue }
                }

                $results.Add($obj)
            }
        }

        return $results
    }
    catch {
        throw "Failed to parse SMTP protocol logs: $_"
    }
}

function Search-TransportLogs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$LogPath,

        [Parameter(Mandatory)]
        [string]$Pattern,

        [int]$ContextLines = 2,

        [int]$MaxFiles = 50
    )

    try {
        if (-not (Test-Path $LogPath)) {
            throw "Log path not found: $LogPath"
        }

        # Pattern is treated as regex; fall back to literal match if it does not compile.
        # Compiled + case-insensitive: interpreting -match per line is far slower on big logs
        $rxOptions = [System.Text.RegularExpressions.RegexOptions]::Compiled -bor
                     [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        $rx = try { [regex]::new($Pattern, $rxOptions) }
              catch { [regex]::new([regex]::Escape($Pattern), $rxOptions) }

        $files = @(
            if ((Get-Item $LogPath).PSIsContainer) {
                Get-ChildItem -Path "$LogPath\*" -Include '*.log','*.LOG','*.csv' -File -Recurse -ErrorAction Stop |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First $MaxFiles
            } else {
                Get-Item $LogPath -ErrorAction Stop
            }
        )
        if ($files.Count -eq 0) {
            throw "No log files found in '$LogPath' (searched recursively)"
        }

        $results = [System.Collections.Generic.List[PSObject]]::new()

        foreach ($file in $files) {
            $lines = $null
            try { $lines = Read-LogLines -Path $file.FullName }
            catch {
                Write-Error "Cannot read '$($file.FullName)': $($_.Exception.Message)"
                continue
            }
            for ($i = 0; $i -lt $lines.Count; $i++) {
                if ($rx.IsMatch($lines[$i])) {
                    $ctxStart = [Math]::Max(0, $i - $ContextLines)
                    $ctxEnd   = [Math]::Min($lines.Count - 1, $i + $ContextLines)

                    $contextBlock = for ($j = $ctxStart; $j -le $ctxEnd; $j++) {
                        $prefix = if ($j -eq $i) { '>>>' } else { '   ' }
                        "$prefix $($j + 1): $($lines[$j])"
                    }

                    $results.Add([PSCustomObject]@{
                        File       = $file.Name
                        FilePath   = $file.FullName
                        LineNumber = $i + 1
                        MatchLine  = $lines[$i]
                        Context    = ($contextBlock -join "`n")
                    })
                }
            }
        }

        return $results
    }
    catch {
        throw "Failed to search transport logs: $_"
    }
}

function Parse-ConnectivityLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$LogPath,

        [string]$Filter,

        [int]$MaxFiles = 50
    )

    try {
        if (-not (Test-Path $LogPath)) {
            throw "Log path not found: $LogPath"
        }

        $files = @(
            if ((Get-Item $LogPath).PSIsContainer) {
                Get-ChildItem -Path "$LogPath\*" -Include '*.log','*.LOG','*.csv' -File -Recurse -ErrorAction Stop |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First $MaxFiles
            } else {
                Get-Item $LogPath -ErrorAction Stop
            }
        )
        if ($files.Count -eq 0) {
            throw "No log files found in '$LogPath' (searched recursively)"
        }

        $results = [System.Collections.Generic.List[PSObject]]::new()

        foreach ($file in $files) {
            $fieldNames = $null

            $lines = $null
            try { $lines = Read-LogLines -Path $file.FullName }
            catch {
                Write-Error "Cannot read '$($file.FullName)': $($_.Exception.Message)"
                continue
            }

            foreach ($line in $lines) {
                if ([string]::IsNullOrWhiteSpace($line)) { continue }

                if ($line -match '^#Fields:\s*(.+)$') {
                    $fieldNames = ($Matches[1] -split ',') | ForEach-Object { $_.Trim() }
                    continue
                }

                if ($line.StartsWith('#')) { continue }
                if ($null -eq $fieldNames) { continue }

                $values = Split-LogLine -Line $line
                $entry = [ordered]@{
                    _SourceFile = $file.Name
                }
                for ($i = 0; $i -lt $fieldNames.Count; $i++) {
                    $val = if ($i -lt $values.Count) { $values[$i].Trim() } else { $null }
                    $entry[$fieldNames[$i]] = $val
                }

                $obj = [PSCustomObject]$entry

                if ($Filter) {
                    $matchFound = $false
                    foreach ($prop in $obj.PSObject.Properties) {
                        if ($prop.Value -and $prop.Value.ToString() -like "*$Filter*") {
                            $matchFound = $true
                            break
                        }
                    }
                    if (-not $matchFound) { continue }
                }

                $results.Add($obj)
            }
        }

        return $results
    }
    catch {
        throw "Failed to parse connectivity logs: $_"
    }
}

# ------------------------------------------------------------------------------
# Reports
# ------------------------------------------------------------------------------

function Get-TransportReportData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('Full','Queues','Connectors','AgentLog','RoutingTable','DSN','Summary','Pipeline','BackPressure')]
        [string]$ReportType,

        [string[]]$Server
    )

    $sb = [System.Text.StringBuilder]::new()

    # Per-server cmdlets iterate these targets; a single $null means "local"
    $serverTargets = @($Server | Where-Object { $_ })
    $singleServer  = if ($serverTargets.Count -eq 1) { $serverTargets[0] } else { $null }
    $trackTargets  = if ($serverTargets.Count -gt 0) { $serverTargets } else { @($null) }

    # -- Helper: section separator --
    $sep = { param($title)
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine(('=' * 80))
        [void]$sb.AppendLine("  $title")
        [void]$sb.AppendLine(('=' * 80))
    }

    # -- Queues --
    $buildQueues = {
        & $sep 'QUEUE STATUS'
        try {
            $queues = @(Get-ExchangeQueues -Server $Server -ErrorAction SilentlyContinue)

            # Summary by status
            $byStatus = $queues | Group-Object Status
            [void]$sb.AppendLine('Status Summary:')
            foreach ($g in $byStatus) {
                $totalMsg = ($g.Group | Measure-Object -Property MessageCount -Sum).Sum
                [void]$sb.AppendLine("  $($g.Name): $($g.Count) queue(s), $totalMsg message(s)")
            }

            # Retry queues with errors
            $retryQueues = $queues | Where-Object { $_.Status -eq 'Retry' -or $_.MessageCount -gt 0 }
            if ($retryQueues) {
                [void]$sb.AppendLine('')
                [void]$sb.AppendLine('Retry / Non-Empty Queues:')
                foreach ($q in $retryQueues) {
                    [void]$sb.AppendLine("  Queue: $($q.Identity)")
                    [void]$sb.AppendLine("    DeliveryType : $($q.DeliveryType)")
                    [void]$sb.AppendLine("    Status       : $($q.Status)")
                    [void]$sb.AppendLine("    Messages     : $($q.MessageCount)")
                    [void]$sb.AppendLine("    NextHop      : $($q.NextHopDomain)")
                    [void]$sb.AppendLine("    NextRetry    : $($q.NextRetryTime)")
                    if ($q.LastError) {
                        [void]$sb.AppendLine("    LastError    : $($q.LastError)")
                    }
                }
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- Connectors --
    $buildConnectors = {
        & $sep 'SEND CONNECTORS'
        try {
            $sendConn = Get-SendConnector -ErrorAction Stop
            foreach ($c in $sendConn) {
                [void]$sb.AppendLine("  [$($c.Name)]")
                [void]$sb.AppendLine("    Enabled        : $($c.Enabled)")
                [void]$sb.AppendLine("    AddressSpaces  : $(($c.AddressSpaces -join ', '))")
                [void]$sb.AppendLine("    SmartHosts     : $(($c.SmartHosts -join ', '))")
                [void]$sb.AppendLine("    TlsDomain      : $($c.TlsDomain)")
                [void]$sb.AppendLine("    RequireTLS     : $($c.RequireTLS)")
                [void]$sb.AppendLine("    MaxMessageSize : $($c.MaxMessageSize)")
                [void]$sb.AppendLine('')
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }

        & $sep 'RECEIVE CONNECTORS'
        try {
            # AD-based: without -Server returns all connectors org-wide
            $rcvParams = @{ ErrorAction = 'Stop' }
            if ($singleServer) { $rcvParams['Server'] = $singleServer }
            $rcvConn = Get-ReceiveConnector @rcvParams
            foreach ($c in $rcvConn) {
                [void]$sb.AppendLine("  [$($c.Name)]")
                [void]$sb.AppendLine("    Enabled           : $($c.Enabled)")
                [void]$sb.AppendLine("    Bindings          : $(($c.Bindings -join ', '))")
                [void]$sb.AppendLine("    RemoteIPRanges    : $(($c.RemoteIPRanges -join ', '))")
                [void]$sb.AppendLine("    AuthMechanism     : $(($c.AuthMechanism -join ', '))")
                [void]$sb.AppendLine("    PermissionGroups  : $(($c.PermissionGroups -join ', '))")
                [void]$sb.AppendLine("    MaxMessageSize    : $($c.MaxMessageSize)")
                [void]$sb.AppendLine("    ProtocolLogging   : $($c.ProtocolLoggingLevel)")
                [void]$sb.AppendLine('')
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- AgentLog --
    $buildAgentLog = {
        & $sep 'TRANSPORT AGENTS'
        try {
            $agents = Get-TransportAgent -ErrorAction Stop | Sort-Object Priority
            [void]$sb.AppendLine('Registered Agents (by priority):')
            foreach ($a in $agents) {
                [void]$sb.AppendLine("  [$($a.Priority)] $($a.Identity) (Enabled: $($a.Enabled))")
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR getting agents: $_")
        }

        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Recent Agent Log Entries (last 100):')
        try {
            # Get-AgentLog has no -Server parameter (Exchange 2013-2019/SE); it reads the session server's logs
            $agentLogs = Get-AgentLog -ErrorAction Stop | Select-Object -Last 100
            foreach ($entry in $agentLogs) {
                [void]$sb.AppendLine("  $($entry.Timestamp) | $($entry.Agent) | $($entry.Event) | $($entry.Action) | $($entry.SmtpResponse)")
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR getting agent logs: $_")
        }
    }

    # -- RoutingTable / TransportConfig --
    $buildRoutingTable = {
        & $sep 'TRANSPORT CONFIGURATION'
        try {
            $tc = Get-TransportConfig -ErrorAction Stop
            [void]$sb.AppendLine('Global Transport Config:')
            [void]$sb.AppendLine("  MaxReceiveSize         : $($tc.MaxReceiveSize)")
            [void]$sb.AppendLine("  MaxSendSize            : $($tc.MaxSendSize)")
            [void]$sb.AppendLine("  MaxRecipientEnvelopeLimit : $($tc.MaxRecipientEnvelopeLimit)")
            [void]$sb.AppendLine("  ShadowRedundancyEnabled : $($tc.ShadowRedundancyEnabled)")
            [void]$sb.AppendLine("  SafetyNetHoldTime      : $($tc.SafetyNetHoldTime)")
            [void]$sb.AppendLine("  TLSSendDomainSecureList: $(($tc.TLSSendDomainSecureList -join ', '))")
            [void]$sb.AppendLine("  TLSReceiveDomainSecureList: $(($tc.TLSReceiveDomainSecureList -join ', '))")
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }

        & $sep 'TRANSPORT SERVICE SETTINGS'
        try {
            # Get-TransportService without -Identity returns every transport server
            $tsParams = @{ ErrorAction = 'Stop' }
            if ($singleServer) { $tsParams['Identity'] = $singleServer }
            $ts = Get-TransportService @tsParams
            foreach ($s in $ts) {
                [void]$sb.AppendLine("  Server: $($s.Name)")
                [void]$sb.AppendLine("    MessageTrackingLogPath        : $($s.MessageTrackingLogPath)")
                [void]$sb.AppendLine("    SendProtocolLogPath           : $($s.SendProtocolLogPath)")
                [void]$sb.AppendLine("    ReceiveProtocolLogPath        : $($s.ReceiveProtocolLogPath)")
                [void]$sb.AppendLine("    ConnectivityLogPath           : $($s.ConnectivityLogPath)")
                [void]$sb.AppendLine("    PipelineTracingPath           : $($s.PipelineTracingPath)")
                [void]$sb.AppendLine("    RoutingTableLogPath           : $($s.RoutingTableLogPath)")
                [void]$sb.AppendLine("    MessageRetryInterval          : $($s.MessageRetryInterval)")
                [void]$sb.AppendLine("    MailboxDeliveryQueueRetryInterval : $($s.MailboxDeliveryQueueRetryInterval)")
                [void]$sb.AppendLine("    OutboundConnectionFailureRetryInterval : $($s.OutboundConnectionFailureRetryInterval)")
                [void]$sb.AppendLine("    TransientFailureRetryInterval : $($s.TransientFailureRetryInterval)")
                [void]$sb.AppendLine("    TransientFailureRetryCount    : $($s.TransientFailureRetryCount)")
                [void]$sb.AppendLine("    MessageExpirationTimeout      : $($s.MessageExpirationTimeout)")
                [void]$sb.AppendLine('')
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- DSN --
    $buildDSN = {
        & $sep 'DSN CONFIGURATION'
        try {
            $tc = Get-TransportConfig -ErrorAction Stop
            [void]$sb.AppendLine("  GenerateCopyOfDSNFor           : $(($tc.GenerateCopyOfDSNFor -join ', '))")
            [void]$sb.AppendLine("  DSNConversionMode              : $($tc.DSNConversionMode)")
            [void]$sb.AppendLine("  ExternalDsnLanguageDetectionEnabled : $($tc.ExternalDsnLanguageDetectionEnabled)")
            [void]$sb.AppendLine("  InternalDsnLanguageDetectionEnabled : $($tc.InternalDsnLanguageDetectionEnabled)")
            [void]$sb.AppendLine("  ExternalDsnDefaultLanguage     : $($tc.ExternalDsnDefaultLanguage)")
            [void]$sb.AppendLine("  ExternalDsnMaxMessageAttachSize: $($tc.ExternalDsnMaxMessageAttachSize)")
            [void]$sb.AppendLine("  InternalDsnMaxMessageAttachSize: $($tc.InternalDsnMaxMessageAttachSize)")
            [void]$sb.AppendLine("  ExternalDsnReportingAuthority  : $($tc.ExternalDsnReportingAuthority)")
            [void]$sb.AppendLine("  ExternalDsnSendHtml            : $($tc.ExternalDsnSendHtml)")
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }

        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Recent DSN Events (last 24h):')
        try {
            $dsnCount = 0
            foreach ($srv in $trackTargets) {
                $dsnParams = @{
                    EventId     = 'DSN'
                    Start       = (Get-Date).AddHours(-24)
                    ResultSize  = 200
                    ErrorAction = 'Stop'
                }
                if ($srv) { $dsnParams['Server'] = $srv }
                try {
                    foreach ($d in (Get-MessageTrackingLog @dsnParams)) {
                        [void]$sb.AppendLine("  $($d.Timestamp) | $($d.Sender) -> $(($d.Recipients -join ';')) | $($d.MessageSubject) | $($d.SourceContext)")
                        $dsnCount++
                    }
                }
                catch {
                    [void]$sb.AppendLine("  ($srv ERROR: $_)")
                }
            }
            if ($dsnCount -eq 0) {
                [void]$sb.AppendLine('  (none)')
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- Summary --
    $buildSummary = {
        & $sep 'DELIVERY SUMMARY (last 24 hours)'
        try {
            $since = (Get-Date).AddHours(-24)

            # Gather all tracking entries across the scoped servers
            $allLogs = [System.Collections.Generic.List[PSObject]]::new()
            foreach ($srv in $trackTargets) {
                $baseParams = @{
                    Start       = $since
                    ResultSize  = 'Unlimited'
                    ErrorAction = 'Stop'
                }
                if ($srv) { $baseParams['Server'] = $srv }
                try {
                    foreach ($entry in (Get-MessageTrackingLog @baseParams)) { $allLogs.Add($entry) }
                }
                catch {
                    [void]$sb.AppendLine("  ($srv ERROR: $_)")
                }
            }

            $eventCounts = $allLogs | Group-Object EventId | Sort-Object Count -Descending
            [void]$sb.AppendLine('Event Counts:')
            foreach ($ec in $eventCounts) {
                [void]$sb.AppendLine("  $($ec.Name): $($ec.Count)")
            }

            $delivered = ($eventCounts | Where-Object { $_.Name -eq 'DELIVER' }).Count
            $sent      = ($eventCounts | Where-Object { $_.Name -eq 'SEND' }).Count
            $received  = ($eventCounts | Where-Object { $_.Name -eq 'RECEIVE' }).Count
            $failed    = ($eventCounts | Where-Object { $_.Name -eq 'FAIL' }).Count
            $total = $delivered + $sent + $failed
            $deliveryRate = if ($total -gt 0) { [math]::Round(($delivered + $sent) / $total * 100, 1) } else { 'N/A' }

            [void]$sb.AppendLine('')
            [void]$sb.AppendLine("Delivery Rate: $deliveryRate%")

            # By server breakdown
            $byServer = $allLogs | Group-Object ServerHostname
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('By Server:')
            foreach ($s in $byServer) {
                [void]$sb.AppendLine("  $($s.Name): $($s.Count) events")
            }

            # Top 20 senders
            $topSenders = $allLogs |
                Where-Object { $_.Sender } |
                Group-Object Sender |
                Sort-Object Count -Descending |
                Select-Object -First 20

            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Top 20 Senders:')
            foreach ($ts in $topSenders) {
                [void]$sb.AppendLine("  $($ts.Count) msg  $($ts.Name)")
            }

            # Recent failures
            $recentFails = $allLogs |
                Where-Object { $_.EventId -in @('FAIL','DEFER') } |
                Sort-Object Timestamp -Descending |
                Select-Object -First 20

            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Recent Failures/Defers (last 20):')
            foreach ($f in $recentFails) {
                [void]$sb.AppendLine("  $($f.Timestamp) | $($f.EventId) | $($f.Sender) -> $(($f.Recipients -join ';')) | $($f.SourceContext)")
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- Pipeline --
    $buildPipeline = {
        & $sep 'TRANSPORT PIPELINE (Agents by Priority)'
        try {
            $agents = Get-TransportAgent -ErrorAction Stop | Sort-Object Priority
            foreach ($a in $agents) {
                [void]$sb.AppendLine("  [$($a.Priority)] $($a.Identity)")
                [void]$sb.AppendLine("    Enabled      : $($a.Enabled)")
                [void]$sb.AppendLine("    AssemblyPath : $($a.AssemblyPath)")
                [void]$sb.AppendLine('')
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- BackPressure --
    $buildBackPressure = {
        & $sep 'BACK PRESSURE / RESOURCE THROTTLING'
        $diagServers = if ($serverTargets.Count -gt 0) { $serverTargets } else { @($env:COMPUTERNAME) }
        foreach ($srvName in $diagServers) {
            try {
                $diag = Get-ExchangeDiagnosticInfo -Server $srvName -Process EdgeTransport -Component ResourceThrottling -ErrorAction Stop
                [void]$sb.AppendLine("Resource Throttling Diagnostics ($srvName):")
                [void]$sb.AppendLine($diag)
            }
            catch {
                [void]$sb.AppendLine("  ERROR getting diagnostics ($srvName): $_")
            }
        }

        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Queue Database Paths:')
        try {
            $tsParams = @{ ErrorAction = 'Stop' }
            if ($singleServer) { $tsParams['Identity'] = $singleServer }
            $ts = Get-TransportService @tsParams
            foreach ($s in $ts) {
                [void]$sb.AppendLine("  Server: $($s.Name)")
                [void]$sb.AppendLine("    QueueDatabasePath    : $($s.QueueDatabasePath)")
                [void]$sb.AppendLine("    QueueDatabaseLoggingPath : $($s.QueueDatabaseLoggingPath)")
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
        }
    }

    # -- Build the requested report --
    [void]$sb.AppendLine("Exchange Transport Report: $ReportType")
    [void]$sb.AppendLine("Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    if ($serverTargets.Count -gt 0) { [void]$sb.AppendLine("Servers: $($serverTargets -join ', ')") }

    switch ($ReportType) {
        'Queues'       { & $buildQueues }
        'Connectors'   { & $buildConnectors }
        'AgentLog'     { & $buildAgentLog }
        'RoutingTable' { & $buildRoutingTable }
        'DSN'          { & $buildDSN }
        'Summary'      { & $buildSummary }
        'Pipeline'     { & $buildPipeline }
        'BackPressure' { & $buildBackPressure }
        'Full' {
            & $buildQueues
            & $buildConnectors
            & $buildAgentLog
            & $buildRoutingTable
            & $buildDSN
            & $buildSummary
            & $buildPipeline
            & $buildBackPressure
        }
    }

    return $sb.ToString()
}

function Get-DashboardData {
    [CmdletBinding()]
    param(
        [string[]]$Server
    )

    $sb = [System.Text.StringBuilder]::new()

    $scopeLabel = if (@($Server | Where-Object { $_ }).Count -gt 0) { ($Server -join ', ') } else { 'local server' }

    [void]$sb.AppendLine('EXCHANGE TRANSPORT DASHBOARD')
    [void]$sb.AppendLine("Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    [void]$sb.AppendLine("Scope: $scopeLabel")
    [void]$sb.AppendLine(('-' * 60))

    # -- Queue Summary --
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('QUEUE OVERVIEW')
    try {
        $queues = @(Get-ExchangeQueues -Server $Server -ErrorAction SilentlyContinue)

        $totalMessages = ($queues | Measure-Object -Property MessageCount -Sum).Sum
        [void]$sb.AppendLine("  Total Queues   : $($queues.Count)")
        [void]$sb.AppendLine("  Total Messages : $totalMessages")

        $byStatus = $queues | Group-Object Status
        foreach ($g in $byStatus) {
            $msgs = ($g.Group | Measure-Object -Property MessageCount -Sum).Sum
            [void]$sb.AppendLine("  $($g.Name): $($g.Count) queue(s), $msgs msg(s)")
        }

        # Retry details
        $retryQ = $queues | Where-Object { $_.Status -eq 'Retry' }
        if ($retryQ) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('  Retry Queue Details:')
            foreach ($r in $retryQ) {
                [void]$sb.AppendLine("    $($r.Identity) | $($r.MessageCount) msg | NextRetry: $($r.NextRetryTime) | $($r.LastError)")
            }
        }
    }
    catch {
        [void]$sb.AppendLine("  ERROR: $_")
    }

    # -- Delivery Stats --
    # Returns a counts hashtable so callers (alerts) can evaluate thresholds
    $buildStats = { param($label, $hours)
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine("DELIVERY STATS (last $label)")
        try {
            $since = (Get-Date).AddHours(-$hours)
            $targets = @($Server | Where-Object { $_ })
            if ($targets.Count -eq 0) { $targets = @($null) }

            $counts = @{}
            foreach ($srv in $targets) {
                $baseParams = @{
                    Start       = $since
                    ResultSize  = 'Unlimited'
                    ErrorAction = 'Stop'
                }
                if ($srv) { $baseParams['Server'] = $srv }
                try {
                    foreach ($entry in (Get-MessageTrackingLog @baseParams)) {
                        $eid = $entry.EventId
                        if ($counts.ContainsKey($eid)) { $counts[$eid]++ } else { $counts[$eid] = 1 }
                    }
                }
                catch {
                    [void]$sb.AppendLine("  ($srv ERROR: $_)")
                }
            }

            $received  = if ($counts['RECEIVE'])  { $counts['RECEIVE'] }  else { 0 }
            $delivered = if ($counts['DELIVER'])   { $counts['DELIVER'] }  else { 0 }
            $sent      = if ($counts['SEND'])      { $counts['SEND'] }     else { 0 }
            $failed    = if ($counts['FAIL'])       { $counts['FAIL'] }    else { 0 }
            $deferred  = if ($counts['DEFER'])      { $counts['DEFER'] }   else { 0 }
            $dsn       = if ($counts['DSN'])        { $counts['DSN'] }     else { 0 }

            $total = $delivered + $sent + $failed
            $rate = if ($total -gt 0) { [math]::Round(($delivered + $sent) / $total * 100, 1) } else { 'N/A' }

            [void]$sb.AppendLine("  Received  : $received")
            [void]$sb.AppendLine("  Delivered : $delivered")
            [void]$sb.AppendLine("  Sent      : $sent")
            [void]$sb.AppendLine("  Failed    : $failed")
            [void]$sb.AppendLine("  Deferred  : $deferred")
            [void]$sb.AppendLine("  DSN       : $dsn")
            [void]$sb.AppendLine("  Delivery Rate : $rate%")

            return @{
                Received  = $received
                Delivered = $delivered
                Sent      = $sent
                Failed    = $failed
                Deferred  = $deferred
                DSN       = $dsn
            }
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
            return @{}
        }
    }

    [void](& $buildStats '1 hour' 1)
    $stats24 = & $buildStats '24 hours' 24

    # -- Connector Health --
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('CONNECTOR HEALTH')
    try {
        $sendConn = Get-SendConnector -ErrorAction Stop
        [void]$sb.AppendLine("  Send Connectors: $($sendConn.Count)")
        $enabledSend = ($sendConn | Where-Object { $_.Enabled }).Count
        [void]$sb.AppendLine("    Enabled  : $enabledSend")
        [void]$sb.AppendLine("    Disabled : $($sendConn.Count - $enabledSend)")
    }
    catch {
        [void]$sb.AppendLine("  Send Connectors: ERROR - $_")
    }

    try {
        # Receive connectors live in AD: without -Server the cmdlet returns them org-wide,
        # which is exactly what an all-servers scope needs
        $rcvParams = @{ ErrorAction = 'Stop' }
        $srvList = @($Server | Where-Object { $_ })
        if ($srvList.Count -eq 1) { $rcvParams['Server'] = $srvList[0] }
        $rcvConn = Get-ReceiveConnector @rcvParams
        [void]$sb.AppendLine("  Receive Connectors: $($rcvConn.Count)")
        $enabledRcv = ($rcvConn | Where-Object { $_.Enabled }).Count
        [void]$sb.AppendLine("    Enabled  : $enabledRcv")
        [void]$sb.AppendLine("    Disabled : $($rcvConn.Count - $enabledRcv)")
    }
    catch {
        [void]$sb.AppendLine("  Receive Connectors: ERROR - $_")
    }

    return [PSCustomObject]@{
        Text          = $sb.ToString()
        DeliveryStats = $stats24
    }
}

# ------------------------------------------------------------------------------
# Export
# ------------------------------------------------------------------------------

function Export-ResultsToFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object]$Data,

        [Parameter(Mandatory)]
        [string]$FilePath,

        [Parameter(Mandatory)]
        [ValidateSet('CSV','JSON')]
        [string]$Format
    )

    try {
        $dir = Split-Path -Path $FilePath -Parent
        if ($dir -and -not (Test-Path $dir)) {
            $null = New-Item -Path $dir -ItemType Directory -Force -ErrorAction Stop
        }

        switch ($Format) {
            'CSV' {
                $Data | Export-Csv -Path $FilePath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
            }
            'JSON' {
                $Data | ConvertTo-Json -Depth 10 -ErrorAction Stop |
                    Set-Content -Path $FilePath -Encoding UTF8 -ErrorAction Stop
            }
        }

        return [PSCustomObject]@{
            FilePath = (Resolve-Path $FilePath).Path
            Format   = $Format
            Records  = @($Data).Count
            Size     = (Get-Item $FilePath).Length
            Success  = $true
        }
    }
    catch {
        throw "Failed to export results to '$FilePath' as ${Format}: $_"
    }
}
