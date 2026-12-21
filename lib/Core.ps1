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
        # another server must not overwrite the module the first one uses. PID and
        # process start time in the name let a later start tell leftovers of a dead
        # process from folders of a live one (Remove-StaleExchangeRemoteModules).
        $modPath = Join-Path ([System.IO.Path]::GetTempPath()) (
            'ExchangeRetryRemote-{0}-{1}-{2}' -f $PID, (Get-ProcessStartStamp -Id $PID),
            [guid]::NewGuid().ToString('N').Substring(0, 12))
        try {
            $cmdNames = @(
                'Get-ExchangeServer', 'Get-TransportService', 'Set-TransportService',
                'Get-Queue', 'Get-Message', 'Retry-Queue', 'Suspend-Queue', 'Resume-Queue',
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
        # Import-PSSession already loaded the proxy module: a failed -Global import must not leave it behind
        if ($module) { Remove-Module -ModuleInfo $module -Force -ErrorAction SilentlyContinue }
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
        without it no background job has Exchange cmdlets. With -AllowMissingModule
        (the machine has the Exchange snap-in, which jobs load instead) a failed
        export comes back as ModuleWarning and the connect goes on.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [switch]$AllowMissingModule
    )

    $session = Connect-ExchangeRemote -Server $Server
    try {
        $module = Get-ExchangeRemoteModule
        if (-not $module.Path -and -not $AllowMissingModule) { throw $module.Error }
        $transportServers = @()
        try { $transportServers = @(Get-ExchangeTransportServers) } catch {}
        [PSCustomObject]@{
            ModulePath       = $module.Path
            ModuleWarning    = if ($module.Path) { $null } else { $module.Error }
            TransportServers = $transportServers
        }
    }
    finally {
        Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    }
}

function Get-ProcessStartStamp {
    <#
    .SYNOPSIS
        Start time of a process as yyyyMMddHHmmss (UTC), or $null when the process
        does not exist or its start time cannot be read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Id)

    try { (Get-Process -Id $Id -ErrorAction Stop).StartTime.ToUniversalTime().ToString('yyyyMMddHHmmss') }
    catch { $null }
}

function Remove-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        Delete a module folder made by Connect-ExchangeRemote. Refuses any path that
        is not an ExchangeRetryRemote-* folder directly in %TEMP% (also when TEMP is
        a drive root), and refuses a folder that is a link: removing a junction or
        symlink recursively could delete what it points to.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        # Only tests pass another root
        [string]$TempRoot = [System.IO.Path]::GetTempPath()
    )

    $withSep = {
        param([string]$p)
        $f = [System.IO.Path]::GetFullPath($p)
        if ($f.EndsWith('\') -or $f.EndsWith('/')) { $f } else { $f + [System.IO.Path]::DirectorySeparatorChar }
    }
    $temp = & $withSep $TempRoot
    $full = [System.IO.Path]::GetFullPath($Path).TrimEnd('\', '/')
    $parentDir = [System.IO.Path]::GetDirectoryName($full)
    $parent = if ($parentDir) { & $withSep $parentDir } else { '' }
    $leaf = [System.IO.Path]::GetFileName($full)
    if ($parent -ne $temp -or $leaf -notlike 'ExchangeRetryRemote-*') {
        throw "Refusing to remove '$Path': not an ExchangeRetry module folder in $temp"
    }
    $item = Get-Item -LiteralPath $full -Force -ErrorAction SilentlyContinue
    if (-not $item) { return }
    if ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
        throw "Refusing to remove '$full': it is a link (reparse point), not a module folder"
    }
    try { Remove-Item -LiteralPath $full -Recurse -Force -ErrorAction Stop }
    catch { throw "Failed to remove Exchange module folder '$full': $_" }
}

function Remove-StaleExchangeRemoteModules {
    <#
    .SYNOPSIS
        Delete module folders left in %TEMP% by ExchangeRetry processes that are
        gone (crashed, or closed while Connect was still running). A folder is
        kept when its process still runs or that cannot be ruled out: same PID
        alive and the start time matches, is unreadable, or the folder name has
        no start time (format before 0.7.6). -IncludeCurrentProcess also removes
        this process's own folders; use it only when no job can still need them.
        Returns Removed (folder names) and Failed (messages).
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeCurrentProcess,
        [string]$TempRoot = [System.IO.Path]::GetTempPath()
    )

    $removed = [System.Collections.Generic.List[string]]::new()
    $failed  = [System.Collections.Generic.List[string]]::new()
    $myStamp = Get-ProcessStartStamp -Id $PID

    $dirs = @(Get-ChildItem -LiteralPath $TempRoot -Directory -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -like 'ExchangeRetryRemote-*' })
    foreach ($dir in $dirs) {
        if ($dir.Name -notmatch '^ExchangeRetryRemote-(\d+)-(?:(\d{14})-)?[0-9a-f]{12}$') { continue }
        $ownerPid = [int]$Matches[1]
        $stamp = $Matches[2]

        if ($ownerPid -eq $PID -and $stamp -and $stamp -eq $myStamp) {
            if (-not $IncludeCurrentProcess) { continue }
        }
        elseif (Get-Process -Id $ownerPid -ErrorAction SilentlyContinue) {
            $liveStamp = Get-ProcessStartStamp -Id $ownerPid
            if (-not $stamp -or -not $liveStamp -or $liveStamp -eq $stamp) { continue }
            # Same PID, other start time: the PID was reused, the owner is gone
        }

        try {
            Remove-ExchangeRemoteModule -Path $dir.FullName -TempRoot $TempRoot
            $removed.Add($dir.Name)
        }
        catch { $failed.Add("$_") }
    }

    [PSCustomObject]@{
        Removed = $removed.ToArray()
        Failed  = $failed.ToArray()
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

function Open-ExchangeCliSession {
    <#
    .SYNOPSIS
        Remote Exchange session for the CLI on a machine without EMS (D3):
        Kerberos to http://<Server>/PowerShell/, cmdlets imported globally so the
        library functions see them. No module export (that is for GUI jobs).
        Returns Session and Module: the caller removes both (Close-ExchangeCliSession).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Server
    )

    $session = $null
    $module = $null
    try {
        $session = New-PSSession -ConfigurationName 'Microsoft.Exchange' -ConnectionUri "http://$Server/PowerShell/" `
            -Authentication Kerberos -ErrorAction Stop
        $module = Import-PSSession -Session $session -DisableNameChecking -AllowClobber -ErrorAction Stop
        Import-Module $module -Global -DisableNameChecking -ErrorAction Stop
        return [PSCustomObject]@{ Session = $session; Module = $module }
    }
    catch {
        # Import-PSSession already loaded the proxy module: a failed -Global import must not leave it behind
        if ($module) { Remove-Module -ModuleInfo $module -Force -ErrorAction SilentlyContinue }
        if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
        throw "Failed to connect to Exchange server '$Server': $_"
    }
}

function Close-ExchangeCliSession {
    <#
    .SYNOPSIS
        Closes what Open-ExchangeCliSession opened. The imported proxy commands
        go too: left in a console they look like EMS to the next run, and implicit
        remoting would silently open a new session that nobody closes.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Connection)

    if ($Connection.Module) { Remove-Module -ModuleInfo $Connection.Module -Force -ErrorAction SilentlyContinue }
    if ($Connection.Session) { Remove-PSSession -Session $Connection.Session -ErrorAction SilentlyContinue }
}

function Invoke-WithExchangeSession {
    <#
    .SYNOPSIS
        Runs a CLI action with Exchange cmdlets available: as is inside EMS,
        otherwise through a Kerberos session to -Server that is closed in the
        end whatever the action did (D3). Without EMS and without -Server it
        throws with what to do instead.
    #>
    [CmdletBinding()]
    param(
        [string]$Server,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock
    )

    if (Test-ExchangeManagementShell) { return (& $ScriptBlock) }
    if (-not $Server) {
        throw 'Exchange cmdlets are not available here: run in the Exchange Management Shell or pass -Server <Exchange server FQDN>'
    }
    $connection = Open-ExchangeCliSession -Server $Server
    try {
        & $ScriptBlock
    }
    finally {
        Close-ExchangeCliSession -Connection $connection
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
    <#
    .SYNOPSIS
        Retry-Queue with a result object. Retry-Queue on a Suspended queue succeeds
        without doing anything, so that case is reported as Skipped (Success =
        $false) with the hint to resume the queue instead.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$QueueIdentity
    )

    try {
        $queue = Get-Queue -Identity $QueueIdentity -ErrorAction Stop | Select-Object -First 1
        if ("$($queue.Status)" -eq 'Suspended') {
            return [PSCustomObject]@{
                Queue   = $QueueIdentity
                Success = $false
                Skipped = $true
                Error   = "queue '$QueueIdentity' is Suspended; Retry Queue does not resume it, use Resume Queue"
            }
        }
        Retry-Queue -Identity $QueueIdentity -Confirm:$false -ErrorAction Stop
        # Suspended between the check and Retry-Queue: the retry did nothing (W6)
        $after = Get-Queue -Identity $QueueIdentity -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($after -and "$($after.Status)" -eq 'Suspended') {
            return [PSCustomObject]@{
                Queue   = $QueueIdentity
                Success = $false
                Skipped = $true
                Error   = "queue '$QueueIdentity' is Suspended after Retry Queue (suspended meanwhile); a Suspended queue is not retried, use Resume Queue"
            }
        }
        return [PSCustomObject]@{
            Queue   = $QueueIdentity
            Success = $true
            Skipped = $false
            Error   = $null
        }
    }
    catch {
        return [PSCustomObject]@{
            Queue   = $QueueIdentity
            Success = $false
            Skipped = $false
            Error   = $_.Exception.Message
        }
    }
}

function Format-MessageActionPrompt {
    <#
    .SYNOPSIS
        Confirmation text for an action on queue messages that names them (W3):
        one line per message with identity, sender and subject, the first
        MaxLines of them, then how many more.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Verb,
        [array]$Messages = @(),
        [switch]$WithNDR,
        [int]$MaxLines = 10
    )

    $items = @($Messages | Where-Object { $_ })
    $head = "$Verb $($items.Count) message(s)"
    if ($WithNDR) { $head += ' (with NDR)' }
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("${head}?")
    $lines.Add('')
    foreach ($m in ($items | Select-Object -First $MaxLines)) {
        $subject = "$($m.Subject)"
        if (-not $subject) { $subject = '(no subject)' }
        if ($subject.Length -gt 60) { $subject = $subject.Substring(0, 57) + '...' }
        $lines.Add("$($m.Identity) | $($m.FromAddress) | $subject")
    }
    if ($items.Count -gt $MaxLines) { $lines.Add("... and $($items.Count - $MaxLines) more") }
    $lines -join "`r`n"
}

function Invoke-QueueSuspend {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$QueueIdentity
    )

    try {
        Suspend-Queue -Identity $QueueIdentity -Confirm:$false -ErrorAction Stop
        [PSCustomObject]@{ Queue = $QueueIdentity; Success = $true; Skipped = $false; Error = $null }
    }
    catch {
        [PSCustomObject]@{ Queue = $QueueIdentity; Success = $false; Skipped = $false; Error = $_.Exception.Message }
    }
}

function Invoke-QueueResume {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$QueueIdentity
    )

    try {
        Resume-Queue -Identity $QueueIdentity -Confirm:$false -ErrorAction Stop
        [PSCustomObject]@{ Queue = $QueueIdentity; Success = $true; Skipped = $false; Error = $null }
    }
    catch {
        [PSCustomObject]@{ Queue = $QueueIdentity; Success = $false; Skipped = $false; Error = $_.Exception.Message }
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
        # A number or 'Unlimited'. Statistics needs every event of the period (W1)
        [ValidateScript({ "$_" -eq 'Unlimited' -or "$_" -match '^[0-9]+$' })]
        [object]$ResultSize = 1000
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
                              TotalBytes, RecipientCount, RelatedRecipientAddress |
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

function Get-TrackingEventsForPeriod {
    <#
    .SYNOPSIS
        Every message tracking event of a period (ResultSize Unlimited), per
        server of the scope. The one reader behind Statistics, the Dashboard,
        the Summary report and the CLI summary, so their figures agree (W1).
    .OUTPUTS
        Events: the events; Errors: 'server: reason' per server that failed;
        Complete: $false when a server failed.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [Parameter(Mandatory)][datetime]$Start,
        [datetime]$End
    )

    $targets = @($Server | Where-Object { $_ })
    if ($targets.Count -eq 0) { $targets = @($null) }

    $events = [System.Collections.Generic.List[object]]::new()
    $errors = @()
    foreach ($srv in $targets) {
        $params = @{
            Start       = $Start
            ResultSize  = 'Unlimited'
            ErrorAction = 'Stop'
        }
        if ($PSBoundParameters.ContainsKey('End')) { $params['End'] = $End }
        if ($srv) { $params['Server'] = $srv }
        try {
            foreach ($entry in (Get-MessageTrackingLog @params)) { $events.Add($entry) }
        }
        catch {
            $errors += "$(if ($srv) { $srv } else { 'local' }): $_"
        }
    }

    [PSCustomObject]@{
        Events   = $events.ToArray()
        Errors   = $errors
        Complete = ($errors.Count -eq 0)
    }
}

function Resolve-TrackingEnd {
    <#
    .SYNOPSIS
        End of a tracking search: the value the user picked, or now when the user
        did not touch the End field (it would otherwise stay at the time the form
        was opened and hide all newer mail).
    #>
    [CmdletBinding()]
    param(
        [datetime]$End,
        [bool]$UserSet,
        [datetime]$Now = (Get-Date)
    )

    if ($UserSet) { $End } else { $Now }
}

function Get-TrackingEndView {
    <#
    .SYNOPSIS
        What the Message Tracking tab shows next to End (W5): whether searches
        run up to now or up to a fixed time the user picked.
    #>
    [CmdletBinding()]
    param(
        [bool]$UserSet,
        [datetime]$End
    )

    if ($UserSet) {
        [PSCustomObject]@{ Fixed = $true; Text = "End fixed at $($End.ToString('yyyy-MM-dd HH:mm')) - 'Now' follows the clock again" }
    } else {
        [PSCustomObject]@{ Fixed = $false; Text = 'End follows the current time' }
    }
}

function Split-RecipientList {
    # Recipients come as an array (Get-MessageTrackingLog) or as one '; '-joined
    # string (Trace-ExchangeMessage output)
    param($Value)
    if ($null -eq $Value) { return @() }
    $items = if ($Value -is [string]) { $Value -split ';' } else { @($Value) }
    @($items | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
}

function Get-RecipientStatusText {
    <#
    .SYNOPSIS
        Readable text of a RecipientStatus value (array per recipient, or text).
        The status itself contains ';', so it is never split. From the
        '[{LED=550 5.1.10 ...};{MSG=};...]' form only the LED part is kept.
    #>
    param($Value)
    $parts = foreach ($v in @($Value)) {
        $s = "$v".Trim()
        if (-not $s) { continue }
        if ($s -match '\{LED=([^}]*)\}' -and $Matches[1]) { $Matches[1].Trim() } else { $s }
    }
    @($parts) -join ' / '
}

function Get-MessageSummary {
    <#
    .SYNOPSIS
        Fold message tracking events into one object per message.
    .DESCRIPTION
        A message is a MessageId with a RECEIVE event in the data: it was accepted
        by transport inside the window. NDRs that Exchange generates (DSN event,
        no RECEIVE) and events of messages accepted before the window are not
        messages here; NDRs are counted by Get-DeliveryStats separately.
        Per recipient: FAIL or DROP -> Failed (wins), DELIVER, SEND,
        DUPLICATEDELIVER or PROCESS -> Delivered, otherwise Pending. DROP and
        PROCESS without recipients apply to every recipient still pending.
        EXPAND (group -> members) and RESOLVE (address as sent -> resolved
        address) replace the address named in RelatedRecipientAddress with the
        addresses of the event, so a group or an alias is not left Pending.
        Events with neither MessageId nor InternalMessageId are not merged.
        Message Status (owner decision A, T-32): Pending while any recipient
        has no outcome yet; otherwise Delivered when every recipient got it,
        Failed when none did, Partial when some did and some failed. Size
        counts once.
    #>
    [CmdletBinding()]
    param(
        [array]$TrackingData = @()
    )

    $groups = [ordered]@{}
    $n = 0
    foreach ($e in $TrackingData) {
        if ($null -eq $e) { continue }
        $n++
        $key = "$($e.MessageId)"
        if (-not $key -and "$($e.InternalMessageId)") { $key = "internal:$($e.InternalMessageId)" }
        # Nothing ties such an event to any other one: it must not join a shared empty key (W4)
        if (-not $key) { $key = "event:$n" }
        if (-not $groups.Contains($key)) { $groups[$key] = [System.Collections.Generic.List[object]]::new() }
        $groups[$key].Add($e)
    }

    foreach ($key in $groups.Keys) {
        $events = @($groups[$key] | Sort-Object { [datetime]$_.Timestamp })
        $receives = @($events | Where-Object { "$($_.EventId)" -eq 'RECEIVE' })
        if ($receives.Count -eq 0) { continue }

        $state = [ordered]@{}
        $deferred = $false
        $deferredTo = [ordered]@{}
        foreach ($r in $receives) {
            foreach ($addr in (Split-RecipientList $r.Recipients)) {
                $k = $addr.ToLowerInvariant()
                if (-not $state.Contains($k)) { $state[$k] = 'Pending' }
            }
        }
        foreach ($e in $events) {
            $eid = "$($e.EventId)"
            if ($eid -notin @('DELIVER', 'SEND', 'DUPLICATEDELIVER', 'PROCESS', 'FAIL', 'DROP', 'DEFER', 'EXPAND', 'RESOLVE')) { continue }
            $addrs = @(Split-RecipientList $e.Recipients | ForEach-Object { $_.ToLowerInvariant() })

            if ($eid -in @('EXPAND', 'RESOLVE')) {
                $related = "$($e.RelatedRecipientAddress)".Trim().ToLowerInvariant()
                if ($related -and $addrs.Count -gt 0 -and $state.Contains($related) -and $state[$related] -eq 'Pending') {
                    $state.Remove($related)
                }
                foreach ($k in $addrs) { if (-not $state.Contains($k)) { $state[$k] = 'Pending' } }
                continue
            }
            if ($addrs.Count -eq 0 -and $eid -in @('DROP', 'PROCESS')) {
                $addrs = @($state.Keys | Where-Object { $state[$_] -eq 'Pending' })
            }
            foreach ($k in $addrs) {
                switch ($eid) {
                    { $_ -in @('FAIL', 'DROP') } { $state[$k] = 'Failed' }
                    'DEFER' { $deferred = $true; $deferredTo[$k] = $true; if (-not $state.Contains($k)) { $state[$k] = 'Pending' } }
                    default { if ($state[$k] -ne 'Failed') { $state[$k] = 'Delivered' } }
                }
            }
        }

        $values = @($state.Values)
        $rDelivered = @($values | Where-Object { $_ -eq 'Delivered' }).Count
        $rFailed    = @($values | Where-Object { $_ -eq 'Failed' }).Count
        $rPending   = $values.Count - $rDelivered - $rFailed
        $status = if ($rPending -gt 0 -or $values.Count -eq 0) { 'Pending' }
                  elseif ($rFailed -eq 0) { 'Delivered' }
                  elseif ($rDelivered -eq 0) { 'Failed' }
                  else { 'Partial' }
        $bytes = ($receives | ForEach-Object { [long]("0$($_.TotalBytes)" -replace '[^0-9]', '') } |
                  Measure-Object -Maximum).Maximum

        [PSCustomObject]@{
            MessageId       = $key
            Sender          = "$($receives[0].Sender)"
            Received        = [datetime]$receives[0].Timestamp
            TotalBytes      = [long]$bytes
            Status          = $status
            Deferred        = $deferred
            DeferredTo      = @($deferredTo.Keys)
            Recipients      = @($state.Keys)
            RecipientStatus = $state
            RecipientsDelivered = [int]$rDelivered
            RecipientsFailed    = [int]$rFailed
            RecipientsPending   = [int]$rPending
        }
    }
}

function Get-DeliveryRate {
    <#
    .SYNOPSIS
        Delivery rate in percent: delivered / (delivered + failed), one decimal.
        Callers pass recipient counts (T-32). $null when nothing has finished.
    #>
    [CmdletBinding()]
    param([int]$Delivered, [int]$Failed)

    $done = $Delivered + $Failed
    if ($done -le 0) { return $null }
    [math]::Round($Delivered / $done * 100, 1)
}

function Get-DeliveryStats {
    <#
    .SYNOPSIS
        Delivery figures from tracking events: the single formula for the
        Dashboard, the Summary report, Statistics, alerts and the CLI.
        Messages are counted by status (Get-MessageSummary); DeliveryRate is
        over recipients with an outcome (T-32: 1 failed of 10 = 90%).
    #>
    [CmdletBinding()]
    param(
        [array]$TrackingData = @()
    )

    $messages = @(Get-MessageSummary -TrackingData $TrackingData)
    Get-DeliveryStatsFromSummary -Messages $messages -NDR (@($TrackingData | Where-Object { $_ -and "$($_.EventId)" -eq 'DSN' } |
        ForEach-Object { "$($_.MessageId)" } | Sort-Object -Unique).Count)
}

function Get-DeliveryStatsFromSummary {
    <#
    .SYNOPSIS
        Delivery figures of messages already folded by Get-MessageSummary (one
        hour, one sender): same keys as Get-DeliveryStats.
    #>
    [CmdletBinding()]
    param(
        [array]$Messages = @(),
        [int]$NDR = 0
    )

    $byStatus = @{ Delivered = 0; Partial = 0; Failed = 0; Pending = 0 }
    $rd = 0; $rf = 0; $rp = 0; $deferred = 0
    foreach ($m in $Messages) {
        $byStatus["$($m.Status)"]++
        $rd += [int]$m.RecipientsDelivered
        $rf += [int]$m.RecipientsFailed
        $rp += [int]$m.RecipientsPending
        if ($m.Deferred) { $deferred++ }
    }

    @{
        Messages            = @($Messages).Count
        Delivered           = $byStatus.Delivered
        Partial             = $byStatus.Partial
        Failed              = $byStatus.Failed
        Pending             = $byStatus.Pending
        Deferred            = $deferred
        NDR                 = $NDR
        Recipients          = $rd + $rf + $rp
        RecipientsDelivered = $rd
        RecipientsFailed    = $rf
        RecipientsPending   = $rp
        DeliveryRate        = Get-DeliveryRate -Delivered $rd -Failed $rf
    }
}

function Format-DeliveryRate {
    <#
    .SYNOPSIS
        One-line delivery rate text, identical wherever it is shown.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Stats)

    $done = [int]$Stats.RecipientsDelivered + [int]$Stats.RecipientsFailed
    if ($null -eq $Stats.DeliveryRate) {
        return "N/A of recipients (no recipient with an outcome, $([int]$Stats.RecipientsPending) pending)"
    }
    $rate = ([double]$Stats.DeliveryRate).ToString('0.0', [System.Globalization.CultureInfo]::InvariantCulture)
    "$rate% of recipients ($([int]$Stats.RecipientsDelivered) of $done recipients with an outcome delivered, $([int]$Stats.RecipientsPending) pending)"
}

function Format-FailureLine {
    <#
    .SYNOPSIS
        One report line for a FAIL/DEFER event. The reason is in RecipientStatus
        (e.g. '550 5.1.10 RESOLVER.ADR.RecipientNotFound'); SourceContext is
        mostly empty for these events.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$TrackingEvent)

    $reason = Get-RecipientStatusText $TrackingEvent.RecipientStatus
    if (-not $reason) { $reason = "$($TrackingEvent.SourceContext)" }
    if (-not $reason) { $reason = '(no reason logged)' }
    "$($TrackingEvent.Timestamp) | $($TrackingEvent.EventId) | $($TrackingEvent.Sender) -> $((Split-RecipientList $TrackingEvent.Recipients) -join ';') | $reason"
}

function Get-DsnEventDetail {
    <#
    .SYNOPSIS
        Detail lines worth printing under a DSN tracking event: its subject and,
        when logged, the recipient status. Empty values give no line.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$TrackingEvent)

    $subject = "$($TrackingEvent.MessageSubject)"
    if (-not $subject -and $TrackingEvent.PSObject.Properties['Subject']) { $subject = "$($TrackingEvent.Subject)" }
    if ($subject) { "Subject: $subject" }
    $status = Get-RecipientStatusText $TrackingEvent.RecipientStatus
    if ($status) { "Status: $status" }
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
            $read = Get-TrackingEventsForPeriod -Server $Server -Start (Get-Date).AddHours(-24)
            foreach ($e in $read.Errors) { [void]$sb.AppendLine("  ($e ERROR)") }
            $allLogs = [System.Collections.Generic.List[PSObject]]::new()
            foreach ($entry in @($read.Events)) { $allLogs.Add($entry) }

            $eventCounts = $allLogs | Group-Object EventId | Sort-Object Count -Descending
            [void]$sb.AppendLine('Event Counts:')
            foreach ($ec in $eventCounts) {
                [void]$sb.AppendLine("  $($ec.Name): $($ec.Count)")
            }

            $ds = Get-DeliveryStats -TrackingData $allLogs.ToArray()
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Messages:')
            [void]$sb.AppendLine("  Accepted  : $($ds.Messages)")
            [void]$sb.AppendLine("  Delivered : $($ds.Delivered)")
            [void]$sb.AppendLine("  Partial   : $($ds.Partial)")
            [void]$sb.AppendLine("  Failed    : $($ds.Failed)")
            [void]$sb.AppendLine("  Pending   : $($ds.Pending)")
            [void]$sb.AppendLine("  Deferred  : $($ds.Deferred)")
            [void]$sb.AppendLine("  NDR sent  : $($ds.NDR)")
            [void]$sb.AppendLine("Recipients: $($ds.Recipients) ($($ds.RecipientsDelivered) delivered, $($ds.RecipientsFailed) failed, $($ds.RecipientsPending) pending)")
            [void]$sb.AppendLine("Delivery Rate: $(Format-DeliveryRate -Stats $ds)")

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
                [void]$sb.AppendLine("  $(Format-FailureLine -TrackingEvent $f)")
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
    # Returned with the text so alerts are built from this read, not from a cache
    $queueData = @()
    $queueError = $null
    try {
        $queues = @(Get-ExchangeQueues -Server $Server -ErrorAction SilentlyContinue)
        $queueData = $queues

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
        $queueError = "$_"
        [void]$sb.AppendLine("  ERROR: $_")
    }

    # -- Delivery Stats --
    # Returns a counts hashtable so callers (alerts) can evaluate thresholds
    $buildStats = { param($label, $hours)
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine("DELIVERY STATS (last $label)")
        try {
            $read = Get-TrackingEventsForPeriod -Server $Server -Start (Get-Date).AddHours(-$hours)
            foreach ($e in $read.Errors) { [void]$sb.AppendLine("  ($e)") }
            if (@($read.Events).Count -eq 0 -and -not $read.Complete) {
                # No figures at all: say so, so alerts are not built from an empty read (W2)
                [void]$sb.AppendLine('  Delivery figures unavailable')
                return @{ Error = ($read.Errors -join '; ') }
            }

            # Messages by status, rate over recipients (N6, T-32)
            $ds = Get-DeliveryStats -TrackingData $read.Events
            [void]$sb.AppendLine("  Messages  : $($ds.Messages)")
            [void]$sb.AppendLine("  Delivered : $($ds.Delivered)")
            [void]$sb.AppendLine("  Partial   : $($ds.Partial)")
            [void]$sb.AppendLine("  Failed    : $($ds.Failed)")
            [void]$sb.AppendLine("  Pending   : $($ds.Pending)")
            [void]$sb.AppendLine("  Deferred  : $($ds.Deferred)")
            [void]$sb.AppendLine("  NDR sent  : $($ds.NDR)")
            [void]$sb.AppendLine("  Recipients: $($ds.Recipients) ($($ds.RecipientsDelivered) delivered, $($ds.RecipientsFailed) failed, $($ds.RecipientsPending) pending)")
            [void]$sb.AppendLine("  Delivery Rate : $(Format-DeliveryRate -Stats $ds)")
            if (-not $read.Complete) {
                # Figures of the servers that answered only: alerts must say so
                $ds['Incomplete'] = ($read.Errors -join '; ')
                [void]$sb.AppendLine('  INCOMPLETE: figures cover only the servers that answered')
            }

            return $ds
        }
        catch {
            [void]$sb.AppendLine("  ERROR: $_")
            return @{ Error = "$_" }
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
        QueueData     = $queueData
        QueueError    = $queueError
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
