#Requires -Version 5.1
<#
.SYNOPSIS
    Core Exchange transport functions library.
.DESCRIPTION
    Dot-sourced by ExchangeRetry.ps1 (window) and by ExchangeTrace.ps1 (CLI).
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
        # Silent: this runs in the window's own thread, where the warnings of the shell go to
        # the console and cannot be caught. The Connect job reads them (Get-ExchangeServerWarning)
        $servers = @(Get-ExchangeServer -ErrorAction Stop -WarningAction SilentlyContinue)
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

function ConvertTo-ObjectWarning {
    <#
    .SYNOPSIS
        Warnings of Exchange about damaged objects, one per object: Server and Text.
    .DESCRIPTION
        Exchange names the object in one line and then writes a line for every wrong
        property, mostly the same one again. A line belongs to the known name in it, a
        line without a name to the object before; repeated lines are left out.
    .PARAMETER Name
        Known object names. The language of the text does not matter.
    #>
    [CmdletBinding()]
    param([string[]]$Line = @(), [string[]]$Name = @())

    $found = New-Object System.Collections.Specialized.OrderedDictionary
    $names = @($Name | Where-Object { $_ } | Sort-Object Length -Descending)
    $at = ''
    foreach ($l in $Line) {
        $text = ("$l" -replace '\s+', ' ').Trim()
        if (-not $text) { continue }
        $hit = $names | Where-Object { $text -match "(?<![\w-])$([regex]::Escape($_))(?![\w-])" } | Select-Object -First 1
        if ($hit) { $at = $hit }
        if (-not $found.Contains($at)) { $found.Add($at, (New-Object System.Collections.ArrayList)) }
        if ($found[$at] -notcontains $text) { [void]$found[$at].Add($text) }
    }
    foreach ($k in $found.Keys) { [PSCustomObject]@{ Server = $k; Text = $found[$k] -join ' ' } }
}

function Get-ExchangeServerWarning {
    <#
    .SYNOPSIS
        What Exchange warns about when it lists its servers. For a job with the snap-in:
        the proxies of the shell write past the streams of the caller.
    #>
    [CmdletBinding()]
    param()
    $all = @(Get-ExchangeServer -ErrorAction Stop 3>&1)
    $lines = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
    ConvertTo-ObjectWarning -Line $lines -Name @($all | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] } | ForEach-Object { "$($_.Name)" })
}

function Assert-ExchangeServerName {
    <#
    .SYNOPSIS
        Throws unless the value is a plain host name, FQDN or IPv4 address (R15).
        It goes into http://<Server>/PowerShell/, so a slash, port, '@' or space
        would send the Kerberos logon somewhere else than the operator thinks.
    #>
    [CmdletBinding()]
    param([string]$Server)

    $label = '[A-Za-z0-9_]([A-Za-z0-9_-]{0,61}[A-Za-z0-9_])?'
    if ($Server.Length -gt 253 -or $Server -notmatch "\A$label(\.$label)*\z") {
        throw "'$Server' is not a server name: use a host name or FQDN such as ex01.contoso.com, without http://, port or path"
    }
}

function New-ExchangeRemoteModulePath {
    # One folder per process and connection: a second instance connected to another
    # server must not overwrite the module the first one uses. PID and process start
    # time in the name let a later start tell leftovers of a dead process from
    # folders of a live one (Remove-StaleExchangeRemoteModules).
    Join-Path ([System.IO.Path]::GetTempPath()) (
        'ExchangeRetryRemote-{0}-{1}-{2}' -f $PID, (Get-ProcessStartStamp -Id $PID),
        [guid]::NewGuid().ToString('N').Substring(0, 12))
}

function Connect-ExchangeRemote {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Server,

        [PSCredential]$Credential,

        [string]$ConfigurationName = 'Microsoft.Exchange'
    )

    Assert-ExchangeServerName -Server $Server
    $session = $null
    $module = $null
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

        $module = Import-PSSession -Session $session -DisableNameChecking -AllowClobber -ErrorAction Stop

        # Export an implicit-remoting module for async runspaces: without Exchange
        # installed locally they cannot Add-PSSnapin, and the session imported above
        # only exists in this runspace. The exported module reconnects on demand.
        # The GUI runs this inside an async job, so the caller must hand the result
        # of Get-ExchangeRemoteModule back to the UI runspace (Set-AsyncExchangeModule).
        $script:ExchangeRemoteModule = $null
        $script:ExchangeRemoteModuleError = $null
        $modPath = New-ExchangeRemoteModulePath
        try {
            $cmdNames = @(
                'Get-ExchangeServer', 'Get-TransportService', 'Set-TransportService', 'Get-FrontendTransportService',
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
        # The caller never gets a session or proxy commands it could remove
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
        $list = Get-TransportServerList
        [PSCustomObject]@{
            ModulePath            = $module.Path
            ModuleWarning         = if ($module.Path) { $null } else { $module.Error }
            TransportServers      = $list.Servers
            TransportServersError = $list.Error
            # Remoting proxies do not hand the warnings over (Get-ExchangeServerWarning)
            ServerWarnings        = @()
        }
    }
    finally {
        Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    }
}

function Open-ExchangeShellConnection {
    <#
    .SYNOPSIS
        Connect inside the Exchange Management Shell, for the same Connect job as
        Open-ExchangeRemoteModule and with the same result. No session is needed,
        but the server must be an Exchange server of the organization: the window
        used to show Connected for any text.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)

    Assert-ExchangeServerName -Server $Server
    try { $null = Get-ExchangeServer -Identity $Server -ErrorAction Stop -WarningAction SilentlyContinue }
    catch { throw "Failed to connect to Exchange server '$Server': $_" }
    $warnings = try { @(Get-ExchangeServerWarning) } catch { [PSCustomObject]@{ Server = ''; Text = "The list of Exchange servers was not read: $_" } }
    $list = Get-TransportServerList
    [PSCustomObject]@{
        ModulePath            = $null
        ModuleWarning         = $null
        TransportServers      = $list.Servers
        TransportServersError = $list.Error
        ServerWarnings        = @($warnings)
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

function Test-ConnectionCut {
    <#
    .SYNOPSIS
        Whether the error (an ErrorRecord or an exception) says that the connection to
        the server broke while a command ran. An error the server itself sent does not.
        What such a command did on the server is not known.
    #>
    [CmdletBinding()]
    param($ErrorItem)

    $x = $ErrorItem
    for ($depth = 0; $x -and $depth -lt 10; $depth++) {
        # A command whose session could not even be kept as disconnected: a plain
        # RuntimeException, only the id tells
        $id = if ($x -is [System.Management.Automation.ErrorRecord]) { $x.FullyQualifiedErrorId } else { $x.ErrorRecord.FullyQualifiedErrorId }
        if ("$id" -like 'PowerShellNetworkFailedStartDisconnect*') { return $true }
        if ($x -is [System.Management.Automation.ErrorRecord]) { $x = $x.Exception; continue }
        if ($x -is [System.Management.Automation.Remoting.PSRemotingTransportException]) { return $true }
        # -ErrorAction Stop wraps the record of the command
        $x = if ($x -is [System.Management.Automation.ActionPreferenceStopException]) { $x.ErrorRecord } else { $x.InnerException }
    }
    $false
}

function Get-DefaultServerName {
    # The server that answers a command without -Server: the one of the session behind the
    # command, or this computer with the snap-in
    $module = (Get-Command Get-MessageTrackingLog -ErrorAction SilentlyContinue).Module
    $name = if ($module) { "$((& $module { $script:PSSession }).ComputerName)" }
    if (-not $name) { $name = $env:COMPUTERNAME }
    if ($name) { Get-ShortServerName $name } else { 'local' }
}

function Get-FailureReason {
    <#
    .SYNOPSIS
        Text of a failed command for 'server: reason'. When the connection broke while the
        command ran it begins like the text of the commands after it (Add-ServerSessionCheck):
        the server that was asked for has not failed, its data came through that connection.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$ErrorItem)
    if (Test-ConnectionCut $ErrorItem) { "no connection to the server: $ErrorItem" } else { "$ErrorItem" }
}

function Add-ServerSessionCheck {
    <#
    .SYNOPSIS
        Let the commands of an exported remoting module say why there is no session, and
        keep in -Link what the job learned about the server.
    .DESCRIPTION
        By itself the module reports only 'No session has been associated with this
        implicit remoting module', and every command of a job waits for a silent server
        again. Each command calls Get-PSImplicitRemotingClientSideParameters before it is
        sent; the version put in here opens the session first. An open session is only
        looked at, nothing is sent for that. After a failure the later commands of the
        job fail at once with the same reason. A module without these two functions
        stays as it is.
    .PARAMETER Link
        Filled for Get-ServerLink: Session, Lost (the reason), Asked (when the last command
        began), Errors and Mark (the errors of the runspace, and the newest one then).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Module, [Parameter(Mandatory)][hashtable]$Link)

    $Link.Errors = $global:Error
    & $Module {
        param($Link)
        foreach ($name in 'Get-PSImplicitRemotingSession', 'Get-PSImplicitRemotingClientSideParameters') {
            if (-not (Test-Path -Path "function:$name")) { return }
        }
        $script:ExchangeRetryLink = $Link
        $script:ExchangeRetryParameters = ${function:Get-PSImplicitRemotingClientSideParameters}
        function script:Get-PSImplicitRemotingClientSideParameters {
            $link = $script:ExchangeRetryLink
            if ($link.Lost) { throw $link.Lost }
            $link.Asked = Get-Date
            $newest = if ($global:Error.Count -gt 0) { $global:Error[0] }
            try { $link.Session = Get-PSImplicitRemotingSession -commandName 'Exchange' }
            catch {
                $why = "$_"
                # New-PSSession has written the real reason just before
                foreach ($e in @($global:Error)) {
                    if ([object]::ReferenceEquals($e, $newest)) { break }
                    if ($e -is [System.Management.Automation.ErrorRecord] -and $e.Exception -is [System.Management.Automation.Remoting.PSRemotingTransportException]) { $why = $e.Exception.Message; break }
                }
                $link.Lost = "no connection to the server: $why"
                throw $link.Lost
            }
            $link.Mark = if ($global:Error.Count -gt 0) { $global:Error[0] }
            & $script:ExchangeRetryParameters @args
        }
    } $Link
}

function Get-ServerLink {
    <#
    .SYNOPSIS
        What a finished job learned about the connection: Answered, and Reason when the
        server did not answer, with Asked, the time of the command that got none. Nothing when the job sent no command through a remoting
        module, as with the Exchange snap-in.
    .PARAMETER Link
        Of Add-ServerSessionCheck. Its runspace must not run any more.
    #>
    [CmdletBinding()]
    param([hashtable]$Link)

    if (-not $Link) { return }
    if ($Link.Lost) { return [PSCustomObject]@{ Answered = $false; Reason = "$($Link.Lost)"; Asked = $Link.Asked } }
    if (-not $Link.Session) { return }
    # Only errors of the last command: after an earlier one the session was opened again
    foreach ($e in @($Link.Errors)) {
        if ([object]::ReferenceEquals($e, $Link.Mark)) { break }
        if (Test-ConnectionCut $e) { return [PSCustomObject]@{ Answered = $false; Reason = "$e"; Asked = $Link.Asked } }
    }
    if ("$($Link.Session.State)" -ne 'Opened') { return [PSCustomObject]@{ Answered = $false; Reason = "the session is $($Link.Session.State)"; Asked = $Link.Asked } }
    [PSCustomObject]@{ Answered = $true; Reason = '' }
}

function Open-ExchangeCliSession {
    <#
    .SYNOPSIS
        Remote Exchange session for the CLI on a machine without EMS (D3):
        Kerberos to http://<Server>/PowerShell/, and a proxy module on disk with
        only the cmdlets the CLI calls. Fills Session and ModulePath of
        -Connection as soon as each exists, so the caller's finally can remove
        them also when Ctrl+C stops this function half way (R4).
        Import-PSSession is not used: it always puts its proxies into the global
        scope, and unloading them deletes the user's own commands of the same
        name, e.g. those of a loaded Exchange Online module (R5).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][hashtable]$Connection
    )

    Assert-ExchangeServerName -Server $Server
    try {
        $Connection.Session = New-PSSession -ConfigurationName 'Microsoft.Exchange' -ConnectionUri "http://$Server/PowerShell/" `
            -Authentication Kerberos -ErrorAction Stop
        $Connection.ModulePath = New-ExchangeRemoteModulePath
        $null = Export-PSSession -Session $Connection.Session -OutputModule $Connection.ModulePath -CommandName @(
            'Get-Queue', 'Get-MessageTrackingLog', 'Get-SendConnector', 'Get-ReceiveConnector',
            'Get-AgentLog', 'Get-TransportConfig', 'Get-TransportService'
        ) -AllowClobber -Force -ErrorAction Stop
    }
    catch {
        throw "Failed to connect to Exchange server '$Server': $_"
    }
}

function Get-RemoteModuleFile {
    # The module file, not the folder: Import-Module treats a folder path as a
    # wildcard pattern, so a TEMP path with [ ] would never resolve
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    $leaf = Split-Path -Path $Path -Leaf
    foreach ($ext in '.psd1', '.psm1') {
        $file = Join-Path $Path ($leaf + $ext)
        if (Test-Path -LiteralPath $file -PathType Leaf) { return $file }
    }
    throw "no $leaf.psd1 or .psm1 in the module folder"
}

function Close-ExchangeCliSession {
    <#
    .SYNOPSIS
        Removes what Open-ExchangeCliSession made: the loaded proxy module, the
        session and the module folder. Every step runs even when another fails.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection)

    if ($Connection.ModulePath) {
        # By name: a stopped Import-Module may have loaded it without returning it
        try { Remove-Module -Name (Split-Path -Path $Connection.ModulePath -Leaf) -Force -ErrorAction SilentlyContinue } catch {}
    }
    if ($Connection.Session) {
        try { Remove-PSSession -Session $Connection.Session -ErrorAction SilentlyContinue } catch {}
    }
    if ($Connection.ModulePath) {
        try { Remove-ExchangeRemoteModule -Path $Connection.ModulePath }
        catch { Write-Warning "$_" }
    }
}

function Invoke-WithExchangeSession {
    <#
    .SYNOPSIS
        Runs a CLI action with Exchange cmdlets available: as is inside EMS,
        otherwise through a Kerberos session to -Server that is closed in the
        end whatever happened, Ctrl+C while connecting included (D3, R4).
        Without EMS and without -Server it throws with what to do instead.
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
    $connection = @{ Session = $null; ModulePath = $null }
    try {
        Open-ExchangeCliSession -Server $Server -Connection $connection
        # Into the scope of this function: the action below sees the proxies, the
        # user's commands of the same name are only shadowed until it returns (R5)
        Import-Module -Name (Get-RemoteModuleFile -Path $connection.ModulePath) -Scope Local `
            -ArgumentList $connection.Session -DisableNameChecking -ErrorAction Stop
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

function Get-TransportServerList {
    <#
    .SYNOPSIS
        Transport server names for the "(All Servers)" scope, or Error with the
        reason when they are not known: every read of that scope then covers the
        connected server only and must say so (S4, -ScopeError of the readers).
    #>
    [CmdletBinding()]
    param()

    $servers = @()
    $reason = $null
    try {
        $servers = @(Get-ExchangeTransportServers | Where-Object { $_ })
        if ($servers.Count -eq 0) { $reason = 'Get-TransportService returned no servers' }
    }
    catch { $reason = "$_" }
    [PSCustomObject]@{ Servers = $servers; Error = $reason }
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
        throw "Failed to get accepted domains: $(Get-FailureReason $_)"
    }
}

function Get-TransportLogPaths {
    <#
    .SYNOPSIS
        Get configured log paths from Exchange transport service, and those of the Front
        End Transport service of the same server. FrontendError: why the latter are not known.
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

        # The paths above are good also without these
        $front = @{ Send = ''; Receive = ''; Connectivity = ''; Error = '' }
        try {
            $fs = Get-FrontendTransportService -Identity $serverName -ErrorAction Stop | Select-Object -First 1
            if (-not $fs) { throw "$serverName returned no Front End Transport service" }
            $front.Send         = "$($fs.SendProtocolLogPath)"
            $front.Receive      = "$($fs.ReceiveProtocolLogPath)"
            $front.Connectivity = "$($fs.ConnectivityLogPath)"
        } catch { $front.Error = if ("$_".Trim()) { Get-FailureReason $_ } else { 'no reason given' } }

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
            foreach ($key in 'Send', 'Receive', 'Connectivity') { $front[$key] = & $toUNC $front[$key] }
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
            FrontendSendProtocolLog    = [string]$front.Send
            FrontendReceiveProtocolLog = [string]$front.Receive
            FrontendConnectivityLog    = [string]$front.Connectivity
            FrontendError              = [string]$front.Error
        }
    }
    catch {
        throw "Failed to get transport log paths: $(Get-FailureReason $_)"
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
        # A connector list that cannot be read is not 'no connectors' (B6)
        $connectorErrors = @{ Send = $null; Receive = $null }
        # The send log of the Front End service has a setting of its own, not a connector
        $front = @{ Level = ''; Error = '' }
        try {
            $front.Level = "$((Get-FrontendTransportService -Identity "$($ts.Name)" -ErrorAction Stop | Select-Object -First 1).IntraOrgConnectorProtocolLoggingLevel)"
            if (-not $front.Level) { throw 'the server returned no logging level' }
        } catch { $front.Error = if ("$_".Trim()) { Get-FailureReason $_ } else { 'no reason given' } }

        return [PSCustomObject]@{
            ServerName                  = "$($ts.Name)"
            IntraOrgProtocolLoggingLevel = "$($ts.IntraOrgConnectorProtocolLoggingLevel)"
            FrontendIntraOrgLevel       = $front.Level
            FrontendError               = $front.Error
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
                } catch { $connectorErrors.Send = Get-FailureReason $_ }
            )
            # Receive connectors logging
            ReceiveConnectors = @(
                try {
                    $srvParam = @{ ErrorAction = 'Stop' }
                    if ($Server) { $srvParam['Server'] = $Server }
                    Get-ReceiveConnector @srvParam | ForEach-Object {
                        [PSCustomObject]@{
                            Name = $_.Name
                            TransportRole = "$($_.TransportRole)"
                            ProtocolLoggingLevel = "$($_.ProtocolLoggingLevel)"
                        }
                    }
                } catch { $connectorErrors.Receive = Get-FailureReason $_ }
            )
            ConnectorErrors = $connectorErrors
        }
    }
    catch {
        throw "Failed to get logging status: $(Get-FailureReason $_)"
    }
}

function Get-ServiceReceiveConnector {
    <#
    .SYNOPSIS
        The receive connectors whose log a type shows: ReceiveProtocol those of the
        Transport service, FrontendReceiveProtocol those of the Front End service. Unread
        are the names of those whose role is not known by name (none, a bare number): they
        may belong here or not.
    #>
    [CmdletBinding()]
    param([array]$Connector = @(), [Parameter(Mandatory)][ValidateSet('ReceiveProtocol', 'FrontendReceiveProtocol')][string]$LogType)

    $role, $kind, $service = if ($LogType -eq 'ReceiveProtocol') { 'HubTransport', 'Transport service receive', 'Transport service' } else { 'FrontendTransport', 'Frontend receive', 'Front End' }
    [PSCustomObject]@{
        Kind       = $kind
        Service    = $service
        Connectors = @($Connector | Where-Object { "$($_.TransportRole)" -match $role })
        Unread     = @($Connector | Where-Object { "$($_.TransportRole)" -notmatch 'HubTransport|FrontendTransport' } | ForEach-Object { "$($_.Name)" })
    }
}

function Get-ProtocolLoggingView {
    <#
    .SYNOPSIS
        Protocol logging of one connector type as Get-TransportLoggingStatus read
        it. Logging and Silent are the names of the connectors that log now and that do
        not. Known is $false when the state could not be read. Receive
        connectors are those of one service (Get-ServiceReceiveConnector).
    .PARAMETER Action
        Enable changes those that do not log, Disable those that do: Connectors.
    #>
    [CmdletBinding()]
    param(
        $Status,
        [Parameter(Mandatory)][ValidateSet('SendProtocol', 'ReceiveProtocol', 'FrontendReceiveProtocol')][string]$LogType,
        [ValidateSet('Enable', 'Disable')][string]$Action
    )

    $kind = if ($LogType -eq 'SendProtocol') { 'Send' } else { 'Receive' }
    $all = @($Status."${kind}Connectors" | Where-Object { $_ })
    $part = if ($kind -eq 'Receive') { Get-ServiceReceiveConnector -Connector $all -LogType $LogType }
    $view = [PSCustomObject]@{
        LogType = $LogType; Kind = $(if ($part) { $part.Kind } else { $kind }); Known = $false; On = 0; Total = 0
        Action = $null; NewState = $false; Connectors = @(); Reason = $null
        Logging = @(); Silent = @()
    }
    if (-not $Status) { $view.Reason = 'logging status has not been read'; return $view }
    if ($Status.ConnectorErrors -and $Status.ConnectorErrors[$kind]) {
        $view.Reason = "$($kind.ToLowerInvariant()) connectors could not be read: $($Status.ConnectorErrors[$kind])"
        return $view
    }
    if ($part) {
        # The list would claim to be complete
        if ($part.Unread.Count -gt 0) { $view.Reason = "the transport role was not read for $($part.Unread -join ', ')"; return $view }
        $all = $part.Connectors
    }
    $on = @($all | Where-Object { "$($_.ProtocolLoggingLevel)" -eq 'Verbose' })
    $view.Known = $true
    $view.On = $on.Count
    $view.Total = $all.Count
    $view.Logging = @($on | ForEach-Object { "$($_.Name)" })
    $view.Silent = @($all | Where-Object { "$($_.ProtocolLoggingLevel)" -ne 'Verbose' } | ForEach-Object { "$($_.Name)" })
    if ($Action) {
        $view.Action = $Action
        $view.NewState = $Action -eq 'Enable'
        $view.Connectors = @(if ($view.NewState) { $view.Silent } else { $view.Logging })
    }
    $view
}

function Format-ProtocolLoggingPrompt {
    <#
    .SYNOPSIS
        Confirmation text of a change of protocol logging (B6): action, server, every
        connector it changes and how, those that stay as they are, the connection. Send
        connectors belong to the organization, not to the connected server, and the text
        says so.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View, [Parameter(Mandatory)][string]$Server)

    $scope = if ($View.Kind -eq 'Send') { 'of the whole organization (send connectors are not per server)' } else { "on $Server" }
    $lines = @("$($View.Action) protocol logging for $($View.Connectors.Count) of $($View.Total) $($View.Kind.ToLowerInvariant()) connector(s) ${scope}?", '')
    $change = if ($View.NewState) { 'None -> Verbose' } else { 'Verbose -> None' }
    # A line each as long as the box fits on a screen
    if (@($View.Connectors).Count -le 20) { foreach ($name in $View.Connectors) { $lines += "${name}: $change" } }
    else { $lines += "${change}: $($View.Connectors -join '; ')" }
    $rest = @(if ($View.NewState) { $View.Logging } else { $View.Silent })
    if ($rest.Count -gt 0) { $lines += '', "Not changed, $(if ($View.NewState) { 'logging already' } else { 'not logging' }): $($rest -join '; ')" }
    if ($View.LogType -eq 'ReceiveProtocol') { $lines += '', 'Frontend connectors are not part of this: see Frontend Receive Protocol.' }
    $lines += '', "Connected to: $Server"
    if ($View.Kind -eq 'Send') { $lines += 'Every server that sends through these connectors is affected.' }
    $lines -join "`r`n"
}

function Set-TransportLogging {
    <#
    .SYNOPSIS
        Enable or disable protocol logging of the connectors the operator confirmed.
    .DESCRIPTION
        Only these are changed, and nothing is when one of them is gone (S3). One that
        cannot be changed does not keep the others from it. Returns Identity (its name),
        Success and Error for each of them.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][ValidateSet('SendProtocol', 'ReceiveProtocol', 'FrontendReceiveProtocol')][string]$LogType,
        [Parameter(Mandatory)][bool]$Enabled,
        [Parameter(Mandatory)][string[]]$Connector
    )

    $level = if ($Enabled) { 'Verbose' } else { 'None' }
    $send = $LogType -eq 'SendProtocol'
    # An error without a text must not pass for none
    $say = { param($e) if ("$e".Trim()) { "$e" } else { 'no reason given' } }
    $found = @()
    $stop = ''
    try {
        $found = @(if ($send) { Get-SendConnector -ErrorAction Stop } else { Get-ReceiveConnector -Server $Server -ErrorAction Stop })
        $where = 'any more'
        if (-not $send) {
            $part = Get-ServiceReceiveConnector -Connector $found -LogType $LogType
            $found = $part.Connectors
            $where = "among the $($part.Service) connectors any more, or its role was not read"
        }
        $gone = @($Connector | Where-Object { @($found | ForEach-Object { "$($_.Name)" }) -notcontains $_ })
        if ($gone.Count -gt 0) { $stop = "connector(s) not found ${where}: $($gone -join '; '); nothing was changed" }
    } catch { $stop = "connectors not read, nothing was changed: $(& $say $_)" }
    if ($stop) {
        foreach ($name in $Connector) { [PSCustomObject]@{ Identity = $name; Success = $false; Error = $stop } }
        return
    }
    foreach ($c in $found | Where-Object { $Connector -contains "$($_.Name)" }) {
        $done = $false
        $cut = $false
        $failure = $null
        try {
            if ($send) { $null = Set-SendConnector -Identity $c.Identity -ProtocolLoggingLevel $level -ErrorAction Stop }
            else { $null = Set-ReceiveConnector -Identity $c.Identity -ProtocolLoggingLevel $level -ErrorAction Stop }
            $done = $true
        } catch { $failure = & $say $_; $cut = Test-ConnectionCut $_ }
        [PSCustomObject]@{ Identity = "$($c.Name)"; Success = $done; Unknown = $cut; Error = $failure }
    }
}

# ------------------------------------------------------------------------------
# Queue Operations
# ------------------------------------------------------------------------------

function Format-ScopeError {
    param([Parameter(Mandatory)][string]$Reason)
    "all but the connected server (the server list was not read: $Reason)"
}

function Get-QueueRead {
    <#
    .SYNOPSIS
        Queues of one, several or the local server, and the servers that did not
        answer. The one reader behind the Dashboard, the Queues tab and the
        Queues report: a caller that shows Queues must also show Errors (R3).
        Get-Queue without -Server only reads the local server, so an "all servers"
        scope must iterate the transport servers and aggregate.
        Throws when servers failed and nothing was read.
        -ScopeError: why the servers of the scope are not known (S4). The read then
        covers the connected server only, and Errors says so.
    .OUTPUTS
        Queues: the queues; Errors: 'server: reason' per server that failed.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [string]$Filter,
        [string]$ScopeError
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
            $failures += "$(if ($srv) { $srv } else { 'local' }): $(Get-FailureReason $_)"
        }
    }

    if ($failures.Count -gt 0 -and $all.Count -eq 0) {
        throw "Failed to get queues: $($failures -join '; ')"
    }
    if ($ScopeError) { $failures += Format-ScopeError $ScopeError }

    [PSCustomObject]@{
        Queues = $all.ToArray()
        Errors = @($failures)
    }
}

function Get-ExchangeQueues {
    <#
    .SYNOPSIS
        Queues only (Get-QueueRead); servers that failed are a non-terminating error.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [string]$Filter
    )

    $read = Get-QueueRead -Server $Server -Filter $Filter
    if ($read.Errors.Count -gt 0) { Write-Error "Some servers failed: $($read.Errors -join '; ')" }
    return $read.Queues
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
        throw "Failed to get messages from queue '$QueueIdentity': $(Get-FailureReason $_)"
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

    $sent = $false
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
        $sent = $true
        Retry-Queue -Identity $QueueIdentity -Confirm:$false -ErrorAction Stop
        # Suspended between the check and Retry-Queue: the retry did nothing (W6)
        # Retry-Queue is done: a check that fails does not undo it
        $after = try { Get-Queue -Identity $QueueIdentity -ErrorAction SilentlyContinue | Select-Object -First 1 } catch {}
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
            Unknown = $sent -and (Test-ConnectionCut $_)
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
    .PARAMETER Queue
        Identity of the queue the messages are in. The text also names the server,
        the queue, the connection and, for Remove, in words whether the senders get
        an NDR.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Verb,
        [array]$Messages = @(),
        [switch]$WithNDR,
        [int]$MaxLines = 10,
        [Parameter(Mandatory)][string]$Queue,
        [string]$ConnectedTo
    )

    $items = @($Messages | Where-Object { $_ })
    $head = "$Verb $($items.Count) message(s)"
    if ($WithNDR) { $head += ' (with NDR)' }
    elseif ($Verb -eq 'Remove') { $head += ' (without NDR)' }
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("${head}?")
    $lines.Add('')
    foreach ($line in Format-QueueTarget -Identity $Queue -ConnectedTo $ConnectedTo) { $lines.Add($line) }
    if ($Verb -eq 'Remove') { $lines.Add($(if ($WithNDR) { 'NDR: yes, the senders are told' } else { 'NDR: no, the senders are not told' })) }
    $lines.Add('')
    foreach ($m in ($items | Select-Object -First $MaxLines)) {
        # A line break in a subject must not add lines that look like those of the question
        $subject = "$($m.Subject)" -replace '\s+', ' '
        if (-not $subject) { $subject = '(no subject)' }
        if ($subject.Length -gt 60) { $subject = $subject.Substring(0, 57) + '...' }
        $lines.Add("$($m.Identity) | $("$($m.FromAddress)" -replace '\s+', ' ') | $subject")
    }
    if ($items.Count -gt $MaxLines) { $lines.Add("... and $($items.Count - $MaxLines) more") }
    $lines -join "`r`n"
}

function Format-QueueTarget {
    # Lines of a question that say where the action goes. The server is the one the queue
    # is on; the window may be connected to another one of the organization.
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Identity, [string]$ConnectedTo)

    "Server: $(($Identity -split '\\')[0])"
    "Queue: $Identity"
    if ($ConnectedTo) { "Connected to: $ConnectedTo" }
}

function Format-QueueActionPrompt {
    <#
    .SYNOPSIS
        Confirmation text for Retry, Suspend or Resume of a queue: server, queue, where
        it delivers to and what the last read said about it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Verb,
        [Parameter(Mandatory)][string]$Identity,
        [string]$NextHop, [string]$Status, [string]$MessageCount, $ReadAt, [string]$ConnectedTo
    )

    $lines = @("$Verb queue '$Identity'?", '') + @(Format-QueueTarget -Identity $Identity -ConnectedTo $ConnectedTo)
    $lines += "Next hop: $NextHop"
    $at = if ($ReadAt -is [datetime]) { " at $($ReadAt.ToString('HH:mm:ss'))" }
    $lines += "At the last read${at}: $Status, $MessageCount message(s)"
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
        [PSCustomObject]@{ Queue = $QueueIdentity; Success = $false; Skipped = $false; Unknown = (Test-ConnectionCut $_); Error = $_.Exception.Message }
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
        [PSCustomObject]@{ Queue = $QueueIdentity; Success = $false; Skipped = $false; Unknown = (Test-ConnectionCut $_); Error = $_.Exception.Message }
    }
}

function Invoke-MessageRetry {
    <#
    .SYNOPSIS
        Resume-Message with a result object per message. Exchange resumes only a
        message in status Suspended, so any other is left alone and reported as
        Skipped (Success = $false) with its Status.
    .DESCRIPTION
        Unsure: Resume-Message was sent without knowing that the message was
        suspended, because its status could not be read or was still PendingSuspend.
        Error then says why.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$MessageIdentities
    )

    $results = foreach ($id in $MessageIdentities) {
        $r = [PSCustomObject]@{ Identity = $id; Success = $false; Skipped = $false; Unsure = $false; Unknown = $false; Status = ''; Error = $null }
        $unread = 'no status returned'
        try { $r.Status = "$((Get-Message -Identity $id -ErrorAction Stop | Select-Object -First 1).Status)" }
        catch { $unread = $_.Exception.Message }
        if ($r.Status -and $r.Status -notin 'Suspended', 'PendingSuspend') {
            $r.Skipped = $true
            $r.Error = "not suspended (status $($r.Status)), left as it was"
        } else {
            try {
                Resume-Message -Identity $id -Confirm:$false -ErrorAction Stop
                $r.Success = $true
                if ($r.Status -ne 'Suspended') {
                    $r.Unsure = $true
                    $r.Error = if ($r.Status) { "status before was $($r.Status)" } else { "status before not read: $unread" }
                }
            }
            catch { $r.Unknown = Test-ConnectionCut $_; $r.Error = $_.Exception.Message }
        }
        $r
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
                Unknown  = Test-ConnectionCut $_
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
                Unknown  = Test-ConnectionCut $_
                Error    = $_.Exception.Message
            }
        }
    }

    return $results
}

# ------------------------------------------------------------------------------
# Message Tracking
# ------------------------------------------------------------------------------

function Get-MessageTrackingRead {
    <#
    .SYNOPSIS
        Message tracking query. Accepts multiple servers: Get-MessageTrackingLog
        only reads one server's logs per call, so an "all servers" scope iterates
        and aggregates. Throws when servers failed and nothing was read.
    .OUTPUTS
        Events: the events, with LoggedBy, the server whose log has the event;
        Errors: 'server: reason' per server that failed; LimitedServers: servers that returned ResultSize events, so more may
        exist (R10); ResultSize: the limit used.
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
        [object]$ResultSize = 1000,
        [string]$ScopeError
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
    $limited = @()

    foreach ($srv in $targets) {
        $before = $all.Count
        $name = if ($srv) { $srv } else { 'local' }
        $by = if ($srv) { $srv } else { Get-DefaultServerName }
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
                              TotalBytes, RecipientCount, RelatedRecipientAddress,
                              @{N='LoggedBy';E={$by}} |
                ForEach-Object { $all.Add($_) }
            if ("$ResultSize" -ne 'Unlimited' -and ($all.Count - $before) -ge [int]"$ResultSize") {
                $limited += $name
            }
        }
        catch {
            $failures += "${name}: $(Get-FailureReason $_)"
        }
    }

    if ($failures.Count -gt 0 -and $all.Count -eq 0) {
        throw "Message tracking query failed: $($failures -join '; ')"
    }

    if ($ScopeError) { $failures += Format-ScopeError $ScopeError }

    $logs = @($all | Sort-Object Timestamp)

    # Get-MessageTrackingLog has no -ConnectorId parameter (Exchange 2013-2019/SE): filter client-side
    if ($ConnectorId) {
        $logs = @($logs | Where-Object { "$($_.ConnectorId)" -like "*$ConnectorId*" })
    }

    [PSCustomObject]@{
        Events         = $logs
        Errors         = @($failures)
        LimitedServers = @($limited)
        ResultSize     = $ResultSize
    }
}

function Trace-ExchangeMessage {
    <#
    .SYNOPSIS
        Events of Get-MessageTrackingRead only; servers that failed are a
        non-terminating error, a reached limit is a warning.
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
        [object]$ResultSize = 1000
    )

    $read = Get-MessageTrackingRead @PSBoundParameters
    if ($read.Errors.Count -gt 0) { Write-Error "Some servers failed: $($read.Errors -join '; ')" }
    $note = Format-TrackingLimitNote -Servers $read.LimitedServers -ResultSize $read.ResultSize
    if ($note) { Write-Warning $note }
    return $read.Events
}

function Format-TrackingLimitNote {
    <#
    .SYNOPSIS
        Text for a tracking read that stopped at its limit (R10), or nothing.
    #>
    [CmdletBinding()]
    param([string[]]$Servers = @(), $ResultSize)

    $names = @($Servers | Where-Object { $_ })
    if ($names.Count -eq 0) { return }
    "LIMIT REACHED: only $ResultSize events were read from $($names -join ', '), more may exist - narrow the period or the filter"
}

function New-TrackingSearchParams {
    <#
    .SYNOPSIS
        Parameters of Get-MessageTrackingRead from the Message Tracking fields.
        Empty fields and EventId 'All' set no filter.
    #>
    [CmdletBinding()]
    param(
        [string]$MessageId, [string]$Sender, [string]$Recipient, [string]$Subject, [string]$EventId,
        [string[]]$Server, [Parameter(Mandatory)][datetime]$Start, [Parameter(Mandatory)][datetime]$End
    )

    $p = @{ Start = $Start; End = $End }
    foreach ($name in 'MessageId', 'Sender', 'Recipient', 'Subject') {
        $value = "$($PSBoundParameters[$name])".Trim()
        if ($value) { $p[$name] = $value }
    }
    if ($EventId -and $EventId -ne 'All') { $p['EventId'] = $EventId }
    $servers = @($Server | Where-Object { $_ })
    if ($servers.Count -gt 0) { $p['Server'] = $servers }
    $p
}

function Get-TrackingEventsForPeriod {
    <#
    .SYNOPSIS
        Every message tracking event of a period (ResultSize Unlimited), per
        server of the scope. The one reader behind Statistics, the Dashboard,
        the Summary report and the CLI summary, so their figures agree (W1).
    .OUTPUTS
        Events: the events; Errors: 'server: reason' per server that failed;
        Complete: $false when a server failed; Counts: Server and Events for each
        server that was read. ServerHostname of an event is not always the server
        that logged it: SEND has the next hop there, AGENTINFO nothing.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [Parameter(Mandatory)][datetime]$Start,
        [datetime]$End,
        [string]$ScopeError
    )

    $targets = @($Server | Where-Object { $_ })
    if ($targets.Count -eq 0) { $targets = @($null) }

    $events = [System.Collections.Generic.List[object]]::new()
    $errors = @()
    $counts = @()
    foreach ($srv in $targets) {
        $before = $events.Count
        $params = @{
            Start       = $Start
            ResultSize  = 'Unlimited'
            ErrorAction = 'Stop'
        }
        if ($PSBoundParameters.ContainsKey('End')) { $params['End'] = $End }
        if ($srv) { $params['Server'] = $srv }
        try {
            foreach ($entry in (Get-MessageTrackingLog @params)) { $events.Add($entry) }
            $counts += [PSCustomObject]@{ Server = $(if ($srv) { $srv } else { Get-DefaultServerName }); Events = $events.Count - $before }
        }
        catch {
            $errors += "$(if ($srv) { $srv } else { 'local' }): $(Get-FailureReason $_)"
        }
    }

    if ($ScopeError) { $errors += Format-ScopeError $ScopeError }

    [PSCustomObject]@{
        Events   = $events.ToArray()
        Errors   = $errors
        Complete = ($errors.Count -eq 0)
        Counts   = @($counts)
    }
}

function Format-TrackingTime {
    # As the Start and End fields of the window show it, in every culture
    param([Parameter(Mandatory)][datetime]$Time)
    $Time.ToString('yyyy-MM-dd HH:mm', [cultureinfo]::InvariantCulture)
}

function ConvertTo-TrackingTime {
    # Time of a Start or End field, nothing when the text is none
    param([string]$Text)
    $time = [datetime]::MinValue
    $formats = [string[]]('yyyy-MM-dd H:mm', 'yyyy-MM-dd H:mm:ss')
    if ([datetime]::TryParseExact($Text.Trim(), $formats, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$time)) {
        # Local, as the clock is: without it a server in another time zone takes the text as its own time
        [datetime]::SpecifyKind($time, 'Local')
    }
}

function Read-TrackingPeriod {
    <#
    .SYNOPSIS
        Period of a search from the text of the Start and End fields.
    .OUTPUTS
        Start, End, and Error with what is wrong with the fields, or empty.
    #>
    [CmdletBinding()]
    param([string]$Start, [string]$End, [bool]$EndFixed, [datetime]$Now = (Get-Date))

    $from = ConvertTo-TrackingTime $Start
    $to = if ($EndFixed) { ConvertTo-TrackingTime $End } else { $Now }
    $wrong = if (-not $from) { 'Start is not a time: write it as 2026-12-31 09:30' }
        elseif (-not $to) { 'End is not a time: write it as 2026-12-31 09:30, or press Now' }
        elseif ($from -ge $to) { 'Start must be before End' }
    [PSCustomObject]@{ Start = $from; End = $to; Error = "$wrong" }
}

function Get-MessageSearchStart {
    <#
    .SYNOPSIS
        Start of a search for one message known from a queue or an error of that time.
        Three days before it: a message is retried for two days by default, and the
        events before the error tell where it came from. Unknown time: 30 days.
    #>
    [CmdletBinding()]
    param($Time, [datetime]$Now = (Get-Date))
    $at = $Time -as [datetime]
    # An empty .NET date is year 1, there is nothing before it
    if ($at -and $at.Year -gt 2000) { $at.AddDays(-3) } else { $Now.AddDays(-30) }
}

function Get-TrackingEndView {
    <#
    .SYNOPSIS
        What the Message Tracking tab shows next to End (W5): whether searches
        run up to now or up to a fixed time the user picked.
    #>
    [CmdletBinding()]
    param([bool]$UserSet)

    if ($UserSet) {
        [PSCustomObject]@{ Fixed = $true; Text = 'End is fixed' }
    } else {
        [PSCustomObject]@{ Fixed = $false; Text = 'End follows clock' }
    }
}

function Split-RecipientList {
    # Recipients come as an array (Get-MessageTrackingLog) or as one '; '-joined
    # string (Trace-ExchangeMessage output)
    param($Value)
    # No pipeline here and in Get-MessageSummary: they run for every event, and
    # Windows PowerShell 5.1 needs a minute per 100,000 events with them (R1)
    if ($null -eq $Value) { return }
    if ($Value -is [string]) { $Value = $Value.Split(';') }
    foreach ($item in $Value) {
        $text = "$item".Trim()
        if ($text) { $text }
    }
}

function Get-RecipientStatusText {
    <#
    .SYNOPSIS
        Readable text of a RecipientStatus value (array per recipient, or text).
        The status itself contains ';', so it is never split. From the
        '[{LED=550 5.1.10 ...};{MSG=};...]' form only the LED part is kept, of every
        recipient when several are joined in one text (equal ones once).
    #>
    param($Value)
    $parts = foreach ($v in @($Value)) {
        $s = "$v".Trim()
        if (-not $s) { continue }
        $led = @([regex]::Matches($s, '\{LED=([^}]+)\}') | ForEach-Object { $_.Groups[1].Value.Trim() } | Select-Object -Unique)
        if ($led.Count -gt 0) { $led -join ' / ' } else { $s }
    }
    @($parts) -join ' / '
}

function Get-ShortServerName {
    # 'EX01.contoso.com' and 'EX01' are one server: SEND logs the FQDN of the next
    # hop, other events the short name. An IP address stays as it is.
    param([string]$Name)
    $n = $Name.Trim().ToLowerInvariant()
    if ($n -match '^[0-9.]+$' -or -not $n.Contains('.')) { return $n }
    $n.Substring(0, $n.IndexOf('.'))
}

function Get-DropReplacedFlag {
    <#
    .SYNOPSIS
        For every recipient of a DROP event: $true when Exchange dropped the
        address only because others took its place ('250 ... Expanded' or
        '... Forwarded'), $false for any other reason.
    #>
    param([Parameter(Mandatory)]$TrackingEvent)

    $codes = [regex]::Matches((@($TrackingEvent.RecipientStatus) -join ' '), '\{LED=([^}]*)')
    $flags = @(foreach ($c in $codes) { $c.Groups[1].Value -match '^250 .*RESOLVER\.(GRP\.Expanded|FWD\.Forwarded)' })
    $count = @(Split-RecipientList $TrackingEvent.Recipients).Count
    # Without one status per recipient only a common answer can be trusted
    if ($flags.Count -ne $count) {
        $all = $flags.Count -gt 0 -and $flags -notcontains $false
        $flags = @(for ($i = 0; $i -lt $count; $i++) { $all })
    }
    $flags
}

function Restore-LostRecipient {
    <#
    .SYNOPSIS
        Replaced addresses that lead nowhere (S2): from them neither a recipient
        nor a closed address (empty group, failed address) can be reached, for
        example a forwarding loop, or a group whose EXPAND is not in the data.
        One address of each such chain is taken out of -Replaced, so it is a
        recipient without an outcome again, and returned.
    #>
    param(
        [Parameter(Mandatory)][hashtable]$Replaced,
        [Parameter(Mandatory)][hashtable]$Targets,
        [Parameter(Mandatory)][hashtable]$Closed,
        # Which address of a loop to prefer, best first
        [string[]]$Prefer = @()
    )

    $good = @{}
    while ($true) {
        do {
            $grew = $false
            foreach ($k in $Replaced.Keys) {
                if ($good.ContainsKey($k)) { continue }
                $ok = $Closed.ContainsKey($k)
                if (-not $ok -and $Targets.ContainsKey($k)) {
                    foreach ($t in $Targets[$k]) {
                        if (-not $Replaced.ContainsKey($t) -or $good.ContainsKey($t)) { $ok = $true; break }
                    }
                }
                if ($ok) { $good[$k] = $true; $grew = $true }
            }
        } while ($grew)

        $lost = @($Replaced.Keys | Where-Object { -not $good.ContainsKey($_) } | Sort-Object)
        if ($lost.Count -eq 0) { return }
        # The end of a chain first: the addresses before it then lead to it
        $pick = $lost | Where-Object { -not $Targets.ContainsKey($_) } | Select-Object -First 1
        if (-not $pick) { $pick = @($Prefer | Where-Object { $lost -contains $_ }) + $lost | Select-Object -First 1 }
        $Replaced.Remove($pick)
        $pick
    }
}

function Get-MessageSummary {
    <#
    .SYNOPSIS
        Fold message tracking events into one object per message.
    .DESCRIPTION
        A message is a MessageId with a RECEIVE event in the data: it was accepted
        by transport inside the window. Events of messages accepted before the
        window are not messages here, nor are NDRs that Exchange generates: their
        MessageId has a DSN event, also when a second server logs a RECEIVE for
        it (R8). NDRs are counted by Get-DeliveryStats separately.
        Per recipient: FAIL or DROP -> Failed (wins), DELIVER, DUPLICATEDELIVER
        or PROCESS -> Delivered, otherwise Pending. SEND only hands the message to
        the next server: it counts as Delivered while nothing later is known (S1).
        A later DEFER makes it Pending again; a later POISONMESSAGE, or DROP
        without recipients, makes it Failed, and a delivery after that (the poison
        queue was released) Delivered.
        DROP, PROCESS, POISONMESSAGE and DEFER without recipients apply to every
        recipient still pending; all but PROCESS also to those that were only
        sent on, except recipients the server of the event never had or has
        already handed to the next hop: that copy is no longer its to lose.
        EXPAND (group -> members), RESOLVE (address as sent -> resolved address)
        and REDIRECT (mailbox -> forwarding address) replace the address named in
        RelatedRecipientAddress with the addresses of the event. Replaced
        addresses are collected first, so the order of the events does not matter
        (R6). Exchange then logs a DROP with '250 ... Expanded' or '... Forwarded'
        for them, which is not a failure; a DROP for any other reason is. A mailbox
        that forwards and keeps a copy has a REDIRECT to itself and stays a
        recipient (R2). When nobody is known behind a replaced address, it stays a
        recipient without an outcome (Restore-LostRecipient, S2).
        Events with neither MessageId nor InternalMessageId are not merged.
        Message Status (owner decision A, T-32): Pending while any recipient
        has no outcome yet; otherwise Delivered when every recipient got it,
        Failed when none did, Partial when some did and some failed. Without any
        recipient it is Delivered only when an EXPAND with no members was logged
        (empty group), otherwise Pending. Size counts once.
    #>
    [CmdletBinding()]
    param(
        [array]$TrackingData = @()
    )

    $replaceEvents = @('EXPAND', 'DUPLICATEEXPAND', 'RESOLVE', 'REDIRECT', 'DUPLICATEREDIRECT')
    $outcomeEvents = @('DELIVER', 'SEND', 'DUPLICATEDELIVER', 'PROCESS', 'FAIL', 'DROP', 'DEFER', 'POISONMESSAGE')
    # Events of one timestamp, which two servers can log: the message is lost after it
    # was sent on, and delivered after it was lost
    $tieOrder = @{ SEND = 1; DROP = 2; POISONMESSAGE = 2; DELIVER = 3; DUPLICATEDELIVER = 3; PROCESS = 3 }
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
        $receives = [System.Collections.Generic.List[object]]::new()
        $isNdr = $false
        $replaced = @{}
        $kept = @{}
        $targets = @{}     # replaced address -> addresses that took its place
        $emptied = @{}     # groups expanded to nobody
        $closed = @{}      # replaced addresses with an end of their own
        $delivered = [ordered]@{}
        $hadBy = @{}       # server -> recipients it accepted or added
        # Usually in order already: the server returns events by time
        $events = $groups[$key]
        for ($i = 1; $i -lt $events.Count; $i++) {
            $gap = [datetime]::Compare([datetime]$events[$i].Timestamp, [datetime]$events[$i - 1].Timestamp)
            if ($gap -lt 0 -or ($gap -eq 0 -and [int]$tieOrder["$($events[$i].EventId)"] -lt [int]$tieOrder["$($events[$i - 1].EventId)"])) {
                $events = @($events | Sort-Object { [datetime]$_.Timestamp }, { [int]$tieOrder["$($_.EventId)"] })
                break
            }
        }
        foreach ($e in $events) {
            $eid = "$($e.EventId)"
            if ($eid -eq 'RECEIVE') { $receives.Add($e) }
            elseif ($eid -eq 'DSN') { $isNdr = $true }
            elseif ($replaceEvents -contains $eid) {
                $related = "$($e.RelatedRecipientAddress)".Trim().ToLowerInvariant()
                if ($related) {
                    $new = @(foreach ($addr in (Split-RecipientList $e.Recipients)) { $addr.ToLowerInvariant() })
                    if ($new -contains $related) { $kept[$related] = $true } else { $replaced[$related] = $true }
                    if ($new.Count -gt 0) { $targets[$related] = @($targets[$related] | Where-Object { $_ }) + $new }
                    elseif ($eid -eq 'EXPAND') { $emptied[$related] = $true; $closed[$related] = $true }
                }
            }
            elseif ($eid -eq 'DROP') {
                $names = @(Split-RecipientList $e.Recipients)
                $flags = @(Get-DropReplacedFlag $e)
                # Also when the EXPAND/REDIRECT itself is on a server that was not read
                $allReplaced = $flags.Count -gt 0 -and $flags -notcontains $false
                for ($i = 0; $i -lt $names.Count; $i++) {
                    $k = $names[$i].ToLowerInvariant()
                    if ($allReplaced) { $replaced[$k] = $true } elseif (-not $flags[$i]) { $closed[$k] = $true }
                }
            }
            elseif ($eid -eq 'FAIL') { foreach ($addr in (Split-RecipientList $e.Recipients)) { $closed[$addr.ToLowerInvariant()] = $true } }
            elseif ($eid -eq 'DELIVER') { foreach ($addr in (Split-RecipientList $e.Recipients)) { $delivered[$addr.ToLowerInvariant()] = $true } }
        }
        if ($receives.Count -eq 0 -or $isNdr) { continue }
        foreach ($k in $kept.Keys) { $replaced.Remove($k) }
        $restored = @()
        if ($replaced.Count -gt 0) {
            $asked = @(foreach ($r in $receives) { foreach ($addr in (Split-RecipientList $r.Recipients)) { $addr.ToLowerInvariant() } })
            $restored = @(Restore-LostRecipient -Replaced $replaced -Targets $targets -Closed $closed -Prefer (@($delivered.Keys) + $asked))
        }

        $state = [ordered]@{}
        foreach ($k in $restored) { $state[$k] = 'Pending' }
        $lostOn = @{}
        $deferredOn = @{}
        $handedOn = @{}    # recipient -> servers that sent it on; $false: got it back since
        $sentTo = @{}      # recipient -> next hop of its last SEND
        $deferred = $false
        $deferredTo = [ordered]@{}
        foreach ($r in $receives) {
            foreach ($addr in (Split-RecipientList $r.Recipients)) {
                $k = $addr.ToLowerInvariant()
                if (-not $state.Contains($k) -and -not $replaced.ContainsKey($k)) { $state[$k] = 'Pending' }
            }
        }
        foreach ($e in $events) {
            $eid = "$($e.EventId)"
            if ($eid -eq 'RECEIVE' -and $handedOn.Count -gt 0) {
                $s = Get-ShortServerName "$($e.ServerHostname)"
                foreach ($addr in (Split-RecipientList $e.Recipients)) {
                    $k = $addr.ToLowerInvariant()
                    if ($handedOn.ContainsKey($k) -and $handedOn[$k][$s]) { $handedOn[$k][$s] = $false }
                }
            }
            if ($outcomeEvents -notcontains $eid -and $replaceEvents -notcontains $eid) { continue }
            $named = $false
            $flags = @()
            if ($eid -eq 'DROP') { $flags = @(Get-DropReplacedFlag $e) }
            $i = -1
            $addrs = @(foreach ($addr in (Split-RecipientList $e.Recipients)) {
                $named = $true
                $i++
                $k = $addr.ToLowerInvariant()
                $wasReplaced = $replaced.ContainsKey($k)
                if ($eid -eq 'DROP') {
                    # 250 Expanded/Forwarded is no outcome of a replaced address, any
                    # other reason is (S2)
                    if (-not $flags[$i] -or (-not $wasReplaced -and $restored -notcontains $k)) { $k }
                    elseif ($state[$k] -eq 'Sent') { $state[$k] = 'Pending' }
                }
                # A real failure of a replaced address still counts
                elseif ($eid -eq 'FAIL' -or -not $wasReplaced) { $k }
            })

            if ($replaceEvents -contains $eid) {
                foreach ($k in $addrs) { if (-not $state.Contains($k)) { $state[$k] = 'Pending' } }
                # Sent on, then replaced there by nobody known: it waits again
                $k = "$($e.RelatedRecipientAddress)".Trim().ToLowerInvariant()
                if ($restored -contains $k) {
                    if ($state[$k] -eq 'Sent') { $state[$k] = 'Pending' }
                    $deferredOn[$k] = Get-ShortServerName "$($e.ServerHostname)"
                }
                continue
            }
            # The server that logged the event: DROP has it in ClientHostname only (lab),
            # DEFER has the next hop in ServerHostname
            $server = ''
            if ($eid -in @('DROP', 'POISONMESSAGE', 'DEFER')) {
                $hosts = @("$($e.ServerHostname)", "$($e.ClientHostname)")
                if ($eid -eq 'DEFER') { $hosts = @($hosts[1], $hosts[0]) }
                $server = Get-ShortServerName $(if ($hosts[0]) { $hosts[0] } else { $hosts[1] })
            }
            if (-not $named -and $eid -eq 'PROCESS') {
                $addrs = @($state.Keys | Where-Object { $state[$_] -eq 'Pending' })
            }
            elseif (-not $named -and $eid -in @('DROP', 'POISONMESSAGE', 'DEFER')) {
                if ($hadBy.Count -eq 0) {
                    foreach ($x in $events) {
                        $isReceive = "$($x.EventId)" -eq 'RECEIVE'
                        if (-not $isReceive -and $replaceEvents -notcontains "$($x.EventId)") { continue }
                        $s = Get-ShortServerName "$($x.ServerHostname)"
                        if (-not $hadBy.ContainsKey($s)) { $hadBy[$s] = @{ Accepted = $false; Names = @{} } }
                        foreach ($addr in (Split-RecipientList $x.Recipients)) {
                            $hadBy[$s].Names[$addr.ToLowerInvariant()] = $true
                            if ($isReceive) { $hadBy[$s].Accepted = $true }
                        }
                    }
                }
                # r1 left for another host, r2 was lost on this server: r1 is not lost
                $had = if ($server -and $hadBy.ContainsKey($server) -and $hadBy[$server].Accepted) { $hadBy[$server].Names } else { $null }
                $addrs = @(foreach ($k in $state.Keys) {
                    if ($server -and $handedOn.ContainsKey($k) -and $handedOn[$k][$server]) { continue }
                    if ($state[$k] -eq 'Pending') { $k }
                    elseif ($state[$k] -eq 'Sent') {
                        # Without a RECEIVE of that server only the next hop tells who had it
                        if ($null -ne $had) { if ($had.ContainsKey($k)) { $k } }
                        elseif (-not $server -or -not $sentTo[$k] -or $sentTo[$k] -eq $server) { $k }
                    }
                })
            }
            $from = ''; $to = ''; $toAddress = $false
            if ($eid -eq 'SEND' -and "$($e.ClientHostname)") {
                $from = Get-ShortServerName "$($e.ClientHostname)"
                $to = Get-ShortServerName "$($e.ServerHostname)"
                # An IP address says nothing about which server it is
                $toAddress = "$($e.ServerHostname)" -match '^[\[\]0-9.]+$|:'
            }
            foreach ($k in $addrs) {
                $now = "$($state[$k])"
                $again = $false
                # Transport hands to the delivery service of its own server with a SEND too (lab)
                if ($from -and $from -ne $to) {
                    if (-not $handedOn.ContainsKey($k)) { $handedOn[$k] = @{} }
                    $again = $handedOn[$k].ContainsKey($from)
                    $handedOn[$k][$from] = $true
                }
                if ($from) { $sentTo[$k] = if ($toAddress) { '' } else { $to } }
                if ($eid -eq 'FAIL' -or ($eid -eq 'DROP' -and $named)) { $state[$k] = 'Failed' }
                elseif ($eid -in @('DROP', 'POISONMESSAGE')) {
                    if ($now -in @('', 'Pending', 'Sent')) { $state[$k] = 'Lost'; $lostOn[$k] = $server }
                }
                elseif ($eid -eq 'DEFER') {
                    $deferred = $true
                    $deferredTo[$k] = $true
                    if ($now -in @('', 'Sent')) { $state[$k] = 'Pending' }
                    # Only the server itself, never the next hop: a retry to that hop is a delivery
                    $deferredOn[$k] = Get-ShortServerName "$($e.ClientHostname)"
                    if ($handedOn.ContainsKey($k) -and $handedOn[$k][$deferredOn[$k]]) { $handedOn[$k][$deferredOn[$k]] = $false }
                }
                elseif ($eid -eq 'SEND') {
                    if ($now -in @('Failed', 'Delivered')) { continue }
                    # The sender logs SEND after the next server has accepted, so that
                    # server may have lost or deferred the message a moment before the SEND
                    $heldBy = if ($now -eq 'Lost') { $lostOn[$k] } elseif ($now -eq 'Pending') { $deferredOn[$k] } else { '' }
                    if ($heldBy -and $from -and $from -ne $heldBy -and ($to -eq $heldBy -or ($toAddress -and -not $again))) { continue }
                    $state[$k] = 'Sent'
                }
                elseif ($now -ne 'Failed') { $state[$k] = 'Delivered' }
            }
        }
        foreach ($k in @($state.Keys)) {
            if ($state[$k] -eq 'Lost') { $state[$k] = 'Failed' } elseif ($state[$k] -eq 'Sent') { $state[$k] = 'Delivered' }
        }

        $rDelivered = 0; $rFailed = 0
        foreach ($v in $state.Values) {
            if ($v -eq 'Delivered') { $rDelivered++ } elseif ($v -eq 'Failed') { $rFailed++ }
        }
        $rPending = $state.Count - $rDelivered - $rFailed
        # No recipient at all: finished only for an empty group
        $status = if ($rPending -gt 0 -or ($state.Count -eq 0 -and $emptied.Count -eq 0)) { 'Pending' }
                  elseif ($rFailed -eq 0) { 'Delivered' }
                  elseif ($rDelivered -eq 0) { 'Failed' }
                  else { 'Partial' }
        $bytes = [long]0
        foreach ($r in $receives) {
            $size = [long]("0$($r.TotalBytes)" -replace '[^0-9]', '')
            if ($size -gt $bytes) { $bytes = $size }
        }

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
        -Messages takes the Get-MessageSummary result of the same events when the
        caller already has it (R1).
    #>
    [CmdletBinding()]
    param(
        [array]$TrackingData = @(),
        [array]$Messages
    )

    if (-not $PSBoundParameters.ContainsKey('Messages')) { $Messages = @(Get-MessageSummary -TrackingData $TrackingData) }
    $ndrIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $TrackingData) { if ($e -and "$($e.EventId)" -eq 'DSN') { [void]$ndrIds.Add("$($e.MessageId)") } }
    Get-DeliveryStatsFromSummary -Messages $Messages -NDR $ndrIds.Count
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
    $failures = [System.Collections.Generic.List[PSObject]]::new()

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
                              TotalBytes, RecipientCount,
                              @{N='LoggedBy';E={$srv}}

            $logs = @($logs)
            foreach ($entry in $logs) {
                $allResults.Add($entry)
            }
            if ($logs.Count -ge $ResultSize) {
                $failures.Add((New-TraceNote -EventId 'QUERY_LIMIT' -Server $srv -MessageId $MessageId -Text "the first $ResultSize events"))
            }
        }
        catch {
            $failures.Add((New-TraceNote -EventId 'QUERY_ERROR' -Server $srv -MessageId $MessageId -Text $_.Exception.Message))
        }
    }

    # One event may come from two servers. Recipients and connector belong to the key: a
    # message for two people that fails for both has two events of the same time
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    $unique = @(foreach ($entry in $allResults) {
        $key = @("$(([datetime]$entry.Timestamp).Ticks)", $entry.ServerHostname, $entry.EventId, $entry.Source, $entry.ConnectorId, $entry.InternalMessageId, $entry.Recipients) -join '|'
        if ($seen.Add($key)) { $entry }
    })

    # Servers that did not answer go last
    return @(Sort-ByTime $unique) + @($failures)
}

function New-TraceNote {
    # What a server did not tell, with the columns of an event: a table takes them from the first row
    param([string]$EventId, [string]$Server, [string]$MessageId, [string]$Text)
    [PSCustomObject]@{
        Timestamp      = $null
        ClientIp       = $null; ClientHostname = $null; ServerIp = $null
        ServerHostname = $Server
        ConnectorId    = $null
        Source         = 'CrossServerTrace'
        EventId        = $EventId
        InternalMessageId = $null; MessageId = $MessageId; Recipients = $null
        Sender         = $null; ReturnPath = $null; Directionality = $null
        Subject        = $null; TotalBytes = $null; RecipientCount = $null
        LoggedBy       = $Server
        SourceContext  = $Text
    }
}

function Sort-ByTime {
    # Events of the same second stay in the order they came: Sort-Object alone may turn them round
    param([array]$Events = @())
    $at = 0
    $Events | ForEach-Object { [PSCustomObject]@{ Time = $_.Timestamp; At = $at++; Event = $_ } } | Sort-Object Time, At | ForEach-Object { $_.Event }
}

function Get-RecentErrorRead {
    <#
    .SYNOPSIS
        FAIL/DEFER/DSN tracking events, and the servers that did not answer (B4).
        Accepts multiple servers because Get-MessageTrackingLog only reads one
        server's logs per call. Throws when servers failed and nothing was read.
    .OUTPUTS
        Events, Errors, LimitedServers, ResultSize as Get-MessageTrackingRead.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [int]$HoursBack = 24,
        [int]$ResultSize = 1000,
        [string]$ScopeError
    )

    $since = (Get-Date).AddHours(-$HoursBack)
    $allResults = [System.Collections.Generic.List[PSObject]]::new()
    $failures = @()
    $limited = @()

    $targets = @($Server | Where-Object { $_ })
    if ($targets.Count -eq 0) { $targets = @($null) }

    foreach ($srv in $targets) {
        $name = if ($srv) { $srv } else { 'local' }
        foreach ($eventType in @('FAIL', 'DEFER', 'DSN')) {
            try {
                $params = @{
                    EventId     = $eventType
                    Start       = $since
                    ResultSize  = $ResultSize
                    ErrorAction = 'Stop'
                }
                if ($srv) { $params['Server'] = $srv }

                $logs = @(Get-MessageTrackingLog @params |
                    Select-Object Timestamp, ClientIp, ClientHostname, OriginalClientIp,
                                  ServerHostname, ConnectorId, Source, EventId,
                                  MessageId, Sender,
                                  @{N='Recipients';E={($_.Recipients -join '; ')}},
                                  @{N='RecipientStatus';E={($_.RecipientStatus -join '; ')}},
                                  MessageSubject, SourceContext, TotalBytes)

                foreach ($entry in $logs) {
                    $allResults.Add($entry)
                }
                if ($logs.Count -ge $ResultSize) { $limited += "$name ($eventType)" }
            }
            catch {
                # The other event types of this server would fail the same way
                $failures += "${name}: $(Get-FailureReason $_)"
                break
            }
        }
    }

    if ($failures.Count -gt 0 -and $allResults.Count -eq 0) {
        throw "Failed to get recent errors: $($failures -join '; ')"
    }
    if ($ScopeError) { $failures += Format-ScopeError $ScopeError }

    [PSCustomObject]@{
        Events         = @($allResults | Sort-Object Timestamp -Descending)
        Errors         = @($failures)
        LimitedServers = @($limited)
        ResultSize     = $ResultSize
    }
}

function Get-RecentErrors {
    <#
    .SYNOPSIS
        Events of Get-RecentErrorRead only; servers that failed are a
        non-terminating error.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [int]$HoursBack = 24,
        [int]$ResultSize = 1000
    )

    $read = Get-RecentErrorRead -Server $Server -HoursBack $HoursBack -ResultSize $ResultSize
    if ($read.Errors.Count -gt 0) { Write-Error "Some servers failed: $($read.Errors -join '; ')" }
    return $read.Events
}

function Get-ErrorSummaryView {
    <#
    .SYNOPSIS
        Head of the Recent Errors table: Counts, and Missing from them. Warn is
        $true when something is.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Read)

    $count = { param($id) @($Read.Events | Where-Object { "$($_.EventId)" -eq $id }).Count }
    $counts = "FAIL: $(& $count 'FAIL') | DEFER: $(& $count 'DEFER') | DSN: $(& $count 'DSN')"
    $missing = @()
    if (@($Read.Errors).Count -gt 0) { $missing += "INCOMPLETE, not read: $(@($Read.Errors) -join '; ')" }
    $note = Format-TrackingLimitNote -Servers $Read.LimitedServers -ResultSize $Read.ResultSize
    if ($note) { $missing += $note }
    [PSCustomObject]@{ Warn = $missing.Count -gt 0; Counts = $counts; Missing = $missing -join ' | ' }
}

# ------------------------------------------------------------------------------
# Header Parsing
# ------------------------------------------------------------------------------

function Get-HopDelayLevel {
    <#
    .SYNOPSIS
        Highlight level of a hop delay: High over 5 s, Medium over 1 s, else Low.
        Takes a TimeSpan or its text as the hops grid holds it ('00:05:00', B7).
    #>
    [CmdletBinding()]
    param($Delay)

    $span = [TimeSpan]::Zero
    if ($Delay -is [TimeSpan]) { $span = $Delay }
    elseif (-not [TimeSpan]::TryParse("$Delay", [System.Globalization.CultureInfo]::InvariantCulture, [ref]$span)) { return 'Low' }
    if ($span.TotalSeconds -gt 5) { 'High' } elseif ($span.TotalSeconds -gt 1) { 'Medium' } else { 'Low' }
}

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
            # The protocol may have several words. Comments go first, they nest: Postfix has
            # '(using TLSv1.3 with cipher ... (256/256 bits))' before its own 'with'
            $bare = $rec
            if ($bare.Contains('(')) {
                # In one pass: a header may be long, and the window waits for it
                $text = New-Object System.Text.StringBuilder
                $open = New-Object System.Collections.Generic.Stack[int]
                foreach ($m in [regex]::Matches($rec, '[()]|[^()]+')) {
                    if ($m.Value -eq ')' -and $open.Count -gt 0) { $text.Length = $open.Pop(); [void]$text.Append(' '); continue }
                    if ($m.Value -eq '(') { $open.Push($text.Length) }
                    [void]$text.Append($m.Value)
                }
                $bare = $text.ToString()
            }
            if ($bare -match '(?:^|\s)with\s+([^\s;()]+(?:\s+(?!(?:id|for|via|tls|from|by)\s)[^\s;()]+)*)') {
                $hop['With'] = $Matches[1] -replace '\s+', ' '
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

function Get-LogDisplayName {
    # Path below the folder that was read: the same file name may be in several subfolders
    param([System.IO.FileInfo]$File, [string]$LogPath)
    $root = (Get-Item $LogPath).FullName.TrimEnd('\', '/')
    if ($File.FullName.Length -gt $root.Length + 1 -and $File.FullName.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) {
        return $File.FullName.Substring($root.Length + 1)
    }
    $File.Name
}

function New-LogReadInfo {
    <#
    .SYNOPSIS
        Table a log parser notes in what its rows cover: Found (files of the folder),
        Files (those of them the file limit left), Read, Fields (names of all #Fields
        lines), NoFields (files whose rows have no such line before them and are left
        out), StoppedIn (file in which the row limit was reached), PatternError.
    #>
    [CmdletBinding()]
    param()
    @{ Found = 0; Files = 0; Read = 0; Fields = @(); NoFields = @(); StoppedIn = ''; PatternError = '' }
}

function Add-LogReadInfo {
    # Count the files of a folder on their way to a log parser
    param([hashtable]$Info, [Parameter(ValueFromPipeline)]$File)
    process {
        if ($Info) { $Info.Found++ }
        $File
    }
}

function Get-PathAttribute {
    # Unlike Test-Path, which says no to every failure, this one throws the reason
    param([Parameter(Mandatory)][string]$Path)
    [System.IO.File]::GetAttributes($Path)
}

function Assert-LogPath {
    <#
    .SYNOPSIS
        Throws when there is nothing to read at the path. A share is asked first: a server
        that does not answer is another reason than a folder that is not there, and so is
        one that refuses. Of a path with a wildcard the folder before it is asked.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogPath)

    $server = if ($LogPath -match '^[\\/]{2}(?![?.][\\/])([^\\/]+)') { $Matches[1] }
    if (-not $server -and (Test-Path $LogPath -ErrorAction SilentlyContinue)) { return }

    $folder = if ($LogPath -match '^(.*?)[\\/][^\\/]*[*?]') { $Matches[1] } else { $LogPath }
    $why = $null
    try { $null = Get-PathAttribute -Path $folder } catch { $why = $_.Exception.GetBaseException() }
    # Not its children: they are 'no such file' and 'no such folder'
    $code = if ($why -and $why.GetType() -eq [System.IO.IOException]) { $why.HResult -band 0xFFFF }
    # Windows errors: no such computer, network name gone, timeout, no network, refused, unreachable, aborted
    if ($server -and $code -in 51, 53, 59, 64, 121, 1203, 1222, 1225, 1231, 1232, 1236, 1256) { throw "no connection to the server ${server}: $($why.Message)" }
    if ($server -and (Test-Path $LogPath -ErrorAction SilentlyContinue)) { return }
    # 67 no such share, 123 and 161 not a path
    if ($why -is [System.UnauthorizedAccessException] -or ($code -and $code -notin 67, 123, 161)) { throw "Log path cannot be read: ${LogPath}: $($why.Message)" }
    throw "Log path not found: $LogPath"
}

function Assert-LogFileRead {
    # An empty table must not stand for logs nobody could open
    param([array]$Files, [System.Collections.ArrayList]$Unread)
    if ($null -eq $Unread -or $Unread.Count -lt $Files.Count) { return }
    throw "none of the $($Files.Count) log file(s) could be read, first $($Unread[0].File): $($Unread[0].Reason)"
}

function ConvertFrom-LogLines {
    <#
    .SYNOPSIS
        Rows of the lines of one protocol log, into Results. The one parser of the files that
        are loaded and of the lines Follow adds, so that a filter means the same for both.
    .PARAMETER FieldNames
        Of the #Fields line, when that was read before these lines.
    .PARAMETER Filter
        Plain text, no wildcards.
    .PARAMETER MaxRows
        Stop when Results has so many rows; 0 is no limit.
    .OUTPUTS
        FieldNames: those of the last line; Stopped: whether MaxRows was reached.
    #>
    [CmdletBinding()]
    param(
        $Lines, [Parameter(Mandatory)][string]$FileName, [string]$Shown, [string]$Filter, [string[]]$FieldNames,
        [int]$MaxRows = 0, [hashtable]$Info, [Parameter(Mandatory)][AllowEmptyCollection()][System.Collections.Generic.List[PSObject]]$Results
    )

    foreach ($line in $lines) {
        # Skip empty lines
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        # Parse #Fields header
        if ($line -match '^#Fields:\s*(.+)$') {
            $FieldNames = @(($Matches[1] -split ',') | ForEach-Object { $_.Trim() })
            if ($Info) { $Info.Fields = @($Info.Fields) + $FieldNames | Where-Object { $_ } | Select-Object -Unique }
            continue
        }

        # Skip other comment lines
        if ($line.StartsWith('#')) { continue }

        if ($null -eq $FieldNames) {
            # Its rows are left out; once per file
            if ($Info -and $Info.NoFields[-1] -ne $Shown) { $Info.NoFields += $Shown }
            continue
        }

        # Most lines do not match: said before the costly split. A quoted line is not
        # decided here, its values differ from its text
        if ($Filter -and -not $line.Contains('"') -and $line.IndexOf($Filter, [StringComparison]::OrdinalIgnoreCase) -lt 0 -and
            $FileName.IndexOf($Filter, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }

        $values = Split-LogLine -Line $line
        $entry = [ordered]@{
            _SourceFile = $FileName
        }
        for ($i = 0; $i -lt $FieldNames.Count; $i++) {
            # An empty name ('a,,b') cannot be a property; its value is left out
            if (-not $FieldNames[$i]) { continue }
            $val = if ($i -lt $values.Count) { $values[$i].Trim() } else { $null }
            $entry[$FieldNames[$i]] = $val
        }

        $obj = [PSCustomObject]$entry

        if ($Filter) {
            $matchFound = $false
            foreach ($prop in $obj.PSObject.Properties) {
                if (-not $prop.Value) { continue }
                if ($prop.Value.ToString().IndexOf($Filter, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                    $matchFound = $true
                    break
                }
            }
            if (-not $matchFound) { continue }
        }

        if ($MaxRows -gt 0 -and $Results.Count -ge $MaxRows) {
            if ($Info) { $Info.StoppedIn = $Shown }
            return @{ FieldNames = $FieldNames; Stopped = $true }
        }
        $Results.Add($obj)
    }
    @{ FieldNames = $FieldNames; Stopped = $false }
}

function Parse-SmtpProtocolLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$LogPath,

        # Plain text, no wildcards
        [string]$Filter,

        [int]$MaxFiles = 50,

        # Files that could not be read go here (File, Reason) instead of the error
        # stream; when none could be read the call throws
        [System.Collections.ArrayList]$Unread,

        # Stop after so many rows; 0 is no limit
        [int]$MaxRows = 0,

        # Of New-LogReadInfo: is told what the rows cover
        [hashtable]$Info
    )

    try {
        Assert-LogPath -LogPath $LogPath

        $files = @(
            if ((Get-Item $LogPath).PSIsContainer) {
                # No \* here: with it PowerShell 5.1 leaves out the subfolders
                Get-ChildItem -Path $LogPath -Include '*.log','*.LOG','*.csv' -File -Recurse -ErrorAction Stop |
                    Add-LogReadInfo -Info $Info |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First $MaxFiles
            } else {
                Get-Item $LogPath -ErrorAction Stop
            }
        )
        if ($files.Count -eq 0) {
            throw "No log files found in '$LogPath' (searched recursively)"
        }
        if ($Info) { $Info.Files = $files.Count }

        $results = [System.Collections.Generic.List[PSObject]]::new()

        foreach ($file in $files) {
            $lines = $null
            try { $lines = Read-LogLines -Path $file.FullName }
            catch {
                # Active log may be exclusively locked
                if ($null -eq $Unread) { Write-Error "Cannot read '$($file.FullName)': $($_.Exception.Message)" }
                else { [void]$Unread.Add([PSCustomObject]@{ File = (Get-LogDisplayName -File $file -LogPath $LogPath); Reason = $_.Exception.GetBaseException().Message }) }
                continue
            }
            $shown = ''
            if ($Info) { $Info.Read++; $shown = Get-LogDisplayName -File $file -LogPath $LogPath }

            $read = ConvertFrom-LogLines -Lines $lines -FileName $file.Name -Shown $shown -Filter $Filter -MaxRows $MaxRows -Info $Info -Results $results
            if ($read.Stopped) { break }
        }

        Assert-LogFileRead -Files $files -Unread $Unread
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

        [int]$MaxFiles = 50,

        # Files that could not be read go here (File, Reason) instead of the error
        # stream; when none could be read the call throws
        [System.Collections.ArrayList]$Unread,

        # Stop after so many rows; 0 is no limit
        [int]$MaxRows = 0,

        # Of New-LogReadInfo: is told what the rows cover
        [hashtable]$Info
    )

    try {
        Assert-LogPath -LogPath $LogPath

        # Pattern is treated as regex; fall back to literal match if it does not compile.
        # Compiled + case-insensitive: interpreting -match per line is far slower on big logs
        $rxOptions = [System.Text.RegularExpressions.RegexOptions]::Compiled -bor
                     [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        $rx = try { [regex]::new($Pattern, $rxOptions) }
              catch {
                  if ($Info) { $Info.PatternError = $_.Exception.GetBaseException().Message }
                  [regex]::new([regex]::Escape($Pattern), $rxOptions)
              }

        $files = @(
            if ((Get-Item $LogPath).PSIsContainer) {
                # No \* here: with it PowerShell 5.1 leaves out the subfolders
                Get-ChildItem -Path $LogPath -Include '*.log','*.LOG','*.csv' -File -Recurse -ErrorAction Stop |
                    Add-LogReadInfo -Info $Info |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First $MaxFiles
            } else {
                Get-Item $LogPath -ErrorAction Stop
            }
        )
        if ($files.Count -eq 0) {
            throw "No log files found in '$LogPath' (searched recursively)"
        }
        if ($Info) { $Info.Files = $files.Count }

        $results = [System.Collections.Generic.List[PSObject]]::new()

        :files foreach ($file in $files) {
            $lines = $null
            try { $lines = Read-LogLines -Path $file.FullName }
            catch {
                if ($null -eq $Unread) { Write-Error "Cannot read '$($file.FullName)': $($_.Exception.Message)" }
                else { [void]$Unread.Add([PSCustomObject]@{ File = (Get-LogDisplayName -File $file -LogPath $LogPath); Reason = $_.Exception.GetBaseException().Message }) }
                continue
            }
            if ($Info) { $Info.Read++ }
            for ($i = 0; $i -lt $lines.Count; $i++) {
                if ($rx.IsMatch($lines[$i])) {
                    if ($MaxRows -gt 0 -and $results.Count -ge $MaxRows) {
                        if ($Info) { $Info.StoppedIn = Get-LogDisplayName -File $file -LogPath $LogPath }
                        break files
                    }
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

        Assert-LogFileRead -Files $files -Unread $Unread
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

        [int]$MaxFiles = 50,

        # Files that could not be read go here (File, Reason) instead of the error
        # stream; when none could be read the call throws
        [System.Collections.ArrayList]$Unread,

        # Stop after so many rows; 0 is no limit
        [int]$MaxRows = 0,

        # Of New-LogReadInfo: is told what the rows cover
        [hashtable]$Info
    )

    try {
        Assert-LogPath -LogPath $LogPath

        $files = @(
            if ((Get-Item $LogPath).PSIsContainer) {
                # No \* here: with it PowerShell 5.1 leaves out the subfolders
                Get-ChildItem -Path $LogPath -Include '*.log','*.LOG','*.csv' -File -Recurse -ErrorAction Stop |
                    Add-LogReadInfo -Info $Info |
                    Sort-Object LastWriteTime -Descending |
                    Select-Object -First $MaxFiles
            } else {
                Get-Item $LogPath -ErrorAction Stop
            }
        )
        if ($files.Count -eq 0) {
            throw "No log files found in '$LogPath' (searched recursively)"
        }
        if ($Info) { $Info.Files = $files.Count }

        $results = [System.Collections.Generic.List[PSObject]]::new()

        :files foreach ($file in $files) {
            $fieldNames = $null

            $lines = $null
            try { $lines = Read-LogLines -Path $file.FullName }
            catch {
                if ($null -eq $Unread) { Write-Error "Cannot read '$($file.FullName)': $($_.Exception.Message)" }
                else { [void]$Unread.Add([PSCustomObject]@{ File = (Get-LogDisplayName -File $file -LogPath $LogPath); Reason = $_.Exception.GetBaseException().Message }) }
                continue
            }
            if ($Info) { $Info.Read++; $shown = Get-LogDisplayName -File $file -LogPath $LogPath }

            foreach ($line in $lines) {
                if ([string]::IsNullOrWhiteSpace($line)) { continue }

                if ($line -match '^#Fields:\s*(.+)$') {
                    $fieldNames = @(($Matches[1] -split ',') | ForEach-Object { $_.Trim() })
                    if ($Info) { $Info.Fields = @($Info.Fields) + $fieldNames | Where-Object { $_ } | Select-Object -Unique }
                    continue
                }

                if ($line.StartsWith('#')) { continue }
                if ($null -eq $fieldNames) {
                    # Its rows are left out; once per file
                    if ($Info -and $Info.NoFields[-1] -ne $shown) { $Info.NoFields += $shown }
                    continue
                }

                $values = Split-LogLine -Line $line
                $entry = [ordered]@{
                    _SourceFile = $file.Name
                }
                for ($i = 0; $i -lt $fieldNames.Count; $i++) {
                    # An empty name ('a,,b') cannot be a property; its value is left out
                    if (-not $fieldNames[$i]) { continue }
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

                if ($MaxRows -gt 0 -and $results.Count -ge $MaxRows) {
                    if ($Info) { $Info.StoppedIn = $shown }
                    break files
                }
                $results.Add($obj)
            }
        }

        Assert-LogFileRead -Files $files -Unread $Unread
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

        [string[]]$Server,

        [string]$ScopeError,

        # Gets a line for every part of the report that could not be read
        [System.Collections.IList]$Failures
    )

    $sb = [System.Text.StringBuilder]::new()
    $now = @{ Section = 'SERVERS' }

    # Per-server cmdlets iterate these targets; a single $null means "local"
    $serverTargets = @($Server | Where-Object { $_ })
    $singleServer  = if ($serverTargets.Count -eq 1) { $serverTargets[0] } else { $null }
    $trackTargets  = if ($serverTargets.Count -gt 0) { $serverTargets } else { @($null) }

    # -- Helper: section separator --
    $sep = { param($title)
        $now.Section = $title
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine(('=' * 80))
        [void]$sb.AppendLine("  $title")
        [void]$sb.AppendLine(('=' * 80))
    }

    # -- Helper: a part that could not be read --
    $fail = { param($text)
        [void]$sb.AppendLine($text)
        if ($null -ne $Failures) { [void]$Failures.Add("$($now.Section): $("$text".Trim())") }
    }

    # -- Queues --
    $buildQueues = {
        & $sep 'QUEUE STATUS'
        try {
            $read = Get-QueueRead -Server $Server
            $queues = @($read.Queues)
            if ($read.Errors.Count -gt 0) { & $fail "  INCOMPLETE, servers not read: $($read.Errors -join '; ')" }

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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
            & $fail "  ERROR getting agents: $(Get-FailureReason $_)"
        }

        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Recent Agent Log Entries (last 100):')
        $now.Section = 'AGENT LOG'
        try {
            # Get-AgentLog has no -Server parameter (Exchange 2013-2019/SE); it reads the session server's logs
            $agentLogs = Get-AgentLog -ErrorAction Stop | Select-Object -Last 100
            foreach ($entry in $agentLogs) {
                [void]$sb.AppendLine("  $($entry.Timestamp) | $($entry.Agent) | $($entry.Event) | $($entry.Action) | $($entry.SmtpResponse)")
            }
        }
        catch {
            # Asked without a location, so an argument error is the folder of the server that
            # does not exist: no agent has ever logged. An ordinary mailbox server has none
            if ($null -ne $Failures -and $_.FullyQualifiedErrorId -match 'Cmdlet-ArgumentException\].*GetAgentLog') { [void]$sb.AppendLine('  (none: this server has no agent log)') }
            else { & $fail "  ERROR getting agent logs: $(Get-FailureReason $_)" }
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
        }

        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Recent DSN Events (last 24h):')
        $now.Section = 'DSN EVENTS'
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
                    & $fail "  ($srv ERROR: $(Get-FailureReason $_))"
                }
            }
            if ($dsnCount -eq 0) {
                [void]$sb.AppendLine('  (none)')
            }
        }
        catch {
            & $fail "  ERROR: $(Get-FailureReason $_)"
        }
    }

    # -- Summary --
    $buildSummary = {
        & $sep 'DELIVERY SUMMARY (last 24 hours)'
        try {
            $read = Get-TrackingEventsForPeriod -Server $Server -Start (Get-Date).AddHours(-24)
            foreach ($e in $read.Errors) { & $fail "  (INCOMPLETE, not read: $e)" }
            $allLogs = [System.Collections.Generic.List[PSObject]]::new()
            foreach ($entry in @($read.Events)) { $allLogs.Add($entry) }

            $eventCounts = $allLogs | Group-Object EventId | Sort-Object Count -Descending
            [void]$sb.AppendLine('Event Counts:')
            foreach ($ec in $eventCounts) {
                [void]$sb.AppendLine("  $($ec.Name): $($ec.Count)")
            }

            # Folding the events is the expensive part: once for the figures and the senders (R1)
            $messages = @(Get-MessageSummary -TrackingData $allLogs.ToArray())
            $ds = Get-DeliveryStats -TrackingData $allLogs.ToArray() -Messages $messages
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

            # By the server whose log has the event
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('By Server:')
            foreach ($s in $read.Counts) {
                [void]$sb.AppendLine("  $($s.Server): $($s.Events) events")
            }

            # Top 20 senders, messages as in the statistics table By Sender
            $topSenders = Get-SenderStatistics -Messages $messages |
                Sort-Object @{ E = { $_.Messages }; Descending = $true }, @{ E = { $_.Sender } } |
                Select-Object -First 20

            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Top 20 Senders:')
            foreach ($ts in $topSenders) {
                [void]$sb.AppendLine("  $($ts.Messages) msg  $($ts.Sender)")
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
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
                # Over a remote session this is an object, not a string
                [void]$sb.AppendLine("$diag")
                if ($null -ne $Failures -and -not "$diag".Trim()) { [void]$Failures.Add("$($now.Section): ${srvName}: no diagnostics came back") }
                # For a server that is not reached the cmdlet answers with an error in the text and raises none
                if ($null -ne $Failures -and "$diag" -match '^\s*<Diagnostics>\s*<error>([^<]*)') {
                    $why = $Matches[1].Trim()
                    if ("$diag" -match '<message>\s*([^\r\n<]+)') { $why = "$why, $($Matches[1].Trim())" }
                    [void]$Failures.Add("$($now.Section): ${srvName}: $why")
                }
            }
            catch {
                & $fail "  ERROR getting diagnostics ($srvName): $(Get-FailureReason $_)"
            }
        }

        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('Queue Database Paths:')
        $now.Section = 'QUEUE DATABASE PATHS'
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
            & $fail "  ERROR: $(Get-FailureReason $_)"
        }
    }

    # -- Build the requested report --
    [void]$sb.AppendLine("Exchange Transport Report: $ReportType")
    [void]$sb.AppendLine("Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    if ($serverTargets.Count -gt 0) { [void]$sb.AppendLine("Servers: $($serverTargets -join ', ')") }
    if ($ScopeError) { & $fail "INCOMPLETE, not read: $(Format-ScopeError $ScopeError)" }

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
    <#
    .SYNOPSIS
        What the Dashboard shows: queues, delivery figures of 1 hour and 24 hours,
        connectors. A part that could not be read has its error and no figures.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,

        [string]$ScopeError
    )

    $generated = Get-Date
    $scopeLabel = if (@($Server | Where-Object { $_ }).Count -gt 0) { ($Server -join ', ') } else { 'local server' }

    # Alerts are built from this read, not from a cache
    $queueData = @()
    # Stays empty when the queues were not read
    $queueSummary = $null
    $queueError = $null
    $queueIncomplete = $null
    try {
        $read = Get-QueueRead -Server $Server -ScopeError $ScopeError
        $queueData = @($read.Queues)
        if ($read.Errors.Count -gt 0) { $queueIncomplete = $read.Errors -join '; ' }
        $queueSummary = [PSCustomObject]@{
            Queues   = $queueData.Count
            Messages = ($queueData | Measure-Object -Property MessageCount -Sum).Sum
            ByStatus = @(foreach ($g in $queueData | Group-Object Status) {
                [PSCustomObject]@{ Status = "$($g.Name)"; Queues = $g.Count; Messages = ($g.Group | Measure-Object -Property MessageCount -Sum).Sum }
            })
        }
    }
    catch { $queueError = "$_" }

    # A hashtable, so that the alerts can evaluate thresholds
    $readStats = { param($hours)
        try {
            $read = Get-TrackingEventsForPeriod -Server $Server -Start (Get-Date).AddHours(-$hours) -ScopeError $ScopeError
            # No figures at all: say so, so alerts are not built from an empty read (W2)
            if (@($read.Events).Count -eq 0 -and -not $read.Complete) { return @{ Error = ($read.Errors -join '; ') } }

            # Messages by status, rate over recipients (N6, T-32)
            $ds = Get-DeliveryStats -TrackingData $read.Events
            # Figures of the servers that answered only: alerts must say so
            if (-not $read.Complete) { $ds['Incomplete'] = ($read.Errors -join '; ') }
            return $ds
        }
        catch { return @{ Error = "$_" } }
    }

    $stats1 = & $readStats 1
    $stats24 = & $readStats 24

    # No numbers for connectors that were not read: 0 would read as 'none exist'
    $sendInfo = @{ Total = $null; Enabled = $null; Disabled = $null; Error = $null }
    $receiveInfo = $sendInfo.Clone()
    try {
        # @(): a single connector comes back as a scalar without .Count (B11)
        $sendConn = @(Get-SendConnector -ErrorAction Stop)
        $enabledSend = @($sendConn | Where-Object { $_.Enabled }).Count
        $sendInfo = @{ Total = $sendConn.Count; Enabled = $enabledSend; Disabled = $sendConn.Count - $enabledSend; Error = $null }
    }
    catch { $sendInfo.Error = Get-FailureReason $_ }

    try {
        # Receive connectors live in AD: without -Server the cmdlet returns them org-wide,
        # which is exactly what an all-servers scope needs
        $rcvParams = @{ ErrorAction = 'Stop' }
        $srvList = @($Server | Where-Object { $_ })
        if ($srvList.Count -eq 1) { $rcvParams['Server'] = $srvList[0] }
        $rcvConn = @(Get-ReceiveConnector @rcvParams)
        $enabledRcv = @($rcvConn | Where-Object { $_.Enabled }).Count
        $receiveInfo = @{ Total = $rcvConn.Count; Enabled = $enabledRcv; Disabled = $rcvConn.Count - $enabledRcv; Error = $null }
    }
    catch { $receiveInfo.Error = Get-FailureReason $_ }

    return [PSCustomObject]@{
        Generated     = $generated
        Scope         = $scopeLabel
        DeliveryStats = $stats24
        DeliveryStats1h = $stats1
        SendConnectors  = [PSCustomObject]$sendInfo
        ReceiveConnectors = [PSCustomObject]$receiveInfo
        QueueData     = $queueData
        QueueSummary  = $queueSummary
        QueueError    = $queueError
        QueueIncomplete = $queueIncomplete
    }
}

# ------------------------------------------------------------------------------
# Export
# ------------------------------------------------------------------------------

function Protect-CsvText {
    <#
    .SYNOPSIS
        Rows for a CSV file: a text that begins with = + - @, a tab or a carriage return gets
        an apostrophe before it, or Excel takes it for a formula, and the sender of a mail
        writes its subject. Numbers and dates stay, and so do the rows that were handed over.
    #>
    [CmdletBinding()]
    param($Data)

    $marks = "=+-@`t`r"
    # A look at each value of 50000 rows takes Windows PowerShell 5.1 over 10 seconds. The
    # text of a row, '@{name=value; name=value}', says at once which of them to look at
    $named = New-Object regex '(?:^@\{|; )([^=;]+)=[=+\-@\t\r]'
    $plain = $null
    foreach ($item in $Data) {
        if ($null -eq $item) { continue }
        # A CSV has the columns of the first row
        if ($null -eq $plain) { $plain = @($item.PSObject.Properties | Where-Object { $_.Name -match '[=;]' }).Count -eq 0 }
        $custom = $item -is [System.Management.Automation.PSCustomObject]
        # An object may have a text of its own
        $said = if ($plain -and $custom) { "$item" } else { '' }
        if ($said.StartsWith('@{')) {
            $m = $named.Match($said)
            if (-not $m.Success) { $item; continue }
            $names = while ($m.Success) { $m.Groups[1].Value; $m = $m.NextMatch() }
        }
        else { $names = foreach ($p in $item.PSObject.Properties) { $p.Name } }
        $row = $null
        foreach ($name in $names) {
            $v = $item.$name
            if ($null -eq $v -or ($v -is [ValueType] -and $v -isnot [char])) { continue }
            # As Export-Csv writes it: a list only when PowerShell has wrapped it
            $text = if ($v -is [psobject]) { "$v" } else { $v.ToString() }
            if (-not $text -or $marks.IndexOf($text[0]) -lt 0) { continue }
            if (-not $row) { $row = if ($custom) { $item.PSObject.Copy() } else { $item | Select-Object * } }
            $row.$name = "'$text"
        }
        if ($row) { $row } else { $item }
    }
}

function Export-CsvFile {
    # The only way to a CSV file, for the window and for the command line
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data, [Parameter(Mandatory)][string]$Path)
    Protect-CsvText -Data $Data | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
}

function Export-ResultsToFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object]$Data,

        [Parameter(Mandatory)]
        [string]$FilePath,

        [Parameter(Mandatory)]
        [ValidateSet('CSV','JSON')]
        [string]$Format,

        # Only these, in this order
        [string[]]$Columns = @()
    )

    if ($Columns.Count -gt 0) { $Data = @($Data | Select-Object -Property $Columns) }
    try {
        $dir = Split-Path -Path $FilePath -Parent
        if ($dir -and -not (Test-Path -LiteralPath $dir)) {
            $null = New-Item -Path $dir -ItemType Directory -Force -ErrorAction Stop
        }

        switch ($Format) {
            'CSV' {
                Export-CsvFile -Data $Data -Path $FilePath
            }
            'JSON' {
                $Data | ConvertTo-Json -Depth 10 -ErrorAction Stop |
                    Set-Content -LiteralPath $FilePath -Encoding UTF8 -ErrorAction Stop
            }
        }

        return [PSCustomObject]@{
            FilePath = (Resolve-Path -LiteralPath $FilePath).Path
            Format   = $Format
            Records  = @($Data).Count
            Size     = (Get-Item -LiteralPath $FilePath).Length
            Success  = $true
        }
    }
    catch {
        throw "Failed to export results to '$FilePath' as ${Format}: $_"
    }
}
