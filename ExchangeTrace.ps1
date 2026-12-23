<#
.SYNOPSIS
    ExchangeTrace - console utility for Exchange message tracing.
.DESCRIPTION
    Parses email headers (Received, X-MS-Exchange-*), searches transport logs,
    builds the message route across servers, generates reports.
.NOTES
    Version: 0.11.1
    Without the Exchange Management Shell, -Server opens a Kerberos session to
    http://<Server>/PowerShell/ and closes it at the end.
    Exit code: 0 - done (also when nothing was found), 1 - an error.
.EXAMPLE
    .\ExchangeTrace.ps1 -HeaderFile .\header.txt
    .\ExchangeTrace.ps1 -MessageId "<abc@domain.com>" -Server exchange01
    .\ExchangeTrace.ps1 -Sender user@domain.com -StartDate "2026-03-01" -Server exchange01
    .\ExchangeTrace.ps1 -Recipient user@domain.com -Server exchange01.domain.com
    .\ExchangeTrace.ps1 -TransportLogPath "\\exchange01\TransportLogs" -SearchPattern "user@domain.com"
    .\ExchangeTrace.ps1 -Report Full -Server exchange01
#>

#Requires -Version 5.1

[CmdletBinding(DefaultParameterSetName = 'Header')]
param(
    [Parameter(ParameterSetName = 'Header')]
    [string]$HeaderFile,

    [Parameter(ParameterSetName = 'Header')]
    [string]$HeaderText,

    # Mandatory, so -Sender/-Recipient alone resolve to the Search set (D4)
    [Parameter(ParameterSetName = 'Track', Mandatory)]
    [string]$MessageId,

    [Parameter(ParameterSetName = 'Track')]
    [Parameter(ParameterSetName = 'Search')]
    [string]$Sender,

    [Parameter(ParameterSetName = 'Track')]
    [Parameter(ParameterSetName = 'Search')]
    [string]$Recipient,

    [Parameter(ParameterSetName = 'Track')]
    [Parameter(ParameterSetName = 'Search')]
    [Parameter(ParameterSetName = 'Report')]
    [string]$Server,

    [Parameter(ParameterSetName = 'Track')]
    [Parameter(ParameterSetName = 'Search')]
    [datetime]$StartDate = (Get-Date).AddDays(-1),

    [Parameter(ParameterSetName = 'Track')]
    [Parameter(ParameterSetName = 'Search')]
    [datetime]$EndDate = (Get-Date),

    [Parameter(ParameterSetName = 'LogSearch')]
    [string]$TransportLogPath,

    [Parameter(ParameterSetName = 'LogSearch')]
    [string]$SearchPattern,

    [Parameter(ParameterSetName = 'Report', Mandatory)]
    [ValidateSet('Full', 'Queues', 'Connectors', 'AgentLog', 'RoutingTable', 'DSN', 'Summary')]
    [string]$Report,

    [string]$OutputFile,

    [ValidateSet('Table', 'List', 'CSV', 'JSON')]
    [string]$OutputFormat = 'Table'
)

# Shared function library: Parse-EmailHeaders, Trace-ExchangeMessage,
# Search-TransportLogs, log parsers and export helpers.
# Unblock first: ZIP downloads carry the Mark-of-the-Web which blocks dot-sourcing under RemoteSigned.
try {
    Get-ChildItem -Path $PSScriptRoot -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
} catch {}
try {
    . (Join-Path $PSScriptRoot 'lib\Core.ps1')
} catch {
    Write-Error ("Failed to load lib\Core.ps1: $_`n" +
        "If the files were downloaded from the internet, run: Get-ChildItem -Recurse -Filter *.ps1 | Unblock-File")
    exit 1
}

function Format-HeaderTrace {
    <#
    .SYNOPSIS
        Pretty-prints the message route.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $ParsedHeaders
    )

    Write-Host "`n===============================================================" -ForegroundColor Cyan
    Write-Host "  EMAIL TRACE REPORT" -ForegroundColor Cyan
    Write-Host "===============================================================" -ForegroundColor Cyan

    Write-Host "`n  Message-ID : $($ParsedHeaders.MessageId)" -ForegroundColor White
    Write-Host "  From       : $($ParsedHeaders.From)"
    Write-Host "  To         : $($ParsedHeaders.To)"
    Write-Host "  Subject    : $($ParsedHeaders.Subject)"
    Write-Host "  Date       : $($ParsedHeaders.Date)"

    # Authentication
    Write-Host "`n-- Authentication ---------------------------------------------" -ForegroundColor Yellow
    $spfColor = if ($ParsedHeaders.SPF -eq 'pass') { 'Green' } else { 'Red' }
    $dkimColor = if ($ParsedHeaders.DKIM -eq 'pass') { 'Green' } else { 'Red' }
    $dmarcColor = if ($ParsedHeaders.DMARC -eq 'pass') { 'Green' } else { 'Red' }
    Write-Host "  SPF   : $(if ($ParsedHeaders.SPF) { $ParsedHeaders.SPF } else { 'N/A' })" -ForegroundColor $spfColor
    Write-Host "  DKIM  : $(if ($ParsedHeaders.DKIM) { $ParsedHeaders.DKIM } else { 'N/A' })" -ForegroundColor $dkimColor
    Write-Host "  DMARC : $(if ($ParsedHeaders.DMARC) { $ParsedHeaders.DMARC } else { 'N/A' })" -ForegroundColor $dmarcColor

    # Route
    $hopList = @($ParsedHeaders.Hops)
    $totalSec = 0
    $dtHops = @($hopList | Where-Object { $_.Timestamp -is [datetime] })
    if ($dtHops.Count -ge 2) {
        $totalSec = [math]::Round(($dtHops[-1].Timestamp - $dtHops[0].Timestamp).TotalSeconds, 2)
    }
    Write-Host "`n-- Route ($($hopList.Count) hops, total: ${totalSec}s) --" -ForegroundColor Yellow
    $hopNum = 0
    foreach ($hop in $hopList) {
        $hopNum++
        $delayStr = ''
        if ($hop.Delay -is [TimeSpan] -and $hop.Delay.TotalSeconds -gt 0) {
            $delaySec = [math]::Round($hop.Delay.TotalSeconds, 2)
            $delayColor = if ($delaySec -gt 5) { 'Red' } elseif ($delaySec -gt 1) { 'Yellow' } else { 'Green' }
            $delayStr = " [+${delaySec}s]"
        }

        Write-Host "  [$hopNum] " -NoNewline -ForegroundColor DarkGray
        Write-Host "$(if ($hop.From) { $hop.From } else { '?' })" -NoNewline -ForegroundColor White
        Write-Host " -> " -NoNewline -ForegroundColor DarkGray
        Write-Host "$(if ($hop.By) { $hop.By } else { '?' })" -NoNewline -ForegroundColor Green
        Write-Host " ($(if ($hop.With) { $hop.With } else { '?' }))" -NoNewline -ForegroundColor DarkGray
        if ($delayStr) {
            Write-Host $delayStr -ForegroundColor $delayColor
        } else {
            Write-Host ''
        }
        if ($hop.Timestamp -is [datetime]) {
            Write-Host "       $($hop.Timestamp.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor DarkGray
        }
    }

    # X-Headers
    if ($ParsedHeaders.XHeaders.Count -gt 0) {
        Write-Host "`n-- Exchange X-Headers -----------------------------------------" -ForegroundColor Yellow
        foreach ($key in ($ParsedHeaders.XHeaders.Keys | Sort-Object)) {
            Write-Host "  $key : $($ParsedHeaders.XHeaders[$key])" -ForegroundColor Gray
        }
    }

    Write-Host "`n===============================================================`n" -ForegroundColor Cyan
}

# --- Message Trace Formatting ------------------------------------------------

function Format-MessageTrace {
    <#
    .SYNOPSIS
        Pretty-prints a message trace.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $TrackingResults
    )

    if ($TrackingResults.Count -eq 0) {
        Write-Host "No tracking results found." -ForegroundColor Yellow
        return
    }

    Write-Host "`n===============================================================" -ForegroundColor Cyan
    Write-Host "  MESSAGE TRACKING TRACE ($($TrackingResults.Count) events)" -ForegroundColor Cyan
    Write-Host "===============================================================" -ForegroundColor Cyan

    $first = $TrackingResults[0]
    Write-Host "  Subject    : $($first.Subject)"
    Write-Host "  Message-ID : $($first.MessageId)"
    Write-Host "  Sender     : $($first.Sender)"
    Write-Host ""

    foreach ($event in $TrackingResults) {
        $eventColor = switch ($event.EventId) {
            'RECEIVE'   { 'Green' }
            'SEND'      { 'Cyan' }
            'DELIVER'   { 'Green' }
            'FAIL'      { 'Red' }
            'DSN'       { 'Red' }
            'DEFER'     { 'Yellow' }
            'EXPAND'    { 'DarkCyan' }
            'REDIRECT'  { 'Magenta' }
            'RESOLVE'   { 'DarkGray' }
            'SUBMIT'    { 'White' }
            default     { 'Gray' }
        }

        $ts = $event.Timestamp.ToString('HH:mm:ss.fff')
        Write-Host "  $ts " -NoNewline -ForegroundColor DarkGray
        Write-Host "$($event.EventId.PadRight(12))" -NoNewline -ForegroundColor $eventColor
        Write-Host "$($event.Source.PadRight(10))" -NoNewline -ForegroundColor Gray
        # The server whose log has the event; for SEND ServerHostname is the next hop
        Write-Host "$($event.LoggedBy)" -NoNewline -ForegroundColor White
        if ($event.ServerHostname -and (Get-ShortServerName $event.ServerHostname) -ne (Get-ShortServerName $event.LoggedBy)) {
            Write-Host " (ServerHostname $($event.ServerHostname))" -NoNewline -ForegroundColor Gray
        }
        if ($event.ConnectorId) {
            Write-Host " [$($event.ConnectorId)]" -NoNewline -ForegroundColor DarkGray
        }
        Write-Host ''
        if ($event.Recipients) {
            Write-Host "             -> $($event.Recipients)" -ForegroundColor DarkCyan
        }
        if ($event.EventId -in @('FAIL', 'DSN', 'DEFER')) {
            $reason = Get-RecipientStatusText $event.RecipientStatus
            if ($reason) { Write-Host "             ! $reason" -ForegroundColor Red }
        }
    }

    Write-Host "`n===============================================================`n" -ForegroundColor Cyan
}

# --- Transport Reports -------------------------------------------------------

function Get-TransportReport {
    <#
    .SYNOPSIS
        Generates reports on the Exchange transport subsystem.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateSet('Full', 'Queues', 'Connectors', 'AgentLog', 'RoutingTable', 'DSN', 'Summary')]
        [string]$ReportType,

        [string]$Server
    )

    $serverParam = @{}
    if ($Server) { $serverParam['Server'] = $Server }

    $report = [ordered]@{}

    # -- Queue Status --
    if ($ReportType -in @('Full', 'Queues', 'Summary')) {
        Write-Host "`n-- Queue Status -----------------------------------------------" -ForegroundColor Yellow
        try {
            # @(): a single queue comes back as a scalar without .Count (N11)
            $queues = @(Get-Queue @serverParam -ErrorAction Stop)
            $report['Queues'] = $queues

            $queueSummary = $queues | Group-Object Status | Select-Object Name, Count
            Write-Host "  Total queues: $($queues.Count)"
            foreach ($g in $queueSummary) {
                $color = if ($g.Name -eq 'Ready') { 'Green' } elseif ($g.Name -eq 'Retry') { 'Red' } else { 'Yellow' }
                Write-Host "    $($g.Name): $($g.Count)" -ForegroundColor $color
            }

            $totalMessages = ($queues | Measure-Object -Property MessageCount -Sum).Sum
            Write-Host "  Total messages in queues: $totalMessages"

            $retryQueues = $queues | Where-Object { $_.Status -eq 'Retry' }
            if ($retryQueues) {
                Write-Host "`n  Retry queues:" -ForegroundColor Red
                foreach ($q in $retryQueues) {
                    Write-Host "    $($q.Identity) - $($q.MessageCount) msgs - $($q.LastError)" -ForegroundColor Red
                }
            }
        }
        catch {
            Write-Warning "  Cannot get queues: $_"
            $script:ReportFailures++
        }
    }

    # -- Send/Receive Connectors --
    if ($ReportType -in @('Full', 'Connectors')) {
        Write-Host "`n-- Send Connectors --------------------------------------------" -ForegroundColor Yellow
        try {
            $sendConn = Get-SendConnector -ErrorAction Stop
            $report['SendConnectors'] = $sendConn
            foreach ($c in $sendConn) {
                $state = if ($c.Enabled) { '[ON]' } else { '[OFF]' }
                $stateColor = if ($c.Enabled) { 'Green' } else { 'Red' }
                Write-Host "  $state " -NoNewline -ForegroundColor $stateColor
                Write-Host "$($c.Name) -> $($c.AddressSpaces -join ', ')" -ForegroundColor White
                Write-Host "         SmartHosts: $($c.SmartHosts -join ', ')" -ForegroundColor DarkGray
            }
        }
        catch {
            Write-Warning "  Cannot get send connectors: $_"
            $script:ReportFailures++
        }

        Write-Host "`n-- Receive Connectors -----------------------------------------" -ForegroundColor Yellow
        try {
            $recvConn = Get-ReceiveConnector @serverParam -ErrorAction Stop
            $report['ReceiveConnectors'] = $recvConn
            foreach ($c in $recvConn) {
                $state = if ($c.Enabled) { '[ON]' } else { '[OFF]' }
                $stateColor = if ($c.Enabled) { 'Green' } else { 'Red' }
                Write-Host "  $state " -NoNewline -ForegroundColor $stateColor
                Write-Host "$($c.Name) - $($c.Bindings -join ', ')" -ForegroundColor White
                Write-Host "         Auth: $($c.AuthMechanism)" -ForegroundColor DarkGray
            }
        }
        catch {
            Write-Warning "  Cannot get receive connectors: $_"
            $script:ReportFailures++
        }
    }

    # -- Transport Agent Log --
    if ($ReportType -in @('Full', 'AgentLog')) {
        Write-Host "`n-- Transport Agent Log (last 50) ------------------------------" -ForegroundColor Yellow
        try {
            # Get-AgentLog has no -Server parameter (Exchange 2013-2019/SE)
            $agentLog = Get-AgentLog -ErrorAction Stop |
                Select-Object -Last 50 Timestamp, SessionId, IPAddress, MessageId, P1FromAddress, P2FromAddresses, Agent, Event, Action, SmtpResponse
            $report['AgentLog'] = $agentLog

            foreach ($entry in $agentLog) {
                $actionColor = if ($entry.Action -eq 'RejectMessage') { 'Red' } elseif ($entry.Action -eq 'AcceptMessage') { 'Green' } else { 'Yellow' }
                Write-Host "  $($entry.Timestamp.ToString('HH:mm:ss')) $($entry.Agent.PadRight(30)) " -NoNewline -ForegroundColor DarkGray
                Write-Host "$($entry.Action)" -ForegroundColor $actionColor
            }
        }
        catch {
            # No AgentLog folder: no transport agent has logged on this server yet
            # (anti-spam agents not installed). Nothing to report, not a failure.
            if ("$_" -match 'does not exist' -and "$_" -match 'Location') {
                Write-Host "  No transport agent log on this server: $_" -ForegroundColor DarkGray
            } else {
                Write-Warning "  Cannot get agent log: $_"
                $script:ReportFailures++
            }
        }
    }

    # -- Routing Table --
    if ($ReportType -in @('Full', 'RoutingTable')) {
        Write-Host "`n-- Transport Config and Service (RoutingTable) ----------------" -ForegroundColor Yellow
        try {
            $config = Get-TransportConfig -ErrorAction Stop
            $report['TransportConfig'] = $config
            Write-Host "  Max receive size      : $($config.MaxReceiveSize)"
            Write-Host "  Max send size         : $($config.MaxSendSize)"
            Write-Host "  Max recipients        : $($config.MaxRecipientEnvelopeLimit)"
            Write-Host "  Shadow redundancy     : $($config.ShadowRedundancyEnabled)"
            Write-Host "  Safety net hold time  : $($config.SafetyNetHoldTime)"

            # Get-TransportService takes the server as -Identity, it has no -Server (D6)
            $tsParams = @{ ErrorAction = 'Stop' }
            if ($Server) { $tsParams['Identity'] = $Server }
            $transportServers = @(Get-TransportService @tsParams)
            $report['TransportService'] = $transportServers
            foreach ($transportServer in $transportServers) {
                Write-Host "`n  Transport Service $($transportServer.Name):"
                Write-Host "    Message tracking   : $($transportServer.MessageTrackingLogEnabled)"
                Write-Host "    Log path           : $($transportServer.MessageTrackingLogPath)"
                Write-Host "    Connectivity log   : $($transportServer.ConnectivityLogPath)"
                Write-Host "    Send protocol log  : $($transportServer.SendProtocolLogPath)"
                Write-Host "    Recv protocol log  : $($transportServer.ReceiveProtocolLogPath)"
            }
        }
        catch {
            Write-Warning "  Cannot get transport config: $_"
            $script:ReportFailures++
        }
    }

    # -- DSN (Delivery Status Notifications) --
    if ($ReportType -in @('Full', 'DSN')) {
        Write-Host "`n-- DSN Configuration ------------------------------------------" -ForegroundColor Yellow
        try {
            $config = Get-TransportConfig -ErrorAction Stop
            Write-Host "  Generate copy of DSN to : $($config.GenerateCopyOfDSNFor -join ', ')"
            Write-Host "  External DSN language   : $($config.ExternalDsnLanguageDetectionEnabled)"
            Write-Host "  Internal DSN language   : $($config.InternalDsnLanguageDetectionEnabled)"
            Write-Host "  External postmaster     : $($config.ExternalPostmasterAddress)"

            # Recent DSN/NDR from tracking
            Write-Host "`n  Recent DSN events (last 24h):" -ForegroundColor Yellow
            $dsnParams = @{
                EventId    = 'DSN'
                Start      = (Get-Date).AddDays(-1)
                End        = Get-Date
                ResultSize = 50
            }
            if ($Server) { $dsnParams['Server'] = $Server }
            $dsnEvents = @(Get-MessageTrackingLog @dsnParams -ErrorAction Stop)
            $report['DSNEvents'] = $dsnEvents

            if ($dsnEvents.Count -eq 0) {
                Write-Host "    No DSN events in the last 24h" -ForegroundColor Green
            }
            else {
                foreach ($dsn in $dsnEvents) {
                    Write-Host "    $($dsn.Timestamp.ToString('MM-dd HH:mm')) $($dsn.Sender) -> $($dsn.Recipients -join ', ')" -ForegroundColor Red
                    # A DSN event carries the NDR subject; RecipientStatus is empty for it (N10)
                    foreach ($detail in (Get-DsnEventDetail -TrackingEvent $dsn)) {
                        Write-Host "      $detail" -ForegroundColor DarkRed
                    }
                }
            }
        }
        catch {
            Write-Warning "  Cannot get DSN config: $_"
            $script:ReportFailures++
        }
    }

    # -- Summary --
    if ($ReportType -eq 'Summary') {
        Write-Host "`n-- Delivery Summary (last 24h) --------------------------------" -ForegroundColor Yellow
        try {
            # Same reader as the GUI Dashboard, Summary report and Statistics (W1)
            $read = Get-TrackingEventsForPeriod -Server $Server -Start (Get-Date).AddDays(-1)
            if (-not $read.Complete) { throw ($read.Errors -join '; ') }
            $allEvents = @($read.Events)

            $summary = $allEvents | Group-Object EventId | Select-Object Name, Count | Sort-Object Count -Descending
            $report['Summary'] = $summary

            foreach ($s in $summary) {
                $color = switch ($s.Name) {
                    'DELIVER' { 'Green' }
                    'FAIL'    { 'Red' }
                    'DEFER'   { 'Yellow' }
                    'DSN'     { 'Red' }
                    default   { 'White' }
                }
                Write-Host "    $($s.Name.PadRight(15)) $($s.Count)" -ForegroundColor $color
            }

            # Same figures as the GUI Dashboard, Summary report and Statistics (N6, T-32)
            $ds = Get-DeliveryStats -TrackingData $allEvents
            $report['DeliveryStats'] = $ds
            Write-Host "`n    Messages: $($ds.Messages) accepted, $($ds.Delivered) delivered, $($ds.Partial) partial, $($ds.Failed) failed, $($ds.Pending) pending, $($ds.Deferred) deferred, $($ds.NDR) NDR sent"
            Write-Host "    Recipients: $($ds.Recipients) ($($ds.RecipientsDelivered) delivered, $($ds.RecipientsFailed) failed, $($ds.RecipientsPending) pending)"
            $rateColor = if ($null -eq $ds.DeliveryRate) { 'Gray' } elseif ($ds.DeliveryRate -ge 95) { 'Green' } elseif ($ds.DeliveryRate -ge 80) { 'Yellow' } else { 'Red' }
            Write-Host "    Delivery rate: $(Format-DeliveryRate -Stats $ds)" -ForegroundColor $rateColor

            # The reason is in RecipientStatus, as in the GUI Summary report (N10)
            $recentFails = @($allEvents | Where-Object { "$($_.EventId)" -in @('FAIL', 'DEFER') } |
                Sort-Object Timestamp -Descending | Select-Object -First 20)
            if ($recentFails.Count -gt 0) {
                Write-Host "`n    Recent failures/defers:" -ForegroundColor Yellow
                foreach ($f in $recentFails) {
                    Write-Host "    $(Format-FailureLine -TrackingEvent $f)" -ForegroundColor Red
                }
            }
        }
        catch {
            Write-Warning "  Cannot get tracking summary: $_"
            $script:ReportFailures++
        }
    }

    Write-Host ""
    return $report
}

# --- Output Helpers ----------------------------------------------------------

function Export-Results {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $Data,
        [Parameter(Mandatory)]
        [string]$FilePath,
        [string]$Format = 'CSV'
    )

    # Nothing to write: say so instead of reporting a file that is not there (D12)
    $items = @($Data | Where-Object { $null -ne $_ })
    if ($items.Count -eq 0) {
        Write-Host "No results, nothing exported to: $FilePath" -ForegroundColor Yellow
        return
    }
    switch ($Format) {
        'CSV'  { $items | Export-Csv -Path $FilePath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop }
        'JSON' { ConvertTo-Json -InputObject $items -Depth 5 | Set-Content -Path $FilePath -Encoding UTF8 -ErrorAction Stop }
        default { $items | Out-File -FilePath $FilePath -Encoding UTF8 -ErrorAction Stop }
    }
    if (-not (Test-Path -LiteralPath $FilePath)) { throw "Export failed: $FilePath was not written" }
    Write-Host "Results exported to: $FilePath ($($items.Count) record(s))" -ForegroundColor Green
}

# --- Main Entry Point --------------------------------------------------------

# 0 = done (also when nothing was found), 1 = error (D12, N12)
$script:ExitCode = 0
$script:ReportFailures = 0

function Invoke-TrackSearch {
    param([hashtable]$TraceParams)
    $read = Get-MessageTrackingRead @TraceParams
    $results = @($read.Events)
    if ($read.Errors.Count -gt 0) {
        Write-Error -Message "Some servers failed: $($read.Errors -join '; ')" -ErrorAction Continue
        $script:ExitCode = 1
    }
    Format-MessageTrace -TrackingResults $results
    # Not an error: the events shown are right, there may be more of them (R10)
    $note = Format-TrackingLimitNote -Servers $read.LimitedServers -ResultSize $read.ResultSize
    if ($note) { Write-Host $note -ForegroundColor Yellow }
    if ($OutputFile) {
        Export-Results -Data $results -FilePath $OutputFile -Format $OutputFormat
    }
}

try {
    switch ($PSCmdlet.ParameterSetName) {

        'Header' {
            # Parse email headers
            $rawHeaders = $null
            if ($HeaderFile) {
                if (-not (Test-Path $HeaderFile)) {
                    throw "Header file not found: $HeaderFile"
                }
                $rawHeaders = Get-Content -Path $HeaderFile -Raw
            }
            elseif ($HeaderText) {
                $rawHeaders = $HeaderText
            }
            else {
                Write-Host "Paste email headers below (end with empty line):" -ForegroundColor Cyan
                $lines = @()
                while ($true) {
                    $line = Read-Host
                    if ([string]::IsNullOrEmpty($line)) { break }
                    $lines += $line
                }
                $rawHeaders = $lines -join "`n"
            }

            if ($rawHeaders) {
                $parsed = Parse-EmailHeaders -RawHeaders $rawHeaders
                Format-HeaderTrace -ParsedHeaders $parsed

                if ($OutputFile) {
                    Export-Results -Data $parsed.Hops -FilePath $OutputFile -Format $OutputFormat
                }
            }
        }

        'Track' {
            Invoke-WithExchangeSession -Server $Server -ScriptBlock {
                $traceParams = @{ Start = $StartDate; End = $EndDate; MessageId = $MessageId }
                if ($Sender)    { $traceParams['Sender'] = $Sender }
                if ($Recipient) { $traceParams['Recipient'] = $Recipient }
                if ($Server)    { $traceParams['Server'] = $Server }
                Invoke-TrackSearch -TraceParams $traceParams
            }
        }

        'Search' {
            if (-not $Sender -and -not $Recipient) {
                throw 'Search needs -Sender and/or -Recipient (or -MessageId for a trace).'
            }
            Invoke-WithExchangeSession -Server $Server -ScriptBlock {
                $traceParams = @{ Start = $StartDate; End = $EndDate }
                if ($Sender)    { $traceParams['Sender'] = $Sender }
                if ($Recipient) { $traceParams['Recipient'] = $Recipient }
                if ($Server)    { $traceParams['Server'] = $Server }
                Invoke-TrackSearch -TraceParams $traceParams
            }
        }

        'LogSearch' {
            # Raw transport log search (pattern is matched literally)
            if (-not $TransportLogPath -or -not $SearchPattern) {
                throw 'Both -TransportLogPath and -SearchPattern are required.'
            }

            Write-Host "Searching logs in '$TransportLogPath' for '$SearchPattern'..." -ForegroundColor Cyan
            $found = @(Search-TransportLogs -LogPath $TransportLogPath -Pattern ([regex]::Escape($SearchPattern)))
            Write-Host "Found $($found.Count) match(es)" -ForegroundColor Green

            foreach ($m in $found) {
                Write-Host "`n-- $($m.File):$($m.LineNumber) --" -ForegroundColor Yellow
                Write-Host $m.Context
            }
            if ($OutputFile) {
                Export-Results -Data $found -FilePath $OutputFile -Format $OutputFormat
            }
        }

        'Report' {
            Invoke-WithExchangeSession -Server $Server -ScriptBlock {
                $reportData = Get-TransportReport -ReportType $Report -Server $Server
                if ($script:ReportFailures -gt 0) {
                    Write-Host "Report finished with $($script:ReportFailures) failed section(s)" -ForegroundColor Red
                    $script:ExitCode = 1
                }
                if ($OutputFile) {
                    if ($reportData -and $reportData.Count -gt 0) {
                        $reportData | ConvertTo-Json -Depth 5 | Set-Content -Path $OutputFile -Encoding UTF8 -ErrorAction Stop
                        Write-Host "Report exported to: $OutputFile" -ForegroundColor Green
                    } else {
                        Write-Host "No report data, nothing exported to: $OutputFile" -ForegroundColor Yellow
                    }
                }
            }
        }
    }
}
catch {
    Write-Error -Message "$_" -ErrorAction Continue
    $script:ExitCode = 1
}

exit $script:ExitCode
