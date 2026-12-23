# Monitoring.ps1 - Monitoring, settings, caching, and logging functions for ExchangeRetry
# Dot-source this file from the main script.

# GetFolderPath resolves to %APPDATA% on Windows and works on non-Windows test hosts
$script:AppDataPath = Join-Path ([System.Environment]::GetFolderPath('ApplicationData')) 'ExchangeRetry'

$script:Cache = @{}

#region Settings Persistence

function Get-DefaultSettings {
    # Get-AppSettings drops every key that is not here
    [CmdletBinding()]
    param()

    @{
        LastServer         = ''
        LastScope           = 'All'
        WindowWidth         = 1200
        WindowHeight        = 800
        # Of the WPF window, WPF units. Left and Top stay empty until it was closed once
        WpfWindow           = @{
            Left      = $null
            Top       = $null
            Width     = 1680
            Height    = 1000
            Maximized = $false
        }
        # Queues tab of the WPF window: part of the queues in the height of the queues and
        # messages, height of the errors against both, whether the errors are open
        WpfQueues           = @{
            QueuesShare = 0.5
            ErrorsRatio = 0.5
            ErrorsShown = $true
        }
        SplitterPositions   = @{
            Main   = 300
            Detail = 400
        }
        RefreshIntervalSec  = 30
        AlertThresholds     = @{
            MaxQueueDepth   = 100
            MinDeliveryRate = 95
            MaxRetryQueues  = 0
        }
        AlertSoundEnabled   = $true
        Theme               = 'Light'
        RecentServers       = @()
    }
}

function Initialize-AppData {
    [CmdletBinding()]
    param()

    try {
        if (-not (Test-Path $script:AppDataPath)) {
            $null = New-Item -Path $script:AppDataPath -ItemType Directory -Force
        }

        $settingsFile = Join-Path $script:AppDataPath 'settings.json'
        if (-not (Test-Path $settingsFile)) {
            Get-DefaultSettings | ConvertTo-Json -Depth 5 | Set-Content -Path $settingsFile -Encoding UTF8
        }

        $logFile = Join-Path $script:AppDataPath 'operator-log.csv'
        if (-not (Test-Path $logFile)) {
            [PSCustomObject]@{
                Timestamp = $null
                User      = $null
                Action    = $null
                Target    = $null
                Details   = $null
            } | Export-Csv -Path $logFile -NoTypeInformation -Encoding UTF8
            # Remove the dummy data row, keep header only
            $header = Get-Content -Path $logFile -TotalCount 1
            Set-Content -Path $logFile -Value $header -Encoding UTF8
        }
    }
    catch {
        Write-Verbose "Initialize-AppData error: $_"
    }
}

function Invoke-SettingsLocked {
    # Two open windows share settings.json. One of them reading while the other writes gets
    # half a file, takes the defaults for it and saves those over everything. Without
    # the lock (a hung window, no right to it) the code runs all the same.
    param([Parameter(Mandatory)][scriptblock]$Code)
    $mutex = $null
    $mine = $false
    try {
        $mutex = New-Object System.Threading.Mutex $false, "Global\ExchangeRetry.settings.$([Environment]::UserName)"
        $mine = $mutex.WaitOne(2000)
    }
    # A window died with the lock: it is ours now
    catch [System.Threading.AbandonedMutexException] { $mine = $true }
    catch { Write-Verbose "settings lock: $_" }
    try { & $Code }
    finally {
        if ($mine) { try { $mutex.ReleaseMutex() } catch {} }
        if ($mutex) { $mutex.Dispose() }
    }
}

function Get-AppSettings {
    [CmdletBinding()]
    param()

    $defaults = Get-DefaultSettings

    try {
        $settingsFile = Join-Path $script:AppDataPath 'settings.json'
        if (-not (Test-Path $settingsFile)) {
            return $defaults
        }

        $text = Invoke-SettingsLocked { Get-Content -Path $settingsFile -Raw -Encoding UTF8 -ErrorAction Stop }
        try { $json = $text | ConvertFrom-Json -ErrorAction Stop }
        catch {
            # The next save writes the defaults over it: keep what the file had
            Copy-Item -Path $settingsFile -Destination "$settingsFile.bad" -Force -ErrorAction SilentlyContinue
            throw
        }

        $settings = @{}
        foreach ($key in $defaults.Keys) {
            $val = $json.PSObject.Properties[$key]
            if ($null -ne $val) {
                $raw = $val.Value
                # Convert PSCustomObject to hashtable for nested objects
                if ($raw -is [System.Management.Automation.PSCustomObject]) {
                    $ht = @{}
                    foreach ($p in $raw.PSObject.Properties) {
                        $ht[$p.Name] = $p.Value
                    }
                    $settings[$key] = $ht
                }
                elseif ($raw -is [System.Object[]]) {
                    $settings[$key] = @($raw)
                }
                else {
                    $settings[$key] = $raw
                }
            }
            else {
                $settings[$key] = $defaults[$key]
            }
        }

        return $settings
    }
    catch {
        Write-Verbose "Get-AppSettings error: $_"
        return $defaults
    }
}

function Save-AppSettings {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Settings
    )

    try {
        Initialize-AppData
        $settingsFile = Join-Path $script:AppDataPath 'settings.json'
        $text = $Settings | ConvertTo-Json -Depth 5
        Invoke-SettingsLocked { Set-Content -Path $settingsFile -Value $text -Encoding UTF8 -ErrorAction Stop }
    }
    catch {
        Write-Verbose "Save-AppSettings error: $_"
    }
}

function Update-RecentServers {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Server
    )

    try {
        $settings = Get-AppSettings

        [System.Collections.ArrayList]$list = @()
        if ($settings.RecentServers) {
            foreach ($s in $settings.RecentServers) {
                [void]$list.Add($s)
            }
        }

        # Remove duplicate if exists
        $existing = $list | Where-Object { $_ -eq $Server }
        if ($existing) {
            $list.Remove($Server)
        }

        # Insert at front
        $list.Insert(0, $Server)

        # Cap at 10
        if ($list.Count -gt 10) {
            $list = [System.Collections.ArrayList]@($list[0..9])
        }

        $settings.RecentServers = @($list)
        Save-AppSettings -Settings $settings
    }
    catch {
        Write-Verbose "Update-RecentServers error: $_"
    }
}

#endregion

#region Cache

function Get-CachedData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Key,

        [int]$MaxAgeSec = 300
    )

    try {
        if ($script:Cache.ContainsKey($Key)) {
            $entry = $script:Cache[$Key]
            $age = (Get-Date) - $entry.Timestamp
            if ($age.TotalSeconds -le $MaxAgeSec) {
                return $entry.Value
            }
        }
    }
    catch {
        Write-Verbose "Get-CachedData error: $_"
    }

    return $null
}

function Set-CachedData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Key,

        [Parameter(Mandatory)]
        $Value
    )

    try {
        $script:Cache[$Key] = @{
            Value     = $Value
            Timestamp = Get-Date
        }
    }
    catch {
        Write-Verbose "Set-CachedData error: $_"
    }
}

function Clear-Cache {
    [CmdletBinding()]
    param()

    $script:Cache = @{}
}

#endregion

#region Operator Action Log

function Write-OperatorLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Action,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Target,

        [string]$Details = '',

        [string]$User = $env:USERNAME
    )

    try {
        Initialize-AppData
        $logFile = Join-Path $script:AppDataPath 'operator-log.csv'

        [PSCustomObject]@{
            Timestamp = (Get-Date -Format 'o')
            User      = $User
            Action    = $Action
            Target    = $Target
            Details   = $Details
        } | Export-Csv -Path $logFile -Append -NoTypeInformation -Encoding UTF8
    }
    catch {
        # Usually the file is open in Excel. The CLI has no job console.
        # Complete-QueueAction says it beside the outcome
        $script:OperatorLogMissed++
        $text = "operator log not written ($Action $Target $Details): $_"
        if (Get-Command Write-AsyncLog -ErrorAction SilentlyContinue) { Write-AsyncLog ERROR $text } else { Write-Warning $text }
    }
}

function Get-OperatorLog {
    [CmdletBinding()]
    param(
        [int]$Last = 100
    )

    try {
        $logFile = Join-Path $script:AppDataPath 'operator-log.csv'
        if (-not (Test-Path $logFile)) {
            return @()
        }

        $entries = Import-Csv -Path $logFile -Encoding UTF8
        if (-not $entries) {
            return @()
        }

        $entries = @($entries)
        if ($entries.Count -le $Last) {
            return $entries
        }

        return $entries[($entries.Count - $Last)..($entries.Count - 1)]
    }
    catch {
        Write-Verbose "Get-OperatorLog error: $_"
        return @()
    }
}

function Clear-OperatorLog {
    [CmdletBinding()]
    param()

    try {
        Initialize-AppData
        $logFile = Join-Path $script:AppDataPath 'operator-log.csv'

        # Recreate with headers only
        [PSCustomObject]@{
            Timestamp = $null
            User      = $null
            Action    = $null
            Target    = $null
            Details   = $null
        } | Export-Csv -Path $logFile -NoTypeInformation -Encoding UTF8
        $header = Get-Content -Path $logFile -TotalCount 1
        Set-Content -Path $logFile -Value $header -Encoding UTF8
    }
    catch {
        Write-Verbose "Clear-OperatorLog error: $_"
    }
}

#endregion

#region Alert Thresholds

function Get-AlertThreshold {
    # Limits of the alerts from the settings, for everything that judges by them
    [CmdletBinding()]
    param()

    $thresholds = (Get-AppSettings).AlertThresholds
    @{
        MaxQueueDepth   = if ($thresholds.MaxQueueDepth)   { $thresholds.MaxQueueDepth }   else { 100 }
        MinDeliveryRate = if ($thresholds.MinDeliveryRate) { $thresholds.MinDeliveryRate } else { 95 }
    }
}

function Test-TransportAlerts {
    <#
    .SYNOPSIS
        Alerts from one read of queues and delivery figures. When the queue read
        failed (QueueError) there is no queue data to judge: that is an alert of
        its own, and no queue alert is built from older data. QueueIncomplete
        names the servers a partial read is missing (R3).
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$QueueData = @(),

        [Parameter()]
        [hashtable]$DeliveryStats = @{},

        [string]$QueueError,

        [string]$QueueIncomplete
    )

    $alerts = [System.Collections.ArrayList]::new()

    try {
        $limits = Get-AlertThreshold
        $maxQueueDepth = $limits.MaxQueueDepth
        $minDeliveryRate = $limits.MinDeliveryRate

        if ($QueueError) {
            [void]$alerts.Add(@{
                Level     = 'Critical'
                Message   = "Queue data unavailable: $QueueError"
                Timestamp = Get-Date
            })
            $QueueData = @()
        }
        elseif ($QueueIncomplete) {
            [void]$alerts.Add(@{
                Level     = 'Warning'
                Message   = "Queue data incomplete, servers not read: $QueueIncomplete"
                Timestamp = Get-Date
            })
        }

        foreach ($queue in $QueueData) {
            $identity = if ($queue.PSObject.Properties['Identity']) { $queue.Identity } else { 'Unknown' }
            $depth = 0
            if ($queue.PSObject.Properties['MessageCount']) {
                $depth = [int]$queue.MessageCount
            }

            if ($depth -gt $maxQueueDepth) {
                [void]$alerts.Add(@{
                    Level     = 'Warning'
                    Message   = "Queue '$identity' depth ($depth) exceeds threshold ($maxQueueDepth)"
                    Timestamp = Get-Date
                })
            }

            $status = ''
            if ($queue.PSObject.Properties['Status']) {
                $status = [string]$queue.Status
            }

            # A Suspended queue is not retrying: it waits for an operator (N8)
            if ($status -eq 'Suspended') {
                [void]$alerts.Add(@{
                    Level     = 'Warning'
                    Message   = "Queue '$identity' is Suspended ($depth msg), resume it to deliver"
                    Timestamp = Get-Date
                })
            }
            elseif ($status -eq 'Retry') {
                [void]$alerts.Add(@{
                    Level     = 'Warning'
                    Message   = "Retry queue detected: '$identity'"
                    Timestamp = Get-Date
                })
            }
        }

        if ($DeliveryStats.ContainsKey('Error') -and $DeliveryStats.Error) {
            [void]$alerts.Add(@{
                Level     = 'Critical'
                Message   = "Delivery data unavailable: $($DeliveryStats.Error)"
                Timestamp = Get-Date
            })
            return @($alerts)
        }

        if ($DeliveryStats.ContainsKey('Incomplete') -and $DeliveryStats.Incomplete) {
            [void]$alerts.Add(@{
                Level     = 'Warning'
                Message   = "Delivery data incomplete, figures cover only the servers that answered: $($DeliveryStats.Incomplete)"
                Timestamp = Get-Date
            })
        }

        # Same per-recipient rate as the Dashboard, Summary report and CLI (T-32)
        $delivered = if ($DeliveryStats.ContainsKey('RecipientsDelivered')) { [int]$DeliveryStats.RecipientsDelivered } else { 0 }
        $failed    = if ($DeliveryStats.ContainsKey('RecipientsFailed'))    { [int]$DeliveryStats.RecipientsFailed }    else { 0 }
        $rate = Get-DeliveryRate -Delivered $delivered -Failed $failed
        if ($null -ne $rate -and $rate -lt $minDeliveryRate) {
            [void]$alerts.Add(@{
                Level     = 'Critical'
                Message   = "Delivery rate ($rate% of recipients) is below threshold ($minDeliveryRate%)"
                Timestamp = Get-Date
            })
        }
    }
    catch {
        # An empty list would read as 'All clear'
        throw "Alerts not evaluated: $_"
    }

    return @($alerts)
}

function Get-AlertsUnavailableView {
    <#
    .SYNOPSIS
        Alert panel content when a Dashboard refresh failed (W2): earlier alerts
        and 'All clear' must not stay on screen as if they were current.
    #>
    [CmdletBinding()]
    param(
        [string]$Reason,
        [datetime]$At = (Get-Date)
    )

    [PSCustomObject]@{
        Label = 'ALERTS: UNAVAILABLE'
        Text  = "[!!!] $($At.ToString('HH:mm:ss')) - Alerts unavailable: the dashboard refresh failed, no alert was evaluated.`r`nReason: $Reason"
    }
}

function Format-AlertText {
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$Alerts = @()
    )

    if ($Alerts.Count -eq 0) {
        return 'No active alerts.'
    }

    $lines = [System.Collections.ArrayList]::new()

    foreach ($alert in $Alerts) {
        $indicator = switch ($alert.Level) {
            'Critical' { '[!!!]' }
            'Warning'  { '[!!]'  }
            'Info'     { '[i]'   }
            default    { '[?]'   }
        }

        $ts = if ($alert.Timestamp) {
            ($alert.Timestamp).ToString('HH:mm:ss')
        }
        else {
            (Get-Date).ToString('HH:mm:ss')
        }

        [void]$lines.Add("$indicator $ts - $($alert.Level): $($alert.Message)")
    }

    # CRLF: not every text box shows a bare LF as a new line (N14)
    return ($lines -join "`r`n")
}

#endregion

#region Statistics

# Sender, Recipient, Domain and Hour statistics count messages (Get-MessageSummary
# in lib/Core.ps1), not tracking events: one message leaves 4-6 events (N4).
# Each takes the events, or -Messages when the caller has already folded them (R1).
# A failure is thrown: an empty table would read as 'no mail' (S8).

function Get-StatisticsData {
    <#
    .SYNOPSIS
        Everything the Statistics tab shows for one period, from every tracking
        event of the period (Get-TrackingEventsForPeriod, no 1000-event cap, W1).
        Complete is $false when a server of the scope could not be read.
    #>
    [CmdletBinding()]
    param(
        [string[]]$Server,
        [Parameter(Mandatory)][datetime]$Start,
        [Parameter(Mandatory)][datetime]$End,
        [string]$ScopeError
    )

    $read = Get-TrackingEventsForPeriod -Server $Server -Start $Start -End $End -ScopeError $ScopeError
    if (@($read.Events).Count -eq 0 -and -not $read.Complete) {
        throw "Message tracking query failed: $($read.Errors -join '; ')"
    }
    $events = @($read.Events)
    # Folding the events is the expensive part: once for all figures (R1)
    $messages = @(Get-MessageSummary -TrackingData $events)
    $delivery = Get-DeliveryStats -TrackingData $events -Messages $messages
    [PSCustomObject]@{
        Sender       = @(Get-SenderStatistics -Messages $messages)
        Recipient    = @(Get-RecipientStatistics -Messages $messages)
        Domain       = @(Get-DomainStatistics -Messages $messages)
        Hourly       = @(Get-HourlyStatistics -Messages $messages)
        Connector    = @(Get-ConnectorStatistics -TrackingData $events)
        MessageCount = [int]$delivery.Messages
        Delivery     = $delivery
        EventCount   = [int]$events.Count
        Complete     = [bool]$read.Complete
        Errors       = @($read.Errors)
    }
}

function Format-StatisticsStatus {
    <#
    .SYNOPSIS
        Status bar text after Statistics loaded: always a number (W6), and says
        when a server of the scope was missing from the figures.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data, [string]$Period)

    $text = "Statistics loaded ($Period): $([int]$Data.MessageCount) message(s) from $([int]$Data.EventCount) tracking event(s)"
    if ($Data.PSObject.Properties['Delivery'] -and $Data.Delivery -is [hashtable]) {
        $d = $Data.Delivery
        $text += " | $([int]$d.Delivered) delivered, $([int]$d.Partial) partial, $([int]$d.Failed) failed, $([int]$d.Pending) pending | Delivery rate: $(Format-DeliveryRate -Stats $d)"
    }
    if (-not $Data.Complete) { $text += " - INCOMPLETE, not read: $(@($Data.Errors) -join '; ')" }
    $text
}

function Get-SenderStatistics {
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$TrackingData = @(),
        [array]$Messages
    )

    try {
        if (-not $PSBoundParameters.ContainsKey('Messages')) { $Messages = @(Get-MessageSummary -TrackingData $TrackingData) }
        if ($messages.Count -eq 0) { return @() }

        # One pass, no Group-Object: on Windows PowerShell 5.1 it compares every value
        # with all groups found so far, minutes when most addresses differ (S7)
        $bySender = [ordered]@{}
        foreach ($m in $messages) {
            $name = if ($m.Sender) { "$($m.Sender)" } else { '<>' }
            $t = $bySender[$name]
            if (-not $t) {
                $t = @{ Messages = 0; Delivered = 0; Partial = 0; Failed = 0; Pending = 0; Bytes = [double]0; LastSeen = $m.Received }
                $bySender[$name] = $t
            }
            $t.Messages++
            $t["$($m.Status)"]++
            $t.Bytes += $m.TotalBytes
            if ($m.Received -gt $t.LastSeen) { $t.LastSeen = $m.Received }
        }

        $results = foreach ($name in $bySender.Keys) {
            $t = $bySender[$name]
            [PSCustomObject]@{
                Sender    = $name
                Messages  = [int]$t.Messages
                Delivered = [int]$t.Delivered
                Partial   = [int]$t.Partial
                Failed    = [int]$t.Failed
                Pending   = [int]$t.Pending
                TotalMB   = [math]::Round($t.Bytes / 1MB, 2)
                LastSeen  = $t.LastSeen
            }
        }

        return @($results | Sort-Object -Property Messages -Descending)
    }
    catch {
        throw "Sender statistics failed: $_"
    }
}

function Get-RecipientStatistics {
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$TrackingData = @(),
        [array]$Messages
    )

    try {
        if (-not $PSBoundParameters.ContainsKey('Messages')) { $Messages = @(Get-MessageSummary -TrackingData $TrackingData) }
        $byRecipient = [ordered]@{}
        foreach ($m in $messages) {
            foreach ($r in $m.Recipients) {
                $name = "$r"
                $t = $byRecipient[$name]
                if (-not $t) {
                    $t = @{ Messages = 0; Delivered = 0; Failed = 0; Pending = 0; Bytes = [double]0; LastSeen = $m.Received }
                    $byRecipient[$name] = $t
                }
                $t.Messages++
                $t["$($m.RecipientStatus[$r])"]++
                $t.Bytes += $m.TotalBytes
                if ($m.Received -gt $t.LastSeen) { $t.LastSeen = $m.Received }
            }
        }
        if ($byRecipient.Count -eq 0) { return @() }

        $results = foreach ($name in $byRecipient.Keys) {
            $t = $byRecipient[$name]
            [PSCustomObject]@{
                Recipient = $name
                Messages  = [int]$t.Messages
                Delivered = [int]$t.Delivered
                Failed    = [int]$t.Failed
                Pending   = [int]$t.Pending
                TotalMB   = [math]::Round($t.Bytes / 1MB, 2)
                LastSeen  = $t.LastSeen
            }
        }

        return @($results | Sort-Object -Property Messages -Descending)
    }
    catch {
        throw "Recipient statistics failed: $_"
    }
}

function Get-DomainStatistics {
    <#
    .SYNOPSIS
        Per domain: messages sent from it (sender domain), messages to it (at
        least one recipient there), and of those how many failed or were deferred
        for a recipient in that domain. Each message counts once per column.
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$TrackingData = @(),
        [array]$Messages
    )

    try {
        if (-not $PSBoundParameters.ContainsKey('Messages')) { $Messages = @(Get-MessageSummary -TrackingData $TrackingData) }
        if ($messages.Count -eq 0) { return @() }

        $domainData = @{}
        $touch = {
            param($d)
            if (-not $domainData.ContainsKey($d)) {
                $domainData[$d] = @{ Sent = 0; Received = 0; Failed = 0; Deferred = 0 }
            }
        }

        foreach ($m in $messages) {
            if ($m.Sender -match '@(.+)$') {
                $sd = $Matches[1].ToLowerInvariant()
                & $touch $sd
                $domainData[$sd].Sent++
            }

            $toDomains = @{}
            foreach ($r in $m.Recipients) {
                if ($r -notmatch '@(.+)$') { continue }
                $rd = $Matches[1].ToLowerInvariant()
                if (-not $toDomains.ContainsKey($rd)) { $toDomains[$rd] = @() }
                $toDomains[$rd] += $m.RecipientStatus[$r]
            }
            # A defer counts only for the domains of the recipients it named
            $deferDomains = @{}
            foreach ($r in @($m.DeferredTo)) {
                if ("$r" -match '@(.+)$') { $deferDomains[$Matches[1].ToLowerInvariant()] = $true }
            }
            foreach ($rd in $toDomains.Keys) {
                & $touch $rd
                $domainData[$rd].Received++
                if ($toDomains[$rd] -contains 'Failed') { $domainData[$rd].Failed++ }
                if ($deferDomains.ContainsKey($rd)) { $domainData[$rd].Deferred++ }
            }
        }

        $results = foreach ($kvp in $domainData.GetEnumerator()) {
            [PSCustomObject]@{
                Domain           = $kvp.Key
                MessagesFrom     = [int]$kvp.Value.Sent
                MessagesTo       = [int]$kvp.Value.Received
                FailedTo         = [int]$kvp.Value.Failed
                DeferredTo       = [int]$kvp.Value.Deferred
            }
        }

        return @($results | Sort-Object -Property { $_.MessagesFrom + $_.MessagesTo } -Descending)
    }
    catch {
        throw "Domain statistics failed: $_"
    }
}

function Get-HourlyStatistics {
    <#
    .SYNOPSIS
        Messages per hour of day in which transport accepted them, with their
        outcome and the delivery rate of that hour (over recipients, T-32).
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$TrackingData = @(),
        [array]$Messages
    )

    try {
        if (-not $PSBoundParameters.ContainsKey('Messages')) { $Messages = @(Get-MessageSummary -TrackingData $TrackingData) }
        if ($messages.Count -eq 0) { return @() }

        $results = foreach ($g in ($messages | Group-Object -Property { $_.Received.Hour } | Sort-Object { [int]$_.Name })) {
            $s = Get-DeliveryStatsFromSummary -Messages $g.Group
            [PSCustomObject]@{
                Hour         = [int]$g.Name
                Messages     = [int]$s.Messages
                Delivered    = [int]$s.Delivered
                Partial      = [int]$s.Partial
                Failed       = [int]$s.Failed
                Pending      = [int]$s.Pending
                Deferred     = [int]$s.Deferred
                Recipients   = [int]$s.Recipients
                DeliveryRate = $s.DeliveryRate
            }
        }

        return @($results)
    }
    catch {
        throw "Hourly statistics failed: $_"
    }
}

function Get-ConnectorStatistics {
    [CmdletBinding()]
    param(
        [Parameter()]
        [array]$TrackingData = @()
    )

    try {
        if ($TrackingData.Count -eq 0) { return @() }

        # One pass with a set per connector: Select-Object -Unique compares every
        # MessageId with all earlier ones and took minutes on a busy server (R1)
        $byConnector = @{}
        foreach ($e in $TrackingData) {
            if ($null -eq $e) { continue }
            $name = "$($e.ConnectorId)"
            if (-not $name) { continue }
            $entry = $byConnector[$name]
            if (-not $entry) {
                $entry = @{ Events = 0; Ids = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase) }
                $byConnector[$name] = $entry
            }
            $entry.Events++
            $id = "$($e.MessageId)"
            if ($id) { [void]$entry.Ids.Add($id) }
        }
        if ($byConnector.Count -eq 0) { return @() }

        $results = foreach ($name in $byConnector.Keys) {
            [PSCustomObject]@{
                Connector      = $name
                EventCount     = [int]$byConnector[$name].Events
                UniqueMessages = [int]$byConnector[$name].Ids.Count
            }
        }

        return @($results | Sort-Object -Property EventCount -Descending)
    }
    catch {
        throw "Connector statistics failed: $_"
    }
}

#endregion

#region Grid data

function ConvertTo-DataTable {
    <#
    .SYNOPSIS
        DataTable for a DataGridView from objects. Columns whose values are all of
        one numeric/date/bool type get that type, so sorting is not lexicographic.
        Values are unwrapped from PSObject first: a wrapped int cannot be stored
        in an Int32 column, which left By Hour empty (N5).
        Reading .PSObject costs about 50 microseconds on Windows PowerShell 5.1, so
        only values that are wrapped are unwrapped: doing it for every value took
        25 s for 5000 tracking events (T-36).
    #>
    [CmdletBinding()]
    param([array]$Data)

    if (-not $Data -or $Data.Count -eq 0) { return $null }

    $names = [string[]]@($Data[0].PSObject.Properties | ForEach-Object { $_.Name })
    $width = $names.Count
    $sortableTypes = @([int],[long],[double],[decimal],[datetime],[bool],[int16],[byte],[uint32],[uint64],[single])
    $types = New-Object 'type[]' $width
    $asText = New-Object 'bool[]' $width
    $rows = New-Object 'System.Collections.Generic.List[object[]]' $Data.Count

    foreach ($item in $Data) {
        $values = New-Object 'object[]' $width
        for ($c = 0; $c -lt $width; $c++) {
            $v = $item.($names[$c])
            if ($null -eq $v -or $v -is [System.DBNull]) { continue }
            if ($v -is [psobject]) { $v = $v.PSObject.BaseObject }
            if ($v -is [System.Collections.IEnumerable] -and $v -isnot [string]) {
                # A list of one is its value, an empty list is no value
                $v = foreach ($part in $v) { ,$part }
                if ($null -eq $v) { continue }
                # Only a number, date or flag: an object would lose its text
                if ($v -is [psobject] -and $sortableTypes -contains $v.GetType()) { $v = $v.PSObject.BaseObject }
            }
            $values[$c] = $v
            if ($asText[$c]) { continue }
            $t = $v.GetType()
            if ($null -eq $types[$c]) {
                if ($sortableTypes -contains $t) { $types[$c] = $t } else { $asText[$c] = $true }
            }
            elseif ($types[$c] -ne $t) { $asText[$c] = $true }
        }
        $rows.Add($values)
    }

    $dt = New-Object System.Data.DataTable
    for ($c = 0; $c -lt $width; $c++) {
        if ($null -eq $types[$c]) { $asText[$c] = $true }
        if ($asText[$c]) { [void]$dt.Columns.Add($names[$c]) }
        else { [void]$dt.Columns.Add($names[$c], $types[$c]) }
    }
    $dt.BeginLoadData()
    foreach ($values in $rows) {
        for ($c = 0; $c -lt $width; $c++) {
            if ($asText[$c] -and $null -ne $values[$c]) { $values[$c] = "$($values[$c])" }
        }
        [void]$dt.Rows.Add($values)
    }
    $dt.EndLoadData()

    return ,$dt
}

#endregion
