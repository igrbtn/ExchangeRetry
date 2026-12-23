<#
.SYNOPSIS
    Views: data -> texts, table rows and level names for a window.
.DESCRIPTION
    No controls and no Exchange calls here: every function takes data and returns
    text, rows or a level (Error, Warning, Notice, Ok or empty). The window
    chooses the color of a level. Loaded by the GUI and by every job runspace.
.NOTES
    Version: 0.11.1
#>

# --- Row levels --------------------------------------------------------------

function Get-RowLevel {
    <#
    .SYNOPSIS
        Level of a table row by the value of its status column: Error, Warning,
        Notice, Ok, or empty when the row has no highlight.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Queue', 'Message', 'Event', 'Certificate', 'Hop')][string]$Kind,
        $Value
    )

    $text = "$Value"
    switch ($Kind) {
        'Queue' {
            if ($text -match 'Retry') { 'Error' }
            elseif ($text -match 'Suspended') { 'Warning' }
            elseif ($text -match 'Active|Ready') { 'Ok' }
            else { '' }
        }
        'Message' { if ($text -match 'Retry|Suspended') { 'Error' } else { '' } }
        'Event' {
            # Whole names: HAREDIRECTFAIL only says that there is no second server for shadow copies
            switch ($text) { { $_ -in 'FAIL', 'SUBMITFAIL', 'RESUBMITFAIL', 'DELIVERFAIL', 'POISONMESSAGE' } { 'Error' } { $_ -in 'DEFER', 'SUBMITDEFER', 'RESUBMITDEFER' } { 'Warning' } 'DSN' { 'Notice' } 'DELIVER' { 'Ok' } default { '' } }
        }
        'Certificate' {
            switch ($text) { 'Expired' { 'Error' } 'Expiring' { 'Warning' } 'Valid' { 'Ok' } default { '' } }
        }
        'Hop' {
            switch (Get-HopDelayLevel -Delay $Value) { 'High' { 'Error' } 'Medium' { 'Warning' } default { 'Ok' } }
        }
    }
}

# --- Failed reads ------------------------------------------------------------

function Get-ReadFailureView {
    <#
    .SYNOPSIS
        What a tab shows instead of its data when the read or its display failed:
        Short for a counter, Text with the reason.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Label, [string]$Reason, [string]$Server, [string]$Detail, [datetime]$At = (Get-Date))

    $short = "$Label at $($At.ToString('HH:mm:ss'))"
    [PSCustomObject]@{ Short = $short; Text = "${short}: $Reason"; Level = 'Error'; At = $At; Problems = @(New-Problem -Kind Failed -Text $Reason -Server $Server -Detail $Detail) }
}

# --- Problems ----------------------------------------------------------------
# What a read could not bring. The state of a read carries Problems and At; the window
# hands both to Set-ShellProblem, and nothing about them stands over a table.

function New-Problem {
    <#
    .SYNOPSIS
        One problem of a read, as a state view reports it.
    .PARAMETER Kind
        Failed: nothing was read. Incomplete: a part is missing. Limit: there may be more
        rows. Warning: the server answered and warned.
    .PARAMETER Text
        As the read gave it, also 'server: reason; server: reason'. Set-AppProblem takes
        the names of the servers out of it.
    .PARAMETER Server
        Who the text is about when it names nobody; without it the connected server.
    .PARAMETER Part
        Part of the table or report, for example a section.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Failed', 'Incomplete', 'Limit', 'Warning')][string]$Kind,
        [string]$Text, [string]$Server, [string]$Part, [string]$Detail
    )
    [PSCustomObject]@{ Kind = $Kind; Server = $Server; Part = $Part; Text = $(if ("$Text".Trim()) { $Text } else { 'no reason was given' }); Detail = $Detail }
}

function Split-ServerReason {
    <#
    .SYNOPSIS
        Server and Reason of every 'server: reason' in the text of a failure. A text that
        names no known server comes back whole, with Server empty.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [string[]]$Server = @())

    $t = ($Text -replace '\s+', ' ').Trim()
    if ($t -match '^\((.*)\)$') { $t = $Matches[1] }
    $t = $t -replace '^ERROR: ' -replace '^INCOMPLETE, (servers )?not read: '
    $names = @($Server | Where-Object { $_ } | ForEach-Object { [regex]::Escape($_) })
    $names += 'local', 'internal \(system DNS\)', 'external \([^)]+\)'
    $any = $names -join '|'
    $one = "(?<name>$any)(?: ERROR)?: "
    $scope = 'all but the connected server \('
    # The reads put their own name before the servers
    $lead = '^(?:(?:Failed to get queues|Failed to get recent errors|Message tracking query failed): )?'
    if ($t -match "$lead(?=$one|$scope)") { $t = $t -replace $lead }
    elseif ($t -match "^ERROR getting diagnostics \((?<name>$any)\): (?<why>.+)$") { return [PSCustomObject]@{ Server = $Matches.name; Reason = $Matches.why } }
    # A lost connection is one reason, whatever was being read: the table is named beside it
    else { return [PSCustomObject]@{ Server = ''; Reason = $t -replace '^(?:Failed to|ERROR getting) [^:]+: (?=no connection to the server)' } }

    # Only where another name follows: a reason may have a semicolon of its own
    foreach ($part in [regex]::Split($t, "; (?=(?:$any)(?: ERROR)?: |$scope)", 'IgnoreCase')) {
        if ($part -match "^$one(?<why>.*)$") { [PSCustomObject]@{ Server = $(if ($Matches.name -eq 'local') { '' } else { $Matches.name }); Reason = $Matches.why.Trim() } }
        elseif ($part -match "^$scope(?<why>.*)\)$") { [PSCustomObject]@{ Server = 'All but the connected server'; Reason = $Matches.why } }
        else { [PSCustomObject]@{ Server = ''; Reason = $part } }
    }
}

function Merge-Problem {
    <#
    .SYNOPSIS
        Entries of the window with the problems: one per server and reason, with a line for
        every table it was seen in. A lost connection is one entry however it was noticed.
    .PARAMETER Problem
        Server, Reason, Kind, Table, Part, Detail, At and Lost (Set-AppProblem).
    #>
    [CmdletBinding()]
    param([array]$Problem = @())

    $entries = [ordered]@{}
    foreach ($p in $Problem) {
        if ($null -eq $p) { continue }
        $key = "$($p.Server)|$(if ($p.Lost) { 'lost' } else { "$($p.Reason)".TrimEnd('. ') })".ToLowerInvariant()
        if (-not $entries.Contains($key)) { $entries[$key] = [PSCustomObject]@{ Server = $p.Server; Reason = $p.Reason; Tables = [System.Collections.ArrayList]@() } }
        $what = switch ($p.Kind) { 'Failed' { 'not read' } 'Incomplete' { 'incomplete' } 'Limit' { 'limit reached' } default { 'warning' } }
        $line = "$($p.Table)$(if ($p.Part) { ", $($p.Part)" }): $what at $($p.At.ToString('HH:mm:ss'))$(if ($p.Detail) { ", $($p.Detail)" })"
        if (-not $entries[$key].Tables.Contains($line)) { [void]$entries[$key].Tables.Add($line) }
    }
    # Servers one after the other, their reasons in the order they came
    $rank = @{}
    foreach ($e in $entries.Values) { if (-not $rank.ContainsKey($e.Server)) { $rank[$e.Server] = $rank.Count } }
    foreach ($name in @($rank.Keys | Sort-Object { $rank[$_] })) { $entries.Values | Where-Object { $_.Server -eq $name } }
}

function Get-ProblemsView {
    <#
    .SYNOPSIS
        The badge and the window for the problems of one tab.
    .PARAMETER Entry
        Of Merge-Problem.
    .OUTPUTS
        Count, Badge (its text, '_' marks the access key), Name (for a screen reader and
        the tooltip), Title, Note, Entries, Text (for the clipboard).
    #>
    [CmdletBinding()]
    param([string]$Tab, [array]$Entry = @())

    $Entry = @($Entry | Where-Object { $_ })
    $name = "$($Entry.Count) problem$(if ($Entry.Count -ne 1) { 's' }) on the $Tab tab"
    $clears = 'A good read of the same table takes its problems away.'
    if (@($Entry | ForEach-Object { $_.Tables } | Where-Object { $_ -like '*: warning at *' }).Count -gt 0) { $clears += ' Warnings about Exchange servers stay until the next connection.' }
    $blocks = foreach ($e in $Entry) { "$($e.Server)`r`n  $($e.Reason)`r`n$(@($e.Tables | ForEach-Object { "  - $_" }) -join "`r`n")" }
    [PSCustomObject]@{
        Count   = $Entry.Count
        Badge   = "_Problems: $($Entry.Count)"
        Name    = $name
        Title   = "Problems: $Tab"
        Note    = if ($Entry.Count -gt 0) { "$name. $clears" } else { "No problems on the $Tab tab any more." }
        Entries = [object[]]$Entry
        Text    = (@("ExchangeRetry, $name") + @($blocks)) -join "`r`n`r`n"
    }
}

function Get-ProblemMarkName {
    # Name and tooltip of the icon in the head of a table. Empty: no problem, no icon
    [CmdletBinding()]
    param([string]$Table, [int]$Count)
    if ($Count -gt 0) { "${Table}: $Count problem$(if ($Count -ne 1) { 's' }), open the list" } else { '' }
}

function Format-ProblemCount {
    # End of a status line after a read: how many problems, not which
    [CmdletBinding()]
    param([int]$Count)
    if ($Count -gt 0) { ", $Count problem$(if ($Count -ne 1) { 's' })" } else { '' }
}

function Get-ReadProblem {
    <#
    .SYNOPSIS
        Problems of a read of several servers that brought something: the servers that
        failed and those that reached the limit.
    .PARAMETER LimitedServers
        Of Get-MessageTrackingRead ('EX1') or Get-RecentErrorRead ('EX1 (FAIL)').
    #>
    [CmdletBinding()]
    param([array]$Errors = @(), [string[]]$LimitedServers = @(), $ResultSize)
    foreach ($e in $Errors) { if ($e) { New-Problem -Kind Incomplete -Text "$e" } }
    foreach ($name in $LimitedServers) {
        if (-not $name) { continue }
        $what = if ($name -match '^(.+) \((\w+)\)$') { $name = $Matches[1]; "$($Matches[2]) events" } else { 'events' }
        New-Problem -Kind Limit -Server $(if ($name -ne 'local') { $name }) -Text "Only the first $ResultSize $what were read, more may exist: narrow the period or the filter"
    }
}

function Get-ProblemTableText {
    <#
    .SYNOPSIS
        What stands in the empty area of a table, so that a read that failed does not look
        like one that found nothing. Empty for a table with rows and for a good read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$State, $Total)
    $kinds = @($State.Problems | Where-Object { $_ } | ForEach-Object { $_.Kind })
    if ($kinds -contains 'Failed') { "Not read at $($State.At.ToString('HH:mm:ss')), see Problems" }
    elseif (($kinds -contains 'Incomplete' -or $kinds -contains 'Limit') -and $null -ne $Total -and [int]$Total -eq 0) { "Nothing found at $($State.At.ToString('HH:mm:ss')), but not everything was read, see Problems" }
    else { '' }
}

# --- Dashboard ---------------------------------------------------------------

function Get-AlertsView {
    <#
    .SYNOPSIS
        Label and level of the worst alert.
    #>
    [CmdletBinding()]
    param([array]$Alerts = @())

    $levels = @($Alerts | ForEach-Object { $_.Level })
    $view = if ($levels -contains 'Critical') { [PSCustomObject]@{ Label = 'ALERTS: CRITICAL'; Level = 'Error' } }
        elseif ($levels -contains 'Warning') { [PSCustomObject]@{ Label = 'ALERTS: Warning'; Level = 'Warning' } }
        else { [PSCustomObject]@{ Label = 'ALERTS: All clear'; Level = 'Ok' } }
    $view
}

function Get-DashboardEmptyView {
    <#
    .SYNOPSIS
        The Dashboard tab without data: only a text (-Text), or after a failure (-Reason)
        the alerts as unavailable. No figure and no 'All clear' of an earlier read stays.
    .OUTPUTS
        The view the tab draws, the same members as Get-DashboardView.
    #>
    [CmdletBinding()]
    param([string]$Text, [string]$Reason, [datetime]$At = (Get-Date))

    $time = $At.ToString('HH:mm:ss')
    $states = @{}
    foreach ($name in 'Alerts', 'Delivery', 'Queues', 'Connectors') { $states[$name] = [PSCustomObject]@{ At = $At; Problems = @(if ($Reason) { New-Problem -Kind Failed -Text $Reason }) } }
    [PSCustomObject]@{
        # Instead of the panels
        Note = $(if ($Reason) { "No data: not read at $time, see Problems" } else { $Text }); AsOf = ''; Scope = ''
        Status = $(if ($Reason) { "Dashboard not read at $time" } else { '' }); States = $states
        HasAlerts = [bool]$Reason; Alerts = $(if ($Reason) { Get-DashboardAlertPanel -Unavailable })
        HasData = $false; Delivery = $null; Queues = $null; Connectors = $null
    }
}

function Get-DashboardView {
    <#
    .SYNOPSIS
        The Dashboard tab for one answer of Get-DashboardData: alerts, delivery, queues
        and connectors as texts, rows and levels. The figures are those of the old text.
        What was not read is in States, one per panel, for Set-ShellProblem; the panels
        have no text about it but where they would look like an empty answer.
    .OUTPUTS
        One object for the bindings of gui/xaml/Dashboard.xaml.
    #>
    [CmdletBinding()]
    param($Data)

    if (-not $Data) { throw 'the refresh returned no data' }

    $parts = @(
        @{ Panel = 'Queues'; None = $Data.QueueError; Some = $Data.QueueIncomplete }
        @{ Panel = 'Delivery'; Name = 'last 1 hour'; None = $Data.DeliveryStats1h.Error; Some = $Data.DeliveryStats1h.Incomplete }
        @{ Panel = 'Delivery'; Name = 'last 24 hours'; None = $Data.DeliveryStats.Error; Some = $Data.DeliveryStats.Incomplete }
        @{ Panel = 'Connectors'; Name = 'send'; None = $Data.SendConnectors.Error }
        @{ Panel = 'Connectors'; Name = 'receive'; None = $Data.ReceiveConnectors.Error }
    )
    $bad = @($parts | Where-Object { $_.None -or $_.Some })
    $states = @{}
    foreach ($name in 'Delivery', 'Queues', 'Connectors') {
        $states[$name] = [PSCustomObject]@{ At = $Data.Generated; Problems = @(foreach ($p in $bad) {
            if ($p.Panel -ne $name) { continue }
            if ($p.None) { New-Problem -Kind Failed -Text $p.None -Part $p.Name } else { New-Problem -Kind Incomplete -Text $p.Some -Part $p.Name }
        }) }
    }
    # The alerts judge what the panels show, so what is missing there is missing here
    $judged = -not ($Data.QueueError -and $Data.DeliveryStats.Error -and $Data.DeliveryStats1h.Error)
    $lacking = @(foreach ($p in $bad) { New-Problem -Kind $(if ($judged) { 'Incomplete' } else { 'Failed' }) -Text $(if ($p.None) { $p.None } else { $p.Some }) })
    $minRate = $null
    try {
        $limit = [double](Get-AlertThreshold).MinDeliveryRate
        $alerts = if ($judged) { Get-DashboardAlertPanel -Alerts @(Get-DashboardAlert -Data $Data) -Checks (Get-DashboardCheck -Data $Data -MinRate $limit) -Incomplete:($bad.Count -gt 0) }
            else { Get-DashboardAlertPanel -Unavailable }
        # Only a limit the alerts could use marks the rates
        $minRate = $limit
    } catch {
        # The figures were read all the same
        $alerts = Get-DashboardAlertPanel -Unavailable
        $lacking = @(New-Problem -Kind Failed -Text "$_" -Server 'This computer')
    }
    $states.Alerts = [PSCustomObject]@{ At = $Data.Generated; Problems = $lacking }

    [PSCustomObject]@{
        Note = ''; AsOf = "As of $($Data.Generated.ToString('yyyy-MM-dd HH:mm:ss'))"; Scope = "Scope: $($Data.Scope)"
        Status = "Dashboard $(if (@($bad | Where-Object { $_.None }).Count -eq $parts.Count) { 'not read' } else { 'updated' }) at $($Data.Generated.ToString('HH:mm:ss'))"
        States     = $states
        HasAlerts  = $true
        Alerts     = $alerts
        HasData    = $true
        Delivery   = Get-DashboardDeliveryPanel -Hour $Data.DeliveryStats1h -Day $Data.DeliveryStats -MinRate $minRate
        Queues     = Get-DashboardQueuePanel -Data $Data -State $states.Queues
        Connectors = [PSCustomObject]@{ Rows = [object[]]@(
            foreach ($c in @{ Name = 'Send connectors'; Info = $Data.SendConnectors }, @{ Name = 'Receive connectors'; Info = $Data.ReceiveConnectors }) {
                $i = $c.Info
                [PSCustomObject]@{
                    Name = $c.Name
                    Text = if ($i.Error) { 'not read' } else { "$($i.Total): $($i.Enabled) enabled, $($i.Disabled) disabled" }
                }
            }
        ) }
    }
}

function Get-DashboardAlert {
    # The alerts of the rules about what was read. That something was not read is no alert
    # here but a problem of its panel, so the rules are not told about it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data)

    $stats = @{}
    if (-not $Data.DeliveryStats.Error) { foreach ($name in $Data.DeliveryStats.Keys) { if ($name -ne 'Incomplete') { $stats[$name] = $Data.DeliveryStats[$name] } } }
    Test-TransportAlerts -QueueData @(if (-not $Data.QueueError) { $Data.QueueData }) -DeliveryStats $stats
}

function Get-DashboardCheck {
    # What the alert rules do not look at (they judge the queues and 24 hours), but the
    # panels show in red: 'All clear' in green must not stand above it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data, [double]$MinRate)

    $hour = $Data.DeliveryStats1h
    if (-not $hour.Error -and $null -ne $hour.DeliveryRate -and $hour.DeliveryRate -lt $MinRate) { "Delivery rate of the last hour ($($hour.DeliveryRate)% of recipients) is below threshold ($MinRate%)" }
}

function Get-DashboardAlertPanel {
    # -Unavailable: no alert was evaluated, which is not 'All clear'
    # -Incomplete: none was found, but not everything was read: not 'All clear' either
    # -Checks: texts of Get-DashboardCheck, listed after the alerts
    [CmdletBinding()]
    param([array]$Alerts = @(), [array]$Checks = @(), [switch]$Incomplete, [switch]$Unavailable, [datetime]$At = (Get-Date))

    if ($Unavailable) { return [PSCustomObject]@{ Label = 'ALERTS: UNAVAILABLE'; Level = 'Error'; Summary = ''; Rows = [object[]]@() } }
    # The list scrolls when it is long: the worst come first, the header has the counts
    $counts = @()
    $rows = foreach ($kind in @{ Name = 'Critical'; Level = 'Error' }, @{ Name = 'Warning'; Level = 'Warning' }) {
        $own = @($Alerts | Where-Object { $_.Level -eq $kind.Name })
        if ($own) { $counts += "$($kind.Name): $($own.Count)" }
        foreach ($a in $own) {
            [PSCustomObject]@{ Time = ([datetime]$a.Timestamp).ToString('HH:mm:ss'); Name = $kind.Name; Level = $kind.Level; Message = "$($a.Message)" }
        }
    }
    $view = Get-AlertsView -Alerts $Alerts
    if ($Incomplete -and $view.Level -eq 'Ok') { $view.Label = 'ALERTS: none in what was read'; $view.Level = 'Warning' }
    $Checks = @($Checks | Where-Object { $_ })
    if ($Checks) {
        $counts += "Check: $($Checks.Count)"
        $rows = @($rows) + @($Checks | ForEach-Object { [PSCustomObject]@{ Time = $At.ToString('HH:mm:ss'); Name = 'Check'; Level = 'Warning'; Message = $_ } })
        if (-not $Alerts) { $view.Label = 'ALERTS: none, but check'; $view.Level = 'Warning' }
    }
    [PSCustomObject]@{ Label = $view.Label; Level = $view.Level; Summary = $counts -join ', '; Rows = [object[]]@($rows) }
}

function Get-DashboardDeliveryPanel {
    <#
    .SYNOPSIS
        Delivery figures (Get-DeliveryStats) of the last hour and of 24 hours side by side.
    .PARAMETER MinRate
        Threshold of the alert; a rate below it gets the level Error.
    #>
    [CmdletBinding()]
    param([hashtable]$Hour = @{}, [hashtable]$Day = @{}, $MinRate)

    # Kind: Part belongs to the figure above it, Rate is the result
    $names = @(
        @('Messages', 'Messages', ''), @('Delivered', 'Delivered', 'Part'), @('Partial', 'Partial', 'Part'), @('Failed', 'Failed', 'Part'), @('Pending', 'Pending', 'Part'),
        @('Deferred', 'Deferred messages', ''), @('NDR', 'NDR sent', ''),
        @('Recipients', 'Recipients', ''), @('RecipientsDelivered', 'Delivered', 'Part'), @('RecipientsFailed', 'Failed', 'Part'), @('RecipientsPending', 'Pending', 'Part')
    )
    $tips = @{ Hour = $(if ($Hour.Error) { 'Not read, see Problems' }); Day = $(if ($Day.Error) { 'Not read, see Problems' }) }
    $rows = foreach ($n in $names) {
        # No number for a period that was not read: 0 would read as 'no mail'
        [PSCustomObject]@{
            Name = $n[1]; Kind = $n[2]
            Hour = if ($Hour.Error) { '-' } else { "$($Hour[$n[0]])" }; HourLevel = ''; HourTip = $tips.Hour
            Day  = if ($Day.Error)  { '-' } else { "$($Day[$n[0]])" };  DayLevel  = ''; DayTip  = $tips.Day
        }
    }
    $rate = [PSCustomObject]@{ Name = 'Delivery rate, recipients'; Kind = 'Rate'; Hour = '-'; HourLevel = ''; HourTip = $tips.Hour; Day = '-'; DayLevel = ''; DayTip = $tips.Day }
    foreach ($p in @{ Key = 'Hour'; Stats = $Hour }, @{ Key = 'Day'; Stats = $Day }) {
        if ($p.Stats.Error) { continue }
        $full = Format-DeliveryRate -Stats $p.Stats
        $rate.($p.Key) = ($full -split ' ')[0]
        $rate."$($p.Key)Tip" = $full
        if ($null -ne $p.Stats.DeliveryRate -and $null -ne $MinRate -and $p.Stats.DeliveryRate -lt $MinRate) { $rate."$($p.Key)Level" = 'Error' }
    }
    [PSCustomObject]@{ Rows = [object[]](@($rows) + $rate) }
}

function Get-DashboardQueuePanel {
    # Counts by status and the queues in Retry
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data, [Parameter(Mandatory)]$State)

    $sum = $Data.QueueSummary
    $statuses = foreach ($s in $sum.ByStatus) {
        [PSCustomObject]@{ Status = $s.Status; Queues = "$($s.Queues)"; Messages = "$([int]$s.Messages)"; Level = Get-RowLevel -Kind Queue -Value $s.Status }
    }
    $retry = @(foreach ($q in $Data.QueueData) {
        if ("$($q.Status)" -ne 'Retry') { continue }
        [PSCustomObject]@{
            Identity  = "$($q.Identity)"
            Messages  = [int]$q.MessageCount
            NextRetry = if ($q.NextRetryTime -is [datetime]) { $q.NextRetryTime.ToString('yyyy-MM-dd HH:mm:ss') } else { "$($q.NextRetryTime)" }
            # Without the wrapping of Exchange (owner decision Q12), whole in the tooltip
            LastError = Get-RecipientStatusText $q.LastError
            FullError = "$($q.LastError)"
        }
    })
    [PSCustomObject]@{
        # Without it a read that failed would look like a server without queues
        Empty       = Get-ProblemTableText -State $State -Total $sum.Queues
        Summary     = if ($sum) { "$($sum.Queues) queue(s), $([int]$sum.Messages) message(s)" } else { '' }
        HasStatuses = @($statuses).Count -gt 0
        Statuses    = [object[]]@($statuses)
        HasRetry    = $retry.Count -gt 0
        RetryTitle  = "Retry queues: $($retry.Count)"
        Retry       = ConvertTo-DataTable $retry
    }
}

# --- Queues ------------------------------------------------------------------

function Get-QueueStateView {
    <#
    .SYNOPSIS
        Label and status text of a queue read: complete, or with the servers that
        were not read (R3).
    #>
    [CmdletBinding()]
    param(
        [array]$Errors = @(),
        # Rows shown, after the filter
        [int]$Count,
        [datetime]$At = (Get-Date)
    )

    $asOf = $At.ToString('HH:mm:ss')
    $missing = @($Errors | Where-Object { $_ }) -join '; '
    if ($missing) {
        return [PSCustomObject]@{
            Text   = "INCOMPLETE at $asOf, servers not read: $missing"
            Info   = "As of $asOf"
            Level  = 'Error'
            Status = "Queues: $Count loaded"
            At = $At; Problems = @(Get-ReadProblem -Errors $Errors)
        }
    }
    [PSCustomObject]@{ Text = "As of $asOf"; Level = ''; Status = "Queues: $Count loaded"; At = $At; Problems = @() }
}

function Get-QueuesUnavailableView {
    <#
    .SYNOPSIS
        State of the Queues tab when the read failed (N7).
    .PARAMETER LastRead
        Time of the last good read, or nothing when there was none.
    #>
    [CmdletBinding()]
    param([string]$Reason, $LastRead, [datetime]$At = (Get-Date))

    $last = if ($LastRead) { "last good read $(([datetime]$LastRead).ToString('HH:mm:ss'))" } else { 'no good read yet' }
    [PSCustomObject]@{
        Text   = "QUEUES UNAVAILABLE at $($At.ToString('HH:mm:ss')) ($last): $Reason"
        Level  = 'Error'
        Status = "Queues not read at $($At.ToString('HH:mm:ss'))"
        At = $At; Problems = @(New-Problem -Kind Failed -Text $Reason -Detail $last)
    }
}

function Get-QueueActionView {
    <#
    .SYNOPSIS
        Outcome of Retry / Suspend / Resume Queue: Done, Skipped (nothing was
        changed on the server, N2), Unknown or Failed, with the operator log details and
        the status text. Label is set only for a skipped action.
    #>
    [CmdletBinding()]
    param([string]$Action, [string]$Identity, $Result)

    $res = @($Result) | Select-Object -First 1
    if (-not $res) { $res = [PSCustomObject]@{ Success = $false; Skipped = $false; Error = 'no result returned' } }
    if ($res.Success) {
        [PSCustomObject]@{ Outcome = 'Done'; LogDetails = 'OK'; Label = ''; Status = "$Action '$Identity': done"; Level = 'Ok' }
    } elseif ($res.Skipped) {
        [PSCustomObject]@{
            Outcome    = 'Skipped'
            LogDetails = "SKIPPED: $($res.Error)"
            Label      = "$Action not done: $($res.Error)"
            Status     = "$Action '$Identity' not done: $($res.Error)"
            Level      = 'Warning'
        }
    } elseif ($res.Unknown) {
        # The connection broke after the command was sent: the server may have done it
        [PSCustomObject]@{ Outcome = 'Unknown'; LogDetails = "UNKNOWN: $($res.Error)"; Label = ''; Status = "$Action '$Identity': outcome unknown, refresh the queues - $($res.Error)"; Level = 'Error' }
    } else {
        [PSCustomObject]@{ Outcome = 'Failed'; LogDetails = "FAILED: $($res.Error)"; Label = ''; Status = "$Action '$Identity' failed: $($res.Error)"; Level = 'Error' }
    }
}

function Get-MessageActionView {
    <#
    .SYNOPSIS
        Outcome of an action over queue messages: one operator log entry (Target,
        Details) per message and one status text.
    .PARAMETER ShownAs
        Name of the action in the status text; without it Action.
    .PARAMETER Noun
        For actions on something else than messages; the status then also names what
        was not done.
    .DESCRIPTION
        RetryMessage resumes suspended messages and does nothing to others, so its
        status says how many were resumed and how many were left as they were.
    #>
    [CmdletBinding()]
    param([string]$Action, [array]$Results = @(), [string]$Noun, [string]$ShownAs)

    $skipped = @($Results | Where-Object { $_.Skipped })
    $unsure = @($Results | Where-Object { $_.Unsure }).Count
    $failed = @($Results | Where-Object { -not $_.Success -and -not $_.Skipped })
    $unknown = @($failed | Where-Object { $_.Unknown }).Count
    $ok = $Results.Count - $failed.Count - $skipped.Count - $unsure
    $isRetry = $Action -eq 'RetryMessage'
    if (-not $ShownAs) { $ShownAs = $Action }
    $parts = @("$ok $(if ($isRetry) { 'resumed' } else { 'ok' })")
    if ($unsure) { $parts += "$unsure sent to be resumed, not known whether suspended" }
    if ($skipped) { $parts += "$($skipped.Count) not suspended and left as they were" }
    if ($failed) { $parts += "$($failed.Count - $unknown) failed" }
    if ($unknown) { $parts += "$unknown unknown" }
    $counts = $parts -join ', '
    # Only the queue can be told to try again now; its waiting messages are mostly Ready, also when it is in Retry
    $hint = if (@($skipped | Where-Object { $_.Status -in 'Ready', 'Retry' })) { '. To try now what waits in the queue use Retry Queue' }
    # Names before the reason: the end of the line may be cut
    if ($Noun -and $failed.Count -gt 0) { $counts += ", not done or unknown: $(@($failed | ForEach-Object { $_.Identity }) -join ', ')" }
    [PSCustomObject]@{
        LogEntries = @(foreach ($item in $Results) {
            [PSCustomObject]@{
                Target  = "$($item.Identity)"
                Details = if ($item.Unsure) { "SENT: $($item.Error)" } elseif ($item.Success) { 'OK' } elseif ($item.Skipped) { "SKIPPED: $($item.Error)" } elseif ($item.Unknown) { "UNKNOWN: $($item.Error)" } else { "FAILED: $($item.Error)" }
            }
        })
        Status     = if ($failed.Count -gt 0) { "${ShownAs}: $counts - $($failed[0].Error)$hint" }
            elseif ($isRetry) { "${ShownAs}: $counts$hint" }
            else { "${ShownAs}: $ok $(if ($Noun) { $Noun } else { 'message(s)' }) processed" }
        Level      = if ($failed.Count -gt 0) { 'Error' } elseif ($skipped -or $unsure) { 'Warning' } else { 'Ok' }
    }
}

function Get-MessageActionFailureView {
    <#
    .SYNOPSIS
        The same as Get-MessageActionView when the whole job failed: which messages
        it reached is not known, so every one of them is logged as unknown (R5).
    #>
    [CmdletBinding()]
    param([string]$Action, [string[]]$Identity = @(), [string]$Reason, [string]$Noun, [string]$ShownAs)

    if (-not $ShownAs) { $ShownAs = $Action }
    [PSCustomObject]@{
        LogEntries = @(foreach ($id in $Identity) { [PSCustomObject]@{ Target = $id; Details = "UNKNOWN, the job failed: $Reason" } })
        Status     = if ($Noun) { "${ShownAs}: job failed, outcome unknown for $($Identity.Count) ${Noun}: $($Identity -join ', ') - $Reason" }
            else { "${ShownAs}: job failed, outcome unknown for $($Identity.Count) message(s), refresh the queue - $Reason" }
        Level      = 'Error'
    }
}

# --- Tables of the Queues tab ------------------------------------------------
# Built in the job. Besides the columns on the screen: RowKey finds the row again after a
# refresh, RowLevel gives the colour, RowTip lists every value of the row, SearchText is
# what the filter looks in. LastError is without the wrapping of Exchange (owner decision
# Q12), FullError has it.

function Format-RowTip {
    # 'name: value' per line, without the empty ones
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Collections.IDictionary]$Values)
    @(foreach ($name in $Values.Keys) { if ("$($Values[$name])") { "${name}: $($Values[$name])" } }) -join "`n"
}

function ConvertTo-QueueTable {
    [CmdletBinding()]
    param([array]$Queues = @())

    ConvertTo-DataTable @(foreach ($q in $Queues) {
        if ($null -eq $q) { continue }
        [PSCustomObject]@{
            RowKey        = "$($q.Identity)"
            Identity      = "$($q.Identity)"
            DeliveryType  = "$($q.DeliveryType)"
            Status        = "$($q.Status)"
            MessageCount  = $q.MessageCount
            NextHopDomain = "$($q.NextHopDomain)"
            NextRetryTime = $q.NextRetryTime
            LastError     = Get-RecipientStatusText $q.LastError
            FullError     = "$($q.LastError)"
            RowLevel      = Get-RowLevel -Kind Queue -Value $q.Status
            # What the filter of the tab looks at
            SearchText    = @($q.Identity, $q.DeliveryType, $q.Status, $q.MessageCount, $q.NextHopDomain, $q.LastError, $q.NextRetryTime | ForEach-Object { "$_" }) -join "`n"
        }
    })
}

function ConvertTo-MessageTable {
    [CmdletBinding()]
    param([array]$Messages = @())

    ConvertTo-DataTable @(foreach ($m in $Messages) {
        if ($null -eq $m) { continue }
        # '1.936 KB (1,982 bytes)', on the server and as text from a remote session
        $size = "$($m.Size)"
        [PSCustomObject]@{
            RowKey       = "$($m.Identity)"
            Identity     = "$($m.Identity)"
            MessageId    = "$($m.InternetMessageId)"
            Subject      = "$($m.Subject)"
            FromAddress  = "$($m.FromAddress)"
            Status       = "$($m.Status)"
            Size         = ($size -split ' \(')[0]
            SizeBytes    = if ($size -match '\(([^)]*\d)[^\d)]*\)') { [long]($Matches[1] -replace '\D') } else { $null }
            DateReceived = $m.DateReceived
            RetryCount   = $m.RetryCount
            LastError    = Get-RecipientStatusText $m.LastError
            FullError    = "$($m.LastError)"
            RowLevel     = Get-RowLevel -Kind Message -Value $m.Status
            RowTip       = Format-RowTip ([ordered]@{
                Subject = $m.Subject; From = $m.FromAddress; Identity = $m.Identity; 'Message-ID' = $m.InternetMessageId
                Size = $m.Size; 'Source IP' = $m.SourceIP; SCL = $m.SCL
            })
        }
    })
}

function ConvertTo-ErrorTable {
    [CmdletBinding()]
    param([array]$Events = @())

    ConvertTo-DataTable @(foreach ($e in $Events) {
        if ($null -eq $e) { continue }
        [PSCustomObject]@{
            RowKey          = "$(if ($e.Timestamp -is [datetime]) { $e.Timestamp.Ticks } else { $e.Timestamp })|$($e.EventId)|$($e.MessageId)|$($e.ServerHostname)|$($e.Recipients)"
            Timestamp       = $e.Timestamp
            EventId         = "$($e.EventId)"
            MessageId       = "$($e.MessageId)"
            Sender          = "$($e.Sender)"
            Recipients      = "$($e.Recipients)"
            MessageSubject  = "$($e.MessageSubject)"
            RecipientStatus = Get-RecipientStatusText $e.RecipientStatus
            FullError       = "$($e.RecipientStatus)"
            RowLevel        = Get-RowLevel -Kind Event -Value $e.EventId
            RowTip          = Format-RowTip ([ordered]@{
                Server = $e.ServerHostname; Source = $e.Source; Connector = $e.ConnectorId; 'Message-ID' = $e.MessageId
                Client = "$($e.ClientHostname) $($e.ClientIp)".Trim(); 'Original client' = $e.OriginalClientIp; Context = $e.SourceContext; Bytes = $e.TotalBytes
            })
        }
    })
}

function ConvertTo-RowFilter {
    <#
    .SYNOPSIS
        RowFilter of a DataView for a filter text: rows with it in SearchText,
        case-insensitive and literal. Empty text keeps every row.
    #>
    [CmdletBinding()]
    param([string]$Text)
    if (-not $Text) { return '' }
    "SearchText LIKE '%$(($Text -replace '([\[\]%*])', '[$1]') -replace "'", "''")%'"
}

function Get-TablePanelView {
    <#
    .SYNOPSIS
        Head of a panel with a table: Title and Info in one line with the buttons, and Empty
        for the area of the table. What was not read is in the window of Problems.
    .PARAMETER State
        Text and Level of a read (Get-QueueStateView, Get-ReadFailureView and others).
    .PARAMETER Total
        Rows that were read, or nothing when there is no answer.
    .PARAMETER Info
        Instead of the text of the state (counts of the events, what was asked).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Title, $Total, $Shown, [Parameter(Mandatory)]$State, [string]$Info)

    $count = if ($null -eq $Total) { '' } elseif ($null -ne $Shown -and $Shown -ne $Total) { " ($Shown of $Total)" } else { " ($Total)" }
    $wrong = @($State.Problems | Where-Object { $_ }).Count -gt 0
    [PSCustomObject]@{
        Title = "$Title$count"
        Info  = if ($Info) { $Info } elseif ($wrong) { "$($State.Info)" } else { $State.Text }
        Level = if ($wrong) { '' } else { $State.Level }
        Empty = Get-ProblemTableText -State $State -Total $Total
    }
}

function Get-MessageLimitView {
    # State of a good read of queue messages: a full page may not be all of them
    [CmdletBinding()]
    param([int]$Count, [int]$ResultSize, [string]$Server, [datetime]$At = (Get-Date))
    $limit = if ($Count -ge $ResultSize) { New-Problem -Kind Limit -Server $Server -Text "Only the first $ResultSize messages of the queue were read, there may be more" }
    [PSCustomObject]@{ Text = "As of $($At.ToString('HH:mm:ss'))"; Info = "As of $($At.ToString('HH:mm:ss'))"; Level = ''; At = $At; Problems = @($limit | Where-Object { $_ }) }
}

# --- Message Tracking --------------------------------------------------------

function Get-TrackingResultView {
    <#
    .SYNOPSIS
        What is missing from a tracking search: servers that were not read, servers
        that reached the result limit (R10). The reasons go last: a line on the
        screen may end before them, but not before the limit and the names.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Read, [datetime]$At = (Get-Date))

    $note = Format-TrackingLimitNote -Servers $Read.LimitedServers -ResultSize $Read.ResultSize
    $parts = @()
    if ($note) { $parts += $note }
    if (@($Read.Errors).Count -gt 0) {
        $names = @(foreach ($reason in $Read.Errors) { ("$reason" -split ':', 2)[0] })
        $parts += "INCOMPLETE, servers not read: $($names -join ', '). $(@($Read.Errors) -join '; ')"
    }
    [PSCustomObject]@{ Level = $(if ($parts) { 'Error' } else { '' }); Missing = $parts -join ' | '; At = $At
        Problems = @(Get-ReadProblem -Errors $Read.Errors -LimitedServers $Read.LimitedServers -ResultSize $Read.ResultSize) }
}

function Get-TrackingEventName {
    # What the EventId box of the Message Tracking tab offers
    'All', 'RECEIVE', 'SEND', 'DELIVER', 'SUBMIT', 'FAIL', 'DSN', 'DEFER', 'EXPAND', 'REDIRECT', 'RESOLVE', 'TRANSFER', 'POISONMESSAGE'
}

function ConvertTo-TrackingTable {
    <#
    .SYNOPSIS
        Table of tracking events for the window: their columns, and besides them RowKey,
        RowLevel and FullError as in the tables of the Queues tab, SameMessage for the
        highlight of one message, RowIndex as the place of the event in the list.
    .DESCRIPTION
        RowKey is unique. Exchange logs events of one message with the same time and
        name, one per recipient or connector; events equal in everything get a number.
        Nothing is computed twice for equal values: 20000 rows come here (docs/gui-wpf.md, 3.3).
    #>
    [CmdletBinding()]
    param([array]$Events = @())

    $table = ConvertTo-DataTable $Events
    if ($null -eq $table) { return }
    $parts = @('EventId', 'Source', 'ServerHostname', 'InternalMessageId', 'MessageId', 'ConnectorId', 'Recipients', 'RecipientStatus' | Where-Object { $table.Columns.Contains($_) })
    $hasStatus = $table.Columns.Contains('RecipientStatus')
    foreach ($name in 'RowKey', 'RowLevel', 'FullError') { [void]$table.Columns.Add($name) }
    [void]$table.Columns.Add('SameMessage', [bool])
    [void]$table.Columns.Add('RowIndex', [int])

    $times = @{}
    $levels = @{}
    $texts = @{}
    $index = 0
    $table.BeginLoadData()
    foreach ($row in $table.Rows) {
        $at = $row['Timestamp']
        if ($at -is [datetime]) { $at = $at.Ticks }
        $key = "$at|$(@(foreach ($name in $parts) { $row[$name] }) -join '|')"
        # Without regard to case, as Set-GridTable looks for them
        $times[$key] = 1 + [int]$times[$key]
        $row['RowKey'] = if ($times[$key] -gt 1) { "$key|$($times[$key])" } else { $key }

        $id = "$($row['EventId'])"
        if (-not $levels.ContainsKey($id)) { $levels[$id] = Get-RowLevel -Kind Event -Value $id }
        $row['RowLevel'] = $levels[$id]
        if ($hasStatus) {
            $status = "$($row['RecipientStatus'])"
            if ($status) {
                if (-not $texts.ContainsKey($status)) { $texts[$status] = Get-RecipientStatusText $status }
                $row['FullError'] = $status
                $row['RecipientStatus'] = $texts[$status]
            }
        }
        $row['SameMessage'] = $false
        $row['RowIndex'] = $index++
    }
    $table.EndLoadData()
    return , $table
}

function Format-TrackingSearch {
    <#
    .SYNOPSIS
        Which search the rows on the screen answer: period, time of the answer, servers,
        filters. The fields and the scope may have been changed since.
    .PARAMETER Search
        Parameters of the search (New-TrackingSearchParams).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search, [datetime]$At = (Get-Date))

    $text = "$(Format-TrackingTime $Search.Start) - $(Format-TrackingTime $Search.End), as of $($At.ToString('HH:mm:ss'))"
    $servers = @($Search.Server | Where-Object { $_ })
    if ($servers.Count -gt 3) { $text += " | $($servers.Count) servers" } elseif ($servers.Count -gt 0) { $text += " | $($servers -join ', ')" }
    $filters = @(foreach ($name in 'MessageId', 'Sender', 'Recipient', 'Subject', 'EventId') { if ($Search[$name]) { "${name}: $($Search[$name])" } })
    if ($filters.Count -gt 0) { $text += " | $($filters -join ', ')" }
    $text
}

function Format-MessagePath {
    <#
    .SYNOPSIS
        Path of one message, step by step, from the events of a tracking search. The
        server whose log has the event is LoggedBy; ServerHostname is a field of the event,
        for SEND it is the next hop.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$MessageId, [array]$Events = @())

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("Message Path for: $MessageId")
    [void]$sb.AppendLine('=' * 70)
    $step = 1
    foreach ($entry in Sort-ByTime @($Events | Where-Object { $_.MessageId -eq $MessageId })) {
        $time = $entry.Timestamp -as [datetime]
        [void]$sb.AppendLine("Step $step`: [$($entry.EventId)] $(if ($time) { $time.ToString('yyyy-MM-dd HH:mm:ss', [cultureinfo]::InvariantCulture) } else { $entry.Timestamp })")
        [void]$sb.AppendLine("  Logged by: $($entry.LoggedBy)  Source: $($entry.Source)  ServerHostname: $($entry.ServerHostname)")
        [void]$sb.AppendLine("  Sender: $($entry.Sender)  Recipients: $($entry.Recipients)")
        if ($entry.PSObject.Properties['ConnectorId'] -and $entry.ConnectorId) {
            [void]$sb.AppendLine("  Connector: $($entry.ConnectorId)")
        }
        [void]$sb.AppendLine('')
        $step++
    }
    $sb.ToString()
}

function Get-CrossTraceView {
    <#
    .SYNOPSIS
        Result of Trace-CrossServerMessage: the events, and by name the servers that
        did not answer, with the reason, or have more events than were read.
    #>
    [CmdletBinding()]
    param([array]$Rows = @(), [string]$ScopeError)

    $events = @($Rows | Where-Object { $_ -and $_.EventId -notin 'QUERY_ERROR', 'QUERY_LIMIT' })
    $limited = @($Rows | Where-Object { $_ -and $_.EventId -eq 'QUERY_LIMIT' })
    $failed = @($Rows | Where-Object { $_ -and $_.EventId -eq 'QUERY_ERROR' })
    $missing = @($failed | ForEach-Object { "$($_.ServerHostname)" })
    $reasons = @($failed | ForEach-Object { "$($_.ServerHostname): $($_.SourceContext)" })
    if ($ScopeError) { $missing += 'server list'; $reasons += "server list: $ScopeError" }
    $text = "$($events.Count) events"
    if ($limited.Count -gt 0) { $text += " | LIMIT REACHED, there are more events: $(@($limited | ForEach-Object { "$($_.ServerHostname)" }) -join ', ')" }
    # All names first: the reasons may not fit into the line
    if ($missing.Count -gt 0) { $text += " | INCOMPLETE, not read: $($missing -join ', '). $($reasons -join '; ')" }
    [PSCustomObject]@{
        Events = $events
        Text   = $text
        Level  = if ($missing.Count + $limited.Count -gt 0) { 'Error' } else { '' }
    }
}

# --- Transport logs ----------------------------------------------------------

function ConvertTo-LogPathTable {
    <#
    .SYNOPSIS
        Result of Get-TransportLogPaths as a hashtable of texts by log key.
    #>
    [CmdletBinding()]
    param($Paths)

    $table = @{}
    foreach ($key in 'SendProtocolLog', 'ReceiveProtocolLog', 'MessageTrackingLog', 'ConnectivityLog', 'RoutingTableLog', 'PipelineTracingPath', 'ServerName',
        'FrontendSendProtocolLog', 'FrontendReceiveProtocolLog', 'FrontendConnectivityLog', 'FrontendError') {
        $table[$key] = "$($Paths.$key)"
    }
    $table
}

function Get-LogTypePath {
    <#
    .SYNOPSIS
        Path of a log type as the window names it ('Send Protocol', ...). Empty
        when the paths or the type are not known (for example 'Custom...').
    #>
    [CmdletBinding()]
    param([hashtable]$Paths, [string]$LogType)

    $key = switch ($LogType) {
        'Send Protocol'    { 'SendProtocolLog' }
        'Receive Protocol' { 'ReceiveProtocolLog' }
        'Frontend Send Protocol'    { 'FrontendSendProtocolLog' }
        'Frontend Receive Protocol' { 'FrontendReceiveProtocolLog' }
        'Frontend Connectivity'     { 'FrontendConnectivityLog' }
        'Message Tracking' { 'MessageTrackingLog' }
        'Connectivity'     { 'ConnectivityLog' }
        'Routing Table'    { 'RoutingTableLog' }
        'Pipeline Tracing' { 'PipelineTracingPath' }
    }
    if ($Paths -and $key) { "$($Paths[$key])" } else { '' }
}

function Get-LogPathView {
    <#
    .SYNOPSIS
        Why a type has no path: Text for the line of the field, and Problems.
    .PARAMETER Reason
        Why the server gave no paths at all.
    #>
    [CmdletBinding()]
    param([hashtable]$Paths, [string]$LogType, [string]$Reason, [datetime]$At = (Get-Date))

    $problem = $null
    if ($Reason) { $problem = New-Problem -Kind Failed -Text $Reason }
    elseif ($Paths -and $LogType -ne 'Custom...' -and -not (Get-LogTypePath -Paths $Paths -LogType $LogType)) {
        $problem = if ($LogType -like 'Frontend *' -and $Paths['FrontendError']) { New-Problem -Kind Failed -Text $Paths['FrontendError'] -Server $Paths['ServerName'] -Part 'Front End service' }
            else { New-Problem -Kind Incomplete -Text "The server has no path for $LogType" -Server $Paths['ServerName'] }
    }
    $text = if (-not $problem) { '' } elseif ($problem.Kind -eq 'Failed') { 'Log paths not read, see Problems' } else { "No path for $LogType, see Problems" }
    [PSCustomObject]@{ Text = $text; At = $At; Problems = @($problem | Where-Object { $_ }) }
}

function Format-LoggingState {
    <#
    .SYNOPSIS
        One line about the logs of a server: protocol logging per connector type
        (on/total, receive connectors per service), connectivity, tracking, pipeline tracing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Status)

    $parts = @()
    foreach ($t in 'SendProtocol', 'ReceiveProtocol', 'FrontendReceiveProtocol') {
        $v = Get-ProtocolLoggingView -Status $Status -LogType $t
        $name = switch ($t) { 'SendProtocol' { 'Send' } 'ReceiveProtocol' { 'Recv' } default { 'Frontend recv' } }
        $parts += if ($v.Known) { "${name}: $($v.On)/$($v.Total)" } else { "${name}: ?" }
    }
    $parts += if ($Status.ConnectivityLogEnabled) { 'Conn:ON' } else { 'Conn:OFF' }
    $parts += if ($Status.MessageTrackingLogEnabled) { 'Track:ON' } else { 'Track:OFF' }
    $parts += if ($Status.PipelineTracingEnabled) { 'Pipe:ON' } else { 'Pipe:OFF' }
    $parts -join ' | '
}

function Get-LoggingPanelView {
    <#
    .SYNOPSIS
        Protocol logging of one connector type for the window: Summary, and the
        connectors that log now (On) and that do not (Off), both also when only some
        of them do. FrontendSendProtocol has no connectors: On is the level of the
        service, Off says what sets it.
    .PARAMETER Status
        Of Get-TransportLoggingStatus, or nothing when it was not read.
    .PARAMETER Reason
        Why it could not be read.
    #>
    [CmdletBinding()]
    param($Status, [string]$Reason, [Parameter(Mandatory)][ValidateSet('SendProtocol', 'ReceiveProtocol', 'FrontendSendProtocol', 'FrontendReceiveProtocol')][string]$LogType, [datetime]$At = (Get-Date))

    $panel = [PSCustomObject]@{ Summary = ''; SummaryLevel = ''; On = ''; OnLevel = ''; Off = ''; OffLevel = ''; At = $At; Problems = @() }
    if ($Reason) {
        $panel.Summary = "Not read at $($At.ToString('HH:mm:ss')), see Problems"
        $panel.Problems = @(New-Problem -Kind Failed -Text $Reason)
        return $panel
    }
    if ($LogType -eq 'FrontendSendProtocol') {
        if (-not $Status) { $panel.Summary = 'State of the Front End service not read yet'; return $panel }
        $panel.Summary = "$(Format-LoggingState -Status $Status) (as of $($At.ToString('HH:mm:ss')))"
        if (-not $Status.FrontendIntraOrgLevel) {
            $panel.On = 'Front End service: not read, see Problems'
            $panel.Problems = @(New-Problem -Kind Failed -Text $Status.FrontendError -Server $Status.ServerName -Part 'Front End service')
            return $panel
        }
        $panel.On = "Front End service on $($Status.ServerName), to the mailbox servers: $($Status.FrontendIntraOrgLevel) (IntraOrgConnectorProtocolLoggingLevel)"
        $panel.OnLevel = if ($Status.FrontendIntraOrgLevel -eq 'Verbose') { 'Ok' } else { 'Warning' }
        $panel.Off = 'No connector sets this, so Enable and Disable are off. Send connectors that go through the Front End service: see Send Protocol'
        return $panel
    }
    $view = Get-ProtocolLoggingView -Status $Status -LogType $LogType
    $kind = $view.Kind.ToLowerInvariant()
    if (-not $Status) { $panel.Summary = "State of the $kind connectors not read yet"; return $panel }
    $panel.Summary = "$(Format-LoggingState -Status $Status) (as of $($At.ToString('HH:mm:ss')))"
    if (-not $view.Known) {
        $panel.On = "$($view.Kind) connectors: not read, see Problems"
        $panel.Problems = @(New-Problem -Kind Failed -Text $view.Reason -Server $Status.ServerName -Part "$kind connectors")
        return $panel
    }
    if ($view.Total -eq 0) { $panel.On = "There are no $kind connectors"; return $panel }
    $names = { param([string[]]$Name) if ($Name.Count -gt 0) { $Name -join ', ' } else { 'none' } }
    $panel.On = "Logging now ($($view.Logging.Count) of $($view.Total) $kind): $(& $names $view.Logging)"
    $panel.Off = "Not logging ($($view.Silent.Count) of $($view.Total) $kind): $(& $names $view.Silent)"
    if ($view.Logging.Count -gt 0) { $panel.OnLevel = 'Ok' }
    if ($view.Silent.Count -gt 0) { $panel.OffLevel = 'Warning' }
    $panel
}

# --- Logs tab ----------------------------------------------------------------

function Get-LogTypeName {
    # Log types a mode of the tab offers; 'Custom...' keeps the path that is there
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Protocol', 'Connectivity', 'Search')][string]$Mode)
    switch ($Mode) {
        'Protocol'     { 'Send Protocol', 'Receive Protocol', 'Frontend Send Protocol', 'Frontend Receive Protocol' }
        'Connectivity' { 'Connectivity', 'Frontend Connectivity' }
        'Search'       {
            'Send Protocol', 'Receive Protocol', 'Frontend Send Protocol', 'Frontend Receive Protocol', 'Message Tracking',
            'Connectivity', 'Frontend Connectivity', 'Routing Table', 'Pipeline Tracing', 'Custom...'
        }
    }
}

function Get-LogColumn {
    <#
    .SYNOPSIS
        Columns of a log table for the names of the #Fields lines: Field, Name (of the
        column in the table), Width (0 takes the rest), MinWidth. The name goes into a
        binding '[name]' and into the sorting, so it has only characters that mean
        nothing there, and differs from the columns the window adds.
    #>
    [CmdletBinding()]
    param([string[]]$Field = @())

    $taken = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($name in 'RowKey', 'RowIndex', 'SearchText') { [void]$taken.Add($name) }
    $fields = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $wide = 'data', 'context', 'description', 'MatchLine'
    $list = @(foreach ($f in $Field) {
        # A field of the same name in other letters is the same property of a row
        if (-not $f -or -not $fields.Add($f)) { continue }
        $name = $f -replace '[^\w\-]', '_' -replace '^(?=\d+$)', '_'
        $base = $name
        for ($n = 2; -not $taken.Add($name); $n++) { $name = "${base}_$n" }
        # Together they leave room for data and context in 1680, else WPF narrows them all
        $width = switch ($f) {
            '_SourceFile'     { 195 }
            'File'            { 190 }
            'LineNumber'      { 100 }
            'FilePath'        { 240 }
            'date-time'       { 180 }
            'connector-id'    { 170 }
            'session-id'      { 145 }
            'session'         { 145 }
            'sequence-number' { 125 }
            'event'           { 60 }
            'local-endpoint'  { 150 }
            'remote-endpoint' { 150 }
            default           { if ($wide -contains $f) { 0 } else { 140 } }
        }
        # In a window of 1280 all of them shrink, but not until nothing can be read
        $least = switch ($f) {
            '_SourceFile'     { 150 }
            'date-time'       { 180 }
            'local-endpoint'  { 120 }
            'remote-endpoint' { 120 }
            'sequence-number' { 90 }
            'event'           { 60 }
            default           { if ($width -eq 0) { 160 } else { 80 } }
        }
        [PSCustomObject]@{ Field = $f; Name = $name; Width = $width; MinWidth = $least }
    })
    # One column at least fills the table
    if ($list.Count -gt 0 -and @($list | Where-Object { $_.Width -eq 0 }).Count -eq 0) { $list[-1].Width = 0; $list[-1].MinWidth = 160 }
    $list
}

function ConvertTo-LogTable {
    <#
    .SYNOPSIS
        Table of log rows: a column per item of Get-LogColumn, and RowKey, RowIndex and
        SearchText as in the other tables.
    .DESCRIPTION
        Values are the text of the log. Only a column in which every value is a whole
        number is one of numbers, so that it sorts 2 before 10. 50000 rows come here:
        no pipeline per row.
    #>
    [CmdletBinding()]
    param([array]$Rows = @(), [array]$Columns = @())

    if ($Rows.Count -eq 0 -or $Columns.Count -eq 0) { return }
    $fields = [string[]]@($Columns | ForEach-Object { $_.Field })
    $width = $fields.Count
    $number = New-Object 'bool[]' $width
    $text = New-Object 'bool[]' $width
    # Not '007': as a number it would lose its zeros
    $whole = New-Object System.Text.RegularExpressions.Regex '^(0|-?[1-9][0-9]{0,17})$'
    $times = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([StringComparer]::OrdinalIgnoreCase)
    $list = New-Object 'System.Collections.Generic.List[object[]]' $Rows.Count
    $index = 0
    foreach ($row in $Rows) {
        $values = [object[]]::new($width + 3)
        # Join takes a list of objects for one value
        $texts = [string[]]::new($width)
        for ($c = 0; $c -lt $width; $c++) {
            $v = [string]$row.($fields[$c])
            if ($v.Length -eq 0) { continue }
            $values[$c] = $v
            $texts[$c] = $v
            if ($text[$c]) { continue }
            if ($whole.IsMatch($v)) { $number[$c] = $true } else { $text[$c] = $true }
        }
        $all = [string]::Join("`n", $texts)
        # The same line may stand in a log twice
        $n = 0
        [void]$times.TryGetValue($all, [ref]$n)
        $times[$all] = $n + 1
        $values[$width] = if ($n -gt 0) { "$all|$($n + 1)" } else { $all }
        $values[$width + 1] = $index++
        $values[$width + 2] = $all
        $list.Add($values)
    }

    $table = New-Object System.Data.DataTable
    for ($c = 0; $c -lt $width; $c++) {
        $number[$c] = $number[$c] -and -not $text[$c]
        [void]$table.Columns.Add($Columns[$c].Name, $(if ($number[$c]) { [long] } else { [string] }))
    }
    [void]$table.Columns.Add('RowKey', [string])
    [void]$table.Columns.Add('RowIndex', [int])
    [void]$table.Columns.Add('SearchText', [string])
    $table.BeginLoadData()
    foreach ($values in $list) {
        for ($c = 0; $c -lt $width; $c++) { if ($number[$c] -and $null -ne $values[$c]) { $values[$c] = [long]$values[$c] } }
        [void]$table.Rows.Add($values)
    }
    $table.EndLoadData()
    return ,$table
}

function Get-LogTableRead {
    <#
    .SYNOPSIS
        Read logs for the window, in the job: Rows, Unread, Info (New-LogReadInfo),
        Columns and Table.
    .PARAMETER Reader
        The parser of lib/Core.ps1 that is called with Arguments.
    .PARAMETER Field
        Columns of a reader whose rows are not those of a #Fields line.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reader, [Parameter(Mandatory)][hashtable]$Arguments, [int]$MaxRows, [string[]]$Field = @())

    $info = New-LogReadInfo
    $unread = New-Object System.Collections.ArrayList
    $rows = @(& $Reader @Arguments -MaxRows $MaxRows -Info $info -Unread $unread)
    $columns = @(Get-LogColumn -Field $(if ($Field.Count -gt 0) { $Field } else { @('_SourceFile') + $info.Fields }))
    $table = ConvertTo-LogTable -Rows $rows -Columns $columns
    [PSCustomObject]@{ Rows = $rows; Unread = @($unread); Info = $info; MaxRows = $MaxRows; Columns = $columns; Table = $table }
}

function Get-LogTableState {
    <#
    .SYNOPSIS
        State of a log read: what is missing from the rows, as Text for the status line,
        the names first and the reasons last because it may be cut, and as Problems. An
        invalid regex is an answer to what was typed: it stands beside the field, no problem.
    .PARAMETER Path
        Folder of the logs: a share tells the server.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Read, [string]$Path, [datetime]$At = (Get-Date))

    $names = {
        param([string[]]$Name)
        "$(@($Name | Select-Object -First 5) -join ', ')$(if ($Name.Count -gt 5) { " and $($Name.Count - 5) more" })"
    }
    $info = $Read.Info
    $unread = @($Read.Unread | Where-Object { $_ })
    $bare = @($info.NoFields | Where-Object { $_ })
    $parts = @()
    $reasons = @()
    if ($unread.Count -gt 0) {
        $parts += "INCOMPLETE, $($unread.Count) log file(s) not read: $(& $names @($unread | ForEach-Object { $_.File }))"
        $reasons += "First reason: $("$($unread[0].Reason)".TrimEnd('.'))"
    }
    if ($bare.Count -gt 0) { $parts += "INCOMPLETE, rows without a #Fields line left out in $($bare.Count) file(s): $(& $names $bare)" }
    if ($info.StoppedIn) {
        $left = $info.Files - $info.Read - $unread.Count
        $parts += "ROW LIMIT, only the first $($Read.MaxRows) rows: stopped in $($info.StoppedIn)$(if ($left -gt 0) { ", $left more file(s) not opened" })"
    }
    if ($info.Found -gt $info.Files) { $parts += "FILE LIMIT, only the newest $($info.Files) of $($info.Found) files" }
    if ($info.PatternError) {
        $parts += 'INVALID REGEX, searched as plain text'
        $reasons += "Regex: $($info.PatternError)"
    }
    $about = @{ Server = Get-LogServer -Path $Path }
    # More names than anybody reads make the window long
    $files = { param([string[]]$Name) "$($Name.Count) file(s): $(@($Name | Select-Object -First 20) -join ', ')$(if ($Name.Count -gt 20) { ' and more' })" }
    $problems = @(
        # Files with the same reason together: it mostly has the path of its file in it
        foreach ($g in $unread | Group-Object { "$($_.Reason)" -replace "'[^']*$([regex]::Escape("$($_.File)"))'", "'...'" }) {
            New-Problem -Kind Incomplete -Text $g.Name -Detail (& $files @($g.Group | ForEach-Object { $_.File })) @about
        }
        if ($bare.Count -gt 0) { New-Problem -Kind Incomplete -Text 'Rows without a #Fields line were left out' -Detail (& $files $bare) @about }
        if ($info.StoppedIn) { New-Problem -Kind Limit -Text "Only the first $($Read.MaxRows) rows were read: stopped in $($info.StoppedIn)$(if ($left -gt 0) { ", $left more file(s) not opened" })" @about }
        if ($info.Found -gt $info.Files) { New-Problem -Kind Limit -Text "Only the newest $($info.Files) of $($info.Found) files were read" @about }
    )
    [PSCustomObject]@{ Text = ($parts + $reasons) -join '. '; Level = $(if ($problems.Count -gt 0) { 'Error' } else { '' }); At = $At; Problems = $problems }
}

function Get-LogServer {
    # Server of a share, for the problems of a read of its logs
    [CmdletBinding()]
    param([string]$Path)
    if ($Path -match '^\\\\(?![?.]\\)([^\\]+)') { $Matches[1] } else { 'This computer' }
}

function Format-LogRequest {
    <#
    .SYNOPSIS
        Which question the rows of a log table answer, in one line. The path is last: it
        is the longest.
    .PARAMETER Read
        Of Get-LogTableRead; without it the line is about a read that failed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asked, $Read, [string]$RowFilter, $At)

    $parts = @(if ($Asked.Type -eq 'Custom...') { 'Custom path' } elseif ($Asked.Typed) { "$($Asked.Type) (path entered by hand)" } else { $Asked.Type })
    if ($Asked.Pattern) { $parts += "pattern '$($Asked.Pattern)'" }
    if ($Asked.Filter) { $parts += "filter '$($Asked.Filter)'" }
    if ($RowFilter) { $parts += "rows with '$RowFilter'" }
    $parts += if ($Read) { "$($Read.Info.Read) file(s) read" } else { "up to $($Asked.MaxFiles) file(s)" }
    if ($At) { $parts += "as of $($At.ToString('HH:mm:ss'))" }
    $parts += $Asked.Path
    $parts -join ' | '
}

function Read-LogFileLimit {
    # The number of files as it was typed: Value, or Error
    [CmdletBinding()]
    param([string]$Text)
    $n = 0
    if ([int]::TryParse($Text.Trim(), [ref]$n) -and $n -ge 1 -and $n -le 500) { return [PSCustomObject]@{ Value = $n; Error = '' } }
    [PSCustomObject]@{ Value = 0; Error = 'Max files: a whole number from 1 to 500' }
}

function Format-LogRow {
    # The selected row in full: the lines around a match, or every field of a log line
    [CmdletBinding()]
    param($Row)
    if ($null -eq $Row) { return '' }
    if ($null -ne $Row.PSObject.Properties['Context'] -and $null -ne $Row.PSObject.Properties['MatchLine']) { return "$($Row.FilePath)`r`n$("$($Row.Context)" -replace "`r?`n", "`r`n")" }
    @(foreach ($p in $Row.PSObject.Properties) { "$($p.Name): $($p.Value)" }) -join "`r`n"
}

# --- Header Analyzer ---------------------------------------------------------

function Format-HeaderSummary {
    <#
    .SYNOPSIS
        Summary text of parsed headers (result of Parse-EmailHeaders).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)

    $sb = [System.Text.StringBuilder]::new()
    if ($Result.MessageId)  { [void]$sb.AppendLine("Message-ID : $($Result.MessageId)") }
    if ($Result.From)       { [void]$sb.AppendLine("From       : $($Result.From)") }
    if ($Result.To)         { [void]$sb.AppendLine("To         : $($Result.To)") }
    if ($Result.Subject)    { [void]$sb.AppendLine("Subject    : $($Result.Subject)") }
    if ($Result.Date)       { [void]$sb.AppendLine("Date       : $($Result.Date)") }
    if ($Result.ReturnPath) { [void]$sb.AppendLine("Return-Path: $($Result.ReturnPath)") }
    [void]$sb.AppendLine('')
    if ($Result.SPF)        { [void]$sb.AppendLine("SPF        : $($Result.SPF)") }
    if ($Result.DKIM)       { [void]$sb.AppendLine("DKIM       : $($Result.DKIM)") }
    if ($Result.DMARC)      { [void]$sb.AppendLine("DMARC      : $($Result.DMARC)") }
    if ($Result.DKIMSignatures -and $Result.DKIMSignatures.Count -gt 0) {
        foreach ($ds in $Result.DKIMSignatures) {
            [void]$sb.AppendLine("DKIM-Sig   : d=$($ds.Domain) s=$($ds.Selector) a=$($ds.Algorithm)")
        }
    }
    if ($Result.ARC) {
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine("ARC        : i=$($Result.ARC.Instance) d=$($Result.ARC.Domain) cv=$($Result.ARC.CV)")
        if ($Result.ARC.AuthResults) { [void]$sb.AppendLine("ARC-Auth   : $($Result.ARC.AuthResults)") }
    }
    if ($Result.Hops) {
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine("Total Hops : $(($Result.Hops | Measure-Object).Count)")
    }
    $sb.ToString()
}

function Get-HopRows {
    # Table rows of the hops, numbered from the sender on
    [CmdletBinding()]
    param([array]$Hops = @())

    $n = 1
    foreach ($hop in $Hops) {
        if ($null -eq $hop) { continue }
        [PSCustomObject]@{
            '#'       = $n
            From      = "$($hop.From)"
            By        = "$($hop.By)"
            With      = "$($hop.With)"
            TLS       = "$($hop.TLS)"
            Timestamp = "$($hop.Timestamp)"
            Delay     = "$($hop.Delay)"
        }
        $n++
    }
}

function Get-HeaderRows {
    <#
    .SYNOPSIS
        Table rows (Header, Value): every X- header, then ARC, DKIM and other
        notable ones. A repeated header gives one row per value.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)

    $rowsOf = {
        param($name, $value)
        if ($value -is [System.Collections.Generic.List[string]]) {
            foreach ($v in $value) { [PSCustomObject]@{ Header = $name; Value = $v } }
        } else {
            [PSCustomObject]@{ Header = $name; Value = "$value" }
        }
    }
    if ($Result.XHeaders -and $Result.XHeaders.Count -gt 0) {
        foreach ($key in $Result.XHeaders.Keys) { & $rowsOf $key $Result.XHeaders[$key] }
    }
    $notable = @('Arc-Seal', 'Arc-Authentication-Results', 'Arc-Message-Signature',
                 'Dkim-Signature', 'DKIM-Signature', 'List-Unsubscribe', 'List-Unsubscribe-Post',
                 'Received-SPF', 'Content-Type', 'Content-Transfer-Encoding', 'Mime-Version')
    foreach ($name in $notable) {
        if ($Result.AllHeaders -and $Result.AllHeaders.Contains($name)) { & $rowsOf $name $Result.AllHeaders[$name] }
    }
}

function ConvertTo-HopTable {
    <#
    .SYNOPSIS
        Table of the hops for the window: the rows of Get-HopRows with Number for '#',
        SortTime and SortDelay to sort by (the shown values are texts), RowKey, RowLevel.
    #>
    [CmdletBinding()]
    param([array]$Hops = @())

    $known = @(foreach ($hop in $Hops) { if ($null -ne $hop) { $hop } })
    ConvertTo-DataTable @(foreach ($row in Get-HopRows -Hops $known) {
        $hop = $known[$row.'#' - 1]
        [PSCustomObject]@{
            RowKey    = "$($row.'#')|$($row.From)|$($row.By)|$($row.Timestamp)"
            Number    = $row.'#'
            From      = $row.From
            By        = $row.By
            With      = $row.With
            TLS       = $row.TLS
            Timestamp = $row.Timestamp
            SortTime  = if ($hop.Timestamp -is [datetime]) { $hop.Timestamp } else { $null }
            Delay     = $row.Delay
            SortDelay = if ($hop.Delay -is [timespan]) { $hop.Delay.TotalSeconds } else { $null }
            # A delay that is not known is not a short one
            RowLevel  = if ($row.Delay) { Get-RowLevel -Kind Hop -Value $row.Delay } else { '' }
        }
    })
}

function ConvertTo-HeaderTable {
    # Table of the rows of Get-HeaderRows
    [CmdletBinding()]
    param([array]$Rows = @())
    $n = 0
    ConvertTo-DataTable @(foreach ($row in $Rows) {
        if ($null -eq $row) { continue }
        $n++
        [PSCustomObject]@{ RowKey = "$n|$($row.Header)"; Header = "$($row.Header)"; Value = "$($row.Value)" }
    })
}

function Get-HeaderAnalysisView {
    <#
    .SYNOPSIS
        What the Header Analyzer tab shows for one result of Parse-EmailHeaders:
        Summary, HopTable, HeaderTable and the State over them.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result, [datetime]$At = (Get-Date))

    $hops = @(foreach ($hop in $Result.Hops) { if ($null -ne $hop) { $hop } })
    $rows = @(Get-HeaderRows -Result $Result)
    $found = $Result.AllHeaders -and $Result.AllHeaders.Count -gt 0
    $asOf = "at $($At.ToString('HH:mm:ss'))"
    [PSCustomObject]@{
        Summary     = if ($found) { Format-HeaderSummary -Result $Result } else { '' }
        Hops        = $hops
        HopTable    = ConvertTo-HopTable $hops
        HeaderCount = $rows.Count
        HeaderTable = ConvertTo-HeaderTable $rows
        State       = if ($found) { [PSCustomObject]@{ Text = "Analyzed $asOf"; Level = '' } }
            else { [PSCustomObject]@{ Text = "Analyzed ${asOf}: no header was found in this text"; Level = 'Warning' } }
    }
}

# --- Diagnostics -------------------------------------------------------------

function Format-DnsHealthSection {
    [CmdletBinding()]
    param($Result, [string]$Title)

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("---------- $Title ----------")
    if (-not $Result) {
        [void]$sb.AppendLine('  (no data)')
        return $sb.ToString()
    }

    [void]$sb.AppendLine("Health: $("$($Result.Health)".ToUpper())")
    if ($Result.Issues.Count -gt 0) {
        [void]$sb.AppendLine("Issues: $($Result.Issues -join '; ')")
    }
    [void]$sb.AppendLine('')
    # A part the resolver did not answer about is not missing
    $none = {
        param($part, $text)
        $reason = @($Result.Unread | Where-Object { $_.Part -eq $part } | ForEach-Object { $_.Reason } | Select-Object -Unique)
        if ($reason) { [void]$sb.AppendLine("  NOT READ: $($reason -join '; ')") } elseif ($text) { [void]$sb.AppendLine("  $text") }
    }

    [void]$sb.AppendLine('--- MX RECORDS ---')
    if ($Result.MX -and ($Result.MX | Measure-Object).Count -gt 0) {
        foreach ($mx in $Result.MX) {
            $ip = if (@($Result.Unread | Where-Object { $_.Part -eq "address of $($mx.MailServer)" }).Count -gt 0) { 'not read' } else { $mx.IP }
            [void]$sb.AppendLine("  Priority: $($mx.Priority)  Server: $($mx.MailServer)  IP: $ip")
        }
    } else { & $none 'MX' 'No MX records found' }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('--- SPF ---')
    if ($Result.SPF.Record) {
        [void]$sb.AppendLine("  Record: $($Result.SPF.Record)")
        [void]$sb.AppendLine("  Qualifier: $($Result.SPF.Qualifier)")
    } else { & $none 'SPF' 'No SPF record' }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('--- DKIM ---')
    if ($Result.DKIM.Record) {
        [void]$sb.AppendLine("  Selector: $($Result.DKIM.Selector)")
        [void]$sb.AppendLine("  Key Type: $($Result.DKIM.KeyType)")
        [void]$sb.AppendLine("  Record: $($Result.DKIM.Record)")
    } else { & $none 'DKIM' 'No DKIM record found' }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('--- DMARC ---')
    if ($Result.DMARC.Record) {
        [void]$sb.AppendLine("  Record: $($Result.DMARC.Record)")
        [void]$sb.AppendLine("  Policy: $($Result.DMARC.Policy)")
        [void]$sb.AppendLine("  Subdomain Policy: $($Result.DMARC.SubdomainPolicy)")
        [void]$sb.AppendLine("  Percentage: $($Result.DMARC.Percentage)")
        [void]$sb.AppendLine("  Report URI: $($Result.DMARC.ReportUri)")
    } else { & $none 'DMARC' 'No DMARC record' }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('--- AUTODISCOVER ---')
    $ad = $Result.Autodiscover
    if ($ad -and $ad.Found) {
        if ($ad.CName) {
            [void]$sb.AppendLine("  $($ad.HostName) CNAME -> $($ad.CName)")
        }
        if ($ad.IPAddresses -and @($ad.IPAddresses).Count -gt 0) {
            [void]$sb.AppendLine("  $($ad.HostName) A: $(@($ad.IPAddresses) -join ', ')")
        }
        if ($ad.SRV) {
            [void]$sb.AppendLine("  SRV _autodiscover._tcp -> $($ad.SRV.Target):$($ad.SRV.Port) (priority $($ad.SRV.Priority))")
        }
        & $none 'Autodiscover'
    } else { & $none 'Autodiscover' 'No Autodiscover records (A/CNAME/SRV)' }

    return $sb.ToString()
}

function Get-DnsHealthView {
    <#
    .SYNOPSIS
        Text and status of a DNS check: Data has Internal, External, ExternalDns
        and ExternalError.
    #>
    [CmdletBinding()]
    param([string]$Domain, [Parameter(Mandatory)]$Data)

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('=' * 60)
    [void]$sb.AppendLine("DOMAIN MAIL HEALTH: $Domain")
    [void]$sb.AppendLine('=' * 60)
    if (-not $Data.Internal -and $Data.InternalError) {
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('---------- INTERNAL VIEW (system DNS) ----------')
        [void]$sb.AppendLine("  Query failed: $($Data.InternalError)")
    } else { [void]$sb.Append((Format-DnsHealthSection -Result $Data.Internal -Title 'INTERNAL VIEW (system DNS)')) }
    if ($Data.External) {
        [void]$sb.Append((Format-DnsHealthSection -Result $Data.External -Title "EXTERNAL VIEW ($($Data.ExternalDns))"))
    } elseif ($Data.ExternalDns) {
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine("---------- EXTERNAL VIEW ($($Data.ExternalDns)) ----------")
        [void]$sb.AppendLine("  Query failed: $($Data.ExternalError)")
        if (-not $Data.ExternalReached) { [void]$sb.AppendLine('  (check firewall: outbound DNS 53/udp+tcp to the external resolver)') }
    }
    $ih = if ($Data.Internal -or -not $Data.InternalError) { "$($Data.Internal.Health)".ToUpper() } else { 'N/A' }
    $eh = if ($Data.External) { "$($Data.External.Health)".ToUpper() } else { 'N/A' }
    [PSCustomObject]@{ Text = $sb.ToString(); Status = "DNS check: internal=$ih, external=$eh" }
}

function Get-DnsPageView {
    <#
    .SYNOPSIS
        Get-DnsHealthView with State (Text, Level) for the head of the page: what was
        asked and when, and what a resolver did not answer. That it knows no such name is a
        result, so it stands in the text. Throws when there is no view at all.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Domain, [Parameter(Mandatory)]$Data, [datetime]$At = (Get-Date))

    $failed = @(
        if ($Data.InternalError) { "internal (system DNS): $($Data.InternalError)" }
        if ($Data.ExternalError) { "external ($($Data.ExternalDns)): $($Data.ExternalError)" }
        foreach ($side in 'Internal', 'External') {
            foreach ($part in $Data.$side.Unread | Where-Object { $_ } | Group-Object Part) { "$($side.ToLower()) $($part.Name): $($part.Group[0].Reason)" }
        }
    )
    $unknown = @(foreach ($side in 'Internal', 'External') { if ($Data.$side.Health -eq 'No such name') { $side.ToLower() } })
    $says = @(
        if ($failed) { "INCOMPLETE, not read: $(Format-MissingPart -Errors $failed)" }
        if ($unknown) { "NO SUCH NAME: $Domain is unknown to the $($unknown -join ' and the ') DNS" }
    )
    if (-not $Data.Internal -and -not $Data.External) { throw $(if ($failed) { $failed -join '; ' } else { 'the check returned no data' }) }
    $who = @{ Internal = 'internal (system DNS)'; External = "external ($($Data.ExternalDns))" }
    $problems = @(foreach ($side in 'Internal', 'External') {
        $why = $Data."${side}Error"
        # Not Failed: the other view is there
        if ($why) { New-Problem -Kind Incomplete -Text $why -Server $who[$side] }
        foreach ($part in $Data.$side.Unread | Where-Object { $_ } | Group-Object Part) { New-Problem -Kind Incomplete -Text $part.Group[0].Reason -Server $who[$side] -Part $part.Name }
    })
    $view = Get-DnsHealthView -Domain $Domain -Data $Data
    [PSCustomObject]@{
        Text   = if ($unknown) { "$($says[-1])`r`n$($view.Text)" } else { $view.Text }
        Status = $view.Status
        Info   = "$($view.Status -replace '^DNS check: '), external DNS: $(if ($Data.ExternalDns) { $Data.ExternalDns } else { 'not asked' }), as of $($At.ToString('HH:mm:ss'))"
        State  = [PSCustomObject]@{ Text = $says -join '. '; Level = $(if ($problems.Count -gt 0) { 'Error' } else { '' }); At = $At; Problems = $problems }
    }
}

function Get-RuleRows {
    # Table rows of transport rules
    [CmdletBinding()]
    param([array]$Rules = @())

    $Rules | Where-Object { $_ } | Select-Object Name, State, Priority, Mode, Conditions, Actions
}

function ConvertTo-RuleTable {
    # Table of the rows of Get-RuleRows; RowIndex is the place of the rule in the list
    [CmdletBinding()]
    param([array]$Rules = @())
    $n = 0
    ConvertTo-DataTable @(foreach ($row in Get-RuleRows -Rules $Rules) {
        [PSCustomObject]@{
            RowKey = "$($row.Name)"; Name = "$($row.Name)"; State = "$($row.State)"; Priority = $row.Priority; Mode = "$($row.Mode)"
            Conditions = "$($row.Conditions)"; Actions = "$($row.Actions)"; RowIndex = $n++
        }
    })
}

function Format-RuleCard {
    # Every property of one rule, one per line
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Rule)

    $sb = [System.Text.StringBuilder]::new()
    foreach ($prop in $Rule.PSObject.Properties) { [void]$sb.AppendLine("$($prop.Name): $($prop.Value)") }
    $sb.ToString()
}

function Get-CertificateRows {
    # Table rows of Exchange certificates
    [CmdletBinding()]
    param([array]$Certificates = @())

    foreach ($c in $Certificates) {
        if ($null -eq $c) { continue }
        [PSCustomObject]@{
            Subject         = $c.Subject
            Issuer          = $c.Issuer
            NotAfter        = "$($c.NotAfter)"
            DaysUntilExpiry = $c.DaysUntilExpiry
            Status          = $c.Status
            Services        = "$($c.Services)"
        }
    }
}

function ConvertTo-CertificateTable {
    # Table of the rows of Get-CertificateRows; NotAfter is a text there, SortNotAfter the time.
    # A remote session brings certificates without Services: empty would read as none
    [CmdletBinding()]
    param([array]$Certificates = @())
    $known = @(foreach ($c in $Certificates) { if ($null -ne $c) { $c } })
    $n = 0
    ConvertTo-DataTable @(foreach ($row in Get-CertificateRows -Certificates $known) {
        $c = $known[$n++]
        [PSCustomObject]@{
            RowKey = "$($c.Thumbprint)|$n"; Subject = "$($row.Subject)"; Issuer = "$($row.Issuer)"; NotAfter = $row.NotAfter
            SortNotAfter = if ($c.NotAfter -is [datetime]) { $c.NotAfter } else { $null }
            DaysUntilExpiry = $row.DaysUntilExpiry; Status = "$($row.Status)"; Services = $(if ($null -eq $c.Services) { 'not sent by the server' } else { $row.Services })
            RowLevel = Get-RowLevel -Kind Certificate -Value $row.Status
        }
    })
}

function Format-CertificateBindings {
    <#
    .SYNOPSIS
        Certificates bound to connectors, after the reads that failed.
    #>
    [CmdletBinding()]
    param([array]$Bindings = @(), [array]$Failures = @())

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('CONNECTOR CERTIFICATE BINDINGS')
    [void]$sb.AppendLine('=' * 60)
    foreach ($f in $Failures) { [void]$sb.AppendLine("ERROR: $f") }
    foreach ($b in $Bindings) {
        [void]$sb.AppendLine("[$($b.ConnectorType)] $($b.ConnectorName)")
        if ($b.CertSubject) {
            [void]$sb.AppendLine("  Cert: $($b.CertSubject)  Status: $($b.CertStatus)  Expires: $($b.CertExpiry)")
        } else {
            [void]$sb.AppendLine('  No certificate bound')
        }
        [void]$sb.AppendLine('')
    }
    $sb.ToString()
}

function Get-ServerReadView {
    <#
    .SYNOPSIS
        State of a read of one server that succeeded.
    .PARAMETER Missing
        What could not be read beside it.
    .PARAMETER Failures
        The reasons of that, for the window of Problems.
    #>
    [CmdletBinding()]
    param([string]$Server, [string]$Missing, [array]$Failures = @(), [datetime]$At = (Get-Date))
    [PSCustomObject]@{
        At = $At; Problems = @(foreach ($f in $Failures) { if ($f) { New-Problem -Kind Incomplete -Text "$f" -Server $Server } })
        Info  = "from $Server, as of $($At.ToString('HH:mm:ss'))"
        Text  = if ($Missing) { "INCOMPLETE, $Missing" } else { '' }
        Level = if ($Missing) { 'Error' } else { '' }
    }
}

# --- Statistics and reports --------------------------------------------------

function Get-StatisticsPeriodName {
    # What the Period box of the statistics offers (New-StatisticsRequest)
    'Last 1h', 'Last 6h', 'Last 24h', 'Last 7d'
}

function Get-ReportPeriodNote {
    # Which time a report is about: it is fixed in Get-TransportReportData
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ReportType)
    switch ($ReportType) {
        'Summary'  { 'Period: the last 24 hours' }
        'DSN'      { 'DSN events: the last 24 hours' }
        'Full'     { 'Current state; delivery summary and DSN events: the last 24 hours' }
        'AgentLog' { 'Current state and the last 100 log entries' }
        default    { 'Current state' }
    }
}

function ConvertTo-StatisticsTable {
    # Table of one statistics list. The first column names the row: sender, domain, hour
    [CmdletBinding()]
    param([array]$Rows = @())
    $table = ConvertTo-DataTable $Rows
    if ($null -eq $table) { return }
    [void]$table.Columns.Add('RowKey')
    foreach ($row in $table.Rows) { $row['RowKey'] = "$($row[0])" }
    return , $table
}

function Format-RequestScope {
    # Servers of a scope (Get-AppScope) for a head: their names, or how many
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Scope)
    $names = @($Scope.Server | Where-Object { $_ })
    if ($names.Count -gt 4) { "$($names.Count) servers" } else { "servers: $($names -join ', ')" }
}

function Format-ReportScope {
    <#
    .SYNOPSIS
        Format-RequestScope for the head of a report. Agents and the agent log come from
        the server the session runs on, whatever the scope is (Get-TransportReportData).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ReportType, [Parameter(Mandatory)][hashtable]$Scope, [string]$SessionServer)
    $only = "server of the session ($SessionServer)"
    switch ($ReportType) {
        { $_ -in 'AgentLog', 'Pipeline' } { "only the $only, not the scope" }
        'Full'  { "$(Format-RequestScope -Scope $Scope); agents and agent log: only the $only" }
        default { Format-RequestScope -Scope $Scope }
    }
}

function Format-MissingPart {
    # 'name: reason' of each part that was not read. All names first: the end of the
    # line may be cut on the screen
    [CmdletBinding()]
    param([array]$Errors = @())
    $parts = @($Errors | Where-Object { $_ } | ForEach-Object { ("$_" -replace '\s*[\r\n]+\s*', ' ').Trim() })
    $names = @($parts | ForEach-Object { if ($_ -match '^([^:]{1,60}): ') { $Matches[1] } } | Select-Object -Unique)
    if ($names.Count -gt 1) { "$($names -join ', ') - $($parts -join '; ')" } else { $parts -join '; ' }
}

function Get-StatisticsStateView {
    # State of loaded statistics: servers that are missing from the figures
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data, [datetime]$At = (Get-Date))
    if ($Data.Complete) { return [PSCustomObject]@{ Text = ''; Level = '' } }
    [PSCustomObject]@{ Text = "INCOMPLETE, not read: $(Format-MissingPart -Errors $Data.Errors)"; Level = 'Error'; At = $At; Problems = @(Get-ReadProblem -Errors $Data.Errors) }
}

function Get-ReportStateView {
    <#
    .SYNOPSIS
        State of a report: the parts of it that could not be read, also when they
        stand far down in the text.
    #>
    [CmdletBinding()]
    param([array]$Failures = @(), [datetime]$At = (Get-Date))
    $problems = @(foreach ($f in $Failures) {
        # 'SECTION: reason' (Get-TransportReportData)
        if ("$f" -cmatch '^([^:]+): (?s:(.+))$') { New-Problem -Kind Incomplete -Part $Matches[1] -Text $Matches[2] } elseif ($f) { New-Problem -Kind Incomplete -Text "$f" }
    })
    $count = @($Failures | Where-Object { $_ }).Count
    if ($count -eq 0) { return [PSCustomObject]@{ Text = ''; Level = '' } }
    [PSCustomObject]@{ Text = "INCOMPLETE, $count part(s) not read: $(Format-MissingPart -Errors $Failures)"; Level = 'Error'; At = $At; Problems = $problems }
}
