# Findings of the acceptance of 0.11.1 (T-53), numbered as in its report

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'

    $script:T0 = [datetime]'2026-12-23T10:00:00'
    # One event in the log of a server (On), as Exchange writes it: ServerHostname is its own field
    $script:NewLogged = {
        param([string]$On, [int]$Second, [string]$EventId, [string]$Id, [string]$ServerHostname, [string]$Sender = 's@x', [string]$To = 'r@x', [string]$Source = 'SMTP')
        [PSCustomObject]@{
            On = $On; Timestamp = $script:T0.AddSeconds($Second); ClientIp = ''; ClientHostname = 'c'; ServerIp = ''; ServerHostname = $ServerHostname; ConnectorId = 'C1'; Source = $Source; EventId = $EventId
            InternalMessageId = 7; MessageId = $Id; Recipients = @($To); RecipientStatus = @(); Sender = $Sender; ReturnPath = $Sender; Directionality = 'Incoming'; MessageSubject = 'Hello'
            TotalBytes = 10; RecipientCount = 1; RelatedRecipientAddress = ''; SourceContext = ''
        }
    }
    # A mail that EX2 accepts and hands to EX1, seen in the lab: SEND names the next hop, AGENTINFO nobody
    $script:CrossMail = {
        param([string]$Id, [string]$Sender = 's@x', [int]$At = 0)
        & $script:NewLogged 'EX2' ($At + 1) 'RECEIVE' $Id 'EX2' $Sender
        & $script:NewLogged 'EX2' ($At + 2) 'AGENTINFO' $Id '' $Sender -Source 'AGENT'
        & $script:NewLogged 'EX2' ($At + 3) 'SEND' $Id 'EX1.lab.test' $Sender
        & $script:NewLogged 'EX1' ($At + 4) 'RECEIVE' $Id 'EX1' $Sender
        & $script:NewLogged 'EX1' ($At + 5) 'DELIVER' $Id 'EX1' $Sender -Source 'STOREDRIVER'
    }
    function script:Get-MessageTrackingLog {
        [CmdletBinding()]
        param($Server, $Start, $End, $ResultSize, $EventId, $MessageId, $Sender, $Recipients, $Source)
        if ($Server -in $script:Down) { throw 'RPC server unavailable' }
        # Unqualified: the CLI has a script scope of its own
        $Logged | Where-Object { $_.On -eq $Server -and (-not $MessageId -or $_.MessageId -eq $MessageId) } | Select-Object * -ExcludeProperty On
    }
    $script:Down = @()
}

Describe 'Summary report' {
    BeforeAll {
        # a@x: 2 mails, 10 events. b@x: 3 mails, 3 events. An NDR has no sender
        $script:Logged = @(& $script:CrossMail '<a1>' 'a@x') + @(& $script:CrossMail '<a2>' 'A@x' 10) +
            @(foreach ($n in 1..3) { & $script:NewLogged 'EX1' (20 + $n) 'RECEIVE' "<b$n>" 'EX1' 'b@x' }) + @(& $script:NewLogged 'EX1' 30 'RECEIVE' '<n1>' 'EX1' '')
        $script:Block = {
            param([string]$Text, [string]$Head)
            $lines = @($Text -split '\r?\n')
            $at = [array]::IndexOf($lines, $Head)
            for ($i = $at + 1; $lines[$i]; $i++) { $lines[$i].Trim() }
        }
    }

    It 'N1: Top 20 Senders counts messages, the same as the statistics table By Sender' {
        $text = Get-TransportReportData -ReportType Summary -Server 'EX1', 'EX2'
        $top = @(& $script:Block $text 'Top 20 Senders:')
        $top | Should -Be @('3 msg  b@x', '2 msg  a@x', '1 msg  <>')
        $table = (Get-StatisticsData -Server 'EX1', 'EX2' -Start $script:T0 -End $script:T0.AddHours(1)).Sender
        $top | Should -Be @($table | ForEach-Object { "$($_.Messages) msg  $($_.Sender)" })
    }

    It 'N1: the first 20 of many, equal ones by name, and the events are folded once' {
        $keep = $script:Logged
        try {
            $script:Logged = @(foreach ($n in 25..1) { & $script:NewLogged 'EX1' $n 'RECEIVE' "<m$n>" 'EX1' ('u{0:00}@x' -f $n) })
            Mock Get-MessageSummary { & $script:Fold -TrackingData $TrackingData }
            $script:Fold = Get-Command Get-MessageSummary -CommandType Function
            $top = @(& $script:Block (Get-TransportReportData -ReportType Summary -Server 'EX1') 'Top 20 Senders:')
            $top | Should -Be @(1..20 | ForEach-Object { '1 msg  u{0:00}@x' -f $_ })
        } finally { $script:Logged = $keep }
        Should -Invoke Get-MessageSummary -Times 1 -Exactly
    }

    It 'N2: By Server counts what each server logged, whatever ServerHostname says' {
        $text = Get-TransportReportData -ReportType Summary -Server 'EX1', 'EX2', 'EX3'
        @(& $script:Block $text 'By Server:') | Should -Be @('EX1: 8 events', 'EX2: 6 events', 'EX3: 0 events')
    }

    It 'N2: a server that was not read has no count, only its line above' {
        $script:Down = @('EX2')
        try { $text = Get-TransportReportData -ReportType Summary -Server 'EX1', 'EX2' } finally { $script:Down = @() }
        @(& $script:Block $text 'By Server:') | Should -Be @('EX1: 8 events')
        $text | Should -Match 'INCOMPLETE, not read: EX2: RPC server unavailable'
    }
}
