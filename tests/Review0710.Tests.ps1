# Findings of the v0.7.9 review (T-34), S1-S9
BeforeDiscovery {
    $script:HasWinForms = $PSVersionTable.PSEdition -eq 'Desktop'
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')

    $script:T0 = Get-Date '2026-12-22 03:00'
    $script:Expanded = '[{LED=250 2.1.5 RESOLVER.GRP.Expanded; distribution list expanded};{MSG=};{FQDN=};{IP=};{LRT=}]'
    $script:Forwarded = '[{LED=250 2.1.5 RESOLVER.FWD.Forwarded; recipient forwarded};{MSG=};{FQDN=};{IP=};{LRT=}]'
    $script:Loop550 = '[{LED=550 5.4.6 RESOLVER.FWD.Loop; there is a forwarding loop};{MSG=};{FQDN=};{IP=};{LRT=}]'
    function script:New-Ev {
        param([int]$Sec, [string]$EventId, [string[]]$Recipients = @(), [string]$On = 'EX1', [string]$Related, [string[]]$Status = @(), [string]$From = '', [string]$MessageId = '<a>')
        [PSCustomObject]@{
            Timestamp = $script:T0.AddSeconds($Sec); EventId = $EventId; MessageId = $MessageId; InternalMessageId = '1'
            Sender = 's@x.test'; Recipients = $Recipients; RecipientStatus = $Status; RelatedRecipientAddress = $Related
            TotalBytes = 1000; ConnectorId = ''; ServerHostname = $On; ClientHostname = $From
        }
    }
    function script:Get-One { param($Events) $m = @(Get-MessageSummary -TrackingData $Events); $m.Count | Should -Be 1; $m[0] }
    # Status of the message, then of every recipient
    function script:Get-Text { param($Events) $m = Get-One $Events; "$($m.Status):$(@($m.RecipientStatus.Keys | Sort-Object | ForEach-Object { " $($_.Split('@')[0])=$($m.RecipientStatus[$_])" }) -join '')" }

    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'ExchangeRetry.ps1'), [ref]$null, [ref]$null)
    $script:GuiFunction = {
        param([string]$Name)
        [scriptblock]::Create($script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $Name }, $true).Extent.Text)
    }
    $script:Assigned = {
        param([string]$Variable)
        $script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($a.Left)" -eq "`$$Variable" }, $true).Extent.Text
    }
    $script:JobWith = {
        param([string]$Pattern)
        @($script:Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and
            $a.GetCommandName() -eq 'Start-AsyncJob' -and $a.Extent.Text -match $Pattern }, $true))
    }
}

Describe 'S1: SEND to the next server is not the end' {
    BeforeAll {
        # EX1 accepted the message and handed it to EX2
        $script:Relay = @(
            New-Ev 0 'RECEIVE' 'r@x.test'
            New-Ev 1 'SEND'    'r@x.test'
            New-Ev 2 'RECEIVE' 'r@x.test' -On 'EX2'
        )
    }

    It '<_> without recipients on the second server: Failed' -ForEach 'POISONMESSAGE', 'DROP' {
        Get-Text ($script:Relay + (New-Ev 3 $_ -On 'EX2')) | Should -Be 'Failed: r=Failed'
        $s = Get-DeliveryStats -TrackingData ($script:Relay + (New-Ev 3 $_ -On 'EX2'))
        $s.Failed | Should -Be 1
        $s.DeliveryRate | Should -Be 0
    }

    It 'POISONMESSAGE that names the recipient: Failed' {
        Get-Text ($script:Relay + (New-Ev 3 'POISONMESSAGE' 'r@x.test' -On 'EX2')) | Should -Be 'Failed: r=Failed'
    }

    It 'DELIVER after <_> wins again' -ForEach 'POISONMESSAGE', 'DROP' {
        Get-Text ($script:Relay + (New-Ev 3 $_ -On 'EX2') + (New-Ev 9 'DELIVER' 'r@x.test' -On 'EX2')) | Should -Be 'Delivered: r=Delivered'
    }

    It 'a mailbox delivery is not undone by <_>, nor turned into a mere SEND (DELIVER, SEND, <_>)' -ForEach 'POISONMESSAGE', 'DROP' {
        Get-Text @((New-Ev 0 'RECEIVE' 'r@x.test'), (New-Ev 1 'DELIVER' 'r@x.test'), (New-Ev 2 'SEND' 'r@x.test'), (New-Ev 3 $_)) | Should -Be 'Delivered: r=Delivered'
    }

    It 'without a later event SEND is a delivery, also after the second server delivered' {
        Get-Text $script:Relay | Should -Be 'Delivered: r=Delivered'
        Get-Text ($script:Relay + (New-Ev 3 'DELIVER' 'r@x.test' -On 'EX2')) | Should -Be 'Delivered: r=Delivered'
    }

    It 'a DEFER on the second server makes it Pending until a delivery' {
        $ev = $script:Relay + (New-Ev 3 'DEFER' 'r@x.test' -On 'EX2')
        Get-Text $ev | Should -Be 'Pending: r=Pending'
        Get-Text ($ev + (New-Ev 9 'DELIVER' 'r@x.test' -On 'EX2')) | Should -Be 'Delivered: r=Delivered'
        Get-Text ($ev + (New-Ev 9 'POISONMESSAGE' -On 'EX2')) | Should -Be 'Failed: r=Failed'
    }

    It 'the order of the input does not matter, also when SEND and <_> have one timestamp' -ForEach 'POISONMESSAGE', 'DROP' {
        $loss = New-Ev 1 $_ -On 'EX2'
        foreach ($ev in @($loss, $script:Relay[2], $script:Relay[1], $script:Relay[0]), @($script:Relay[0], $loss, $script:Relay[1], $script:Relay[2])) {
            Get-Text $ev | Should -Be 'Failed: r=Failed'
        }
    }

    It 'a SEND logged a moment after the next server lost the message does not hide the loss' {
        $ev = @(
            New-Ev 0 'RECEIVE' 'r@x.test'
            New-Ev 1 'RECEIVE' 'r@x.test' -On 'EX2'
            New-Ev 2 'DROP' -On 'EX2'
            New-Ev 3 'SEND' 'r@x.test' -On 'EX2.x.test' -From 'EX1'
        )
        Get-Text $ev | Should -Be 'Failed: r=Failed'
        # Released from the poison queue and sent on by EX2 itself
        Get-Text ($ev + (New-Ev 9 'SEND' 'r@x.test' -On 'mx.other.test' -From 'EX2')) | Should -Be 'Delivered: r=Delivered'
    }

    It 'a recipient that left for another host is not lost with the one EX2 had' {
        Get-Text @(
            New-Ev 0 'RECEIVE' 'r@x.test', 'out@y.test'
            New-Ev 1 'SEND'    'out@y.test' -On 'mx.y.test' -From 'EX1'
            New-Ev 1 'SEND'    'r@x.test' -On 'EX2.x.test' -From 'EX1'
            New-Ev 2 'RECEIVE' 'r@x.test' -On 'EX2'
            New-Ev 3 'POISONMESSAGE' -On 'EX2'
        ) | Should -Be 'Partial: out=Delivered r=Failed'
    }

    It 'members of a group that EX2 expanded are lost on EX2' {
        Get-Text @(
            New-Ev 0 'RECEIVE' 'g@x.test'
            New-Ev 1 'SEND'    'g@x.test'
            New-Ev 2 'RECEIVE' 'g@x.test' -On 'EX2'
            New-Ev 3 'EXPAND'  'm1@x.test', 'm2@x.test' -On 'EX2' -Related 'g@x.test'
            New-Ev 4 'SEND'    'm1@x.test' -On 'EX2'
            New-Ev 5 'DROP'    -On 'EX2'
        ) | Should -Be 'Failed: m1=Failed m2=Failed'
    }

    It 'FAIL and a DROP that names the recipient stay final' {
        foreach ($id in 'FAIL', 'DROP') {
            Get-Text ($script:Relay + (New-Ev 3 $id 'r@x.test' -On 'EX2' -Status $script:Loop550) + (New-Ev 4 'SEND' 'r@x.test')) | Should -Be 'Failed: r=Failed'
        }
    }
}

Describe 'S2: replaced addresses with nobody behind them' {
    BeforeAll {
        # u forwards to v, v forwards to u
        $script:Loop = @(
            New-Ev 0 'RECEIVE'  'u@x.test'
            New-Ev 1 'REDIRECT' 'v@x.test' -Related 'u@x.test'
            New-Ev 2 'REDIRECT' 'u@x.test' -Related 'v@x.test'
        )
    }

    It 'a forwarding loop without an outcome is Pending' {
        Get-Text $script:Loop | Should -Be 'Pending: u=Pending'
        Get-Text ($script:Loop + (New-Ev 3 'DROP' 'u@x.test', 'v@x.test' -Status $script:Forwarded, $script:Forwarded)) | Should -Be 'Pending: u=Pending'
        (Get-DeliveryStats -TrackingData $script:Loop).DeliveryRate | Should -BeNullOrEmpty
    }

    It 'a loop on the second server is Pending although EX1 logged SEND, Failed with DROP 550' {
        $ev = @(
            New-Ev 0 'RECEIVE'  'u@x.test'
            New-Ev 1 'SEND'     'u@x.test'
            New-Ev 2 'RECEIVE'  'u@x.test' -On 'EX2'
            New-Ev 3 'REDIRECT' 'v@x.test' -On 'EX2' -Related 'u@x.test'
            New-Ev 4 'REDIRECT' 'u@x.test' -On 'EX2' -Related 'v@x.test'
        )
        Get-Text $ev | Should -Be 'Pending: u=Pending'
        Get-Text ($ev + (New-Ev 5 'DROP' 'u@x.test' -On 'EX2' -Status $script:Loop550)) | Should -Be 'Failed: u=Failed'
    }

    It 'the loop with DROP 550 of <_> is Failed' -ForEach 'u@x.test', 'v@x.test' {
        $name = $_.Split('@')[0]
        Get-Text ($script:Loop + (New-Ev 3 'DROP' $_ -Status $script:Loop550)) | Should -Be "Failed: $name=Failed"
    }

    It 'the loop with a DROP or POISONMESSAGE without recipients is Failed' {
        foreach ($id in 'DROP', 'POISONMESSAGE') { Get-Text ($script:Loop + (New-Ev 3 $id)) | Should -Be 'Failed: u=Failed' }
    }

    It 'a delivery to a mailbox of the loop counts' {
        Get-Text ($script:Loop + (New-Ev 3 'DELIVER' 'v@x.test')) | Should -Be 'Delivered: v=Delivered'
    }

    It 'a loop next to a delivered recipient keeps the message Pending' {
        $ev = @(New-Ev 0 'RECEIVE' 'u@x.test', 'r@x.test') + $script:Loop[1..2] + (New-Ev 3 'DELIVER' 'r@x.test')
        Get-Text $ev | Should -Be 'Pending: r=Delivered u=Pending'
    }

    It 'DROP <Name> without its EXPAND or REDIRECT is Pending' -ForEach @(@{ Name = 'Expanded' }, @{ Name = 'Forwarded' }) {
        $status = if ($Name -eq 'Expanded') { $script:Expanded } else { $script:Forwarded }
        $ev = @((New-Ev 0 'RECEIVE' 'g@x.test'), (New-Ev 1 'DROP' 'g@x.test' -Status $status))
        Get-Text $ev | Should -Be 'Pending: g=Pending'
        # Two servers: EX1 handed it over, EX2 replaced the address
        Get-Text @((New-Ev 0 'RECEIVE' 'g@x.test'), (New-Ev 1 'SEND' 'g@x.test'), (New-Ev 2 'RECEIVE' 'g@x.test' -On 'EX2'), (New-Ev 3 'DROP' 'g@x.test' -On 'EX2' -Status $status)) | Should -Be 'Pending: g=Pending'
        Get-Text @((New-Ev 0 'RECEIVE' 'g@x.test', 'r@x.test'), $ev[1], (New-Ev 2 'DELIVER' 'r@x.test')) | Should -Be 'Pending: g=Pending r=Delivered'
    }

    It 'a chain whose last group is unknown has one waiting recipient' {
        Get-Text @(
            New-Ev 0 'RECEIVE' 'g@x.test'
            New-Ev 1 'EXPAND'  'inner@x.test' -Related 'g@x.test'
            New-Ev 2 'DROP'    'g@x.test', 'inner@x.test' -Status $script:Expanded, $script:Expanded
        ) | Should -Be 'Pending: inner=Pending'
    }

    It 'Delivered without recipients needs an EXPAND to nobody and nothing else waiting' {
        $empty = @((New-Ev 0 'RECEIVE' 'g@x.test'), (New-Ev 1 'EXPAND' -Related 'g@x.test'), (New-Ev 1 'DROP' 'g@x.test' -Status $script:Expanded))
        Get-Text $empty | Should -Be 'Delivered:'
        Get-Text @((New-Ev 0 'RECEIVE' 'g@x.test', 'u@x.test'), $empty[1], $script:Loop[1], $script:Loop[2]) | Should -Be 'Pending: u=Pending'
        Get-Text @(New-Ev 0 'RECEIVE') | Should -Be 'Pending:'
    }

    It 'a DROP of a replaced address counts by its own status' {
        $ev = @((New-Ev 0 'RECEIVE' 'g@x.test', 'r@x.test'), (New-Ev 1 'EXPAND' 'm@x.test' -Related 'g@x.test'), (New-Ev 3 'DELIVER' 'm@x.test'))
        Get-Text ($ev + (New-Ev 2 'DROP' 'r@x.test', 'g@x.test' -Status $script:Loop550, $script:Expanded)) | Should -Be 'Partial: m=Delivered r=Failed'
        Get-Text ($ev + (New-Ev 2 'DROP' 'g@x.test', 'r@x.test' -Status $script:Loop550, $script:Loop550)) | Should -Be 'Partial: g=Failed m=Delivered r=Failed'
        # Get-MessageTrackingRead joins the statuses into one text
        $joined = New-Ev 2 'DROP' 'r@x.test', 'g@x.test' -Status "$($script:Loop550); $($script:Expanded)"
        Get-Text ($ev + $joined) | Should -Be 'Partial: m=Delivered r=Failed'
    }
}
