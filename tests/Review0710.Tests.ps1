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
            $a.GetCommandName() -eq 'Start-Request' -and $a.Extent.Text -match $Pattern }, $true))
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

    It 'a DEFER without recipients makes a sent recipient Pending' {
        $m = Get-One ($script:Relay + (New-Ev 3 'DEFER' -On 'EX2'))
        $m.Status | Should -Be 'Pending'
        $m.Deferred | Should -BeTrue
    }

    It 'a <_> without recipients is no outcome for anybody' -ForEach 'DELIVER', 'SEND', 'FAIL' {
        Get-Text @((New-Ev 0 'RECEIVE' 'r@x.test'), (New-Ev 1 $_)) | Should -Be 'Pending: r=Pending'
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

    It 'the same for a DROP as Exchange logs it, with its server in ClientHostname only (lab)' {
        Get-Text @(
            New-Ev 0 'RECEIVE' 'r@x.test', 'out@y.test'
            New-Ev 1 'SEND'    'out@y.test' -On 'mx.y.test' -From 'EX1'
            New-Ev 1 'SEND'    'r@x.test' -On 'EX2.x.test' -From 'EX1'
            New-Ev 2 'RECEIVE' 'r@x.test' -On 'EX2'
            New-Ev 3 'DROP'    -On '' -From 'EX2'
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

# Findings of the review of the v0.7.10 branch
Describe 'S1: a server cannot lose the copy it has already handed on' {
    BeforeAll {
        $script:Out = @(
            New-Ev 0 'RECEIVE' @('a@x.test', 'b@x.test')
            New-Ev 1 'SEND' 'a@x.test' -On 'mx.ext.test' -From 'EX1'
        )
        $script:Hop = @(
            New-Ev 0 'RECEIVE' 'a@x.test'
            New-Ev 1 'SEND' 'a@x.test' -On 'EX2.x.test' -From 'EX1'
            New-Ev 1 'RECEIVE' 'a@x.test' -On 'EX2'
        )
    }

    It 'one server, external recipient, then <_> without recipients: still Delivered' -ForEach 'DROP', 'POISONMESSAGE', 'DEFER' {
        $e = @((New-Ev 0 'RECEIVE' 'a@x.test'), (New-Ev 1 'SEND' 'a@x.test' -On 'mx.ext.test' -From 'EX1'), (New-Ev 2 $_ -On '' -From 'EX1'))
        Get-Text $e | Should -Be 'Delivered: a=Delivered'
        (Get-DeliveryStats -TrackingData $e).DeliveryRate | Should -Be 100
    }

    It '<_> takes only the recipient that is still on the server: Partial' -ForEach 'DROP', 'POISONMESSAGE' {
        Get-Text ($script:Out + (New-Ev 2 $_ -On '' -From 'EX1')) | Should -Be 'Partial: a=Delivered b=Failed'
    }

    It 'a DEFER without recipients does not leave the sent one waiting forever' {
        Get-Text ($script:Out + (New-Ev 2 'DEFER' -On '' -From 'EX1') + (New-Ev 9 'DELIVER' 'b@x.test')) | Should -Be 'Delivered: a=Delivered b=Delivered'
    }

    It 'a DROP without recipients after everybody was served changes nothing' {
        Get-Text ($script:Out + (New-Ev 2 'DELIVER' 'b@x.test') + (New-Ev 3 'DROP' -On '' -From 'EX1')) | Should -Be 'Delivered: a=Delivered b=Delivered'
    }

    It 'relayed EX1 -> EX2 -> outside: a DROP on <_> changes nothing' -ForEach 'EX1', 'EX2' {
        Get-Text ($script:Hop + (New-Ev 2 'SEND' 'a@x.test' -On 'mx.ext.test' -From 'EX2') + (New-Ev 3 'DROP' -On '' -From $_)) | Should -Be 'Delivered: a=Delivered'
    }

    It 'the loss on EX2, which has not sent it on, still counts' {
        Get-Text ($script:Hop + (New-Ev 3 'DROP' -On '' -From 'EX2')) | Should -Be 'Failed: a=Failed'
    }

    It 'a SEND to the delivery service of the same server does not take the message off it: <_>' -ForEach 'DROP', 'POISONMESSAGE' {
        $e = @((New-Ev 0 'RECEIVE' 'a@x.test'), (New-Ev 1 'SEND' 'a@x.test' -On 'EX1.x.test' -From 'EX1'), (New-Ev 2 $_ -On '' -From 'EX1'))
        Get-Text $e | Should -Be 'Failed: a=Failed'
        Get-Text ($e + (New-Ev 3 'DELIVER' 'a@x.test')) | Should -Be 'Delivered: a=Delivered'
    }

    It 'a server that got the message back can lose it' {
        $e = $script:Hop + (New-Ev 2 'SEND' 'a@x.test' -On 'EX1' -From 'EX2') + (New-Ev 3 'RECEIVE' 'a@x.test' -On 'EX1') + (New-Ev 4 'DROP' -On '' -From 'EX1')
        Get-Text $e | Should -Be 'Failed: a=Failed'
    }

    It 'without the RECEIVE of the losing server only what was sent to it is lost' {
        $e = $script:Out + (New-Ev 1 'SEND' 'b@x.test' -On 'EX2' -From 'EX1')
        Get-Text ($e + (New-Ev 2 'DROP' -On '' -From 'EX2')) | Should -Be 'Partial: a=Delivered b=Failed'
        Get-Text ($e + (New-Ev 2 'DROP' -On '' -From 'EX3')) | Should -Be 'Delivered: a=Delivered b=Delivered'
    }
}

Describe 'S1: SEND logged after the next server has acted' {
    BeforeAll {
        $script:Got = @((New-Ev 0 'RECEIVE' 'a@x.test'), (New-Ev 1 'RECEIVE' 'a@x.test' -On 'EX2'))
    }

    It 'a DEFER on EX2 at <Sec> s and SEND at 2 s: still queued on EX2' -ForEach @(@{ Sec = 1 }, @{ Sec = 2 }) {
        Get-Text ($script:Got + (New-Ev $Sec 'DEFER' 'a@x.test' -On '' -From 'EX2') + (New-Ev 2 'SEND' 'a@x.test' -On 'EX2.x.test' -From 'EX1')) | Should -Be 'Pending: a=Pending'
    }

    It 'EX2 sends it after its own DEFER: Delivered' {
        Get-Text ($script:Got + (New-Ev 1 'SEND' 'a@x.test' -On 'EX2' -From 'EX1') + (New-Ev 2 'DEFER' 'a@x.test' -On '' -From 'EX2') +
            (New-Ev 5 'SEND' 'a@x.test' -On 'mx.ext.test' -From 'EX2')) | Should -Be 'Delivered: a=Delivered'
    }

    It 'a DEFER that names only the next hop <_>: the retry to it is a delivery' -ForEach 'mx.ext.test', '10.0.0.9' {
        Get-Text @((New-Ev 0 'RECEIVE' 'a@x.test'), (New-Ev 1 'DEFER' 'a@x.test' -On $_), (New-Ev 5 'SEND' 'a@x.test' -On $_ -From 'EX1')) | Should -Be 'Delivered: a=Delivered'
    }

    It 'EX1 got it back after <_> on EX2 and sent it to a smart host given by address: Delivered' -ForEach 'POISONMESSAGE', 'DEFER' {
        $e = @(
            New-Ev 0 'RECEIVE' 'a@x.test'
            New-Ev 1 'SEND' 'a@x.test' -On 'EX2' -From 'EX1'
            New-Ev 1 'RECEIVE' 'a@x.test' -On 'EX2'
            New-Ev 2 $_ 'a@x.test' -On 'EX2' -From 'EX2'
            New-Ev 5 'RECEIVE' 'a@x.test'
            New-Ev 6 'SEND' 'a@x.test' -On '10.0.0.9' -From 'EX1'
        )
        Get-Text $e | Should -Be 'Delivered: a=Delivered'
    }

    It 'a forwarding loop on EX2 stays Pending when the SEND to EX2 is logged after it' {
        $e = $script:Got + (New-Ev 1 'REDIRECT' 'f@x.test' -On 'EX2' -Related 'a@x.test') + (New-Ev 1 'REDIRECT' 'a@x.test' -On 'EX2' -Related 'f@x.test') +
            (New-Ev 2 'SEND' 'a@x.test' -On 'EX2.x.test' -From 'EX1')
        (Get-One $e).Status | Should -Be 'Pending'
    }

    It 'the next hop is logged as <_>: the loss on EX2 is not hidden' -ForEach '10.0.0.2', '[10.0.0.2]', 'fe80::1' {
        Get-Text ($script:Got + (New-Ev 2 'POISONMESSAGE' -On 'EX2') + (New-Ev 3 'SEND' 'a@x.test' -On $_ -From 'EX1')) | Should -Be 'Failed: a=Failed'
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

    It 'a loop as Exchange logs it is Failed with one recipient (lab)' {
        Get-Text ($script:Loop + @(
            New-Ev 3 'FAIL' 'u@x.test' -Status $script:Loop550
            New-Ev 3 'DROP' 'u@x.test', 'v@x.test' -Status $script:Forwarded, $script:Forwarded
        )) | Should -Be 'Failed: u=Failed'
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

Describe 'S3: protocol logging changes only what was confirmed' {
    BeforeAll {
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) 'A', 'B', 'New' | ForEach-Object { [PSCustomObject]@{ Name = $_; Identity = "EX1\$_" } } }
        function script:Get-SendConnector { [CmdletBinding()] param() 'Out', 'Out2' | ForEach-Object { [PSCustomObject]@{ Name = $_; Identity = $_ } } }
        function script:Set-ReceiveConnector { [CmdletBinding()] param($Identity, $ProtocolLoggingLevel) $script:Changed += "$Identity=$ProtocolLoggingLevel" }
        function script:Set-SendConnector { [CmdletBinding()] param($Identity, $ProtocolLoggingLevel) $script:Changed += "$Identity=$ProtocolLoggingLevel" }
    }
    BeforeEach { $script:Changed = @() }

    It 'a connector added after the question is not touched' {
        Set-TransportLogging -Server 'EX1' -LogType ReceiveProtocol -Enabled $true -Connector 'A', 'B' | Should -Be 'OK'
        $script:Changed | Should -Be @('EX1\A=Verbose', 'EX1\B=Verbose')
        $script:Changed = @()
        Set-TransportLogging -Server 'EX1' -LogType SendProtocol -Enabled $false -Connector 'Out' | Should -Be 'OK'
        $script:Changed | Should -Be @('Out=None')
    }

    It 'nothing is changed when a confirmed connector is gone, or none was confirmed' {
        { Set-TransportLogging -Server 'EX1' -LogType ReceiveProtocol -Enabled $true -Connector 'A', 'Old' } | Should -Throw '*Old*nothing was changed*'
        $null = Set-TransportLogging -Server 'EX1' -LogType ReceiveProtocol -Enabled $true -Connector @()
        $script:Changed.Count | Should -Be 0
    }

    It 'the GUI passes the confirmed connectors and checks the connection after the answer' {
        $c = & $script:Assigned 'confirmLoggingChange'
        # The request takes the connectors from the view, checked in Requests.Tests.ps1
        $c | Should -Match 'New-LoggingChangeRequest .*-View \$view'
        $c.IndexOf("'YesNo'") | Should -BeLessThan $c.IndexOf('Test-ConnectedTo $server')
        $c.IndexOf('Test-ConnectedTo $server') | Should -BeLessThan $c.IndexOf('Start-Request')
        $click = $script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($a.Expression)" -eq '$btnToggleLogging' -and "$($a.Member)" -eq 'Add_Click' }, $true).Extent.Text
        $click.IndexOf('Test-ConnectedTo') | Should -BeLessThan $click.IndexOf('confirmLoggingChange')
    }

    It 'Test-ConnectedTo is true only for the server the window is connected to' {
        . (& $script:GuiFunction 'Test-ConnectedTo')
        $script:Connected = $true; $script:ConnectedServer = 'ex1.x.test'
        Test-ConnectedTo 'EX1.x.test' | Should -BeTrue
        Test-ConnectedTo 'ex2.x.test' | Should -BeFalse
        $script:Connected = $false
        Test-ConnectedTo 'ex1.x.test' | Should -BeFalse
    }
}

Describe 'S4: an unread server list is incomplete data' {
    BeforeAll {
        function script:Get-Queue { [CmdletBinding()] param($Server, $Filter) [PSCustomObject]@{ Identity = 'EX1\Submission'; DeliveryType = 'Undefined'; Status = 'Ready'; MessageCount = 0; NextHopDomain = ''; LastError = ''; NextRetryTime = $null } }
        function script:Get-SendConnector { [CmdletBinding()] param() }
        function script:Get-ReceiveConnector { [CmdletBinding()] param($Server) }
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($Server, $Start, $End, $ResultSize, $EventId)
            if (-not $EventId) { New-Ev 0 'RECEIVE' 'r@x.test'; New-Ev 1 'DELIVER' 'r@x.test' }
        }
        $script:Gap = 'all but the connected server \(the server list was not read: access denied\)'
    }

    It 'Get-TransportServerList gives the names, or the reason' {
        Mock Get-ExchangeTransportServers { 'EX1', 'EX2' }
        $l = Get-TransportServerList
        $l.Servers | Should -Be @('EX1', 'EX2')
        $l.Error | Should -BeNullOrEmpty
        Mock Get-ExchangeTransportServers { throw 'access denied' }
        (Get-TransportServerList).Error | Should -Match 'access denied'
        Mock Get-ExchangeTransportServers { }
        $l = Get-TransportServerList
        @($l.Servers).Count | Should -Be 0
        $l.Error | Should -Match 'no servers'
    }

    It 'the remote connect hands the reason over' {
        Mock Connect-ExchangeRemote { [System.Runtime.Serialization.FormatterServices]::GetUninitializedObject([System.Management.Automation.Runspaces.PSSession]) }
        Mock Remove-PSSession { }
        Mock Get-ExchangeRemoteModule { [PSCustomObject]@{ Path = 'm'; Error = $null } }
        Mock Get-ExchangeTransportServers { throw 'access denied' }
        (Open-ExchangeRemoteModule -Server 'ex1').TransportServersError | Should -Match 'access denied'
    }

    It 'the Dashboard and its alerts say so, no "All clear"' {
        $d = Get-DashboardData -ScopeError 'access denied'
        $d.Text | Should -Match "INCOMPLETE, servers not read: $script:Gap"
        $d.Text | Should -Match "\(INCOMPLETE, not read: $script:Gap"   # delivery figures too
        $a = @(Test-TransportAlerts -QueueData $d.QueueData -DeliveryStats $d.DeliveryStats -QueueError $d.QueueError -QueueIncomplete $d.QueueIncomplete)
        @($a | Where-Object { $_.Level -eq 'Warning' }).Count | Should -Be 2
        $d = Get-DashboardData
        $d.QueueIncomplete | Should -BeNullOrEmpty
        @(Test-TransportAlerts -QueueData $d.QueueData -DeliveryStats $d.DeliveryStats -QueueError $d.QueueError -QueueIncomplete $d.QueueIncomplete).Count | Should -Be 0
    }

    It 'queues, tracking, errors, statistics and reports say so' {
        (Get-QueueRead -ScopeError 'access denied').Errors | Should -Match $script:Gap
        (Get-MessageTrackingRead -ScopeError 'access denied').Errors | Should -Match $script:Gap
        (Get-ErrorSummaryView -Read (Get-RecentErrorRead -ScopeError 'access denied')).Text | Should -Match "INCOMPLETE, not read: $script:Gap"
        $s = Get-StatisticsData -Start $script:T0 -End $script:T0.AddHours(1) -ScopeError 'access denied'
        $s.Complete | Should -BeFalse
        Format-StatisticsStatus -Data $s -Period 'Last 24h' | Should -Match "INCOMPLETE, not read: $script:Gap"
        Get-TransportReportData -ReportType Queues -ScopeError 'access denied' | Should -Match "INCOMPLETE, not read: $script:Gap"
    }

    It 'every job of the "(All Servers)" scope gets the reason' {
        foreach ($p in 'New-DashboardRequest', 'New-QueuesRequest', 'New-RecentErrorsRequest', 'New-ReportRequest') {
            $j = & $script:JobWith $p
            $j.Count | Should -Be 1 -Because $p
            $j[0].Extent.Text | Should -Match '-ScopeError \(Get-ScopeError\)' -Because $p
        }
        foreach ($p in 'New-MessageTrackingRequest', 'New-StatisticsRequest') {
            $script:Ast.Extent.Text | Should -Match "(?s)$p [^{]*?-ScopeError \(Get-ScopeError\)" -Because $p
        }
    }

    It 'Get-ScopeError is silent for one server or a known list only' {
        foreach ($n in 'Get-ScopeServers', 'Get-ScopeError') { . (& $script:GuiFunction $n) }
        function Get-SelectedScope { $script:Scope }
        $script:TransportServersError = 'access denied'
        $script:TransportServers = @(); $script:Scope = $null
        Get-ScopeError | Should -Be 'access denied'
        $script:Scope = 'EX1'
        Get-ScopeError | Should -BeNullOrEmpty
        $script:Scope = $null; $script:TransportServers = @('EX1', 'EX2'); $script:TransportServersError = ''
        Get-ScopeError | Should -BeNullOrEmpty
        $script:TransportServers = @()
        Get-ScopeError | Should -Not -BeNullOrEmpty
    }
}

Describe 'S5: a failed tracking search' {
    It 'clears the grid and the data for export, and says so' {
        $f = & $script:Assigned 'showTrackFailure'
        $f | Should -Match '\$script:LastTrackingResults = @\(\)'
        $f | Should -Match 'Set-DGVData -DGV \$dgvTracking -Data @\(\)'
        $f | Should -Match 'lblTrackCount\.Text = "SEARCH FAILED'
        $job = (& $script:JobWith 'Get-TrackingResultView')[0].Extent.Text
        $job.Substring($job.IndexOf('-OnError')) | Should -Match '\$showTrackFailure'
    }
}

Describe 'S6: only the operator selects a row' {
    It 'the queue, message and tracking grids are protected' {
        foreach ($g in 'dgvQueues', 'dgvMessages', 'dgvTracking') { $script:Ast.Extent.Text | Should -Match "Protect-GridChoice \`$$g\b" }
    }

    It 'nothing is selected after the first show, on focus and on return to the tab; a choice stays' -Skip:(-not $HasWinForms) {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        foreach ($n in 'Set-DGVData', 'Clear-GridChoice', 'Protect-GridChoice') { . (& $script:GuiFunction $n) }
        function Update-StatusBar { param($m) throw $m }
        $pump = { for ($i = 0; $i -lt 5; $i++) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 20 } }
        $form = New-Object System.Windows.Forms.Form
        $tabs = New-Object System.Windows.Forms.TabControl
        $one = New-Object System.Windows.Forms.TabPage; $two = New-Object System.Windows.Forms.TabPage
        $button = New-Object System.Windows.Forms.Button
        $grid = New-Object System.Windows.Forms.DataGridView
        $rows = 1..3 | ForEach-Object { [PSCustomObject]@{ Identity = "q$_"; Status = 'Retry' } }
        try {
            $grid.SelectionMode = 'FullRowSelect'; $grid.AllowUserToAddRows = $false
            Protect-GridChoice $grid
            $two.Controls.AddRange(@($grid, $button)); $tabs.TabPages.AddRange(@($one, $two)); $form.Controls.Add($tabs)
            $form.Show(); & $pump
            # The first load after Connect ends while another tab is open
            Set-DGVData -DGV $grid -Data $rows -KeyColumns 'Identity'
            $tabs.SelectedTab = $two; & $pump
            $grid.Rows.Count | Should -Be 3
            $grid.SelectedRows.Count | Should -Be 0
            [void]$button.Focus(); & $pump; [void]$grid.Focus(); & $pump
            $grid.SelectedRows.Count | Should -Be 0
            $grid.CurrentCell = $grid.Rows[1].Cells[0]; & $pump
            $tabs.SelectedTab = $one; & $pump; $tabs.SelectedTab = $two; & $pump
            @($grid.SelectedRows | ForEach-Object { $_.Cells['Identity'].Value }) | Should -Be @('q2')
        } finally { $form.Dispose() }
    }
}

Describe 'S7, S8: statistics by sender and recipient' {
    It 'S7: one pass gives the figures, without regard to case' {
        $m = @(
            [PSCustomObject]@{ Sender = 'A@x.test'; Status = 'Partial'; TotalBytes = 1MB; Received = $script:T0; Recipients = @('r1@x.test', 'r2@x.test'); RecipientStatus = @{ 'r1@x.test' = 'Delivered'; 'r2@x.test' = 'Failed' } }
            [PSCustomObject]@{ Sender = 'a@X.test'; Status = 'Delivered'; TotalBytes = 1MB; Received = $script:T0.AddHours(1); Recipients = @('R1@x.test'); RecipientStatus = @{ 'R1@x.test' = 'Delivered' } }
            [PSCustomObject]@{ Sender = ''; Status = 'Pending'; TotalBytes = 0; Received = $script:T0; Recipients = @('r3@x.test'); RecipientStatus = @{ 'r3@x.test' = 'Pending' } }
        )
        $s = @(Get-SenderStatistics -Messages $m)
        $s.Count | Should -Be 2
        "$($s[0].Sender) $($s[0].Messages) $($s[0].Delivered) $($s[0].Partial) $($s[0].Failed) $($s[0].Pending) $($s[0].TotalMB)" | Should -Be 'A@x.test 2 1 1 0 0 2'
        $s[0].LastSeen | Should -Be $script:T0.AddHours(1)
        $s[1].Sender | Should -Be '<>'
        $r = @(Get-RecipientStatistics -Messages $m)
        $r.Count | Should -Be 3
        "$($r[0].Recipient) $($r[0].Messages) $($r[0].Delivered)" | Should -Be 'r1@x.test 2 2'
        ($r | Where-Object Recipient -eq 'r2@x.test').Failed | Should -Be 1
        ($r | Where-Object Recipient -eq 'r3@x.test').Pending | Should -Be 1
    }

    It 'S7: no Group-Object over addresses' {
        foreach ($n in 'Get-SenderStatistics', 'Get-RecipientStatistics') { (Get-Command $n).ScriptBlock.Ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Group-Object' }, $true).Count | Should -Be 0 }
    }

    It 'S8: <_> throws instead of returning an empty table' -ForEach 'Sender', 'Recipient', 'Domain', 'Hourly' {
        Mock Get-MessageSummary { throw 'bad event data' }
        $f = "Get-${_}Statistics"
        { & $f -TrackingData @(New-Ev 0 'RECEIVE' 'r@x.test') } | Should -Throw "*$_ statistics failed*bad event data*"
    }

    It 'S8: the connector table throws too, and so does the whole load' {
        Mock Sort-Object { throw 'sort failed' }
        { Get-ConnectorStatistics -TrackingData @([PSCustomObject]@{ ConnectorId = 'c'; MessageId = 'm' }) } | Should -Throw '*Connector statistics failed*sort failed*'
        Mock Get-TrackingEventsForPeriod { [PSCustomObject]@{ Events = @(New-Ev 0 'RECEIVE' 'r@x.test'); Errors = @(); Complete = $true } }
        Mock Get-RecipientStatistics { throw 'Recipient statistics failed: x' }
        { Get-StatisticsData -Start $script:T0 -End $script:T0 } | Should -Throw '*statistics failed*'
    }
}

Describe 'S9: Cross-Server Trace' {
    It 'takes the servers of the scope' {
        $click = $script:Ast.Find({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($a.Expression)" -eq '$btnCrossTrace' -and "$($a.Member)" -eq 'Add_Click' }, $true).Extent.Text
        $click | Should -Match '\$serverList = Get-ScopeServers'
        $click | Should -Not -Match '\.Name\b'
    }

    It 'returns the events of both servers and names one that failed' {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($MessageId, $Server, $ResultSize, $Start, $End)
            if ($Server -eq 'EX3') { throw 'RPC server is unavailable' }
            New-Ev $(if ($Server -eq 'EX1') { 0 } else { 1 }) 'RECEIVE' 'r@x.test' -On $Server
        }
        $r = @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'EX1', 'EX2', 'EX3')
        @($r | Where-Object EventId -eq 'RECEIVE' | ForEach-Object ServerHostname) | Should -Be @('EX1', 'EX2')
        @($r | Where-Object EventId -eq 'QUERY_ERROR').ServerHostname | Should -Be 'EX3'
    }
}
