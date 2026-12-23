BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    . (Join-Path $script:RepoRoot 'lib/Views.ps1')

    $script:AllScripts = @(
        'ExchangeRetry.WinForms.ps1'
        'ExchangeTrace.ps1'
        'lib/Core.ps1'
        'lib/Diagnostics.ps1'
        'lib/Monitoring.ps1'
        'lib/Views.ps1'
        'lib/AsyncRunner.ps1'
        'lib/AsyncRunnerWinForms.ps1'
        'lib/Requests.ps1'
        'lib/AppState.ps1'
        'lib/Connection.ps1'
        'ExchangeRetry.ps1'
        'gui/XamlLoader.ps1'
        'gui/Dialogs.ps1'
        'gui/Shell.ps1'
        'gui/Tables.ps1'
        'gui/ResultWindow.ps1'
        'gui/tabs/Dashboard.ps1'
        'gui/tabs/Queues.ps1'
        'gui/tabs/Tracking.ps1'
        'gui/tabs/Logs.ps1'
        'gui/tabs/Headers.ps1'
        'gui/tabs/Diagnostics.ps1'
        'gui/tabs/Reports.ps1'
    )
}

Describe 'Script syntax' {
    It 'parses all scripts without errors' {
        foreach ($rel in $script:AllScripts) {
            $tokens = $null
            $errors = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$tokens, [ref]$errors)
            $errors | Should -BeNullOrEmpty -Because "$rel must be syntactically valid"
        }
    }

    It 'has no value of a hashtable that is an if without else' {
        # PowerShell 7 parses it, Windows PowerShell 5.1 does not when another key follows
        $bad = foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            foreach ($hash in $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.HashtableAst] }, $true)) {
                foreach ($pair in $hash.KeyValuePairs) {
                    if ($pair.Item2 -is [System.Management.Automation.Language.IfStatementAst] -and -not $pair.Item2.ElseClause) { "${rel}:$($pair.Item1.Extent.StartLineNumber)" }
                }
            }
        }
        $bad | Should -BeNullOrEmpty
    }
}

Describe 'ASCII-only scripts' {
    # Windows PowerShell 5.1 reads a BOM-less UTF-8 file as ANSI: a multi-byte
    # character can turn into a quote and break parsing (baseline defect D1).
    BeforeAll {
        function script:Get-NonAsciiLines {
            param([Parameter(Mandatory)][string]$Path)
            $bytes = [System.IO.File]::ReadAllBytes($Path)
            $line = 1
            $hits = [System.Collections.Generic.List[int]]::new()
            foreach ($b in $bytes) {
                if ($b -eq 10) { $line++; continue }
                if ($b -gt 127 -and ($hits.Count -eq 0 -or $hits[$hits.Count - 1] -ne $line)) { $hits.Add($line) }
            }
            , $hits.ToArray()
        }
    }

    It 'detects a non-ASCII byte and reports its line' {
        $tmp = Join-Path ([System.IO.Path]::GetTempPath()) "ascii-check-$([guid]::NewGuid()).ps1"
        try {
            [System.IO.File]::WriteAllBytes($tmp, [byte[]](0x61, 0x0A, 0x62, 0xE2, 0x94, 0x80, 0x0A))
            Get-NonAsciiLines -Path $tmp | Should -Be @(2)
        } finally {
            Remove-Item $tmp -ErrorAction SilentlyContinue
        }
    }

    It 'every .ps1 in the repository is pure ASCII' {
        $files = @(Get-ChildItem -Path $script:RepoRoot -Recurse -File -Filter '*.ps1' |
            Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' })
        $files.Count | Should -BeGreaterThan 0
        $bad = foreach ($f in $files) {
            $lines = Get-NonAsciiLines -Path $f.FullName
            if ($lines.Count -gt 0) { "$($f.FullName) lines $($lines -join ',')" }
        }
        $bad | Should -BeNullOrEmpty
    }
}

Describe 'Function definitions' {

    It 'defines core functions after dot-sourcing lib' {
        foreach ($fn in @('Connect-ExchangeRemote', 'Get-ExchangeQueues', 'Get-QueueMessages',
                          'Invoke-QueueRetry', 'Invoke-MessageRetry', 'Parse-EmailHeaders',
                          'Search-TransportLogs', 'Parse-SmtpProtocolLog', 'Parse-ConnectivityLog',
                          'Split-LogLine', 'Test-TransportAlerts')) {
            Get-Command -Name $fn -ErrorAction SilentlyContinue |
                Should -Not -BeNullOrEmpty -Because "$fn must be defined"
        }
    }

    It 'defines each function in exactly one file' {
        $seen = @{}
        foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            $fns = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
            foreach ($fn in $fns) {
                if (-not $seen.ContainsKey($fn.Name)) { $seen[$fn.Name] = [System.Collections.Generic.List[string]]::new() }
                if ($seen[$fn.Name] -notcontains $rel) { $seen[$fn.Name].Add($rel) }
            }
        }
        $dupes = $seen.GetEnumerator() | Where-Object { $_.Value.Count -gt 1 } |
            ForEach-Object { "$($_.Key): $($_.Value -join ', ')" }
        $dupes | Should -BeNullOrEmpty
    }
}

Describe 'Call sites match lib function signatures' {
    # Guards against calling a lib function with a parameter name it does not declare
    # (e.g. -Identity vs -QueueIdentity), which fails only at runtime inside a runspace.
    It 'uses only declared parameter names when calling lib functions' {
        $defs = @{}
        foreach ($rel in ($script:AllScripts | Where-Object { $_ -match '^(lib|gui)/' })) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            $fns = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
            foreach ($fn in $fns) {
                $names = [System.Collections.Generic.List[string]]::new()
                if ($fn.Body.ParamBlock) {
                    foreach ($p in $fn.Body.ParamBlock.Parameters) {
                        $names.Add($p.Name.VariablePath.UserPath)
                        foreach ($attr in $p.Attributes) {
                            if ($attr -is [System.Management.Automation.Language.AttributeAst] -and
                                $attr.TypeName.Name -eq 'Alias') {
                                foreach ($arg in $attr.PositionalArguments) { $names.Add("$($arg.Value)") }
                            }
                        }
                    }
                }
                $defs[$fn.Name] = $names
            }
        }

        $common = @([System.Management.Automation.PSCmdlet]::CommonParameters) +
                  @([System.Management.Automation.PSCmdlet]::OptionalCommonParameters)

        $violations = [System.Collections.Generic.List[string]]::new()
        foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            $cmds = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true)
            foreach ($cmd in $cmds) {
                $name = $cmd.GetCommandName()
                if (-not $name -or -not $defs.ContainsKey($name)) { continue }
                $valid = @($defs[$name]) + $common
                foreach ($el in $cmd.CommandElements) {
                    if ($el -isnot [System.Management.Automation.Language.CommandParameterAst]) { continue }
                    $pn = $el.ParameterName
                    $exact  = @($valid | Where-Object { $_ -ieq $pn }).Count -gt 0
                    $prefix = @($valid | Where-Object { $_.StartsWith($pn, [System.StringComparison]::OrdinalIgnoreCase) })
                    if (-not $exact -and $prefix.Count -ne 1) {
                        $violations.Add("${rel}:$($el.Extent.StartLineNumber) $name -$pn")
                    }
                }
            }
        }
        $violations | Should -BeNullOrEmpty
    }
}

Describe 'GUI callbacks get click values only through -State (V1)' {
    # A callback runs later from the poller timer: variables of the click handler
    # (or of any other scriptblock that started the job) no longer exist then, so a
    # callback reading one sees $null (D7, N3). Every OnComplete/OnError must read
    # such values from its $state parameter.
    BeforeAll {
        $L = 'System.Management.Automation.Language'
        $file = Join-Path $script:RepoRoot 'ExchangeRetry.WinForms.ps1'
        $script:GuiAst = [System.Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
        $script:GuiBody = $script:GuiAst.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Show-ExchangeRetryGUI' }, $true).Body

        function script:Get-AssignedNames {
            param($ScriptBlockAst)
            $names = @{}
            foreach ($a in $ScriptBlockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
                # '$a, $b = ...' assigns every variable of the list (W6)
                $lefts = if ($a.Left -is [System.Management.Automation.Language.ArrayLiteralAst]) { @($a.Left.Elements) } else { @($a.Left) }
                foreach ($l in $lefts) {
                    if ($l -is [System.Management.Automation.Language.ConvertExpressionAst]) { $l = $l.Child }
                    if ($l -is [System.Management.Automation.Language.VariableExpressionAst]) { $names[$l.VariablePath.UserPath] = $true }
                }
            }
            foreach ($p in $ScriptBlockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] }, $true)) {
                $names[$p.Name.VariablePath.UserPath] = $true
            }
            foreach ($f in $ScriptBlockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.ForEachStatementAst] }, $true)) {
                $names[$f.Variable.VariablePath.UserPath] = $true
            }
            $names
        }

        # Every -OnComplete / -OnError scriptblock with the Start-Request call it belongs to
        $script:Callbacks = foreach ($cmd in $script:GuiAst.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -in 'Start-Request', 'Start-Connect' }, $true)) {
            $els = $cmd.CommandElements
            for ($i = 0; $i -lt $els.Count - 1; $i++) {
                if ($els[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $els[$i].ParameterName -in 'OnComplete', 'OnError', 'OnStale', 'Show', 'OnConnected', 'OnRefused') {
                    [PSCustomObject]@{ Call = $cmd; Kind = $els[$i].ParameterName; Block = $els[$i + 1].ScriptBlock }
                }
            }
        }
    }

    It 'finds the callbacks of every job' {
        @($script:Callbacks).Count | Should -BeGreaterThan 35
    }

    It 'no callback reads a variable of the scriptblock that started its job' {
        $violations = foreach ($cb in $script:Callbacks) {
            $own = Get-AssignedNames $cb.Block
            $outer = @{}
            $p = $cb.Call.Parent
            while ($p -and $p -ne $script:GuiBody) {
                if ($p -is [System.Management.Automation.Language.ScriptBlockAst]) {
                    foreach ($k in (Get-AssignedNames $p).Keys) { $outer[$k] = $true }
                }
                $p = $p.Parent
            }
            foreach ($v in $cb.Block.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                $vp = $v.VariablePath
                if ($vp.IsScript -or $vp.IsGlobal -or $vp.DriveName) { continue }
                if ($own.ContainsKey($vp.UserPath)) { continue }
                if ($outer.ContainsKey($vp.UserPath)) { "line $($v.Extent.StartLineNumber): `$$($vp.UserPath) in $($cb.Kind)" }
            }
        }
        $violations | Should -BeNullOrEmpty
    }

    It 'sees variables assigned by destructuring' {
        $sb = [System.Management.Automation.Language.Parser]::ParseInput('$a, [int]$b = 1, 2', [ref]$null, [ref]$null)
        @((Get-AssignedNames $sb).Keys) | Sort-Object | Should -Be @('a', 'b')
    }

    It 'helper scriptblocks that callbacks run read only their own and GUI-level variables' {
        # '& $helper' inside a callback runs a scriptblock of the GUI body at
        # callback time: it may read only what exists then (W6)
        $nearestBlock = { param($n) $p = $n.Parent; while ($p -and $p -isnot [System.Management.Automation.Language.ScriptBlockAst]) { $p = $p.Parent }; $p }
        $topNames = @{}
        $helpers = @{}
        foreach ($a in $script:GuiAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
            $blk = & $nearestBlock $a
            if ($blk -ne $script:GuiBody -and $blk -ne $script:GuiAst) { continue }
            if ($a.Left -isnot [System.Management.Automation.Language.VariableExpressionAst]) { continue }
            $topNames[$a.Left.VariablePath.UserPath] = $true
            $expr = $a.Right.Expression
            if ($expr -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $helpers[$a.Left.VariablePath.UserPath] = $expr.ScriptBlock }
        }
        foreach ($p in $script:GuiAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] -and (& $nearestBlock $n) -eq $script:GuiBody }, $true)) {
            $topNames[$p.Name.VariablePath.UserPath] = $true
        }
        $automatic = @('_', 'PSItem', 'true', 'false', 'null', 'args', 'this', 'input', 'Matches', 'LASTEXITCODE',
            'Error', 'PID', 'PSScriptRoot', 'PSCmdlet', 'PSBoundParameters', 'sender', 'EventArgs', 'Host', 'MyInvocation')
        $invoked = {
            param($block)
            foreach ($c in $block.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.InvocationOperator -eq 'Ampersand' }, $true)) {
                $first = $c.CommandElements[0]
                if ($first -is [System.Management.Automation.Language.VariableExpressionAst] -and $helpers.ContainsKey($first.VariablePath.UserPath)) {
                    $first.VariablePath.UserPath
                }
            }
        }

        $queue = [System.Collections.Generic.Queue[string]]::new()
        foreach ($cb in $script:Callbacks) { foreach ($h in (& $invoked $cb.Block)) { $queue.Enqueue($h) } }
        $seen = @{}
        $violations = [System.Collections.Generic.List[string]]::new()
        while ($queue.Count -gt 0) {
            $h = $queue.Dequeue()
            if ($seen.ContainsKey($h)) { continue }
            $seen[$h] = $true
            $block = $helpers[$h]
            $own = Get-AssignedNames $block
            foreach ($v in $block.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                # Only reads that belong to the helper itself; nested job callbacks are checked above
                $inner = $v.Parent
                $nested = $false
                while ($inner -and $inner -ne $block) {
                    if ($inner -is [System.Management.Automation.Language.ScriptBlockAst] -and $inner.Parent -is [System.Management.Automation.Language.ScriptBlockExpressionAst] -and
                        $inner.Parent.Parent -is [System.Management.Automation.Language.CommandAst] -and $inner.Parent.Parent.GetCommandName() -in 'Start-Request', 'Start-Connect') { $nested = $true; break }
                    $inner = $inner.Parent
                }
                if ($nested) { continue }
                $vp = $v.VariablePath
                if ($vp.IsScript -or $vp.IsGlobal -or $vp.DriveName) { continue }
                $n = $vp.UserPath
                if ($own.ContainsKey($n) -or $topNames.ContainsKey($n) -or $n -in $automatic) { continue }
                $violations.Add("`$$h line $($v.Extent.StartLineNumber): `$$n")
            }
            foreach ($next in (& $invoked $block)) { $queue.Enqueue($next) }
        }
        $seen.Count | Should -BeGreaterThan 2
        $violations | Should -BeNullOrEmpty
    }

    It 'a callback that reads $state declares it as its second parameter' {
        $bad = foreach ($cb in $script:Callbacks) {
            $reads = $cb.Block.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] -and $n.VariablePath.UserPath -eq 'state' }, $true)
            if (@($reads).Count -eq 0) { continue }
            $params = @($cb.Block.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
            if ($params.Count -lt 2 -or $params[1] -ne 'state') { "line $($cb.Block.Extent.StartLineNumber) ($($cb.Kind))" }
        }
        $bad | Should -BeNullOrEmpty
    }

    It 'a failed queue or message read clears the grids instead of leaving old rows (N7)' {
        $gui = [System.IO.File]::ReadAllText((Join-Path (Split-Path $PSScriptRoot -Parent) 'ExchangeRetry.WinForms.ps1'))
        foreach ($pair in @('New-QueuesRequest', 'showQueueFailure'), @('New-QueueMessagesRequest', 'showMessagesFailure')) {
            $cb = @($script:Callbacks | Where-Object { $_.Kind -eq 'OnError' -and $_.Call.Extent.Text.Contains($pair[0]) })
            $cb.Count | Should -Be 1 -Because $pair[0]
            $cb[0].Block.Extent.Text | Should -Match ('& \$' + $pair[1])
            $text = [regex]::Match($gui, '(?s)\$' + $pair[1] + ' = \{.*?\n    \}').Value
            $text | Should -Match ([regex]::Escape('Set-DGVData -DGV $dgvMessages -Data @()'))
            $text | Should -Match ([regex]::Escape('$script:LastMessageData = @()'))
        }
    }
}

Describe 'Split-LogLine' {

    It 'splits a plain CSV line' {
        $r = Split-LogLine -Line 'a,b,c'
        $r.Count | Should -Be 3
        $r[1] | Should -Be 'b'
    }

    It 'keeps commas inside quoted fields' {
        $r = Split-LogLine -Line '2026-03-12T10:00:00.000Z,SEND,"220 mail.contoso.com ready, ESMTP",ok'
        $r.Count | Should -Be 4
        $r[2] | Should -Be '220 mail.contoso.com ready, ESMTP'
    }

    It 'unescapes doubled quotes' {
        $r = Split-LogLine -Line 'x,"say ""hi"", now",y'
        $r[1] | Should -Be 'say "hi", now'
    }

    It 'handles empty fields' {
        $r = Split-LogLine -Line 'a,,c,'
        $r.Count | Should -Be 4
        $r[1] | Should -Be ''
        $r[3] | Should -Be ''
    }
}

Describe 'Invoke-MessageRetry' {
    BeforeAll {
        # Stub the Exchange cmdlet: succeed for good*, fail otherwise
        function script:Resume-Message {
            [CmdletBinding(SupportsShouldProcess)]
            param([Parameter(Mandatory)][string]$Identity)
            if ($Identity -notlike 'good*') { throw "no such message: $Identity" }
        }
    }

    It 'returns a per-identity result with Success flags' {
        $results = @(Invoke-MessageRetry -MessageIdentities @('good1', 'bad2', 'good3'))
        $results.Count | Should -Be 3
        @($results | Where-Object { $_.Success }).Count | Should -Be 2
        ($results | Where-Object { -not $_.Success }).Identity | Should -Be 'bad2'
    }

    It 'a message in status <Status>: <Say>' -TestCases @(
        @{ Status = 'Suspended'; Say = 'resumed'; Calls = 1; Want = 'True False False '; }
        @{ Status = 'Retry'; Say = 'left alone'; Calls = 0; Want = 'False True False not suspended (status Retry), left as it was' }
        @{ Status = 'Ready'; Say = 'left alone'; Calls = 0; Want = 'False True False not suspended (status Ready), left as it was' }
        @{ Status = 'Active'; Say = 'left alone'; Calls = 0; Want = 'False True False not suspended (status Active), left as it was' }
        @{ Status = 'PendingSuspend'; Say = 'sent as before, the effect is not claimed'; Calls = 1; Want = 'True False True status before was PendingSuspend' }
        @{ Status = ''; Say = 'sent as before, the effect is not claimed'; Calls = 1; Want = 'True False True status before not read: no status returned' }
        @{ Status = 'throw'; Say = 'sent as before, the effect is not claimed'; Calls = 1; Want = 'True False True status before not read: denied' }
    ) {
        $script:Resumed = @()
        function script:Get-Message { [CmdletBinding()] param($Identity) if ($Status -eq 'throw') { throw 'denied' }; [PSCustomObject]@{ Identity = $Identity; Status = $Status } }
        function script:Resume-Message { [CmdletBinding(SupportsShouldProcess)] param($Identity) $script:Resumed += $Identity }
        $r = @(Invoke-MessageRetry -MessageIdentities 'EX1\3\1')
        "$($r.Count) $($r[0].Success) $($r[0].Skipped) $($r[0].Unsure) $($r[0].Error)" | Should -Be "1 $Want"
        $script:Resumed.Count | Should -Be $Calls
    }

    It 'a suspended message that cannot be resumed is a failure' {
        function script:Get-Message { [CmdletBinding()] param($Identity) [PSCustomObject]@{ Status = 'Suspended' } }
        function script:Resume-Message { [CmdletBinding(SupportsShouldProcess)] param($Identity) throw 'gone' }
        $r = Invoke-MessageRetry -MessageIdentities 'EX1\3\1'
        "$($r.Success) $($r.Skipped) $($r.Unsure) $($r.Error)" | Should -Be 'False False False gone'
    }

    It 'errors that do not stop, as Exchange writes them, count all the same, and nothing asks' {
        $script:Asked = @()
        function script:Get-Message { [CmdletBinding()] param($Identity) if ($Identity -eq 'unread') { Write-Error 'denied' } else { [PSCustomObject]@{ Status = 'Suspended' } } }
        function script:Resume-Message { [CmdletBinding(SupportsShouldProcess)] param($Identity) $script:Asked += "$($PSBoundParameters['Confirm'])"; if ($Identity -eq 'gone') { Write-Error 'not there' } }
        # As in a job, whatever the test run uses
        $ErrorActionPreference = 'Continue'
        $r = @(Invoke-MessageRetry -MessageIdentities 'gone', 'unread' 2>$null)
        @($r | ForEach-Object { "$($_.Success) $($_.Unsure) $($_.Error)" }) | Should -Be @('False False not there', 'True True status before not read: denied')
        $script:Asked | Should -Be @('False', 'False') -Because 'a question of the cmdlet cannot be answered in a job'
    }
}

Describe 'Multi-server scope' {
    BeforeAll {
        function script:Get-Queue {
            [CmdletBinding()]
            param([string]$Server, [string]$Filter)
            if ($Server -eq 'BAD') { throw 'server unreachable' }
            [PSCustomObject]@{
                Identity = "$Server\Queue1"; DeliveryType = 'SmtpRelay'; Status = 'Ready'
                MessageCount = 1; NextHopDomain = 'contoso.com'; LastError = $null; NextRetryTime = $null
            }
        }
        function script:Get-MessageTrackingLog {
            [CmdletBinding()]
            param($Server, $Start, $End, $ResultSize, $MessageId, $Sender, $Recipients,
                  $EventId, $Source, $MessageSubject)
            [PSCustomObject]@{
                Timestamp = Get-Date; ServerHostname = $Server; EventId = 'RECEIVE'
                Recipients = @('user@contoso.com'); RecipientStatus = @()
                MessageSubject = 'test'; Sender = 's@contoso.com'; ConnectorId = "$Server\Default"
            }
        }
    }

    It 'aggregates queues across all scoped servers' {
        $q = @(Get-ExchangeQueues -Server @('S1', 'S2'))
        $q.Count | Should -Be 2
    }

    It 'returns partial results when one server fails' {
        $q = @(Get-ExchangeQueues -Server @('S1', 'BAD') -ErrorAction SilentlyContinue)
        $q.Count | Should -Be 1
    }

    It 'throws when every server fails' {
        { Get-ExchangeQueues -Server @('BAD') } | Should -Throw
    }

    It 'queries tracking logs on every scoped server' {
        $logs = @(Trace-ExchangeMessage -Server @('S1', 'S2'))
        $logs.Count | Should -Be 2
        @($logs.ServerHostname) | Should -Contain 'S1'
        @($logs.ServerHostname) | Should -Contain 'S2'
    }
}

Describe 'Read-LogLines' {

    It 'reads all lines of a file' {
        $f = Join-Path ([System.IO.Path]::GetTempPath()) "readloglines-$(Get-Random).log"
        Set-Content -Path $f -Value "line1`nline2`nline3"
        try {
            $lines = Read-LogLines -Path $f
            @($lines).Count | Should -Be 3
            $lines[1] | Should -Be 'line2'
        }
        finally { Remove-Item $f -Force -ErrorAction SilentlyContinue }
    }

    It 'reads a file that another handle holds open for writing' {
        $f = Join-Path ([System.IO.Path]::GetTempPath()) "locked-$(Get-Random).log"
        $writer = [System.IO.File]::Open($f, [System.IO.FileMode]::Create,
            [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
        try {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes("a`r`nb`r`n")
            $writer.Write($bytes, 0, $bytes.Length)
            $writer.Flush()
            $lines = Read-LogLines -Path $f
            @($lines).Count | Should -Be 2
        }
        finally {
            $writer.Dispose()
            Remove-Item $f -Force -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Get-DnsAutodiscoverRecord' {

    It 'finds A/CNAME and SRV records' {
        function script:Resolve-DnsName {
            [CmdletBinding()]
            param($Name, $Type, $Server)
            if ($Type -eq 'A') {
                [PSCustomObject]@{ QueryType = 'CNAME'; NameHost = 'mail.contoso.com' }
                [PSCustomObject]@{ QueryType = 'A'; IPAddress = '203.0.113.10' }
            }
            elseif ($Type -eq 'SRV') {
                [PSCustomObject]@{ Type = 'SRV'; NameTarget = 'mail.contoso.com'; Port = 443; Priority = 0 }
            }
        }
        $r = Get-DnsAutodiscoverRecord -Domain 'contoso.com'
        $r.Found | Should -BeTrue
        $r.CName | Should -Be 'mail.contoso.com'
        $r.SRV.Port | Should -Be 443
    }

    It 'passes the external DNS server through to Resolve-DnsName' {
        $script:capturedServer = $null
        function script:Resolve-DnsName {
            [CmdletBinding()]
            param($Name, $Type, $Server)
            $script:capturedServer = $Server
            [PSCustomObject]@{ QueryType = 'A'; IPAddress = '203.0.113.10' }
        }
        [void](Get-DnsAutodiscoverRecord -Domain 'contoso.com' -DnsServer '8.8.8.8')
        $script:capturedServer | Should -Be '8.8.8.8'
    }
}

Describe 'Test-TransportAlerts' {

    It 'raises a warning when queue depth exceeds threshold' {
        $queues = @([PSCustomObject]@{ Identity = 'srv\1'; MessageCount = 5000; Status = 'Active'; DeliveryType = 'SmtpRelay' })
        $alerts = @(Test-TransportAlerts -QueueData $queues)
        @($alerts | Where-Object { $_.Message -match 'depth' }).Count | Should -BeGreaterOrEqual 1
    }

    It 'raises a critical alert when delivery rate is below threshold' {
        $stats = @{ RecipientsDelivered = 10; RecipientsFailed = 90 }
        $alerts = @(Test-TransportAlerts -DeliveryStats $stats)
        @($alerts | Where-Object { $_.Level -eq 'Critical' }).Count | Should -BeGreaterOrEqual 1
    }

    It 'stays quiet when delivery rate is healthy' {
        $stats = @{ RecipientsDelivered = 990; RecipientsFailed = 10 }
        $alerts = @(Test-TransportAlerts -DeliveryStats $stats)
        @($alerts | Where-Object { $_.Level -eq 'Critical' }).Count | Should -Be 0
    }
}

Describe 'Remote mode: Exchange cmdlets in background jobs' {
    # Baseline defect D2: Connect runs in its own async runspace, so the module path
    # it exported never reached the UI runspace and no job imported the cmdlets.
    BeforeAll {
        . (Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1')
        $script:LibRoot = Join-Path $script:RepoRoot 'lib'
        $script:WorkDir = [System.IO.Path]::GetTempPath()

        function script:Invoke-InitInRunspace {
            param($Init, [string]$Probe)
            $rs = [runspacefactory]::CreateRunspace()
            $rs.Open()
            $ps = [powershell]::Create()
            $ps.Runspace = $rs
            try {
                $failure = Invoke-AsyncInitScript -PowerShell $ps -Init $Init
                $out = $null
                if ($Probe) { [void]$ps.AddScript($Probe); $out = $ps.Invoke() }
                [PSCustomObject]@{ Failure = $failure; Output = $out }
            } finally {
                $ps.Dispose(); $rs.Dispose()
            }
        }

        # Folder with a module whose Get-Queue answers 'from-module'; the folder and
        # module name may carry any characters a user's TEMP path can have
        function script:New-FakeExchangeModule {
            param([string]$Name = "ExRemoteTest-$([guid]::NewGuid())")
            $dir = Join-Path ([System.IO.Path]::GetTempPath()) $Name
            $null = New-Item -ItemType Directory -Path $dir
            $psm1 = Join-Path $dir ((Split-Path $dir -Leaf) + '.psm1')
            [System.IO.File]::WriteAllText($psm1, "function Get-Queue { 'from-module' }")
            $dir
        }

        # Poll like the GUI timer until every tracked job has finished
        function script:Wait-AsyncJobs {
            param([int]$TimeoutSec = 60)
            $deadline = (Get-Date).AddSeconds($TimeoutSec)
            do {
                Update-AsyncJobs
                if (-not ($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' })) { return }
                Start-Sleep -Milliseconds 100
            } while ((Get-Date) -lt $deadline)
            throw 'async jobs did not finish in time'
        }
    }

    Context 'Connect-ExchangeRemote' {
        BeforeAll {
            Mock New-PSSession { [PSCustomObject]@{ Name = 'fake' } }
            Mock Import-PSSession {} -RemoveParameterType Session
            Mock Remove-PSSession {} -RemoveParameterType Session
        }

        It 'reports the exported module path, unique per process and connection' {
            Mock Export-PSSession {} -RemoveParameterType Session
            $s = Connect-ExchangeRemote -Server 'ex01.contoso.com'
            $s.Name | Should -Be 'fake'
            $first = Get-ExchangeRemoteModule
            $first.Error | Should -BeNullOrEmpty
            Split-Path $first.Path -Leaf | Should -Match "^ExchangeRetryRemote-$PID-$(Get-ProcessStartStamp -Id $PID)-[0-9a-f]{12}$"
            Should -Invoke Export-PSSession -Times 1 -ParameterFilter { $CommandName -contains 'Get-Queue' }

            $null = Connect-ExchangeRemote -Server 'ex02.contoso.com'
            (Get-ExchangeRemoteModule).Path | Should -Not -Be $first.Path
        }

        It 'reports why the module was not exported instead of hiding it' {
            Mock Export-PSSession { throw 'access denied' } -RemoveParameterType Session
            $null = Connect-ExchangeRemote -Server 'ex01.contoso.com'
            $m = Get-ExchangeRemoteModule
            $m.Path | Should -BeNullOrEmpty
            $m.Error | Should -Match 'access denied'
        }

        It 'closes the session when Import-PSSession fails' {
            Mock Import-PSSession { throw 'import broke' } -RemoveParameterType Session
            { Connect-ExchangeRemote -Server 'ex01.contoso.com' } | Should -Throw '*import broke*'
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

        It 'Open-ExchangeRemoteModule returns the module and servers and closes its session' {
            Mock Export-PSSession {} -RemoveParameterType Session
            Mock Get-ExchangeTransportServers { 'EX01', 'EX02' }
            $r = Open-ExchangeRemoteModule -Server 'ex01.contoso.com'
            $r.ModulePath | Should -Match 'ExchangeRetryRemote-'
            $r.TransportServers | Should -Be @('EX01', 'EX02')
            $r.PSObject.Properties.Name | Should -Not -Contain 'Session'
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

        It 'Open-ExchangeRemoteModule fails with the reason when the export fails, and closes its session' {
            Mock Export-PSSession { throw 'access denied' } -RemoveParameterType Session
            { Open-ExchangeRemoteModule -Server 'ex01.contoso.com' } | Should -Throw '*Export-PSSession failed*access denied*'
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

        It 'with -AllowMissingModule (snap-in machine) a failed export is a warning, not a failed connect (V4)' {
            Mock Export-PSSession { throw 'access denied' } -RemoveParameterType Session
            Mock Get-ExchangeTransportServers { 'EX01' }
            $r = Open-ExchangeRemoteModule -Server 'ex01.contoso.com' -AllowMissingModule
            $r.ModulePath | Should -BeNullOrEmpty
            $r.ModuleWarning | Should -Match 'access denied'
            $r.TransportServers | Should -Be @('EX01')
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

        It 'exports Resume-Queue for the Resume Queue action (N2)' {
            Mock Export-PSSession {} -RemoveParameterType Session
            $null = Connect-ExchangeRemote -Server 'ex01.contoso.com'
            Should -Invoke Export-PSSession -Times 1 -ParameterFilter { $CommandName -contains 'Resume-Queue' }
            Remove-ExchangeRemoteModule -Path (Get-ExchangeRemoteModule).Path
        }
    }

    Context 'Remove-ExchangeRemoteModule' {
        It 'deletes a module folder in TEMP' {
            $dir = New-FakeExchangeModule -Name "ExchangeRetryRemote-$PID-test$([guid]::NewGuid().ToString('N').Substring(0, 8))"
            Remove-ExchangeRemoteModule -Path $dir
            Test-Path -LiteralPath $dir | Should -BeFalse
        }

        It 'accepts a folder that is already gone' {
            { Remove-ExchangeRemoteModule -Path (Join-Path ([System.IO.Path]::GetTempPath()) 'ExchangeRetryRemote-gone') } | Should -Not -Throw
        }

        It 'refuses a folder that is not an ExchangeRetry module folder' {
            $dir = New-FakeExchangeModule -Name "NotOurs-$([guid]::NewGuid())"
            try {
                { Remove-ExchangeRemoteModule -Path $dir } | Should -Throw '*Refusing*'
                Test-Path -LiteralPath $dir | Should -BeTrue
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'works when TEMP is a drive root (V6)' {
            $root = [System.IO.Path]::GetPathRoot([System.IO.Path]::GetTempPath())
            $gone = Join-Path $root "ExchangeRetryRemote-gone-$([guid]::NewGuid().ToString('N'))"
            { Remove-ExchangeRemoteModule -Path $gone -TempRoot $root } | Should -Not -Throw
            { Remove-ExchangeRemoteModule -Path (Join-Path $root 'Other') -TempRoot $root } | Should -Throw '*Refusing*'
        }

        It 'refuses a module folder that is a link and leaves its target alone (V6)' {
            $target = New-FakeExchangeModule -Name "LinkTarget-$([guid]::NewGuid())"
            $link = Join-Path ([System.IO.Path]::GetTempPath()) "ExchangeRetryRemote-link-$([guid]::NewGuid().ToString('N').Substring(0, 8))"
            $onWindows = [System.Environment]::OSVersion.Platform -eq 'Win32NT'
            $type = if ($onWindows) { 'Junction' } else { 'SymbolicLink' }
            $null = New-Item -ItemType $type -Path $link -Value $target
            try {
                { Remove-ExchangeRemoteModule -Path $link } | Should -Throw '*reparse point*'
                @(Get-ChildItem -LiteralPath $target).Count | Should -Be 1
            } finally {
                if ($onWindows) { cmd /c rmdir "$link" | Out-Null } else { [System.IO.Directory]::Delete($link) }
                Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'refuses an ExchangeRetryRemote-* folder outside TEMP' {
            $parent = New-FakeExchangeModule -Name "Outer-$([guid]::NewGuid())"
            $dir = Join-Path $parent 'ExchangeRetryRemote-nested'
            $null = New-Item -ItemType Directory -Path $dir
            try {
                { Remove-ExchangeRemoteModule -Path $dir } | Should -Throw '*Refusing*'
                Test-Path -LiteralPath $dir | Should -BeTrue
            } finally {
                Remove-Item -LiteralPath $parent -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    Context 'Remove-StaleExchangeRemoteModules (V3)' {
        BeforeEach {
            $script:StaleRoot = Join-Path ([System.IO.Path]::GetTempPath()) "StaleTest-$([guid]::NewGuid().ToString('N'))"
            $null = New-Item -ItemType Directory -Path $script:StaleRoot
            $script:MkDir = {
                param([string]$Name)
                $null = New-Item -ItemType Directory -Path (Join-Path $script:StaleRoot $Name)
                $Name
            }
            $script:Hex = { [guid]::NewGuid().ToString('N').Substring(0, 12) }
            # A PID that is not running
            $script:DeadPid = 2147480000
            while (Get-Process -Id $script:DeadPid -ErrorAction SilentlyContinue) { $script:DeadPid++ }
            # A live process of our own that stays alive for the whole test: an
            # arbitrary process of the machine may exit meanwhile (W6)
            $exe = (Get-Process -Id $PID).Path
            $spArgs = @{ FilePath = $exe; ArgumentList = @('-NoProfile', '-NonInteractive', '-Command', 'Start-Sleep -Seconds 120'); PassThru = $true }
            # -WindowStyle exists only on Windows
            if ($env:OS -eq 'Windows_NT') { $spArgs['WindowStyle'] = 'Hidden' }
            $script:Other = Start-Process @spArgs
            $deadline = (Get-Date).AddSeconds(10)
            while (-not (Get-ProcessStartStamp -Id $script:Other.Id) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 100 }
        }
        AfterEach {
            if ($script:Other -and -not $script:Other.HasExited) { $script:Other.Kill() }
            Remove-Item -LiteralPath $script:StaleRoot -Recurse -Force -ErrorAction SilentlyContinue
        }

        It 'removes folders of dead or replaced processes and keeps folders of live ones' {
            $me = Get-ProcessStartStamp -Id $PID
            $dead       = & $script:MkDir "ExchangeRetryRemote-$($script:DeadPid)-20200101000000-$(& $script:Hex)"
            $deadOld    = & $script:MkDir "ExchangeRetryRemote-$($script:DeadPid)-$(& $script:Hex)"
            $reusedPid  = & $script:MkDir "ExchangeRetryRemote-$PID-20000101000000-$(& $script:Hex)"
            $mine       = & $script:MkDir "ExchangeRetryRemote-$PID-$me-$(& $script:Hex)"
            $liveOther  = & $script:MkDir "ExchangeRetryRemote-$($script:Other.Id)-$(Get-ProcessStartStamp -Id $script:Other.Id)-$(& $script:Hex)"
            $liveOld    = & $script:MkDir "ExchangeRetryRemote-$($script:Other.Id)-$(& $script:Hex)"
            $notOurs    = & $script:MkDir 'ExchangeRetryRemote-handmade'

            $r = Remove-StaleExchangeRemoteModules -TempRoot $script:StaleRoot
            @($r.Removed) | Sort-Object | Should -Be (@($dead, $deadOld, $reusedPid) | Sort-Object)
            @($r.Failed).Count | Should -Be 0
            $left = @(Get-ChildItem -LiteralPath $script:StaleRoot | ForEach-Object Name)
            $left | Should -Contain $mine
            $left | Should -Contain $liveOther
            $left | Should -Contain $liveOld
            $left | Should -Contain $notOurs
        }

        It 'removes the own folders only with -IncludeCurrentProcess' {
            $mine = & $script:MkDir "ExchangeRetryRemote-$PID-$(Get-ProcessStartStamp -Id $PID)-$(& $script:Hex)"
            @((Remove-StaleExchangeRemoteModules -TempRoot $script:StaleRoot).Removed).Count | Should -Be 0
            @((Remove-StaleExchangeRemoteModules -TempRoot $script:StaleRoot -IncludeCurrentProcess).Removed) | Should -Be @($mine)
        }
    }

    Context 'Runspace init script' {
        It 'keeps values out of the script text' {
            $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule 'C:\Temp\Odd''Path$x'
            $init.Script | Should -Not -Match 'Odd'
            $init.Parameters.ExchangeRetryRemoteModule | Should -Be 'C:\Temp\Odd''Path$x'
            $init.Script | Should -Not -Match 'SilentlyContinue'
        }

        It 'Set-AsyncExchangeModule registers the path for later jobs' {
            Set-AsyncExchangeModule -Path 'C:\Temp\ExchangeRetryRemote-1-abc'
            Get-AsyncExchangeModule | Should -Be 'C:\Temp\ExchangeRetryRemote-1-abc'
            Set-AsyncExchangeModule -Path $null
            Get-AsyncExchangeModule | Should -BeNullOrEmpty
        }

        It 'makes module commands available in a fresh runspace' {
            $dir = New-FakeExchangeModule
            try {
                $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule $dir
                $r = Invoke-InitInRunspace -Init $init -Probe 'Get-Queue'
                $r.Failure | Should -BeNullOrEmpty
                @($r.Output)[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'imports a module from a path with every kind of quote, $ and backtick' {
            # U+0027 and U+2018..U+201B all end a single-quoted string in PowerShell
            $odd = "ExRemote q' " + [char]0x2018 + [char]0x2019 + [char]0x201A + [char]0x201B + ' $x `n ' + [guid]::NewGuid()
            $dir = New-FakeExchangeModule -Name $odd
            try {
                $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $dir -RemoteModule $dir
                $r = Invoke-InitInRunspace -Init $init -Probe 'Get-Queue; (Get-Location).Path'
                $r.Failure | Should -BeNullOrEmpty
                @($r.Output)[0] | Should -Be 'from-module'
                @($r.Output)[1] | Should -Be $dir
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'imports a module from a path with [ ] that Import-Module -Name would read as a wildcard (V5)' {
            $dir = New-FakeExchangeModule -Name "ExRemote [x] [1] $([guid]::NewGuid())"
            try {
                $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule $dir
                $r = Invoke-InitInRunspace -Init $init -Probe 'Get-Queue'
                $r.Failure | Should -BeNullOrEmpty
                @($r.Output)[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'returns a visible error when the module cannot be imported, and still loads lib functions' {
            $missing = Join-Path ([System.IO.Path]::GetTempPath()) "NoSuchModule-$([guid]::NewGuid())"
            $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule $missing
            $r = Invoke-InitInRunspace -Init $init -Probe "[bool](Get-Command Get-ExchangeQueues -ErrorAction SilentlyContinue)"
            $r.Failure | Should -Match 'Exchange remoting module import failed'
            $r.Failure | Should -Match ([regex]::Escape($missing))
            @($r.Output)[0] | Should -BeTrue
        }

        It 'returns a visible error when the snap-in cannot be loaded, and still loads lib functions' {
            $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -Snapin 'No.Such.Exchange.SnapIn'
            $r = Invoke-InitInRunspace -Init $init -Probe "[bool](Get-Command Get-ExchangeQueues -ErrorAction SilentlyContinue)"
            $r.Failure | Should -Match 'Exchange snap-in load failed \(No\.Such\.Exchange\.SnapIn\)'
            @($r.Output)[0] | Should -BeTrue
        }
    }

    Context 'Start-AsyncJob' {
        BeforeEach {
            $script:ExchangeSnapin = $null
            $script:AsyncJobs.Clear()
            $script:Seen = [System.Collections.Generic.List[object]]::new()
        }
        AfterEach {
            Set-AsyncExchangeModule -Path $null
        }

        It 'a job sees the command of the module registered in the UI scope' {
            $dir = New-FakeExchangeModule
            try {
                Set-AsyncExchangeModule -Path $dir
                $job = Start-AsyncJob -Name 'Queues' -ScriptBlock { Get-Queue } -OnComplete { param($r) $script:Seen.Add($r) }
                $job.InitError | Should -BeNullOrEmpty
                Wait-AsyncJobs
                $job.Status | Should -Be 'Completed'
                @($script:Seen[0])[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'a job has no module command when nothing is registered' {
            $job = Start-AsyncJob -Name 'Queues' -ScriptBlock { Get-Queue } -OnError { param($e) $script:Seen.Add($e) }
            Wait-AsyncJobs
            $job.Status | Should -Be 'Failed'
            $script:Seen[0] | Should -Match 'Get-Queue'
        }

        It 'passes -State to the callbacks after the caller is gone (V1)' {
            function script:Invoke-FakeClick {
                $identity = 'EX01\7'
                $null = Start-AsyncJob -Name 'RetryQueue' -ScriptBlock { 'ok' } -State @{ Identity = $identity } -OnComplete {
                    param($r, $state)
                    $script:Seen.Add("$($state.Identity)|$r")
                }
                $null = Start-AsyncJob -Name 'Broken' -ScriptBlock { throw 'boom' } -State @{ Identity = $identity } -OnError {
                    param($err, $state)
                    $script:Seen.Add("$($state.Identity)|error")
                }
            }
            Invoke-FakeClick
            Wait-AsyncJobs
            $script:Seen | Should -Contain 'EX01\7|ok'
            $script:Seen | Should -Contain 'EX01\7|error'
        }

        It 'a callback that reads a variable of the finished click handler fails visibly, not silently (N3)' {
            function script:Invoke-OldStyleClick {
                $identity = 'EX01\7'
                Start-AsyncJob -Name 'RetryQueue' -ScriptBlock { 'ok' } -OnComplete {
                    param($r)
                    if (-not $identity) { throw 'identity is empty in the callback' }
                }
            }
            $job = Invoke-OldStyleClick
            Wait-AsyncJobs
            $job.CallbackError | Should -Match 'identity is empty'
        }

        It 'the module path returned by a Connect job reaches the next job (D2 chain)' {
            $dir = New-FakeExchangeModule
            try {
                $null = Start-AsyncJob -Name 'Connect' -ScriptBlock {
                    param($Path)
                    [PSCustomObject]@{ ModulePath = $Path }
                } -Parameters @{ Path = $dir } -OnComplete {
                    param($result)
                    Set-AsyncExchangeModule -Path $result.ModulePath
                    $null = Start-AsyncJob -Name 'Queues' -ScriptBlock { Get-Queue } -OnComplete { param($r) $script:Seen.Add($r) }
                }
                Wait-AsyncJobs
                Wait-AsyncJobs
                @($script:AsyncJobs | Where-Object { $_.Name -eq 'Queues' }).Count | Should -Be 1
                @($script:Seen[0])[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }
}
