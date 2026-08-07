BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')

    $script:AllScripts = @(
        'ExchangeRetry.ps1'
        'ExchangeTrace.ps1'
        'lib/Core.ps1'
        'lib/Diagnostics.ps1'
        'lib/Monitoring.ps1'
        'lib/AsyncRunner.ps1'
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
        foreach ($rel in ($script:AllScripts | Where-Object { $_ -like 'lib/*' })) {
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
}

Describe 'Test-TransportAlerts' {

    It 'raises a warning when queue depth exceeds threshold' {
        $queues = @([PSCustomObject]@{ Identity = 'srv\1'; MessageCount = 5000; Status = 'Active'; DeliveryType = 'SmtpRelay' })
        $alerts = @(Test-TransportAlerts -QueueData $queues)
        @($alerts | Where-Object { $_.Message -match 'depth' }).Count | Should -BeGreaterOrEqual 1
    }

    It 'raises a critical alert when delivery rate is below threshold' {
        $stats = @{ Delivered = 10; Sent = 0; Failed = 90 }
        $alerts = @(Test-TransportAlerts -DeliveryStats $stats)
        @($alerts | Where-Object { $_.Level -eq 'Critical' }).Count | Should -BeGreaterOrEqual 1
    }

    It 'stays quiet when delivery rate is healthy' {
        $stats = @{ Delivered = 950; Sent = 40; Failed = 10 }
        $alerts = @(Test-TransportAlerts -DeliveryStats $stats)
        @($alerts | Where-Object { $_.Level -eq 'Critical' }).Count | Should -Be 0
    }
}
