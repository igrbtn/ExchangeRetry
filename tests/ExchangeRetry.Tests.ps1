BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')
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
