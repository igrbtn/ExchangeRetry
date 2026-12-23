# No test may touch the settings and the operator log of the person who runs it (T-53, N7).
# lib/Monitoring.ps1 takes their folder from Windows when it is loaded, and no environment
# variable changes that: a test sets $script:AppDataPath in the line after the load.

BeforeDiscovery {
    $script:TestFiles = @(Get-ChildItem $PSScriptRoot -File -Filter '*.ps1' | ForEach-Object { @{ File = $_.Name } })
}

BeforeAll {
    # What is wrong in the text of a test file, one line each
    $script:Check = {
        param([string]$Text)
        $lines = $Text -split '\r?\n'
        for ($i = 0; $i -lt $lines.Count; $i++) {
            $line = $lines[$i]
            if ($line -match '^\s*#') { continue }
            # A load of the file by its name, or of a file whose name is not in the line; a
            # list of other names is one that is
            if ($line -match "foreach \(\`$\w+ in '" -and $line -notmatch 'Monitoring') { continue }
            if ($line -match '(^|[\s{"''(;])\. ' -and $line -match 'Monitoring|lib[/\\]?["'']?\)?[/\\ ]*["'']?\$|Get-ChildItem' -and $line -match '\blib\b') {
                if ($lines[$i + 1] -notmatch 'script:AppDataPath = ') { "line $($i + 1): the folder of the data is not set right after the load" }
            }
            if ($line -match 'script:AppDataPath = (.*)$' -and $Matches[1] -notmatch 'TestDrive|GetTempPath|^\$script:KeepAppData\b|^\$keep\b|^\$Data$') {
                "line $($i + 1): the folder of the data is not one of the test"
            }
            # The program itself in a process: Start.Tests.ps1 does it on a copy with stand-ins
            if ($line -match '(Start-Process|-File|&|\. ).*[''"\\/]ExchangeRetry\.ps1' ) { "line $($i + 1): starts the program" }
        }
    }
}

Describe 'Tests keep away from the real settings and operator log' {
    It '<File>' -TestCases $script:TestFiles {
        $bad = @(& $script:Check ([System.IO.File]::ReadAllText((Join-Path $PSScriptRoot $File))))
        if ($File -eq 'Isolation.Tests.ps1') { return }
        # Its processes start the copy that the next test looks at
        if ($File -eq 'Start.Tests.ps1') { $bad = @($bad | Where-Object { $_ -notmatch 'starts the program' }) }
        $bad -join "`n" | Should -BeNullOrEmpty
    }

    It 'the program that Start.Tests.ps1 starts has an empty stand-in of every file it loads' {
        $text = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Start.Tests.ps1'))
        $text | Should -Match ([regex]::Escape("[System.IO.File]::WriteAllText(`$file, '')"))
        $text | Should -Match ([regex]::Escape("`$file = Join-Path `$root `$rel"))
        $text | Should -Not -Match 'Copy-Item'
        # A start of the script itself is only for computers without WPF, where it ends
        # before it loads anything
        $tests = @($text -split '(?m)^    It ')
        $own = @($tests | Where-Object { $_ -match 'script:Start .*\$script:Entry' -or $_ -match 'script:Start .*\(\$script:Entry\)' })
        $own.Count | Should -Be 2
        foreach ($t in $own) { ($t -split '\r?\n')[0] | Should -Match '-Skip:\$OnWindows \{$' }
    }

    It 'the check finds <Why>' -TestCases @(
        @{ Why = 'a load without a folder'; Text = "    . (Join-Path `$script:RepoRoot 'lib/Monitoring.ps1')`n`n    `$x = 1" }
        @{ Why = 'a load in a loop'; Text = "    foreach (`$n in 'Core', 'Monitoring') { . (Join-Path `$script:RepoRoot `"lib/`$n.ps1`") }`n    `$x = 1" }
        @{ Why = 'a load of all files'; Text = "    Get-ChildItem (Join-Path `$script:RepoRoot 'lib') | ForEach-Object { . `$_.FullName }`n    `$x = 1" }
        @{ Why = 'a load in a runspace'; Text = "    foreach (`$f in 'Monitoring') { `$null = `$ps.AddScript(`". '`$(Join-Path `$script:RepoRoot `"lib/`$f.ps1`")'`").Invoke() }`n    `$x = 1" }
        @{ Why = 'the folder set to another place'; Text = "    `$script:AppDataPath = Join-Path `$env:APPDATA 'ExchangeRetry'" }
        @{ Why = 'a start of the program'; Text = "    & (Join-Path `$script:RepoRoot 'ExchangeRetry.ps1')" }
    ) {
        @(& $script:Check $Text).Count | Should -Be 1
    }

    It 'and lets a load with a folder of the test pass' {
        & $script:Check "    . (Join-Path `$script:RepoRoot 'lib/Monitoring.ps1')`n    `$script:AppDataPath = Join-Path `$TestDrive 'appdata'" | Should -BeNullOrEmpty
    }
}
