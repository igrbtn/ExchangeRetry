# Job runner without controls and its WinForms side (T-38, step 3 of docs/gui-wpf.md)

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -ne 'Core' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1')
    $script:ExchangeSnapin = $null

    function script:Wait-AllJobs {
        $deadline = (Get-Date).AddSeconds(60)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $deadline) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
    }
}

Describe 'The job runner knows no controls' {
    It 'the core has no control, no color and no -Form' {
        $code = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1'))
        $code | Should -Not -Match 'System\.(Windows|Drawing)'
        $code | Should -Not -Match 'JobConsole|ProgressBar|\$Form'
    }

    It 'the window passes no -Form and writes to the job log only through Write-AsyncLog' {
        $gui = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'ExchangeRetry.WinForms.ps1'))
        $gui | Should -Not -Match ' -Form '
        $gui | Should -Not -Match 'JobConsole\.'
    }
}

Describe 'Order of events' {
    BeforeEach {
        $script:AsyncJobs.Clear()
        $script:Events = [System.Collections.Generic.List[string]]::new()
        Set-AsyncUi -WriteLog { param([string]$Line) $script:Events.Add(($Line -replace '^\[\d\d:\d\d:\d\d\] ', '' -replace '#\d+', '#' -replace '\([\d.,]+s\)', '(s)')) } `
            -ShowRunning { param([int]$Count) $script:Events.Add("running $Count") }
    }
    AfterEach { Set-AsyncUi }

    It 'the indicator is on right after the start, before the job is polled (B9)' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { Start-Sleep -Milliseconds 200; 1 }
        $script:Events | Should -Be @('START  # A', 'running 1')
        Wait-AllJobs
    }

    It 'a finished job: log line, indicator, callback' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { 'x' } -OnComplete { param($r) $script:Events.Add("callback $r") }
        Wait-AllJobs
        $script:Events | Should -Be @('START  # A', 'running 1', 'DONE   # A (s)', 'running 0', 'callback x')
    }

    It 'a job that threw: ERROR, indicator, OnError' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { throw 'boom' } -OnError { param($e) $script:Events.Add("error $e") }
        Wait-AllJobs
        $script:Events.Count | Should -Be 5
        $script:Events[2] | Should -Match '^ERROR  # A: boom$'
        @($script:Events[3], $script:Events[4]) | Should -Be @('running 0', 'error boom')
    }

    It 'a job with only a written error: FAIL, indicator, OnError' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { Write-Error 'no answer' } -OnError { param($e) $script:Events.Add("error $e") }
        Wait-AllJobs
        $script:Events | Should -Be @('START  # A', 'running 1', 'FAIL   # A (s) no answer', 'running 0', 'error no answer')
    }

    It 'a result with a written error: WARN before DONE' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { Write-Error 'one file'; 'x' }
        Wait-AllJobs
        $script:Events | Should -Be @('START  # A', 'running 1', 'WARN   # A: one file', 'DONE   # A (s)', 'running 0')
    }

    It 'a job started from a callback keeps the indicator on' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { 'x' } -OnComplete { $null = Start-AsyncJob -Name 'B' -ScriptBlock { 'y' } }
        Wait-AllJobs
        @($script:Events | Where-Object { $_ -like 'running*' }) | Should -Be @('running 1', 'running 0', 'running 1', 'running 0')
        $script:Events[-1] | Should -Be 'running 0'
    }

    It 'counts every running job' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { Start-Sleep -Milliseconds 300 }
        $null = Start-AsyncJob -Name 'B' -ScriptBlock { Start-Sleep -Milliseconds 300 }
        @($script:Events | Where-Object { $_ -like 'running*' }) | Should -Be @('running 1', 'running 2')
        Wait-AllJobs
        $script:Events | Should -Contain 'running 0'
    }

    It 'a callback that fails is written to the log' {
        $job = Start-AsyncJob -Name 'A' -ScriptBlock { 'x' } -OnComplete { throw 'bad view' }
        Wait-AllJobs
        $job.CallbackError | Should -Match 'bad view'
        $script:Events[-1] | Should -Match '^ERROR  # A callback: bad view'
    }

    It 'what the window returns does not mix into the job' {
        Set-AsyncUi -WriteLog { 1 } -ShowRunning { 2 }
        $job = Start-AsyncJob -Name 'Quiet' -ScriptBlock { 'x' }
        @($job).Count | Should -Be 1
        $job | Should -BeOfType [hashtable]
        for ($t = 0; $t -lt 100 -and (Get-RunningJobCount) -gt 0; $t++) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
        Get-RunningJobCount | Should -Be 0
    }

    It 'a window that fails to show the log or the indicator does not stop the job' {
        Set-AsyncUi -WriteLog { throw 'no console' } -ShowRunning { throw 'no bar' }
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { 'x' } -OnComplete { param($r) $script:Events.Add("callback $r") }
        Wait-AllJobs
        $script:Events | Should -Be @('callback x')
    }

    It 'the session a job opened is removed before its runspace goes, a disconnected one is left, also after <Case>' -TestCases @(
        @{ Case = 'an answer'; End = { 1 }; Want = 'callback 1' }, @{ Case = 'a failure'; End = { throw 'boom' }; Want = 'error boom' }
    ) {
        $seen = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        $null = Start-AsyncJob -Name 'A' -Parameters @{ Seen = $seen; End = "$End" } -ScriptBlock {
            param($Seen, $End)
            $global:Seen = $Seen
            function global:Get-PSSession { [PSCustomObject]@{ Name = 'session 1'; State = 'Opened' }; [PSCustomObject]@{ Name = 'session 2'; State = 'Disconnected' } }
            function global:Remove-PSSession { process { [void]$global:Seen.Add("removed $($_.Name)") } }
            & ([scriptblock]::Create($End))
        } -OnComplete { param($r) $script:Events.Add("callback $r") } -OnError { param($e) $script:Events.Add("error $e") }
        Wait-AllJobs
        $seen | Should -Be 'removed session 1'
        $script:Events[-1] | Should -Be $Want
    }

    It 'a job runspace has the view functions' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { Get-RowLevel -Kind Queue -Value 'Retry' } -OnComplete { param($r) $script:Events.Add("level $r") }
        Wait-AllJobs
        $script:Events[-1] | Should -Be 'level Error'
    }
}

Describe 'WinForms side' {
    It 'event handlers read no local variable of the function that added them (B5)' {
        $file = Join-Path $script:RepoRoot 'lib/AsyncRunnerWinForms.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
        $blocks = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true))
        $blocks.Count | Should -BeGreaterThan 4
        $bad = foreach ($b in $blocks) {
            $own = @($b.ScriptBlock.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] }, $true) | ForEach-Object { $_.Name.VariablePath.UserPath })
            foreach ($v in $b.ScriptBlock.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                $vp = $v.VariablePath
                if ($vp.IsScript -or $vp.UserPath -in $own -or $vp.UserPath -in '_', 'true', 'false', 'null') { continue }
                "line $($v.Extent.StartLineNumber): `$$($vp.UserPath)"
            }
        }
        $bad | Should -BeNullOrEmpty
    }

    Context 'the panel itself' -Skip:(-not $script:OnWindows) {
        BeforeAll {
            Add-Type -AssemblyName System.Windows.Forms, System.Drawing
            . (Join-Path $script:RepoRoot 'lib/AsyncRunnerWinForms.ps1')
            $script:TestForm = New-Object System.Windows.Forms.Form
            $script:TestForm.ClientSize = New-Object System.Drawing.Size(1200, 600)
            $script:TestForm.Controls.Add((New-JobConsolePanel -Height 130))
            $script:TestForm.PerformLayout()
        }
        AfterAll {
            Set-AsyncUi
            if ($script:TestForm) { $script:TestForm.Dispose() }
        }

        It 'the Jobs and Clear buttons are inside the window' {
            foreach ($b in @($script:JobTopBar.Controls | Where-Object { $_ -is [System.Windows.Forms.Button] })) {
                $b.Right | Should -BeLessOrEqual $script:JobTopBar.ClientSize.Width -Because $b.Text
                $b.Left | Should -BeGreaterThan 300 -Because $b.Text
            }
        }

        It 'Jobs collapses the panel and opens it again (B5)' {
            $click = [System.Windows.Forms.Button].GetMethod('OnClick', [System.Reflection.BindingFlags]'Instance, NonPublic')
            $script:JobPanel.Height | Should -Be 130
            $click.Invoke($script:JobToggleButton, @([System.EventArgs]::Empty))
            $script:JobPanel.Height | Should -Be 28
            $script:JobToggleButton.Text | Should -Be 'Jobs +'
            $click.Invoke($script:JobToggleButton, @([System.EventArgs]::Empty))
            $script:JobPanel.Height | Should -Be 130
            $script:JobToggleButton.Text | Should -Be 'Jobs'
        }

        It 'shows log lines and the number of jobs' {
            Write-AsyncLog WARN 'a line'
            $script:JobConsole.Text | Should -Match '\] WARN   a line\r\n$'
            Show-RunningJobs -Count 2
            $script:JobCountLabel.Text | Should -Be 'Running: 2 job(s)'
            "$($script:ProgressBar.Style)" | Should -Be 'Marquee'
            Show-RunningJobs -Count 0
            $script:JobCountLabel.Text | Should -Be ''
        }
    }
}
