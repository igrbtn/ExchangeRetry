# Job runner without controls (T-38, step 3 of docs/gui-wpf.md)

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

    It 'the sessions a job opened are removed before its runspace goes, also a disconnected one, after <Case>' -TestCases @(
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
        # In the background, so the wait of a silent server is no matter there
        for ($t = 0; $t -lt 100 -and (Get-AsyncCleanupCount) -gt 0; $t++) { Start-Sleep -Milliseconds 50 }
        $seen | Should -Be 'removed session 1', 'removed session 2'
        $script:Events[-1] | Should -Be $Want
    }

    It 'a job runspace has the view functions' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock { Get-RowLevel -Kind Queue -Value 'Retry' } -OnComplete { param($r) $script:Events.Add("level $r") }
        Wait-AllJobs
        $script:Events[-1] | Should -Be 'level Error'
    }
}
