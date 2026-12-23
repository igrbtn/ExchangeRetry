# A source that failed is named, never taken for one without data (T-38, step 2 of
# docs/gui-wpf.md). What a tab shows then is tested with the tab.

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Diagnostics.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    . (Join-Path $script:RepoRoot 'lib/Views.ps1')
    . (Join-Path $script:RepoRoot 'lib/Requests.ps1')

    $script:NewLogDir = {
        param([string[]]$Good, [string[]]$Bad)
        $dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        foreach ($f in @($Good) + @($Bad) | Where-Object { $_ }) {
            Set-Content -Path (Join-Path $dir $f) -Value '#Fields: date-time,session,event', "2026-12-22T10:00:00Z,$f,needle"
        }
        $dir
    }
}

Describe 'Log files that cannot be read' {
    BeforeAll {
        Mock Read-LogLines { throw [System.IO.IOException]::new('used by another process') } -ParameterFilter { (Split-Path $Path -Leaf) -like 'bad*' }
    }

    It '<Name>: rows of the others, the file by name, nothing in the error stream' -TestCases @(
        @{ Name = 'Parse-SmtpProtocolLog'; More = @{} }
        @{ Name = 'Parse-ConnectivityLog'; More = @{} }
        @{ Name = 'Search-TransportLogs'; More = @{ Pattern = 'needle' } }
    ) {
        $dir = & $script:NewLogDir @('good.LOG') @('bad.LOG')
        $unread = New-Object System.Collections.ArrayList
        $rows = @(& $Name -LogPath $dir -Unread $unread @More -ErrorAction Stop)
        $rows.Count | Should -Be 1
        $unread.Count | Should -Be 1
        $unread[0].File | Should -Be 'bad.LOG'
        $unread[0].Reason | Should -Be 'used by another process'
    }

    It 'the <Job> job fails when its command is not there, instead of returning no rows' -TestCases @(@{ Job = 'ProtocolLog'; More = @{ LogPath = 'x' } }, @{ Job = 'LogSearch'; More = @{ LogPath = 'x'; Pattern = 'y' } }, @{ Job = 'ConnectivityLog'; More = @{ LogPath = 'x' } }) {
        $ps = [powershell]::Create()
        try {
            $null = $ps.AddScript((& "New-${Job}Request" @More).ScriptBlock.ToString()).AddParameter('LogPath', 'x')
            { $ps.Invoke() } | Should -Throw '*is not recognized*'
        } finally { $ps.Dispose() }
    }

    It 'a file in a subfolder is named with its folder' {
        $dir = & $script:NewLogDir @('good.LOG') @()
        $null = New-Item -ItemType Directory -Path (Join-Path $dir 'EX2')
        Set-Content -Path (Join-Path (Join-Path $dir 'EX2') 'bad.LOG') -Value 'x'
        $unread = New-Object System.Collections.ArrayList
        $null = Search-TransportLogs -LogPath $dir -Pattern 'needle' -Unread $unread
        $unread[0].File | Should -Be (Join-Path 'EX2' 'bad.LOG')
    }

    It '<Name>: no readable file at all is a failure, not an empty table' -TestCases @(
        @{ Name = 'Parse-SmtpProtocolLog'; More = @{} }
        @{ Name = 'Parse-ConnectivityLog'; More = @{} }
        @{ Name = 'Search-TransportLogs'; More = @{ Pattern = 'needle' } }
    ) {
        $dir = & $script:NewLogDir @() @('bad1.LOG', 'bad2.LOG')
        { & $Name -LogPath $dir -Unread (New-Object System.Collections.ArrayList) @More } | Should -Throw '*none of the 2 log file(s)*used by another process*'
    }

    It 'without -Unread the error stream names the file, as before (CLI)' {
        $dir = & $script:NewLogDir @('good.LOG') @('bad.LOG')
        $rows = @(Search-TransportLogs -LogPath $dir -Pattern 'needle' -ErrorAction SilentlyContinue -ErrorVariable e)
        $rows.Count | Should -Be 1
        "$e" | Should -Match 'Cannot read .*bad\.LOG'
    }

    It 'the counter and the text' {
        $v = Get-LogReadView -Count 7
        $v.Short, $v.Text, $v.Level | Should -Be @('7 entries', '', '')
        $files = 1..7 | ForEach-Object { [PSCustomObject]@{ File = "$_.LOG"; Reason = "r$_" } }
        $v = Get-LogReadView -Count 7 -Shown 0 -Unread $files
        $v.Short | Should -Be '0 / 7 entries, INCOMPLETE'
        $v.Text | Should -Be 'INCOMPLETE, 7 log file(s) not read: 1.LOG, 2.LOG, 3.LOG, 4.LOG, 5.LOG and 2 more. First reason: r1'
        $v.Level | Should -Be 'Error'
    }
}

Describe 'Get-ReadFailureView' {
    It 'names the time and the reason' {
        $at = [datetime]'2026-12-22T10:20:30'
        $v = Get-ReadFailureView -Label 'LOAD FAILED' -At $at -Reason 'Log path not found: "C:\x"'
        $v.Short | Should -Be 'LOAD FAILED at 10:20:30'
        $v.Text | Should -Be 'LOAD FAILED at 10:20:30: Log path not found: "C:\x"'
    }
}

Describe 'Cross-Server Trace with a server that did not answer' {
    BeforeAll {
        function script:Get-MessageTrackingLog {
            [CmdletBinding()] param($MessageId, $Server, $ResultSize, $Start, $End)
            if ($Server -like 'BAD*') { throw 'RPC server is unavailable' }
            [PSCustomObject]@{ Timestamp = [datetime]'2026-12-22'; EventId = 'RECEIVE'; Source = 'SMTP'; ServerHostname = $Server; MessageId = $MessageId; MessageSubject = 'Invoice' }
        }
    }

    It 'keeps the Subject column and names the server' {
        $rows = @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'BAD1', 'EX2')
        $rows[0].Subject | Should -Be 'Invoice'
        (ConvertTo-DataTable -Data $rows).Columns['Subject'] | Should -Not -BeNullOrEmpty
        $v = Get-CrossTraceView -Rows $rows
        @($v.Events).Count | Should -Be 1
        $v.Text | Should -Be '1 events | INCOMPLETE, not read: BAD1. BAD1: RPC server is unavailable'
        $v.Level | Should -Be 'Error'
    }

    It 'the failure row has the columns of an event' {
        $event, $failure = @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'BAD1', 'EX2')
        foreach ($p in $event.PSObject.Properties.Name) { $failure.PSObject.Properties[$p] | Should -Not -BeNullOrEmpty -Because $p }
    }

    It 'nobody answered, and a server list that was not read' {
        $v = Get-CrossTraceView -Rows @(Trace-CrossServerMessage -MessageId '<a>' -Servers 'BAD1', 'BAD2')
        $v.Text | Should -Match '^0 events \| INCOMPLETE, not read: BAD1, BAD2\. BAD1: RPC'
        (Get-CrossTraceView -Rows @() -ScopeError 'denied').Text | Should -Be '0 events | INCOMPLETE, not read: server list. server list: denied'
        (Get-CrossTraceView -Rows @()).Level | Should -Be ''
    }
}

Describe 'Alerts that could not be evaluated' {
    It 'throw instead of returning an empty list' {
        Mock Get-DeliveryRate { throw 'bad figures' }
        { Test-TransportAlerts -DeliveryStats @{} } | Should -Throw '*Alerts not evaluated*bad figures*'
    }
}
