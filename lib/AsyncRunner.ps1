<#
.SYNOPSIS
    Async execution framework of the GUI: jobs in PowerShell runspaces.
.DESCRIPTION
    No controls here. The window gives two scriptblocks to Set-AsyncUi, one that
    writes a log line and one that shows the number of running jobs, and calls
    Update-AsyncJobs periodically from its own thread.
#>

# --- Job Tracker -------------------------------------------------------------

$script:AsyncJobs = [System.Collections.Generic.List[hashtable]]::new()
$script:AsyncJobId = 0

# Finished jobs whose session and runspace are being closed, and the runspaces that do it.
# Closing waits for a server that went silent, 21 to 42 s a job: never in the UI thread
$script:AsyncCleanups = [System.Collections.Generic.List[hashtable]]::new()
$script:AsyncCleaner = $null
# With so many of them no read and no action is started any more (Start-Request)
$script:AsyncCleanupLimit = 30

# How the window shows log lines and the number of running jobs (Set-AsyncUi)
$script:AsyncWriteLog = $null
$script:AsyncShowRunning = $null
$script:AsyncJobEnded = $null

# Last failure reported by Invoke-AsyncPoll
$script:AsyncPollerError = $null

function Set-AsyncUi {
    <#
    .SYNOPSIS
        Connect the job runner to a window. Both scriptblocks run in the thread
        that calls Start-AsyncJob and Update-AsyncJobs; without them nothing is shown.
    .PARAMETER WriteLog
        param([string]$Line): add a line to the job log.
    .PARAMETER ShowRunning
        param([int]$Count): show how many jobs run, 0 hides the indicator.
    .PARAMETER JobEnded
        param($Job, $Link): a job has ended, before its callback runs. Link is what it
        learned about the server (Get-ServerLink) or nothing.
    #>
    [CmdletBinding()]
    param([scriptblock]$WriteLog, [scriptblock]$ShowRunning, [scriptblock]$JobEnded)
    $script:AsyncWriteLog = $WriteLog
    $script:AsyncShowRunning = $ShowRunning
    $script:AsyncJobEnded = $JobEnded
}

function Write-AsyncLog {
    # One line of the job log. A window that cannot show it must not break the job.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('START', 'DONE', 'WARN', 'FAIL', 'ERROR', 'STALE')][string]$Level,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Text
    )
    if (-not $script:AsyncWriteLog) { return }
    try { $null = & $script:AsyncWriteLog ('[{0}] {1,-6} {2}' -f (Get-Date).ToString('HH:mm:ss'), $Level, $Text) } catch {}
}

# Detect Exchange snap-in name once for runspace initialization
$script:ExchangeSnapin = $null
try {
    $snap = Get-PSSnapin -Name Microsoft.Exchange.Management.PowerShell.SnapIn -Registered -ErrorAction SilentlyContinue
    if ($snap) { $script:ExchangeSnapin = $snap.Name }
} catch {}
if (-not $script:ExchangeSnapin) {
    try {
        $snap = Get-PSSnapin -Name Microsoft.Exchange.Management.PowerShell.E2010 -Registered -ErrorAction SilentlyContinue
        if ($snap) { $script:ExchangeSnapin = $snap.Name }
    } catch {}
}

# Implicit-remoting module exported by Connect-ExchangeRemote. Connect runs in its
# own async runspace, so the GUI passes the path here when Connect completes.
$script:ExchangeRemoteModule = $null

function Set-AsyncExchangeModule {
    [CmdletBinding()]
    param([string]$Path)
    $script:ExchangeRemoteModule = if ($Path) { $Path } else { $null }
}

function Get-AsyncExchangeModule {
    [CmdletBinding()]
    param()
    $script:ExchangeRemoteModule
}

# Values reach the init script as parameters, never spliced into its text: a path
# with any quote character (PowerShell also treats U+2018..U+201B as quotes) or
# a '$' cannot break out of a string literal.
$script:AsyncInitScriptText = @'
param([string]$ExchangeRetryLibRoot, [string]$ExchangeRetryWorkDir, [string]$ExchangeRetrySnapin, [string]$ExchangeRetryRemoteModule, [hashtable]$ExchangeRetryLink)
Set-Location -LiteralPath $ExchangeRetryWorkDir
foreach ($ExchangeRetryLib in 'Core.ps1', 'Diagnostics.ps1', 'Monitoring.ps1', 'Views.ps1', 'Follow.ps1') {
    . (Join-Path $ExchangeRetryLibRoot $ExchangeRetryLib)
}
if ($ExchangeRetrySnapin) {
    try { Add-PSSnapin -Name $ExchangeRetrySnapin -ErrorAction Stop }
    catch { Write-Error ("Exchange snap-in load failed ($ExchangeRetrySnapin): $_") }
}
elseif ($ExchangeRetryRemoteModule) {
    # Import the module file, not the folder: Import-Module -Name treats a folder
    # path as a wildcard pattern, so a TEMP path with [ ] would never resolve
    try {
        $ExchangeRetryModLeaf = Split-Path -Path $ExchangeRetryRemoteModule -Leaf
        $ExchangeRetryModFile = $null
        foreach ($ExchangeRetryExt in '.psd1', '.psm1') {
            $ExchangeRetryCandidate = Join-Path $ExchangeRetryRemoteModule ($ExchangeRetryModLeaf + $ExchangeRetryExt)
            if (Test-Path -LiteralPath $ExchangeRetryCandidate -PathType Leaf) { $ExchangeRetryModFile = $ExchangeRetryCandidate; break }
        }
        if (-not $ExchangeRetryModFile) { throw "no $ExchangeRetryModLeaf.psd1 or .psm1 in the folder" }
        $ExchangeRetryModule = Import-Module -Name $ExchangeRetryModFile -DisableNameChecking -PassThru -ErrorAction Stop
        if ($ExchangeRetryLink) { Add-ServerSessionCheck -Module $ExchangeRetryModule -Link $ExchangeRetryLink }
    }
    catch { Write-Error ("Exchange remoting module import failed ($ExchangeRetryRemoteModule): $_") }
}
'@

function New-AsyncInitScript {
    <#
    .SYNOPSIS
        Init script and its parameters for a job runspace: lib functions plus
        Exchange cmdlets, from the local snap-in on an Exchange server or from the
        implicit-remoting module when connected remotely. A failed snap-in load or
        module import is written to the error stream, never swallowed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ScriptRoot,
        [Parameter(Mandatory)][string]$WorkingDirectory,
        [string]$Snapin,
        [string]$RemoteModule,
        # Of Add-ServerSessionCheck
        [hashtable]$Link
    )

    [PSCustomObject]@{
        Script     = $script:AsyncInitScriptText
        Parameters = @{
            ExchangeRetryLibRoot      = $ScriptRoot
            ExchangeRetryWorkDir      = $WorkingDirectory
            ExchangeRetrySnapin       = $Snapin
            ExchangeRetryRemoteModule = $RemoteModule
            ExchangeRetryLink         = $Link
        }
    }
}

function Invoke-AsyncInitScript {
    <#
    .SYNOPSIS
        Run the init script in the job's PowerShell instance. Returns the error
        text when anything failed, otherwise $null; leaves the instance clean
        for the job script.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][powershell]$PowerShell,
        [Parameter(Mandatory)]$Init
    )

    [void]$PowerShell.AddScript($Init.Script)
    foreach ($key in $Init.Parameters.Keys) {
        [void]$PowerShell.AddParameter($key, $Init.Parameters[$key])
    }
    $failure = $null
    try {
        [void]$PowerShell.Invoke()
        if ($PowerShell.Streams.Error.Count -gt 0) {
            $failure = ($PowerShell.Streams.Error | ForEach-Object { $_.ToString() }) -join '; '
        }
    } catch {
        $failure = "$_"
    }
    $PowerShell.Commands.Clear()
    $PowerShell.Streams.Error.Clear()
    $failure
}

function Start-AsyncJob {
    <#
    .SYNOPSIS
        Run a scriptblock asynchronously in a runspace.
        Returns job hashtable with Id, Name, Status, StartTime.
        Update-AsyncJobs, called by the window's timer, runs the completion callbacks.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [hashtable]$Parameters = @{},
        [scriptblock]$OnComplete,
        [scriptblock]$OnError,
        # Values the callbacks need from the caller. Callbacks run later from the
        # poller timer, when the caller's local variables are gone, so they get
        # this hashtable as their second argument: param($result, $state)
        [hashtable]$State = @{},
        # param($state): text when the answer must not be shown any more, nothing
        # when it is still wanted. Asked right before the callback.
        [scriptblock]$StaleReason,
        # Runs instead of OnComplete and OnError for such an answer, same arguments
        [scriptblock]$OnStale,
        # A read that is repeated all the time (Follow): the job log has only its
        # failures, and it does not hold up the auto-refresh
        [switch]$Quiet
    )

    $script:AsyncJobId++
    $jobId = $script:AsyncJobId

    # Create runspace with imported modules
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'
    $runspace.ThreadOptions = 'ReuseThread'
    $runspace.Open()

    $link = [hashtable]::Synchronized(@{})
    $init = New-AsyncInitScript -Link $link -ScriptRoot $PSScriptRoot -WorkingDirectory $PWD.Path `
        -Snapin $script:ExchangeSnapin -RemoteModule $script:ExchangeRemoteModule

    $ps = [powershell]::Create()
    $ps.Runspace = $runspace

    $initFailure = Invoke-AsyncInitScript -PowerShell $ps -Init $init
    if ($initFailure) { Write-AsyncLog ERROR "#$jobId $Name runspace init: $initFailure" }

    # Now add the actual work
    [void]$ps.AddScript($ScriptBlock)
    foreach ($key in $Parameters.Keys) {
        [void]$ps.AddParameter($key, $Parameters[$key])
    }

    $asyncResult = $ps.BeginInvoke()

    $job = @{
        Id          = $jobId
        Name        = $Name
        Status      = 'Running'
        StartTime   = Get-Date
        EndTime     = $null
        Duration    = $null
        PowerShell  = $ps
        AsyncResult = $asyncResult
        Runspace    = $runspace
        Link        = $link
        OnComplete  = $OnComplete
        OnError     = $OnError
        State       = $State
        StaleReason = $StaleReason
        OnStale     = $OnStale
        Quiet       = [bool]$Quiet
        Result      = $null
        Error       = $null
        InitError   = $initFailure
        CallbackError = $null
    }

    $script:AsyncJobs.Add($job)

    if (-not $Quiet) { Write-AsyncLog START "#$jobId $Name" }
    Update-AsyncProgress

    return $job
}

$script:AsyncCleanupScript = @'
param($PowerShell, $Runspace, $Stop)
if ($Stop) { try { $PowerShell.EndStop($Stop) } catch {} }
# The remoting module opened a session in the runspace: closed only together with the
# runspace, it stays in memory for good (about 2 MB and 20 handles per job)
try {
    $PowerShell.Commands.Clear()
    [void]$PowerShell.AddScript('Get-PSSession | Remove-PSSession')
    [void]$PowerShell.Invoke()
} catch {}
try { $PowerShell.Dispose() } catch {}
try { $Runspace.Close() } catch {}
try { $Runspace.Dispose() } catch {}
'@

function Start-AsyncCleanup {
    <#
    .SYNOPSIS
        Close the session and the runspace of a job in the background. It goes on by
        itself, also when nobody calls Update-AsyncCleanup any more.
    .PARAMETER Stop
        Result of BeginStop when the job is cut off.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][powershell]$PowerShell, [Parameter(Mandatory)]$Runspace, $Stop)

    if (-not $script:AsyncCleaner) {
        $script:AsyncCleaner = [runspacefactory]::CreateRunspacePool(1, $script:AsyncCleanupLimit)
        $script:AsyncCleaner.Open()
    }
    $ps = [powershell]::Create()
    $ps.RunspacePool = $script:AsyncCleaner
    [void]$ps.AddScript($script:AsyncCleanupScript).AddArgument($PowerShell).AddArgument($Runspace).AddArgument($Stop)
    $script:AsyncCleanups.Add(@{ PowerShell = $ps; Handle = $ps.BeginInvoke() })
}

function Update-AsyncCleanup {
    # Drop the clean-ups that are done
    [CmdletBinding()]
    param()
    for ($i = $script:AsyncCleanups.Count - 1; $i -ge 0; $i--) {
        $c = $script:AsyncCleanups[$i]
        if (-not $c.Handle.IsCompleted) { continue }
        $script:AsyncCleanups.RemoveAt($i)
        try { [void]$c.PowerShell.EndInvoke($c.Handle) } catch {}
        $c.PowerShell.Dispose()
    }
}

function Get-AsyncCleanupCount {
    # Finished jobs that still close their session
    [CmdletBinding()]
    param()
    Update-AsyncCleanup
    $script:AsyncCleanups.Count
}

function Close-AsyncCleaner {
    # Close the runspaces of the clean-ups. With one still busy this would wait for it
    [CmdletBinding()]
    param()
    if (-not $script:AsyncCleaner -or (Get-AsyncCleanupCount) -gt 0) { return }
    $script:AsyncCleaner.Close()
    $script:AsyncCleaner.Dispose()
    $script:AsyncCleaner = $null
}

function Get-AwaitedJobCount {
    # Running jobs whose answer is still wanted. A dropped one, such as a cancelled
    # Connect waiting for its timeout, must not hold up the auto-refresh, nor a quiet one.
    [CmdletBinding()]
    param()
    @($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' -and -not $_.Quiet -and -not ($_.StaleReason -and "$(& $_.StaleReason $_.State)") }).Count
}

function Invoke-AsyncCallback {
    <#
    .SYNOPSIS
        Run a job callback as & $Callback $Argument $Job.State. An exception in
        the callback is kept on the job and written to the job log instead of
        being dropped: a silent failure here leaves stale data on screen.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Job,
        [Parameter(Mandatory)][scriptblock]$Callback,
        $Argument
    )

    $state = if ($Job.State) { $Job.State } else { @{} }
    try {
        & $Callback $Argument $state
    } catch {
        $Job.CallbackError = "$_ (line $($_.InvocationInfo.ScriptLineNumber))"
        Write-AsyncLog ERROR "#$($Job.Id) $($Job.Name) callback: $($Job.CallbackError)"
    }
}

function Complete-AsyncJob {
    # Hand the answer to its callback, unless it is stale: then only the job log
    # and OnStale hear of it
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Job,
        [scriptblock]$Callback,
        $Argument
    )

    if ($script:AsyncJobEnded) {
        try { $null = & $script:AsyncJobEnded $Job (Get-ServerLink -Link $Job.Link) }
        catch { Write-AsyncLog ERROR "#$($Job.Id) $($Job.Name) connection: $_" }
    }
    $reason = if ($Job.StaleReason) { "$(& $Job.StaleReason $Job.State)" }
    if ($reason) {
        Write-AsyncLog STALE "#$($Job.Id) $($Job.Name) not shown: $reason"
        $Callback = $Job.OnStale
    }
    if ($Callback) { Invoke-AsyncCallback -Job $Job -Callback $Callback -Argument $Argument }
}

function Update-AsyncJobs {
    <#
    .SYNOPSIS
        Called by the window's timer. Checks all running jobs, invokes callbacks on completion.
        Must be called from the UI thread.
        Order for a finished job: log line, number of running jobs, connection, callback. A
        callback may keep a dialog open, the indicator must not run meanwhile.
    #>
    [CmdletBinding()]
    param()

    for ($i = $script:AsyncJobs.Count - 1; $i -ge 0; $i--) {
        $job = $script:AsyncJobs[$i]
        if ($job.Status -ne 'Running') { continue }

        if ($job.AsyncResult.IsCompleted) {
            try {
                $result = $job.PowerShell.EndInvoke($job.AsyncResult)
                $errors = $job.PowerShell.Streams.Error

                $job.EndTime = Get-Date
                $job.Duration = ($job.EndTime - $job.StartTime)

                $resultCount = if ($null -ne $result) { @($result).Count } else { 0 }

                if ($errors.Count -gt 0 -and $resultCount -eq 0) {
                    $job.Status = 'Failed'
                    $job.Error = ($errors | ForEach-Object { $_.ToString() }) -join '; '
                    if ($job.InitError) { $job.Error = "$($job.InitError); $($job.Error)" }

                    Write-AsyncLog FAIL "#$($job.Id) $($job.Name) ($([math]::Round($job.Duration.TotalSeconds, 1))s) $($job.Error)"
                    Update-AsyncProgress

                    Complete-AsyncJob -Job $job -Callback $job.OnError -Argument $job.Error
                } else {
                    # Non-terminating errors with a usable result: complete, but surface a warning
                    $job.Status = 'Completed'
                    $job.Result = $result

                    if ($job.InitError) { Write-AsyncLog WARN "#$($job.Id) $($job.Name) finished despite runspace init error: $($job.InitError)" }
                    if ($errors.Count -gt 0) { Write-AsyncLog WARN "#$($job.Id) $($job.Name): $($errors[0])" }
                    if (-not $job.Quiet) { Write-AsyncLog DONE "#$($job.Id) $($job.Name) ($([math]::Round($job.Duration.TotalSeconds, 1))s)" }
                    Update-AsyncProgress

                    Complete-AsyncJob -Job $job -Callback $job.OnComplete -Argument $result
                }
            }
            catch {
                $job.Status = 'Failed'
                # A job that threw arrives wrapped as 'Exception calling "EndInvoke"...':
                # on a tab that text pushed the reason out of sight
                $ex = $_.Exception
                if ($ex -is [System.Management.Automation.MethodInvocationException] -and $ex.InnerException) { $ex = $ex.InnerException }
                $job.Error = $ex.Message
                if ($job.InitError) { $job.Error = "$($job.InitError); $($job.Error)" }
                $job.EndTime = Get-Date
                $job.Duration = ($job.EndTime - $job.StartTime)

                Write-AsyncLog ERROR "#$($job.Id) $($job.Name): $($job.Error)"
                Update-AsyncProgress

                Complete-AsyncJob -Job $job -Callback $job.OnError -Argument $job.Error
            }
            finally {
                # Release the references, so completed jobs do not hold memory
                try { Start-AsyncCleanup -PowerShell $job.PowerShell -Runspace $job.Runspace }
                catch { Write-AsyncLog WARN "#$($job.Id) $($job.Name): its session was not closed: $_" }
                $job.PowerShell  = $null
                $job.Runspace    = $null
                $job.Link        = $null
                $job.AsyncResult = $null
                $job.Result      = $null
            }

            Clear-CompletedJobs
        }
    }
    Update-AsyncCleanup
}

function Invoke-AsyncPoll {
    # Update-AsyncJobs for a periodic caller: a failure is written to the job log,
    # once per different error, and the polling goes on
    [CmdletBinding()]
    param()
    try { Update-AsyncJobs }
    catch {
        if ("$_" -ne $script:AsyncPollerError) {
            $script:AsyncPollerError = "$_"
            Write-AsyncLog ERROR "job polling: $_"
        }
    }
}

function Update-AsyncProgress {
    # Tell the window how many jobs run now
    if (-not $script:AsyncShowRunning) { return }
    try { $null = & $script:AsyncShowRunning (Get-RunningJobCount) } catch {}
}

function Get-RunningJobCount {
    # @(): a job is a hashtable, .Count of a single one is its number of keys (B8)
    return @($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' }).Count
}

function Clear-CompletedJobs {
    <#
    .SYNOPSIS
        Remove completed/failed jobs from the tracker (keep last 50).
    #>
    $completed = @($script:AsyncJobs | Where-Object { $_.Status -ne 'Running' })
    if ($completed.Count -gt 50) {
        $toRemove = $completed | Select-Object -First ($completed.Count - 50)
        foreach ($j in $toRemove) { $script:AsyncJobs.Remove($j) }
    }
}
