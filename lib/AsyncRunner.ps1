<#
.SYNOPSIS
    Async execution framework for WinForms GUI.
    Uses PowerShell runspaces with form timer polling for thread-safe UI updates.
#>

# --- Job Tracker -------------------------------------------------------------

$script:AsyncJobs = [System.Collections.Generic.List[hashtable]]::new()
$script:AsyncJobId = 0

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
param([string]$ExchangeRetryLibRoot, [string]$ExchangeRetryWorkDir, [string]$ExchangeRetrySnapin, [string]$ExchangeRetryRemoteModule)
Set-Location -LiteralPath $ExchangeRetryWorkDir
foreach ($ExchangeRetryLib in 'Core.ps1', 'Diagnostics.ps1', 'Monitoring.ps1', 'Views.ps1') {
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
        Import-Module -Name $ExchangeRetryModFile -DisableNameChecking -ErrorAction Stop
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
        [string]$RemoteModule
    )

    [PSCustomObject]@{
        Script     = $script:AsyncInitScriptText
        Parameters = @{
            ExchangeRetryLibRoot      = $ScriptRoot
            ExchangeRetryWorkDir      = $WorkingDirectory
            ExchangeRetrySnapin       = $Snapin
            ExchangeRetryRemoteModule = $RemoteModule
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
        The polling timer (Start-AsyncPoller) handles completion callbacks.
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
        # Untyped: the WinForms type does not resolve where tests run without it
        $Form
    )

    $script:AsyncJobId++
    $jobId = $script:AsyncJobId

    # Create runspace with imported modules
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'
    $runspace.ThreadOptions = 'ReuseThread'
    $runspace.Open()

    $init = New-AsyncInitScript -ScriptRoot $PSScriptRoot -WorkingDirectory $PWD.Path `
        -Snapin $script:ExchangeSnapin -RemoteModule $script:ExchangeRemoteModule

    $ps = [powershell]::Create()
    $ps.Runspace = $runspace

    $initFailure = Invoke-AsyncInitScript -PowerShell $ps -Init $init
    if ($initFailure -and $script:JobConsole) {
        $tsInit = (Get-Date).ToString('HH:mm:ss')
        $script:JobConsole.AppendText("[$tsInit] ERROR  #$jobId $Name runspace init: $initFailure`r`n")
    }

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
        OnComplete  = $OnComplete
        OnError     = $OnError
        State       = $State
        Form        = $Form
        Result      = $null
        Error       = $null
        InitError   = $initFailure
        CallbackError = $null
    }

    $script:AsyncJobs.Add($job)

    # Log to job console. Start-AsyncJob always runs on the UI thread, so append
    # directly: marshaling a PS scriptblock through Control.Invoke can execute it
    # on a thread foreign to its runspace
    if ($script:JobConsole) {
        $ts = (Get-Date).ToString('HH:mm:ss')
        $script:JobConsole.AppendText("[$ts] START  #$jobId $Name`r`n")
        $script:JobConsole.ScrollToCaret()
    }

    return $job
}

function Invoke-AsyncCallback {
    <#
    .SYNOPSIS
        Run a job callback as & $Callback $Argument $Job.State. An exception in
        the callback is kept on the job and written to the job console instead of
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
        if ($script:JobConsole) {
            $ts = (Get-Date).ToString('HH:mm:ss')
            $script:JobConsole.AppendText("[$ts] ERROR  #$($Job.Id) $($Job.Name) callback: $($Job.CallbackError)`r`n")
            $script:JobConsole.ScrollToCaret()
        }
    }
}

function Update-AsyncJobs {
    <#
    .SYNOPSIS
        Called by form timer. Checks all running jobs, invokes callbacks on completion.
        Must be called from UI thread.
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

                    # Log
                    $ts = (Get-Date).ToString('HH:mm:ss')
                    $dur = [math]::Round($job.Duration.TotalSeconds, 1)
                    if ($script:JobConsole) {
                        $script:JobConsole.AppendText("[$ts] FAIL   #$($job.Id) $($job.Name) (${dur}s) $($job.Error)`r`n")
                        $script:JobConsole.ScrollToCaret()
                    }

                    if ($job.OnError) { Invoke-AsyncCallback -Job $job -Callback $job.OnError -Argument $job.Error }
                } else {
                    # Non-terminating errors with a usable result: complete, but surface a warning
                    $job.Status = 'Completed'
                    $job.Result = $result

                    # Log
                    $ts = (Get-Date).ToString('HH:mm:ss')
                    $dur = [math]::Round($job.Duration.TotalSeconds, 1)
                    if ($script:JobConsole) {
                        if ($job.InitError) {
                            $script:JobConsole.AppendText("[$ts] WARN   #$($job.Id) $($job.Name) finished despite runspace init error: $($job.InitError)`r`n")
                        }
                        if ($errors.Count -gt 0) {
                            $script:JobConsole.AppendText("[$ts] WARN   #$($job.Id) $($job.Name): $($errors[0])`r`n")
                        }
                        $script:JobConsole.AppendText("[$ts] DONE   #$($job.Id) $($job.Name) (${dur}s)`r`n")
                        $script:JobConsole.ScrollToCaret()
                    }

                    if ($job.OnComplete) { Invoke-AsyncCallback -Job $job -Callback $job.OnComplete -Argument $result }
                }
            }
            catch {
                $job.Status = 'Failed'
                $job.Error = $_.ToString()
                if ($job.InitError) { $job.Error = "$($job.InitError); $($job.Error)" }
                $job.EndTime = Get-Date
                $job.Duration = ($job.EndTime - $job.StartTime)

                $ts = (Get-Date).ToString('HH:mm:ss')
                if ($script:JobConsole) {
                    $script:JobConsole.AppendText("[$ts] ERROR  #$($job.Id) $($job.Name): $($job.Error)`r`n")
                    $script:JobConsole.ScrollToCaret()
                }

                if ($job.OnError) { Invoke-AsyncCallback -Job $job -Callback $job.OnError -Argument $job.Error }
            }
            finally {
                # Cleanup runspace and release references so completed jobs do not hold memory
                try {
                    $job.PowerShell.Dispose()
                    $job.Runspace.Close()
                    $job.Runspace.Dispose()
                } catch {}
                $job.PowerShell  = $null
                $job.Runspace    = $null
                $job.AsyncResult = $null
                $job.Result      = $null
            }

            # Update progress bar
            Update-AsyncProgress
            Clear-CompletedJobs
        }
    }
}

function Update-AsyncProgress {
    <#
    .SYNOPSIS
        Update the progress bar based on running jobs count.
    #>
    $running = Get-RunningJobCount
    if ($script:ProgressBar) {
        if ($running -gt 0) {
            $script:ProgressBar.Style = 'Marquee'
            $script:ProgressBar.MarqueeAnimationSpeed = 30
            $script:ProgressBar.Visible = $true
        } else {
            $script:ProgressBar.Style = 'Continuous'
            $script:ProgressBar.Value = 0
            $script:ProgressBar.Visible = $false
        }
    }
    if ($script:JobCountLabel) {
        if ($running -gt 0) {
            $script:JobCountLabel.Text = "Running: $running job(s)"
            $script:JobCountLabel.ForeColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
        } else {
            $script:JobCountLabel.Text = ''
        }
    }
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

# --- GUI Components for Job Console ------------------------------------------

function New-JobConsolePanel {
    <#
    .SYNOPSIS
        Creates the bottom panel with progress bar, job count, and collapsible job console.
        Returns the panel. Sets script-scope variables for components.
    #>
    [CmdletBinding()]
    param([int]$Height = 120)

    $panel = New-Object System.Windows.Forms.Panel
    $panel.Dock = 'Bottom'
    $panel.Height = $Height

    # Top bar: progress + job count + toggle
    $topBar = New-Object System.Windows.Forms.Panel
    $topBar.Dock = 'Top'
    $topBar.Height = 28
    $topBar.BackColor = [System.Drawing.Color]::FromArgb(235, 235, 240)

    $script:ProgressBar = New-Object System.Windows.Forms.ProgressBar
    $script:ProgressBar.Location = New-Object System.Drawing.Point(5, 4)
    $script:ProgressBar.Size = New-Object System.Drawing.Size(200, 20)
    $script:ProgressBar.Style = 'Continuous'
    $script:ProgressBar.Visible = $false

    $script:JobCountLabel = New-Object System.Windows.Forms.Label
    $script:JobCountLabel.Location = New-Object System.Drawing.Point(215, 6)
    $script:JobCountLabel.AutoSize = $true
    $script:JobCountLabel.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $script:JobCountLabel.Text = ''

    $btnToggle = New-Object System.Windows.Forms.Button
    $btnToggle.Text = 'Jobs'
    $btnToggle.FlatStyle = 'Flat'
    $btnToggle.Size = New-Object System.Drawing.Size(60, 22)
    $btnToggle.Location = New-Object System.Drawing.Point(500, 3)
    $btnToggle.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $btnToggle.Anchor = 'Top, Right'

    $btnClear = New-Object System.Windows.Forms.Button
    $btnClear.Text = 'Clear'
    $btnClear.FlatStyle = 'Flat'
    $btnClear.Size = New-Object System.Drawing.Size(50, 22)
    $btnClear.Location = New-Object System.Drawing.Point(565, 3)
    $btnClear.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $btnClear.Anchor = 'Top, Right'

    $topBar.Controls.AddRange(@($script:ProgressBar, $script:JobCountLabel, $btnToggle, $btnClear))

    # Job console textbox
    $script:JobConsole = New-Object System.Windows.Forms.TextBox
    $script:JobConsole.Dock = 'Fill'
    $script:JobConsole.Multiline = $true
    $script:JobConsole.ScrollBars = 'Vertical'
    $script:JobConsole.ReadOnly = $true
    $script:JobConsole.WordWrap = $false
    $script:JobConsole.Font = New-Object System.Drawing.Font('Consolas', 8.5)
    $script:JobConsole.BackColor = [System.Drawing.Color]::FromArgb(20, 20, 30)
    $script:JobConsole.ForeColor = [System.Drawing.Color]::FromArgb(180, 200, 180)

    $panel.Controls.Add($script:JobConsole)
    $panel.Controls.Add($topBar)

    # Toggle collapse
    $script:JobConsoleExpanded = $true
    $btnToggle.Add_Click({
        if ($script:JobConsoleExpanded) {
            $panel.Height = 28
            $script:JobConsoleExpanded = $false
            $btnToggle.Text = 'Jobs +'
        } else {
            $panel.Height = $Height
            $script:JobConsoleExpanded = $true
            $btnToggle.Text = 'Jobs'
        }
    })

    $btnClear.Add_Click({
        $script:JobConsole.Text = ''
        Clear-CompletedJobs
    })

    return $panel
}

# --- Async Poller Timer ------------------------------------------------------

function New-AsyncPollerTimer {
    <#
    .SYNOPSIS
        Creates a WinForms timer that polls async jobs every 200ms.
    #>
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 200
    $timer.Add_Tick({ Update-AsyncJobs })
    $timer.Start()
    return $timer
}
