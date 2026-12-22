<#
.SYNOPSIS
    WinForms side of AsyncRunner.ps1: job panel, progress indicator, poller timer.
.DESCRIPTION
    Goes away together with the WinForms window (docs/gui-wpf.md, step 15).
    Event handlers run after the function that added them has returned, so they
    read only $script: variables: a local one would be empty there (B5).
.NOTES
    Version: 0.7.12
#>

function Set-JobConsoleExpanded {
    # Full panel, or only its top bar with the indicator and the buttons
    param([bool]$Expanded)
    $script:JobConsoleExpanded = $Expanded
    $script:JobPanel.Height = if ($Expanded) { $script:JobPanelHeight } else { $script:JobTopBar.Height }
    $script:JobToggleButton.Text = if ($Expanded) { 'Jobs' } else { 'Jobs +' }
}

function New-JobConsolePanel {
    <#
    .SYNOPSIS
        Creates the bottom panel with progress bar, job count, and collapsible job
        console, and connects the job runner to it. Returns the panel.
    #>
    [CmdletBinding()]
    param([int]$Height = 120)

    $script:JobPanelHeight = $Height
    $script:JobPanel = New-Object System.Windows.Forms.Panel
    $script:JobPanel.Dock = 'Bottom'
    $script:JobPanel.Height = $Height

    # Top bar: progress + job count + toggle. The width is set before the buttons are
    # added: they keep the distance to the right edge they have at that moment, and
    # with the default width of 200 they ended up outside the window
    $script:JobTopBar = New-Object System.Windows.Forms.Panel
    $script:JobTopBar.Dock = 'Top'
    $script:JobTopBar.Size = New-Object System.Drawing.Size(625, 28)
    $script:JobTopBar.BackColor = [System.Drawing.Color]::FromArgb(235, 235, 240)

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

    $script:JobToggleButton = New-Object System.Windows.Forms.Button
    $script:JobToggleButton.Text = 'Jobs'
    $script:JobToggleButton.FlatStyle = 'Flat'
    $script:JobToggleButton.Size = New-Object System.Drawing.Size(60, 22)
    $script:JobToggleButton.Location = New-Object System.Drawing.Point(500, 3)
    $script:JobToggleButton.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $script:JobToggleButton.Anchor = 'Top, Right'

    $btnClear = New-Object System.Windows.Forms.Button
    $btnClear.Text = 'Clear'
    $btnClear.FlatStyle = 'Flat'
    $btnClear.Size = New-Object System.Drawing.Size(50, 22)
    $btnClear.Location = New-Object System.Drawing.Point(565, 3)
    $btnClear.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $btnClear.Anchor = 'Top, Right'

    $script:JobTopBar.Controls.AddRange(@($script:ProgressBar, $script:JobCountLabel, $script:JobToggleButton, $btnClear))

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

    $script:JobPanel.Controls.Add($script:JobConsole)
    $script:JobPanel.Controls.Add($script:JobTopBar)

    $script:JobConsoleExpanded = $true
    $script:JobToggleButton.Add_Click({ Set-JobConsoleExpanded -Expanded (-not $script:JobConsoleExpanded) })
    $btnClear.Add_Click({
        $script:JobConsole.Text = ''
        Clear-CompletedJobs
    })

    Set-AsyncUi -WriteLog {
        param([string]$Line)
        $script:JobConsole.AppendText("$Line`r`n")
        $script:JobConsole.ScrollToCaret()
    } -ShowRunning {
        param([int]$Count)
        Show-RunningJobs -Count $Count
    }

    return $script:JobPanel
}

function Show-RunningJobs {
    # Moving progress bar and the number of jobs while any job runs
    param([int]$Count)
    if ($Count -gt 0) {
        $script:ProgressBar.Style = 'Marquee'
        $script:ProgressBar.MarqueeAnimationSpeed = 30
        $script:ProgressBar.Visible = $true
        $script:JobCountLabel.Text = "Running: $Count job(s)"
        $script:JobCountLabel.ForeColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
    } else {
        $script:ProgressBar.Style = 'Continuous'
        $script:ProgressBar.Value = 0
        $script:ProgressBar.Visible = $false
        $script:JobCountLabel.Text = ''
    }
}

function New-AsyncPollerTimer {
    <#
    .SYNOPSIS
        Creates a WinForms timer that polls async jobs every 200ms. A failed tick is
        written to the job log, once per different error, and the polling goes on.
    #>
    $script:AsyncPollerError = $null
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 200
    $timer.Add_Tick({
        try { Update-AsyncJobs }
        catch {
            if ("$_" -ne $script:AsyncPollerError) {
                $script:AsyncPollerError = "$_"
                Write-AsyncLog ERROR "job polling: $_"
            }
        }
    })
    $timer.Start()
    return $timer
}
