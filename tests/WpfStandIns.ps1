# Stand-ins of the controls and of everything that would start something, for the tests
# of the WPF window. Dot-source it in BeforeAll after lib/ and gui/.

# A stand-in of a control: its properties, and Add_* methods that keep the handler
$script:NewControl = {
    param([string]$Name, [hashtable]$Properties, [string[]]$Events = @())
    $c = [PSCustomObject]$Properties
    foreach ($e in $Events) {
        $c | Add-Member -MemberType ScriptMethod -Name "Add_$e" -Value ([scriptblock]::Create("param(`$h) `$script:Handlers['$Name.$e'] = `$h"))
    }
    $c
}
$script:NewCombo = {
    $c = [PSCustomObject]@{ Text = ''; Items = [System.Collections.ArrayList]@(); SelectedItem = $null }
    $c | Add-Member -MemberType ScriptProperty -Name SelectedIndex -Value { $this.Items.IndexOf($this.SelectedItem) }
    $c
}
$script:NewShell = {
    param([hashtable]$Settings = @{})
    Initialize-Shell -Settings $Settings
    $script:Handlers = @{}
    $log = [PSCustomObject]@{ Text = '' }
    $log | Add-Member ScriptMethod AppendText { param($t) $this.Text += $t }
    $log | Add-Member ScriptMethod ScrollToEnd {}
    $log | Add-Member ScriptMethod Clear { $this.Text = '' }
    $log | Add-Member ScriptMethod UpdateLayout {}
    $log | Add-Member ScriptMethod Add_IsVisibleChanged { param($h) $script:Handlers['TxtJobs.IsVisibleChanged'] = $h }
    $script:App.Ui.Shell = @{
        CmbServer = & $script:NewCombo; CmbScope = & $script:NewCombo; TxtJobs = $log
        BtnConnect    = & $script:NewControl 'BtnConnect' @{ IsEnabled = $true } 'Click'
        BtnDisconnect = & $script:NewControl 'BtnDisconnect' @{ Visibility = 'Collapsed' } 'Click'
        BtnJobsClear  = & $script:NewControl 'BtnJobsClear' @{} 'Click'
        ChkAuto       = & $script:NewControl 'ChkAuto' @{} 'Checked', 'Unchecked'
        LblConn       = [PSCustomObject]@{ Text = 'Not connected'; Tag = 'Idle' }
        LblStatus     = [PSCustomObject]@{ Text = 'Ready' }
        LblStatusTime = [PSCustomObject]@{ Text = '' }
        LblRunning    = [PSCustomObject]@{ Text = '' }
        LblNoTabs     = [PSCustomObject]@{ Visibility = 'Visible' }
        Tabs          = [PSCustomObject]@{ Items = [System.Collections.ArrayList]@(); SelectedIndex = -1; Visibility = 'Collapsed' }
    }
    $script:App.Window = & $script:NewControl 'Window' @{ WindowState = 'Normal'; WindowStartupLocation = ''; Left = 10.5; Top = 20; Width = 1500; Height = 900; MinWidth = 0; MinHeight = 0; RestoreBounds = $null } 'PreviewKeyDown', 'ContentRendered', 'Closing'
    Set-ShellScope
    Initialize-ShellHandlers
    $script:Ui = $script:App.Ui.Shell
}

# From here on instead of the real ones: nothing starts, everything is noted
$script:RealStartRequest = ${function:Start-Request}
function Start-Request {
    param($Request, $OnComplete, $OnError, $OnStale, $State = @{}, $Stamp)
    if ($script:StartFails) { throw $script:StartFails }
    $script:Order += $Request.Name
    $script:Started += [PSCustomObject]@{ Request = $Request; OnComplete = $OnComplete; OnError = $OnError; OnStale = $OnStale; State = $State; Stamp = $Stamp }
}
function Show-Message { param($Text, $Title, $Icon) $script:Boxes += "$Icon|$Title|$Text" }
function Write-OperatorLog { param($Action, $Target, $Details) $script:Order += "log $Action $Target"; $script:OpLog += "$Action|$Target|$Details" }
function Update-RecentServers { param($Server) $script:Recent = $Server }
function Remove-RemoteModuleFolder { param($Path) if ($Path) { $script:Removed += $Path } }
function Write-AsyncLog { param($Level, $Text) $script:JobLog += "$Level $Text" }

$script:Reset = {
    param([hashtable]$Settings = @{})
    Reset-AppState
    Set-AsyncExchangeModule -Path $null
    $script:AsyncJobs.Clear()
    $script:Started = @(); $script:Boxes = @(); $script:OpLog = @(); $script:Removed = @(); $script:JobLog = @(); $script:Order = @()
    $script:StartFails = $null; $script:Recent = $null
    & $script:NewShell $Settings
    $script:Ui.CmbServer.Text = ' EX1 '
    $script:Reply = [PSCustomObject]@{ ModulePath = 'mod1'; ModuleWarning = $null; TransportServers = @('EX1', 'EX2'); TransportServersError = $null }
}
# What the window shows of the connection, in one line
$script:Shown = { "$($script:Ui.LblConn.Text)|$($script:Ui.LblConn.Tag)|$($script:Ui.BtnConnect.IsEnabled)|$($script:Ui.BtnDisconnect.Visibility)" }
$script:Click = { param($Name) & $script:Handlers["$Name.Click"] }
$script:Answer = { $s = @($script:Started | Where-Object { $_.Request.Slot -eq 'Connect' })[-1]; & $s.OnComplete $script:Reply $s.State }
$script:Press = {
    param([string]$Key, [string]$Modifiers = 'None', [bool]$Repeat)
    $e = [PSCustomObject]@{ Key = $Key; IsRepeat = $Repeat; KeyboardDevice = [PSCustomObject]@{ Modifiers = $Modifiers }; Handled = $false }
    & $script:Handlers['Window.PreviewKeyDown'] $null $e
    $e.Handled
}
