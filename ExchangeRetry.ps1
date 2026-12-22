<#
.SYNOPSIS
    ExchangeRetry v0.9.0 - Exchange Transport Manager: a window with seven tabs,
    Dashboard, Queues, Message Tracking, Logs, Header Analyzer, Diagnostics and Reports.
.DESCRIPTION
    Starts from any folder, from the Exchange Management Shell, with -File, and by a right
    click, Run with PowerShell. Takes no parameters; the environment variable
    EXCHANGE_SERVER fills in the server name. The window needs WPF, so it does not open on
    Server Core. The old window is ExchangeRetry.WinForms.ps1 in the same folder.
    The window itself is in gui/, the shared code in lib/.
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\ExchangeRetry.ps1
.NOTES
    Version: 0.9.0
#>

#Requires -Version 5.1

$scriptRoot = $PSScriptRoot

# Files downloaded as a ZIP carry the Mark-of-the-Web, which blocks dot-sourcing
# under RemoteSigned. Remove it so the files load here and in the job runspaces.
try {
    Get-ChildItem -Path $scriptRoot -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
} catch {}

function Show-StartFailure {
    param([string]$Reason, [string]$Hint, [string]$Lead = 'ExchangeRetry cannot start.')
    $text = "$Lead $Reason`n`n$Hint`n`n" +
        "The old window is still there: powershell.exe -STA -File `"$(Join-Path "$scriptRoot" 'ExchangeRetry.WinForms.ps1')`""
    Write-Host $text -ForegroundColor Red
    # The console of Run with PowerShell closes at once and takes the text with it
    try {
        if ([Environment]::UserInteractive) {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
            [void][System.Windows.Forms.MessageBox]::Show($text, 'ExchangeRetry', 'OK', 'Error')
        }
    } catch {}
}

if ($args.Count -gt 0) {
    # Names only: a value may be a password
    $names = @($args | Where-Object { "$_" -match '^-[A-Za-z]' } | ForEach-Object { ("$_" -split ':')[0] }) -join ', '
    Write-Host "ExchangeRetry.ps1 takes no parameters, ignored: $(if ($names) { $names } else { "$($args.Count) value(s)" }). To fill in the server name set `$env:EXCHANGE_SERVER first." -ForegroundColor Yellow
}

try { Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop }
catch {
    Show-StartFailure -Reason "The window needs WPF, and it does not load here: $_" -Hint 'WPF is a part of .NET Framework and needs Windows with a desktop. Server Core has none: work from another computer, or use the command line, ExchangeTrace.ps1.'
    exit 1
}
if ("$([System.Threading.Thread]::CurrentThread.GetApartmentState())" -ne 'STA') {
    Show-StartFailure -Reason 'This PowerShell runs without STA (it was started with -MTA), and a window needs STA.' -Hint "Start it with: powershell.exe -STA -File `"$PSCommandPath`""
    exit 1
}

$part = ''
try {
    foreach ($part in 'lib/Core.ps1', 'lib/Diagnostics.ps1', 'lib/Monitoring.ps1', 'lib/Views.ps1', 'lib/AsyncRunner.ps1',
        'lib/AppState.ps1', 'lib/Requests.ps1', 'lib/Connection.ps1', 'gui/XamlLoader.ps1', 'gui/Dialogs.ps1', 'gui/Tables.ps1', 'gui/ResultWindow.ps1', 'gui/Shell.ps1',
        'gui/tabs/Dashboard.ps1', 'gui/tabs/Queues.ps1', 'gui/tabs/Tracking.ps1', 'gui/tabs/Logs.ps1',
        'gui/tabs/Headers.ps1', 'gui/tabs/Diagnostics.ps1', 'gui/tabs/Reports.ps1') {
        . (Join-Path $scriptRoot $part)
    }
} catch {
    Show-StartFailure -Reason "${part}: $_" -Hint "Copy the whole folder, with lib and gui. If the files were downloaded from the internet, unblock them: Get-ChildItem -Recurse '$scriptRoot' -Filter *.ps1 | Unblock-File"
    exit 1
}

function Show-ExchangeRetryWindow {
    try { Initialize-AppData } catch {}
    Initialize-Shell -Settings $(try { Get-AppSettings } catch { @{} })
    $script:IsEMS = Test-ExchangeManagementShell
    $xamlRoot = Join-Path $scriptRoot 'gui/xaml'
    New-ShellWindow -XamlRoot $xamlRoot
    Initialize-DashboardTab -XamlRoot $xamlRoot
    Initialize-QueuesTab -XamlRoot $xamlRoot
    Initialize-TrackingTab -XamlRoot $xamlRoot
    Initialize-LogsTab -XamlRoot $xamlRoot
    Initialize-HeadersTab -XamlRoot $xamlRoot
    Initialize-DiagnosticsTab -XamlRoot $xamlRoot
    Initialize-ReportsTab -XamlRoot $xamlRoot
    Show-ShellWindow
}

if ($MyInvocation.InvocationName -ne '.') {
    try { Show-ExchangeRetryWindow }
    catch {
        Show-StartFailure -Lead 'ExchangeRetry has stopped.' -Reason "$_" -Hint 'If the window was already open, an action may be unfinished: see the operator log.'
        exit 1
    }
}
