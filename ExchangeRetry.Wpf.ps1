<#
.SYNOPSIS
    ExchangeRetry v0.8.5 - the new WPF window with its seven tabs: Dashboard, Queues,
    Message Tracking, Logs, Header Analyzer, Diagnostics and Reports.
.DESCRIPTION
    The window moves from WinForms to WPF step by step (docs/gui-wpf.md, section 8).
    Until the switch (step 14) the working tool is ExchangeRetry.ps1. The window itself is
    in gui/, the shared code in lib/.
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\ExchangeRetry.Wpf.ps1
.NOTES
    Version: 0.8.5
#>

#Requires -Version 5.1

$scriptRoot = $PSScriptRoot

# Files downloaded as a ZIP carry the Mark-of-the-Web, which blocks dot-sourcing
# under RemoteSigned. Remove it so the files load here and in the job runspaces.
try {
    Get-ChildItem -Path $scriptRoot -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
} catch {}

# There is no window yet to show an error: the console gets the file and the reason
$part = 'WPF (.NET Framework, a desktop is needed: not on Server Core)'
try {
    if ("$([System.Threading.Thread]::CurrentThread.GetApartmentState())" -ne 'STA') {
        throw "the window needs an STA thread. Start it with: powershell.exe -STA -File `"$PSCommandPath`""
    }
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    foreach ($part in 'lib/Core.ps1', 'lib/Diagnostics.ps1', 'lib/Monitoring.ps1', 'lib/Views.ps1', 'lib/AsyncRunner.ps1',
        'lib/AppState.ps1', 'lib/Requests.ps1', 'lib/Connection.ps1', 'gui/XamlLoader.ps1', 'gui/Dialogs.ps1', 'gui/Tables.ps1', 'gui/ResultWindow.ps1', 'gui/Shell.ps1',
        'gui/tabs/Dashboard.ps1', 'gui/tabs/Queues.ps1', 'gui/tabs/Tracking.ps1', 'gui/tabs/Logs.ps1',
        'gui/tabs/Headers.ps1', 'gui/tabs/Diagnostics.ps1', 'gui/tabs/Reports.ps1') {
        . (Join-Path $scriptRoot $part)
    }
} catch {
    Write-Host "ExchangeRetry cannot start. ${part}: $_" -ForegroundColor Red
    Write-Host 'If the files were downloaded from the internet, unblock them: Get-ChildItem -Recurse -Filter *.ps1 | Unblock-File'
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
        Write-Host "ExchangeRetry window: $_" -ForegroundColor Red
        exit 1
    }
}
