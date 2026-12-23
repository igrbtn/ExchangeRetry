<#
.SYNOPSIS
    ExchangeRetry v0.11.2 - Exchange Transport Manager: a window with seven tabs,
    Dashboard, Queues, Message Tracking, Logs, Header Analyzer, Diagnostics and Reports.
.DESCRIPTION
    Starts from any folder, from the Exchange Management Shell, with -File, and by a right
    click, Run with PowerShell. Takes no parameters; the environment variable
    EXCHANGE_SERVER fills in the server name. The window needs WPF, so it does not open on
    Server Core; the command line, ExchangeTrace.ps1, works there.
    The window itself is in gui/, the shared code in lib/.
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\ExchangeRetry.ps1
.NOTES
    Version: 0.11.2
#>

#Requires -Version 5.1

$scriptRoot = $PSScriptRoot

# Files downloaded as a ZIP carry the Mark-of-the-Web, which blocks dot-sourcing
# under RemoteSigned. Remove it so the files load here and in the job runspaces.
try {
    Get-ChildItem -LiteralPath $scriptRoot -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
} catch {}

$copyHint = 'Copy the whole folder, with lib and gui. If the files were downloaded from the internet, unblock them: ' +
    "Get-ChildItem -LiteralPath '$([System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent("$scriptRoot"))' -Recurse -Filter *.ps1 | Unblock-File"
$cliHint = "`n`nUntil then search, header analysis and reports work from the command line, ExchangeTrace.ps1."

function Show-StartFailure {
    param([string]$Reason, [string]$Hint, [string]$Lead = 'ExchangeRetry cannot start.')
    $text = "$Lead $Reason`n`n$Hint"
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
    # Not what they are: any of them may be a password
    Write-Host "ExchangeRetry.ps1 takes no parameters, ignored: $($args.Count). To fill in the server name set `$env:EXCHANGE_SERVER first." -ForegroundColor Yellow
}

try { Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop }
catch {
    Show-StartFailure -Reason "The window needs WPF, and it does not load here: $_" -Hint 'WPF is a part of .NET Framework and needs Windows with a desktop. Server Core has none: work from another computer, or use the command line, ExchangeTrace.ps1.'
    exit 1
}
if ("$([System.Threading.Thread]::CurrentThread.GetApartmentState())" -ne 'STA') {
    Show-StartFailure -Reason 'This PowerShell runs without STA (it was started with -MTA), and a window needs STA.' -Hint "Start it with: powershell.exe -ExecutionPolicy Bypass -STA -File `"$PSCommandPath`""
    exit 1
}

$part = ''
try {
    foreach ($part in 'lib/Core.ps1', 'lib/Diagnostics.ps1', 'lib/Monitoring.ps1', 'lib/Views.ps1', 'lib/Follow.ps1', 'lib/AsyncRunner.ps1',
        'lib/AppState.ps1', 'lib/Requests.ps1', 'lib/Connection.ps1', 'gui/XamlLoader.ps1', 'gui/Dialogs.ps1', 'gui/Tables.ps1', 'gui/ResultWindow.ps1', 'gui/Problems.ps1', 'gui/Shell.ps1', 'gui/Follow.ps1',
        'gui/tabs/Dashboard.ps1', 'gui/tabs/Queues.ps1', 'gui/tabs/Tracking.ps1', 'gui/tabs/Logs.ps1',
        'gui/tabs/Headers.ps1', 'gui/tabs/Diagnostics.ps1', 'gui/tabs/Reports.ps1') {
        . (Join-Path $scriptRoot $part)
    }
} catch {
    # The only file of these the command line needs too
    Show-StartFailure -Reason "${part}: $_" -Hint $(if ($part -eq 'lib/Core.ps1') { $copyHint } else { "$copyHint$cliHint" })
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
        if ($script:App.Opened) { Show-StartFailure -Lead 'ExchangeRetry has stopped.' -Reason "$_" -Hint 'An action may be unfinished: see the operator log, then start ExchangeRetry again.' }
        else { Show-StartFailure -Reason "$_" -Hint "$copyHint$cliHint" }
        exit 1
    }
}
