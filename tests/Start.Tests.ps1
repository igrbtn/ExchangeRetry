# How ExchangeRetry.ps1 starts (docs/gui-wpf.md, step 14). Every start is a process of its
# own on a copy of the script. The files it loads are stand-ins that say what was called, so
# no window opens; in the copy a message box never waits for an answer.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:Entry = Join-Path $script:RepoRoot 'ExchangeRetry.ps1'
    $script:Text = [System.IO.File]::ReadAllText($script:Entry)
    $script:Loaded = @([regex]::Matches($script:Text, "'((?:lib|gui)/[\w/]+\.ps1)'") | ForEach-Object { $_.Groups[1].Value })
    $script:Host1 = (Get-Process -Id $PID).Path

    # A folder with the script, with these changes, and with a stand-in of each file it loads
    $script:NewCopy = {
        param([hashtable]$Change = @{}, [string]$Shell = '', [string]$Omit = '', [string]$Folder = 'copy')
        $root = Join-Path (Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))) $Folder
        foreach ($rel in $script:Loaded) {
            $file = Join-Path $root $rel
            $null = [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($file))
            if ($rel -ne $Omit) { [System.IO.File]::WriteAllText($file, '') }
        }
        $tabs = [regex]::Matches($script:Text, '(?m)^    (Initialize-\w+Tab) ') | ForEach-Object { "function $($_.Groups[1].Value) { param(`$XamlRoot) 'TAB $($_.Groups[1].Value)' }" }
        $stand = @('function Initialize-AppData { "APPDATA" }', 'function Get-AppSettings { @{ LastServer = "saved" } }', 'function Initialize-Shell { param($Settings) $script:App = @{}; "SETTINGS $($Settings.LastServer)" }',
            'function Test-ExchangeManagementShell { [bool]$env:T46_EMS }', 'function New-ShellWindow { param($XamlRoot) "XAML $(Test-Path (Split-Path (Split-Path $XamlRoot)))" }',
            'function Show-ShellWindow { $script:App.Opened = $true; "SHOWN $env:EXCHANGE_SERVER EMS $script:IsEMS" }') + $tabs + $Shell
        if ($Omit -ne 'ExchangeRetry.WinForms.ps1') { [System.IO.File]::WriteAllText((Join-Path $root 'ExchangeRetry.WinForms.ps1'), '') }
        if ($Omit -ne 'gui/Shell.ps1') { [System.IO.File]::WriteAllText((Join-Path $root 'gui/Shell.ps1'), ($stand -join "`n")) }
        $all = @{ '[Environment]::UserInteractive' = '$false'; '"$([System.Threading.Thread]::CurrentThread.GetApartmentState())"' = "'STA'"; 'Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop' = '$null = 1' }
        foreach ($key in $Change.Keys) { $all[$key] = $Change[$key] }
        $text = $script:Text
        foreach ($key in $all.Keys) {
            if (-not $text.Contains($key)) { throw "not in the script: $key" }
            $text = $text.Replace($key, $all[$key])
        }
        [System.IO.File]::WriteAllText((Join-Path $root 'ExchangeRetry.ps1'), $text)
        Join-Path $root 'ExchangeRetry.ps1'
    }
    $script:Start = {
        param([string[]]$With, [string]$From = $TestDrive)
        Push-Location $From
        try { $out = & $script:Host1 -NoProfile @With 2>&1 | Out-String } finally { Pop-Location }
        # The console may have wrapped a long line
        [PSCustomObject]@{ Out = $out; Flat = $out -replace '\r?\n', ' '; Code = $LASTEXITCODE }
    }
    # Without spaces: the console may have wrapped a path or a command anywhere
    $script:Bare = { param([string]$Text) $Text -replace '\s' }
    $script:NoWpf = @{ 'Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop' = "throw 'no such assembly'" }
}

Describe 'The start of the window' {
    AfterEach { $env:EXCHANGE_SERVER = $env:T46_EMS = $null }

    It '<Way>: every tab, then the window; the server of the environment is there' -TestCases @(
        @{ Way = '-File, from another folder' }, @{ Way = 'from an open console, as in EMS' }, @{ Way = 'Run with PowerShell' }
    ) {
        $env:EXCHANGE_SERVER = 'ex-env.x.test'
        $file = & $script:NewCopy
        $with = switch -Wildcard ($Way) {
            '-File*' { '-File', $file }
            'from*'  { '-Command', "Set-Location '$(Split-Path $file)'; .\ExchangeRetry.ps1; exit `$LASTEXITCODE" }
            # The command Explorer runs
            'Run*'   { '-Command', "if((Get-ExecutionPolicy ) -ne 'AllSigned') { `$null = 1 }; & '$file'" }
        }
        $r = & $script:Start $with
        $r.Out | Should -Match 'SHOWN ex-env\.x\.test'
        $r.Out | Should -Match 'XAML True'
        $r.Flat | Should -Match 'APPDATA.*SETTINGS saved.*XAML' -Because 'the folder of the data first, then the settings, then the window'
        $r.Out | Should -Match 'EMS False'
        ([regex]::Matches($r.Out, 'TAB Initialize-\w+Tab')).Count | Should -Be 7
        $r.Out | Should -Not -Match 'no parameters|cannot start'
        $r.Code | Should -Be 0
    }

    It 'dot-sourced it only loads' {
        $r = & $script:Start '-Command', ". '$(& $script:NewCopy)'; `"HAS `$([bool](Get-Command Show-ExchangeRetryWindow))`""
        $r.Out | Should -Match 'HAS True'
        $r.Out | Should -Not -Match 'SHOWN'
    }

    It 'in the Exchange Management Shell the window knows it, for the automatic connect' {
        $env:T46_EMS = '1'
        (& $script:Start '-File', (& $script:NewCopy)).Out | Should -Match 'SHOWN\s+EMS True'
    }

    It 'the files are unblocked before they are loaded, in a folder with any name' {
        $file = & $script:NewCopy -Folder "a [1] b's"
        # Instead of the cmdlet, which needs Windows
        $r = & $script:Start '-Command', "function Unblock-File { [CmdletBinding()] param([Parameter(ValueFromPipeline)]`$File) process { 'FREE ' + `$File.Name } }; & '$($file -replace "'", "''")'"
        @([regex]::Matches($r.Out, 'FREE ')).Count | Should -Be ($script:Loaded.Count + 2)
        $r.Flat | Should -Match 'FREE.*SHOWN'
    }

    It 'parameters are counted, nothing of them is shown, and the window opens: <With>' -TestCases @(
        @{ With = '-Server', 'EX1', '-Password=geheim'; Count = 3 }
        @{ With = '-Password', '-geheim'; Count = 2 }
        @{ With = , 'geheim'; Count = 1 }
    ) {
        $r = & $script:Start (@('-File', (& $script:NewCopy)) + $With)
        $r.Flat | Should -Match "takes no parameters, ignored: $Count\. .*\`$env:EXCHANGE_SERVER"
        $r.Out | Should -Not -Match 'geheim|EX1|Password|-Server'
        $r.Out | Should -Match 'SHOWN'
    }
}

Describe 'A start that cannot work says why, and names the old window where that one works' {
    It '<Why>' -TestCases @(
        @{ Why = 'no WPF'; Old = $false; Change = $null; Omit = ''; Shell = ''; Say = 'cannot start\. The window needs WPF, .*no such assembly.*Server Core.*ExchangeTrace\.ps1' }
        @{ Why = 'no STA'; Old = $true; Change = @{ '"$([System.Threading.Thread]::CurrentThread.GetApartmentState())"' = "'MTA'" }; Omit = ''; Shell = ''; Say = 'cannot start\. .*without STA.*powershell\.exe -ExecutionPolicy Bypass -STA -File ".*[\\/]ExchangeRetry\.ps1"' }
        @{ Why = 'a missing file of the window'; Old = $true; Change = @{}; Omit = 'gui/Tables.ps1'; Shell = ''; Say = 'cannot start\. gui/Tables\.ps1: .*Copy the whole folder.*Unblock-File' }
        @{ Why = 'a missing file of both windows'; Old = $false; Change = @{}; Omit = 'lib/Core.ps1'; Shell = ''; Say = 'cannot start\. lib/Core\.ps1: .*Copy the whole folder.*Unblock-File' }
        @{ Why = 'a missing XAML file'; Old = $true; Change = @{}; Omit = ''; Shell = 'function New-ShellWindow { param($XamlRoot) $null = [System.IO.File]::OpenRead((Join-Path $XamlRoot "MainWindow.xaml")) }'; Say = 'cannot start\. .*MainWindow\.xaml.*Copy the whole folder.*Unblock-File' }
        @{ Why = 'an open window that fails'; Old = $true; Change = @{}; Omit = ''; Shell = 'function Show-ShellWindow { $script:App.Opened = $true; throw "broken" }'; Say = 'has stopped\. broken.*operator log' }
        @{ Why = 'the old window is not in the folder'; Old = $false; Change = @{}; Omit = 'ExchangeRetry.WinForms.ps1'; Shell = 'function New-ShellWindow { param($XamlRoot) throw "bad" }'; Say = 'cannot start\. bad.*Copy the whole folder' }
    ) {
        if ($null -eq $Change) { $Change = $script:NoWpf }
        $file = & $script:NewCopy $Change $Shell $Omit
        $r = & $script:Start '-File', $file
        $r.Flat | Should -Match $Say
        $named = & $script:Bare "The old window is still there: powershell.exe -ExecutionPolicy Bypass -STA -File `"$(Join-Path (Split-Path $file) 'ExchangeRetry.WinForms.ps1')`""
        (& $script:Bare $r.Out).Contains($named) | Should -Be $Old
        $r.Out -match 'old window' | Should -Be $Old
        $r.Out -match 'operator log' | Should -Be ($Why -eq 'an open window that fails')
        $r.Out | Should -Not -Match 'SHOWN'
        $r.Code | Should -Be 1
    }

    It 'the printed command finds the files in a folder with any name' {
        $file = & $script:NewCopy -Omit 'gui/Tables.ps1' -Folder "a[1]b's"
        $r = & $script:Start '-File', $file
        $command = [regex]::Match($r.Flat, 'Get-ChildItem .*?-Filter \*\.ps1').Value
        $command | Should -Not -BeNullOrEmpty
        @(& ([scriptblock]::Create($command))).Count | Should -Be ($script:Loaded.Count + 1)
    }

    It 'the script itself, on a computer without WPF' -Skip:$OnWindows {
        $r = & $script:Start '-File', $script:Entry
        $r.Flat | Should -Match 'cannot start\. The window needs WPF'
        $r.Code | Should -Be 1
    }

    It 'a box shows the text too: the console of Run with PowerShell closes at once' -Skip:$OnWindows {
        $box = 'namespace System.Windows.Forms { public static class MessageBox { public static string Show(string a, string b, string c, string d) { System.Console.WriteLine("BOX " + b + " " + d + " " + a.Contains("WinForms.ps1")); return "OK"; } } }'
        $r = & $script:Start '-Command', "Add-Type -TypeDefinition '$box'; function Add-Type { if (`"`$args`" -match 'Presentation') { throw 'none' } }; & '$($script:Entry)'"
        $r.Out | Should -Match 'BOX ExchangeRetry Error True'
    }
}

Describe 'The way back' {
    It 'the old window is a script of its own, says so in its title, and loads nothing of the new one' {
        $old = Join-Path $script:RepoRoot 'ExchangeRetry.WinForms.ps1'
        $old | Should -Exist
        $text = [System.IO.File]::ReadAllText($old)
        $text | Should -Match "\`$form\.Text = 'ExchangeRetry v[\d.]+ - Exchange Transport Manager \(old window\)'"
        $text | Should -Match '-File \.\\ExchangeRetry\.WinForms\.ps1'
        $text | Should -Not -Match 'PresentationFramework|gui[\\/]'
        [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'gui/xaml/MainWindow.xaml')) | Should -Match 'Title="ExchangeRetry v[\d.]+ - Exchange Transport Manager"'
    }

    It 'started, the script of the old window opens it; dot-sourced it only loads' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'ExchangeRetry.WinForms.ps1'), [ref]$null, [ref]$null)
        # The window itself needs WinForms: its function is replaced, the last statement is the real one
        $file = Join-Path $TestDrive 'oldentry.ps1'
        [System.IO.File]::WriteAllText($file, "function Show-ExchangeRetryGUI { 'OPEN' }`n$($ast.EndBlock.Statements[-1].Extent.Text)")
        (& $script:Start '-File', $file).Out | Should -Match 'OPEN'
        (& $script:Start '-Command', ". '$file'; 'LOADED'").Out.Trim() | Should -Be 'LOADED'
        $gui = @($ast.EndBlock.Statements | Where-Object { $_.Name -eq 'Show-ExchangeRetryGUI' })
        $gui.Count | Should -Be 1
        $gui[0].Body.EndBlock.Statements[-1].Extent.Text | Should -Be '[void]$form.ShowDialog()'
    }

    It 'no script and no text of the program names the entry of the time of the move' {
        $files = @(Get-ChildItem $script:RepoRoot -File -Filter '*.ps1') + @(foreach ($d in 'lib', 'gui') { Get-ChildItem (Join-Path $script:RepoRoot $d) -Recurse -File })
        @($files | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -match 'ExchangeRetry\.Wpf' } | ForEach-Object Name) | Should -BeNullOrEmpty
        Join-Path $script:RepoRoot 'ExchangeRetry.Wpf.ps1' | Should -Not -Exist
    }
}
