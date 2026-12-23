# Header Analyzer tab of the WPF window (docs/gui-wpf.md, step 11): its real handlers on
# stand-ins of the controls, its tables, the bindings of its XAML, and on Windows the real tab.

BeforeDiscovery { $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows }

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Diagnostics', 'Monitoring', 'Views', 'Follow', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'ResultWindow', 'Shell', 'Follow', 'tabs/Headers') { . (Join-Path $script:GuiRoot "$n.ps1") }
    $script:ExchangeSnapin = $null
    $script:IsEMS = $false
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:KeepAppData = $script:AppDataPath
    $script:AppDataPath = Join-Path $TestDrive 'headers'
    $script:Sample = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures/t38-headers.txt'))
    $script:SampleFile = Join-Path $PSScriptRoot 'fixtures/t38-headers.txt'
    function Get-SavePath { param($DefaultName, [switch]$CsvOnly) $script:SaveName = "$DefaultName $CsvOnly"; $script:SaveTo }
    function Get-OpenPath { $script:OpenFrom }
}

AfterAll {
    $script:AppDataPath = $script:KeepAppData
    Set-AsyncUi
}

Describe 'Handlers of the Header Analyzer tab' {
    BeforeEach {
        & $script:Reset
        $script:SaveTo = $null; $script:SaveName = $null; $script:OpenFrom = $null
        Mock Import-Xaml { [PSCustomObject]@{} | Add-Member ScriptMethod FindResource { param($k) $k } -PassThru }
        Mock Add-CellTip {}
        Mock Get-XamlElement { & $script:XamlUi 'Headers' }
        Mock Add-ShellTab { & $script:AddTab $Title $Actions }
        Mock Set-GridTable { & $script:FillGrid $Grid $Table }
        Initialize-HeadersTab -XamlRoot 'x'
        $script:Tab = $script:App.Ui.Headers
        $script:Head = { & $script:HeadText $script:Tab.HeadResult 'Header Analyzer' 'Header Analyzer' }
        $script:Rows = { "$($script:Tab.GridHops.Items.Count) $($script:Tab.GridHeaders.Items.Count) $($script:App.Headers.Hops.Count) $([bool]$script:Tab.TxtSummary.Text)" }
        $script:Start = 'Header Analyzer|Paste the headers of a message or load a file, then Analyze||'
    }

    It '<Way> analyzes without a connection' -TestCases @(@{ Way = 'Analyze' }, @{ Way = 'F5' }) {
        & $script:Head | Should -Be $script:Start
        $script:Tab.TxtInput.Text = $script:Sample
        if ($Way -eq 'F5') { & $script:Press 'F5' | Should -BeTrue } else { & $script:Click 'BtnAnalyze' }
        $old = Parse-EmailHeaders -HeaderText $script:Sample
        $script:Tab.TxtSummary.Text | Should -Be (Format-HeaderSummary -Result $old)
        $script:Tab.GridHops.Items.Count | Should -Be 3
        $was = @(Get-HopRows -Hops $old.Hops)
        foreach ($i in 0..2) {
            $row = $script:Tab.GridHops.Items[$i]
            "$($row['Number'])|$($row['From'])|$($row['By'])|$($row['With'])|$($row['TLS'])|$($row['Timestamp'])|$($row['Delay'])" |
                Should -Be "$($was[$i].'#')|$($was[$i].From)|$($was[$i].By)|$($was[$i].With)|$($was[$i].TLS)|$($was[$i].Timestamp)|$($was[$i].Delay)"
        }
        $headers = @(Get-HeaderRows -Result $old)
        $script:Tab.GridHeaders.Items.Count | Should -Be $headers.Count
        @($script:Tab.GridHeaders.Items | ForEach-Object { "$($_['Header'])=$($_['Value'])" }) | Should -Be @($headers | ForEach-Object { "$($_.Header)=$($_.Value)" })
        & $script:Head | Should -Be 'Header Analyzer|Analyzed at HH:mm:ss||'
        "$($script:Tab.LblHops.Text)|$($script:Tab.LblHeaders.Text)" | Should -Be "Hops (3)|X-Headers and authentication ($($headers.Count))"
        $script:Started.Count | Should -Be 0
    }

    It 'another text empties what the last message left (B10): <What>' -TestCases @(@{ What = 'typed' }, @{ What = 'empty' }, @{ What = 'file' }, @{ What = 'same file' }) {
        $script:Tab.TxtInput.Text = $script:Sample
        & $script:Click 'BtnAnalyze'
        & $script:Rows | Should -Match '^3 \d+ 3 True$'
        switch ($What) {
            'typed'     { $script:Tab.TxtInput.Text = "Subject: other`r`n" }
            'empty'     { $script:Tab.TxtInput.Text = '' }
            'file'      { $script:OpenFrom = Join-Path $TestDrive 'other.txt'; [System.IO.File]::WriteAllText($script:OpenFrom, 'Subject: other'); & $script:Click 'BtnLoad' }
            'same file' { $script:OpenFrom = $script:SampleFile; & $script:Click 'BtnLoad' }
        }
        & $script:Rows | Should -Be '0 0 0 False'
        & $script:Head | Should -Be $script:Start
        $script:Tab.LblHops.Text | Should -Be 'Hops'
    }

    It 'a message without hops and X-headers shows none of the earlier one' {
        $script:Tab.TxtInput.Text = $script:Sample
        & $script:Click 'BtnAnalyze'
        $script:Tab.TxtInput.Text = 'Subject: only this'
        & $script:Click 'BtnAnalyze'
        & $script:Rows | Should -Be '0 0 0 True'
        $script:Tab.TxtSummary.Text | Should -Match 'Subject    : only this'
        & $script:Head | Should -Be 'Header Analyzer|Analyzed at HH:mm:ss||'
        $script:Tab.LblHops.Text | Should -Be 'Hops (0)'
    }

    It 'a text without a header says so, an empty field asks for one' {
        $script:Tab.TxtInput.Text = 'just words'
        & $script:Click 'BtnAnalyze'
        & $script:Head | Should -Be 'Header Analyzer|Analyzed at HH:mm:ss: no header was found in this text|Warning|'
        $script:Tab.TxtInput.Text = "  `r`n "
        & $script:Click 'BtnAnalyze'
        & $script:Head | Should -Be $script:Start
        $script:Ui.LblStatus.Text | Should -Be 'Header Analyzer: no headers to analyze'
    }

    It 'a failed analysis is on the tab, the rows are gone, and the next text removes it' {
        $script:Tab.TxtInput.Text = $script:Sample
        & $script:Click 'BtnAnalyze'
        Mock Parse-EmailHeaders { throw 'broken' }
        & $script:Click 'BtnAnalyze'
        & $script:Rows | Should -Be '0 0 0 False'
        & $script:Head | Should -Be 'Header Analyzer|||!Failed This computer: broken'
        Set-AppDisconnected
        & $script:Head | Should -Be 'Header Analyzer|||!Failed This computer: broken' -Because 'the text needs no connection'
        $script:Tab.TxtInput.Text = 'x'
        & $script:Head | Should -Be $script:Start
    }

    It 'Load File fills the field; no choice changes nothing; an unreadable file is an error on the tab' {
        $script:OpenFrom = $script:SampleFile
        & $script:Click 'BtnLoad'
        $script:Tab.TxtInput.Text | Should -Be $script:Sample
        & $script:Click 'BtnAnalyze'
        $script:OpenFrom = $null
        & $script:Click 'BtnLoad'
        & $script:Rows | Should -Match '^3 '
        $script:OpenFrom = Join-Path $TestDrive 'none.txt'
        & $script:Click 'BtnLoad'
        & $script:Head | Should -Match '^Header Analyzer\|\|\|!Failed This computer: .*none\.txt'
        & $script:Rows | Should -Be '0 0 0 False'
    }

    It '<Way> writes the hops with their whole lines, and nothing when there are none' -TestCases @(@{ Way = 'Export' }, @{ Way = 'Ctrl+E' }) {
        $do = { if ($Way -eq 'Export') { & $script:Click 'BtnExport' } else { $null = & $script:Press 'E' 'Control' } }
        & $do
        $script:Boxes | Should -Be '|Export|No data to export.'
        $script:Tab.TxtInput.Text = $script:Sample
        & $script:Click 'BtnAnalyze'
        $script:SaveTo = Join-Path $TestDrive "$($Way -replace '\W').csv"
        & $do
        $script:SaveName | Should -Be 'header-hops False'
        $rows = @(Import-Csv $script:SaveTo)
        $rows.Count | Should -Be 3
        $rows[0].Raw | Should -Match 'sender\.example\.org'
        # A folder has that name
        $script:SaveTo = $TestDrive
        & $do
        $script:Ui.LblStatus.Text | Should -Match '^Export error: '
    }

    It 'stays as it is over Connect and Disconnect' {
        $script:Tab.TxtInput.Text = $script:Sample
        & $script:Click 'BtnAnalyze'
        $before = "$(& $script:Rows) $(& $script:Head)"
        & $script:Connected
        & $script:Click 'BtnDisconnect'
        "$(& $script:Rows) $(& $script:Head)" | Should -Be $before
        $script:Tab.TxtInput.Text | Should -Be $script:Sample
    }

    It 'Ctrl+F goes to the text' {
        $null = & $script:Press 'F' 'Control'
        $script:Tab.TxtInput.Focused | Should -BeTrue
    }
}

Describe 'Tables of the Header Analyzer' {
    It 'time and delay sort as what they are, and the colour follows the delay' {
        $t0 = [datetime]'2026-12-21T09:59:00'
        $hops = @(
            [PSCustomObject]@{ From = 'a'; By = 'b'; With = ''; TLS = ''; Timestamp = $t0; Delay = $null }
            [PSCustomObject]@{ From = 'b'; By = 'c'; With = ''; TLS = ''; Timestamp = $t0.AddSeconds(9); Delay = [timespan]::FromSeconds(9) }
            $null
            [PSCustomObject]@{ From = 'c'; By = 'd'; With = ''; TLS = ''; Timestamp = $t0.AddMinutes(30); Delay = [timespan]::FromMinutes(30) }
        )
        $t = ConvertTo-HopTable $hops
        $t.Columns['SortTime'].DataType | Should -Be ([datetime])
        $t.Columns['SortDelay'].DataType | Should -Be ([double])
        @($t.Rows | ForEach-Object { "$($_.Number) $($_.From) $($_.SortDelay)" }) | Should -Be '1 a ', '2 b 9', '3 c 1800'
        "$($t.Rows[0].RowLevel)" | Should -Be ''
        foreach ($i in 1, 2) { $t.Rows[$i].RowLevel | Should -Be (Get-RowLevel -Kind Hop -Value $t.Rows[$i].Delay) }
        $t.Rows[2].RowLevel | Should -Be 'Error'
    }

    It 'the columns of Headers.xaml are in the tables, those shown as text sort by their value' {
        $view = Get-HeaderAnalysisView -Result (Parse-EmailHeaders -HeaderText $script:Sample)
        $xml = [xml](Get-Content (Join-Path $script:GuiRoot 'xaml/Headers.xaml') -Raw)
        foreach ($pair in @('GridHops', $view.HopTable, 7), @('GridHeaders', $view.HeaderTable, 2)) {
            $columns = @($xml.SelectNodes("//*[@*[local-name()='Name']='$($pair[0])']//*[local-name()='DataGridTextColumn']"))
            $columns.Count | Should -Be $pair[2]
            foreach ($c in $columns) {
                $pair[1].Columns.Contains(($c.GetAttribute('Binding') -replace '^\{Binding (\w+).*$', '$1')) | Should -BeTrue
                if ($c.GetAttribute('SortMemberPath')) { $pair[1].Columns.Contains($c.GetAttribute('SortMemberPath')) | Should -BeTrue }
            }
        }
        @($xml.SelectNodes("//*[@SortMemberPath]") | ForEach-Object { "$($_.Header) $($_.SortMemberPath)" }) | Should -Be 'Timestamp SortTime', 'Delay SortDelay'
        foreach ($c in 'RowKey', 'RowLevel') { $view.HopTable.Columns.Contains($c) | Should -BeTrue }
    }
}

Describe 'The real Header Analyzer tab' -Skip:(-not $script:OnWindows) {
    It 'shows a pasted message, and nothing of it after the next letter' {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        & $script:Reset
        Initialize-Shell -Settings @{ WpfWindow = @{ Width = 1280; Height = 720 } }
        New-ShellWindow -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        Initialize-HeadersTab -XamlRoot (Join-Path $script:GuiRoot 'xaml')
        $tab = $script:App.Ui.Headers
        $tab.TxtInput.Text = $script:Sample
        Start-HeaderAnalysis
        "$($tab.GridHops.Items.Count) $($tab.GridHops.Columns[5].SortMemberPath)" | Should -Be '3 SortTime'
        $tab.GridHeaders.Items.Count | Should -BeGreaterThan 3
        $tab.TxtInput.AppendText('x')
        "$($tab.GridHops.Items.Count) $($tab.GridHeaders.Items.Count) $($tab.TxtSummary.Text)" | Should -Be '0 0 '
    }
}
