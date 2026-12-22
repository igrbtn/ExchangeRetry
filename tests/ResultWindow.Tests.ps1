# The real Show-ResultWindow on stand-ins of its controls

BeforeDiscovery {
    $script:Cases = @(
        @{ Case = 'a text'; More = @{ Text = 'the path' }; Shown = 'text'; Line = '' }
        @{ Case = 'a text with a state'; More = @{ Text = 'the card'; State = 'from EX1' }; Shown = 'text'; Line = 'from EX1' }
        @{ Case = 'a table with a state'; More = @{ Table = 2; State = 'two events' }; Shown = 'table'; Line = 'two events' }
        @{ Case = 'a failed table'; More = @{ Table = $null; State = 'TRACE FAILED' }; Shown = 'table'; Line = 'TRACE FAILED' }
    )
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Core', 'Views') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    foreach ($n in 'XamlLoader', 'Tables', 'ResultWindow') { . (Join-Path $script:GuiRoot "$n.ps1") }
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    # Parameters of a case: a number of rows becomes a table, a text a state
    $script:CaseArgs = {
        param([hashtable]$More)
        $p = @{ Title = 'The title' } + $More
        if ($p.Table) { $t = New-Object System.Data.DataTable; [void]$t.Columns.Add('Subject'); foreach ($i in 1..$p.Table) { [void]$t.Rows.Add("s$i") }; $p.Table = $t }
        if ($p.State) { $p.State = [PSCustomObject]@{ Text = $p.State; Level = 'Error' } }
        $p
    }
}

Describe 'Show-ResultWindow' {
    BeforeEach {
        $resources = [PSCustomObject]@{ MergedDictionaries = [System.Collections.ArrayList]@() }
        $script:App = @{ Closing = $false; XamlRoot = 'x'; Window = [PSCustomObject]@{ Resources = $resources } }
        $script:Win = [PSCustomObject]@{ Resources = $resources; Title = ''; Owner = $null; Opened = $false }
        $script:Win | Add-Member ScriptMethod FindResource { param($k) $k }
        $script:Win | Add-Member ScriptMethod Add_PreviewKeyDown { param($h) }
        $script:Win | Add-Member ScriptMethod Show { $this.Opened = $true }
        $plain = { [PSCustomObject]@{ Text = ''; Tag = ''; Visibility = 'Visible'; ItemsSource = $null } }
        $script:Parts = @{}
        foreach ($n in 'BoxResult', 'LblResult', 'TxtResult', 'GridResult') { $script:Parts[$n] = & $plain }
        Mock Import-Xaml { $script:Win }
        Mock Add-CellTip {}
        Mock Get-XamlElement { $script:Parts }
    }

    It 'shows <Case>' -TestCases $script:Cases {
        $p = & $script:CaseArgs $More
        Show-ResultWindow @p
        "$($script:Win.Title) $($script:Win.Opened)" | Should -Be 'The title True'
        "$($script:Parts.TxtResult.Visibility) $($script:Parts.GridResult.Visibility)" | Should -Be $(if ($Shown -eq 'text') { 'Visible Collapsed' } else { 'Collapsed Visible' })
        $script:Parts.TxtResult.Text | Should -Be "$($More.Text)"
        "$($script:Parts.BoxResult.Visibility)|$($script:Parts.LblResult.Text)" | Should -Be $(if ($Line) { "Visible|$Line" } else { 'Collapsed|' })
        @($script:Parts.GridResult.ItemsSource | Where-Object { $_ }).Count | Should -Be $(if ($More.Table) { $More.Table } else { 0 })
    }
}
