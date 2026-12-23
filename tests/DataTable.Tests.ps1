# ConvertTo-DataTable in one pass (T-36): the same table as before, much faster
BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Core.ps1')
    . (Join-Path $script:RepoRoot 'lib/Monitoring.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'

    function script:ConvertTo-DataTableBefore {
        # The implementation before T-36, the reference for the result
        [CmdletBinding()]
        param([array]$Data)

        if (-not $Data -or $Data.Count -eq 0) { return $null }

        $dt = New-Object System.Data.DataTable
        $props = @($Data[0].PSObject.Properties | ForEach-Object { $_.Name })
        $sortableTypes = @([int],[long],[double],[decimal],[datetime],[bool],[int16],[byte],[uint32],[uint64],[single])

        $valueOf = {
            param($item, $name)
            $v = $item.$name
            if ($null -eq $v -or $v -is [System.DBNull]) { return $null }
            $v.PSObject.BaseObject
        }

        foreach ($p in $props) {
            $colType = $null
            $mixed = $false
            foreach ($item in $Data) {
                $v = & $valueOf $item $p
                if ($null -eq $v) { continue }
                $t = $v.GetType()
                if ($sortableTypes -notcontains $t) { $mixed = $true; break }
                if ($null -eq $colType) { $colType = $t }
                elseif ($colType -ne $t) { $mixed = $true; break }
            }
            if ($colType -and -not $mixed) { [void]$dt.Columns.Add($p, $colType) }
            else { [void]$dt.Columns.Add($p) }
        }

        foreach ($item in $Data) {
            $row = $dt.NewRow()
            foreach ($p in $props) {
                $v = & $valueOf $item $p
                if ($null -eq $v) { $row[$p] = [System.DBNull]::Value }
                elseif ($dt.Columns[$p].DataType -eq [string]) { $row[$p] = "$v" }
                else { $row[$p] = $v }
            }
            [void]$dt.Rows.Add($row)
        }

        return ,$dt
    }

    # Names, types and every value; DBNull and an empty string are not the same
    function script:Get-TableText {
        param($Table)
        ($Table.Columns | ForEach-Object { "$($_.ColumnName):$($_.DataType.Name)" }) -join '|'
        foreach ($r in $Table.Rows) {
            (@($r.ItemArray) | ForEach-Object { if ($_ -is [System.DBNull]) { '<null>' } else { "$($_.GetType().Name)=$_" } }) -join '|'
        }
    }
    function script:New-TrackRow {
        param([int]$I)
        $id = @('RECEIVE', 'SUBMIT', 'SEND', 'DELIVER', 'FAIL')[$I % 5]
        [PSCustomObject]@{
            Timestamp = ([datetime]'2026-12-22 08:00:00').AddMilliseconds($I * 731); ClientIp = "10.0.0.$($I % 250)"; ClientHostname = 'client1'
            ServerIp = '10.0.1.1'; ServerHostname = "EX0$(1 + $I % 2)"; ConnectorId = 'EX01\Default Frontend'; Source = 'SMTP'; EventId = $id
            InternalMessageId = [long](1000000 + $I); MessageId = "<m$I@x.test>"; Recipients = [string[]]@("u$($I % 97)@x.test")
            RecipientStatus = [string[]]@(); Sender = 's@x.test'; ReturnPath = 's@x.test'; Directionality = 'Originating'
            Subject = "Message $I"; TotalBytes = [int](2000 + $I); RecipientCount = 1; RelatedRecipientAddress = ''
        }
    }
}

Describe 'ConvertTo-DataTable (T-36)' {

    It 'gives the same table as before: <Name>' -ForEach @(
        @{ Name = 'tracking events'; Rows = { 0..60 | ForEach-Object { New-TrackRow $_ } } }
        @{ Name = 'every sortable type'; Rows = { 1..3 | ForEach-Object { [PSCustomObject]@{ I = [int]$_; L = [long]$_; D = [double]$_ / 3; M = [decimal]$_; T = [datetime]'2026-12-22' ; B = ($_ -eq 2); S = [int16]$_; Y = [byte]$_; U = [uint32]$_; V = [uint64]$_; F = [single]$_ } } } }
        @{ Name = 'null, DBNull and empty text'; Rows = { [PSCustomObject]@{ A = $null; B = ''; C = 1; D = [System.DBNull]::Value }; [PSCustomObject]@{ A = 5; B = 'x'; C = $null; D = 2.5 } } }
        @{ Name = 'a column without any value'; Rows = { [PSCustomObject]@{ A = $null; B = 1 }; [PSCustomObject]@{ A = $null; B = 2 } } }
        @{ Name = 'numbers of different types, number and text'; Rows = { [PSCustomObject]@{ A = 1; B = 1 }; [PSCustomObject]@{ A = [long]2; B = 'n/a' }; [PSCustomObject]@{ A = 3; B = 3 } } }
        @{ Name = 'lists of none, one and several'; Rows = { [PSCustomObject]@{ A = @(); B = @(1); C = @('a', 'b'); D = [string[]]@('q') }; [PSCustomObject]@{ A = @('z'); B = @(2); C = @(); D = [string[]]@() } } }
        @{ Name = 'a later object lacks a property or has one more'; Rows = { [PSCustomObject]@{ A = 1; B = 'x' }; [PSCustomObject]@{ B = 'y' }; [PSCustomObject]@{ A = 3; B = 'z'; C = 'new' } } }
        @{ Name = 'a list of one object'; Rows = { [PSCustomObject]@{ A = @([PSCustomObject]@{ p = 1 }); B = @([System.Management.Automation.PSSerializer]::Deserialize([System.Management.Automation.PSSerializer]::Serialize([version]'15.2.1'))) } } }
        @{ Name = 'lists in lists'; Rows = { [PSCustomObject]@{ A = @(@(1, 2), @(3, 4)); B = @(, @(5)); C = @(, @()) } } }
        @{ Name = 'values wrapped in PSObject'; Rows = { foreach ($n in @(3, 1, 2 | Sort-Object)) { [PSCustomObject]@{ A = $n; B = (Write-Output $n); C = (Write-Output 'text'); E = (Get-Date '2026-12-22' | Write-Output) } } } }
        @{ Name = 'one row with one column'; Rows = { [PSCustomObject]@{ Only = 7 } } }
        @{ Name = 'enum, version, hashtable and nested object'; Rows = { [PSCustomObject]@{ A = [System.DayOfWeek]::Friday; B = [version]'15.2.1'; C = @{ k = 1 }; D = [PSCustomObject]@{ p = 1 } } } }
        @{ Name = 'culture dependent values as text'; Rows = { [PSCustomObject]@{ A = 1.5; B = [datetime]'2026-12-22 13:05:00' }; [PSCustomObject]@{ A = 'x'; B = 'y' } } }
    ) {
        $data = @(& $Rows)
        $new = ConvertTo-DataTable -Data $data
        Should -ActualValue $new -BeOfType ([System.Data.DataTable])
        @(Get-TableText $new) | Should -BeExactly @(Get-TableText (ConvertTo-DataTableBefore -Data $data))
    }

    It 'takes a list with one wrapped number, which failed before' {
        $data = @([PSCustomObject]@{ A = @(Write-Output 4) }, [PSCustomObject]@{ A = @(Write-Output 5) })
        { ConvertTo-DataTableBefore -Data $data } | Should -Throw
        $table = ConvertTo-DataTable -Data $data
        $table.Columns['A'].DataType | Should -Be ([int])
        $table.Rows[1]['A'] | Should -Be 5
    }

    It 'gives nothing for no data' {
        ConvertTo-DataTable -Data @() | Should -BeNullOrEmpty
        ConvertTo-DataTable -Data $null | Should -BeNullOrEmpty
    }

    It 'loads 5000 tracking events in seconds (25 s before on Windows PowerShell 5.1)' {
        $data = @(0..4999 | ForEach-Object { New-TrackRow $_ })
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        (ConvertTo-DataTable -Data $data).Rows.Count | Should -Be 5000
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 10
    }
}
