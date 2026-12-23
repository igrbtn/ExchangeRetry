# Functions of gui/ that the tests of the tabs replace, run for real. Off Windows the WPF
# and Windows Forms types they make are stand-ins; the dialog itself is one everywhere.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell', 'tabs/Logs') { . (Join-Path $script:RepoRoot "gui/$n.ps1") }
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
    if ($script:OnWindows) { Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms }
    elseif (-not ('System.Windows.Data.Binding' -as [type])) {
        Add-Type -IgnoreWarnings -WarningAction SilentlyContinue -TypeDefinition @'
using System;
namespace System.Windows { public class PropertyPath { public string Path { get; set; } } }
namespace System.Windows.Data {
  public enum BindingMode { TwoWay, OneWay }
  public class Binding { public Binding(string p) { Path = new System.Windows.PropertyPath { Path = p }; } public System.Windows.PropertyPath Path { get; set; } public BindingMode Mode { get; set; } }
}
namespace System.Windows.Controls {
  public enum DataGridLengthUnitType { Auto, Pixel, Star }
  public class DataGridLength {
    public DataGridLength(double v) : this(v, DataGridLengthUnitType.Pixel) {}
    public DataGridLength(double v, DataGridLengthUnitType t) { Value = v; UnitType = t; }
    public double Value { get; set; } public DataGridLengthUnitType UnitType { get; set; }
  }
  public class DataGridTextColumn {
    public object Header { get; set; } public object HeaderTemplate { get; set; } public System.Windows.Data.Binding Binding { get; set; }
    public string SortMemberPath { get; set; } public object ElementStyle { get; set; } public double MinWidth { get; set; } public DataGridLength Width { get; set; }
  }
}
'@
    }
    if (-not ('NotingDispatcher' -as [type])) {
        # The two overloads PowerShell has to choose from, as Dispatcher has them
        Add-Type -TypeDefinition @'
using System;
public class NotingDispatcher {
  public Delegate Code; public object[] Arguments;
  public object BeginInvoke(Delegate method, params object[] args) { Code = method; Arguments = args; return this; }
  public object BeginInvoke(Delegate method, DayOfWeek priority, params object[] args) { throw new Exception("not this one"); }
  public void Run() { Code.DynamicInvoke(Arguments); }
}
'@
    }
}

Describe 'Invoke-ShellLater' {
    BeforeEach {
        $script:Got = @()
        $script:App = @{ Window = [PSCustomObject]@{ Dispatcher = New-Object NotingDispatcher } }
        $script:Post = { param($Value) Invoke-ShellLater -Argument $Value -Code { param($x) $script:Got += , $x } }
    }

    It 'runs the code later, not at once' {
        & $script:Post 'a'
        $script:Got.Count | Should -Be 0
        $script:App.Window.Dispatcher.Run()
        $script:Got -join ',' | Should -Be 'a'
    }

    It 'the code gets the argument itself: <Kind>' -TestCases @(
        @{ Kind = 'a hashtable, as the question about the logging'; Value = @{ What = 'x' } }
        @{ Kind = 'a list of two'; Value = @(1, 2) }
        @{ Kind = 'a list of one'; Value = @(1) }
        @{ Kind = 'an empty list'; Value = @() }
    ) {
        & $script:Post $Value
        $script:App.Window.Dispatcher.Run()
        $script:Got.Count | Should -Be 1
        [object]::ReferenceEquals($script:Got[0], $Value) | Should -BeTrue
    }

    It 'no argument is nothing, not an error' {
        & $script:Post $null
        $script:App.Window.Dispatcher.Run()
        "$($script:Got.Count) $($null -eq $script:Got[0])" | Should -Be '1 True'
    }
}

Describe 'Get-FolderPath' {
    BeforeEach {
        $script:Steps = @()
        $script:Answer = 'OK'
        $script:App = @{ Window = if ($script:OnWindows) { New-Object System.Windows.Window } else { [PSCustomObject]@{ Id = 4711 } } }
        $script:Dialog = [PSCustomObject]@{ SelectedPath = 'D:\Logs [old]' }
        $script:Dialog | Add-Member ScriptMethod ShowDialog { param($owner) $script:Steps += "show $($null -ne $owner) $($owner.Handle)"; if ($script:Answer -eq 'throw') { throw 'no dialog' }; $script:Answer }
        $script:Dialog | Add-Member ScriptMethod Dispose { $script:Steps += 'dispose' }
        Mock New-Object { $script:Dialog } -ParameterFilter { $TypeName -eq 'System.Windows.Forms.FolderBrowserDialog' }
        if (-not $script:OnWindows) {
            Mock Add-Type {}
            Mock New-Object {
                $o = [PSCustomObject]@{ Handle = 0 }
                $o | Add-Member ScriptMethod AssignHandle { param($h) $this.Handle = $h }
                $o | Add-Member ScriptMethod ReleaseHandle { $script:Steps += 'release'; $this.Handle = 0 }
                $o
            } -ParameterFilter { $TypeName -eq 'System.Windows.Forms.NativeWindow' }
            Mock New-Object { [PSCustomObject]@{ Handle = @($ArgumentList)[0].Id } } -ParameterFilter { $TypeName -eq 'System.Windows.Interop.WindowInteropHelper' }
        }
    }

    It 'OK gives the folder as it is' {
        Get-FolderPath | Should -Be 'D:\Logs [old]'
        $script:Steps[-1] | Should -Be 'dispose'
    }

    It 'starts where it is told, else as Windows has it' {
        $script:Dialog.SelectedPath = ''
        Get-FolderPath | Should -Be ''
        Get-FolderPath -Start '\\EX1\C$\Logs [x]' | Should -Be '\\EX1\C$\Logs [x]'
    }

    It 'Cancel gives nothing' {
        $script:Answer = 'Cancel'
        Get-FolderPath | Should -BeNullOrEmpty
        $script:Steps[-1] | Should -Be 'dispose'
    }

    It 'a dialog that fails is let go as well' {
        $script:Answer = 'throw'
        { Get-FolderPath } | Should -Throw '*no dialog*'
        $script:Steps[-1] | Should -Be 'dispose'
    }

    It 'the dialog belongs to the window, and the handle is released' -Skip:$script:OnWindows {
        $null = Get-FolderPath
        $script:Steps -join '; ' | Should -Be 'show True 4711; release; dispose'
    }
}

Describe 'New-LogGridColumn' {
    BeforeAll {
        # Objects of the types the properties have on Windows
        $script:NewStyle = { param([string]$Name) if ($script:OnWindows) { New-Object System.Windows.Style } else { $Name } }
        $script:Styles = @{ Text = & $script:NewStyle 'text'; Number = & $script:NewStyle 'number'; Head = if ($script:OnWindows) { New-Object System.Windows.DataTemplate } else { 'head' } }
        $script:App = @{ Logs = @{ Styles = $script:Styles } }
        $script:Column = { param([string]$Field, [double]$Width) [PSCustomObject]@{ Field = $Field; Name = $Field -replace '/', '_'; Width = $Width; MinWidth = 60 } }
    }

    It 'is bound in brackets, one way, and sorts by the name of the column' {
        $c = New-LogGridColumn -Column (& $script:Column 'date/time-x_y' 150)
        "$($c.Binding.Path.Path) $($c.Binding.Mode) $($c.SortMemberPath) $($c.Header)" | Should -Be '[date_time-x_y] OneWay date_time-x_y date/time-x_y'
        [object]::ReferenceEquals($c.HeaderTemplate, $script:Styles.Head) | Should -BeTrue
    }

    It 'numbers have the style of numbers, everything else that of text' {
        [object]::ReferenceEquals((New-LogGridColumn -Column (& $script:Column 'n' 80) -IsNumber $true).ElementStyle, $script:Styles.Number) | Should -BeTrue
        [object]::ReferenceEquals((New-LogGridColumn -Column (& $script:Column 't' 80) -IsNumber $false).ElementStyle, $script:Styles.Text) | Should -BeTrue
    }

    It 'has its width, or takes the rest with a minimum' {
        $c = New-LogGridColumn -Column (& $script:Column 'a' 150)
        "$($c.Width.Value) $($c.Width.UnitType) $($c.MinWidth)" | Should -Be '150 Pixel 60'
        $c = New-LogGridColumn -Column (& $script:Column 'a' 0)
        "$($c.Width.Value) $($c.Width.UnitType) $($c.MinWidth)" | Should -Be '1 Star 60'
    }
}

Describe 'Set-GridTable' {
    BeforeAll {
        $script:NewTable = {
            param([string[]]$Key)
            $t = New-Object System.Data.DataTable
            foreach ($n in 'RowKey', 'Text') { [void]$t.Columns.Add($n) }
            foreach ($k in $Key) { [void]$t.Rows.Add($k, "text of $k") }
            , $t
        }
        # What the function uses of a DataGrid. A new ItemsSource drops selection and sorting
        $script:NewGrid = {
            param([string]$Mode)
            $items = Add-Member -InputObject ([System.Collections.ArrayList]@()) NoteProperty SortDescriptions ([System.Collections.ArrayList]@()) -PassThru
            $g = [PSCustomObject]@{ Name = 'Grid'; SelectionMode = $Mode; Items = $items; Source = $null; SelectedItem = $null; SelectedItems = @(); CurrentItem = $null; CurrentColumn = $null; Columns = @(); IsKeyboardFocusWithin = $false; Template = $null; All = 0 }
            $g | Add-Member ScriptProperty ItemsSource { , $this.Source } {
                param($v)
                $this.Source = $v; $this.SelectedItem = $null; $this.SelectedItems = @()
                $this.Items.Clear(); $this.Items.SortDescriptions.Clear()
                if ($null -ne $v) { foreach ($row in $v) { [void]$this.Items.Add($row) } }
            }
            $g | Add-Member ScriptMethod SelectAll { $this.All++; $this.SelectedItems = @($this.Items) }
            $g
        }
        $script:Select = { param($Grid, [int[]]$Index) $Grid.SelectedItems = @(foreach ($i in $Index) { $Grid.Items[$i] }); $Grid.SelectedItem = $Grid.SelectedItems[0] }
    }
    BeforeEach {
        $script:App = @{ FillingGrid = $false; GridSort = @{} }
        # Uses protected methods of WPF
        Mock Add-GridSelection { $Grid.SelectedItems = @($Row); $Grid.SelectedItem = $Row[0] }
    }

    It 'a single selected row is selected again by its key: <Mode>' -TestCases @(@{ Mode = 'Single' }, @{ Mode = 'Extended' }) {
        $grid = & $script:NewGrid $Mode
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b', 'c')
        & $script:Select $grid 1
        $new = & $script:NewTable 'new', 'a', 'B', 'c'
        Set-GridTable -Grid $grid -Table $new
        "$($grid.SelectedItem['RowKey']) $($script:App.FillingGrid)" | Should -Be 'B False'
        # The row of the new table, not the one that was selected
        [object]::ReferenceEquals($grid.SelectedItem.Row.Table, $new) | Should -BeTrue
    }

    It 'several rows stay selected, one that is gone does not, a new one is not selected' {
        $grid = & $script:NewGrid 'Extended'
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b', 'c')
        & $script:Select $grid 0, 1, 2
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'new', 'a', 'c')
        @($grid.SelectedItems | ForEach-Object { $_['RowKey'] }) -join ',' | Should -Be 'a,c'
        $grid.All | Should -Be 0
    }

    It 'nothing selected: nothing is selected after it' {
        $grid = & $script:NewGrid 'Extended'
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a')
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b')
        "$($null -eq $grid.SelectedItem) $(@($grid.SelectedItems).Count)" | Should -Be 'True 0'
    }

    It 'the sorting comes back after an empty table, and the filter counts' {
        $grid = & $script:NewGrid 'Single'
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a')
        [void]$grid.Items.SortDescriptions.Add([PSCustomObject]@{ PropertyName = 'Text'; Direction = 'Descending' })
        Set-GridTable -Grid $grid
        $grid.Items.Count | Should -Be 0
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b') -Filter "Text LIKE '%of b%'"
        "$($grid.Items.Count) $($grid.Items[0]['RowKey']) $($grid.Items.SortDescriptions[0].PropertyName)" | Should -Be '1 b Text'
    }
}
