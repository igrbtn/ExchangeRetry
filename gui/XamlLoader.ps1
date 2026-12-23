<#
.SYNOPSIS
    Reads the XAML files of the window.
.DESCRIPTION
    XAML can create any object, so only files of the program folder are loaded.
.NOTES
    Version: 0.11.2
#>

function Import-Xaml {
    # From a stream: with an XmlNodeReader an error has no line number (T-35)
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    $stream = [System.IO.File]::OpenRead($Path)
    try { [System.Windows.Markup.XamlReader]::Load($stream) }
    catch {
        $ex = $_.Exception
        while ($ex.InnerException -and -not $ex.LineNumber) { $ex = $ex.InnerException }
        $line = $ex.LineNumber
        while ($ex.InnerException) { $ex = $ex.InnerException }
        throw "$Path, line ${line}: $($ex.Message)"
    }
    finally { $stream.Dispose() }
}

function Get-XamlElement {
    <#
    .SYNOPSIS
        Every named element of a loaded file as a hashtable. Each file has its own
        names: search from its root, not from the window.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Root, [Parameter(Mandatory)][string]$Path)

    $found = @{}
    foreach ($m in [regex]::Matches([System.IO.File]::ReadAllText($Path), 'x:Name="(\w+)"')) {
        $name = $m.Groups[1].Value
        # A name inside a template is not found this way
        $element = $Root.FindName($name)
        if ($element) { $found[$name] = $element }
    }
    $found
}
