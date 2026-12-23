# The skeleton of a module Export-PSSession writes (Windows PowerShell 5.1, taken from the
# lab): the functions around the session as they are there, two proxies, and stand-ins for
# New-PSSession and Invoke-Command that play the server. $global:FakeServer: Silent (no
# session can be opened), Quiet (none, and no error says why), Cut (the connection breaks in the next command), Refuse (the
# server answers the next command with an error), Opened (how many sessions were opened).
param($PSSessionOverride, $PSSessionOptionOverride)

$script:MyModule = $MyInvocation.MyCommand.ScriptBlock.Module
$script:NewPSSession = {
    Start-Sleep -Milliseconds ([int]$global:FakeServer.OpenMs)
    if ($global:FakeServer.Quiet) { return }
    if ($global:FakeServer.Silent) {
        $e = New-Object System.Management.Automation.Remoting.PSRemotingTransportException '[ex1] Connecting to remote server ex1 failed: WinRM cannot complete the operation.'
        Write-Error -ErrorRecord (New-Object System.Management.Automation.ErrorRecord $e, 'PSSessionOpenFailed', 'OpenError', $null)
        return
    }
    $global:FakeServer.Opened++
    [PSCustomObject]@{ Name = ''; State = 'Opened'; Runspace = [PSCustomObject]@{ RunspaceStateInfo = [PSCustomObject]@{ State = 'Opened' } } }
}
$script:InvokeCommand = {
    param([switch]$HideComputerName, $Session, $ArgumentList, $ScriptBlock)
    $global:FakeServer.Commands += "$($ArgumentList[0]) "
    if ($global:FakeServer.Cut) {
        $global:FakeServer.Cut = $false
        if ($global:FakeServer.Breaks) { $Session.State = 'Broken'; $Session.Runspace.RunspaceStateInfo.State = 'Broken' }
        $e = New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'Processing data from remote server ex1 failed: WinRM cannot complete the operation.'
        Write-Error -ErrorRecord (New-Object System.Management.Automation.ErrorRecord $e, 'JobFailure', 'OpenError', $null) -ErrorAction Stop
    }
    if ($global:FakeServer.Refuse) { throw (New-Object System.Management.Automation.RemoteException 'the queue does not exist') }
    if ($ArgumentList[0] -eq 'Get-Queue') { [PSCustomObject]@{ Identity = 'EX1\1'; Status = 'Ready' } }
}

$script:PSSession = $null
function Set-PSImplicitRemotingSession
{
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [AllowNull()]
        $PSSession,
        [Parameter(Mandatory = $false, Position = 1)]
        [bool] $createdByModule = $false)
    if ($PSSession -ne $null) { $script:PSSession = $PSSession }
}

function Get-PSImplicitRemotingSession
{
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]
        $commandName
    )
    if (($script:PSSession -eq $null) -or ($script:PSSession.Runspace.RunspaceStateInfo.State -ne 'Opened'))
    {
        Set-PSImplicitRemotingSession `
            -CreatedByModule $true `
            -PSSession ( & $script:NewPSSession )
    }
    if (($script:PSSession -eq $null) -or ($script:PSSession.Runspace.RunspaceStateInfo.State -ne 'Opened'))
    {
        throw 'No session has been associated with this implicit remoting module.'
    }
    return $script:PSSession
}

function Get-PSImplicitRemotingClientSideParameters
{
    param(
        [Parameter(Mandatory = $true, Position = 1)]
        $PSBoundParameters,
        [Parameter(Mandatory = $true, Position = 2)]
        $proxyForCmdlet)
    $clientSideParameters = @{}
    if ($PSBoundParameters.ContainsKey('AsJob')) { $null = $PSBoundParameters.Remove('AsJob') }
    return $clientSideParameters
}

foreach ($name in 'Get-Queue', 'Suspend-Message') {
    Set-Item "function:script:$name" {
    param(${ErrorAction}, ${Server}, ${Identity}, [switch]${Confirm}, [switch]${AsJob})
    Begin {
        try {
            $me = $MyInvocation.MyCommand.Name
            $positionalArguments = New-Object collections.arraylist
            $positionalArguments.AddRange($args)
            $clientSideParameters = Get-PSImplicitRemotingClientSideParameters $PSBoundParameters $True
            $scriptCmd = { & $script:InvokeCommand `
                            @clientSideParameters `
                            -HideComputerName `
                            -Session (Get-PSImplicitRemotingSession -CommandName $me) `
                            -Arg ($me, $PSBoundParameters, $positionalArguments) `
                            -Script { param($name, $boundParams, $unboundParams) & $name @boundParams @unboundParams } `
                         }
            $steppablePipeline = $scriptCmd.GetSteppablePipeline($myInvocation.CommandOrigin)
            $steppablePipeline.Begin($myInvocation.ExpectingInput, $ExecutionContext)
        } catch {
            throw
        }
    }
    Process { try { $steppablePipeline.Process($_) } catch { throw } }
    End { try { $steppablePipeline.End() } catch { throw } }
    }
}
Export-ModuleMember -Function 'Get-Queue', 'Suspend-Message'
