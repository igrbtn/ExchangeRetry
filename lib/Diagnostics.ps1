<#
.SYNOPSIS
    Diagnostic functions for Exchange transport: DNS, transport rules,
    certificates, connectivity logs.
.DESCRIPTION
    Dot-source this file to import DNS mail diagnostics (MX/SPF/DKIM/DMARC),
    transport rule inspection and certificate monitoring.
.NOTES
    Version: 0.11.3
#>

# ===============================================================================
# DNS DIAGNOSTICS
# ===============================================================================

function Get-DnsMxRecord {
    <#
    .SYNOPSIS
        Resolve MX records for a domain.
    .PARAMETER Domain
        The domain to query MX records for.
    .PARAMETER DnsServer
        Optional DNS server to query (e.g. 8.8.8.8 for the external view).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Domain,

        [string]$DnsServer,

        # Gets the queries the resolver did not answer (Add-DnsUnread)
        [System.Collections.IList]$Unread
    )

    $dns = @{}
    if ($DnsServer) { $dns['Server'] = $DnsServer }

    try {
        $mxRecords = Resolve-DnsName -Name $Domain -Type MX -ErrorAction Stop @dns |
            Where-Object { $_.QueryType -eq 'MX' }

        if (-not $mxRecords) {
            Write-Warning "No MX records found for '$Domain'."
            return @()
        }

        $results = foreach ($mx in $mxRecords | Sort-Object Preference) {
            $ip = $null
            try {
                $aRecord = Resolve-DnsName -Name $mx.NameExchange -Type A -ErrorAction Stop @dns |
                    Where-Object { $_.QueryType -eq 'A' } | Select-Object -First 1
                $ip = $aRecord.IPAddress
            }
            catch {
                Add-DnsUnread -Unread $Unread -Part "address of $($mx.NameExchange)" -ErrorRecord $_
                Write-Verbose "Could not resolve A record for $($mx.NameExchange): $_"
            }

            [PSCustomObject]@{
                Domain     = $Domain
                Priority   = $mx.Preference
                MailServer = $mx.NameExchange
                IP         = $ip
            }
        }
        return $results
    }
    catch {
        Add-DnsUnread -Unread $Unread -Part 'MX' -ErrorRecord $_
        Write-Warning "Failed to resolve MX for '$Domain': $_"
        return @()
    }
}

function Get-DnsSpfRecord {
    <#
    .SYNOPSIS
        Get and parse SPF TXT record for a domain.
    .PARAMETER Domain
        The domain to query SPF for.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Domain,

        [string]$DnsServer,

        # Gets the queries the resolver did not answer (Add-DnsUnread)
        [System.Collections.IList]$Unread
    )

    $dns = @{}
    if ($DnsServer) { $dns['Server'] = $DnsServer }

    try {
        $txtRecords = Resolve-DnsName -Name $Domain -Type TXT -ErrorAction Stop @dns |
            Where-Object { $_.QueryType -eq 'TXT' }

        $spfRecord = $txtRecords | Where-Object {
            $_.Strings -join '' -match '^v=spf1'
        } | Select-Object -First 1

        if (-not $spfRecord) {
            Write-Warning "No SPF record found for '$Domain'."
            return [PSCustomObject]@{
                Domain     = $Domain
                Record     = $null
                Mechanisms = @()
                Qualifier  = $null
            }
        }

        $raw = ($spfRecord.Strings -join '')
        $tokens = $raw -split '\s+' | Where-Object { $_ -and $_ -ne 'v=spf1' }

        $mechanisms = @()
        $allQualifier = $null

        foreach ($token in $tokens) {
            $qualifier = '+'
            $mechanism = $token

            if ($token -match '^([+\-~?])(.+)$') {
                $qualifier = $Matches[1]
                $mechanism = $Matches[2]
            }

            if ($mechanism -match '^all$') {
                $allQualifier = $qualifier
            }

            $mechanisms += [PSCustomObject]@{
                Qualifier = $qualifier
                Mechanism = $mechanism
                Raw       = $token
            }
        }

        return [PSCustomObject]@{
            Domain     = $Domain
            Record     = $raw
            Mechanisms = $mechanisms
            Qualifier  = $allQualifier
        }
    }
    catch {
        Add-DnsUnread -Unread $Unread -Part 'SPF' -ErrorRecord $_
        Write-Warning "Failed to query SPF for '$Domain': $_"
        return [PSCustomObject]@{
            Domain     = $Domain
            Record     = $null
            Mechanisms = @()
            Qualifier  = $null
        }
    }
}

function Get-DnsDkimRecord {
    <#
    .SYNOPSIS
        Get DKIM TXT record for a domain.
    .PARAMETER Domain
        The domain to query DKIM for.
    .PARAMETER Selector
        DKIM selector (default: tries common selectors).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Domain,

        [string]$Selector = 'default',

        [string]$DnsServer,

        # Gets the queries the resolver did not answer (Add-DnsUnread)
        [System.Collections.IList]$Unread
    )

    $dns = @{}
    if ($DnsServer) { $dns['Server'] = $DnsServer }

    $selectors = if ($Selector -ne 'default') {
        @($Selector)
    }
    else {
        @('default', 'selector1', 'selector2', 'google', 'k1')
    }

    # Selectors without an answer; of no interest once another one has the record
    $silent = New-Object System.Collections.ArrayList
    foreach ($sel in $selectors) {
        $dkimName = "$sel._domainkey.$Domain"
        try {
            $txtRecords = Resolve-DnsName -Name $dkimName -Type TXT -ErrorAction Stop @dns |
                Where-Object { $_.QueryType -eq 'TXT' }

            if (-not $txtRecords) { continue }

            $raw = ($txtRecords[0].Strings -join '')

            $keyType = $null
            if ($raw -match 'k=([^;]+)') { $keyType = $Matches[1].Trim() }

            $keyData = $null
            if ($raw -match 'p=([^;]+)') { $keyData = $Matches[1].Trim() }

            return [PSCustomObject]@{
                Domain   = $Domain
                Selector = $sel
                Record   = $raw
                KeyType  = $keyType
                KeyData  = $keyData
            }
        }
        catch {
            Add-DnsUnread -Unread $silent -Part 'DKIM' -ErrorRecord $_
            Write-Verbose "No DKIM record at '$dkimName': $_"
        }
    }

    if ($null -ne $Unread) { foreach ($s in $silent) { [void]$Unread.Add($s) } }
    Write-Warning "No DKIM record found for '$Domain' (tried selectors: $($selectors -join ', '))."
    return [PSCustomObject]@{
        Domain   = $Domain
        Selector = $null
        Record   = $null
        KeyType  = $null
        KeyData  = $null
    }
}

function Get-DnsDmarcRecord {
    <#
    .SYNOPSIS
        Get and parse _dmarc TXT record for a domain.
    .PARAMETER Domain
        The domain to query DMARC for.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Domain,

        [string]$DnsServer,

        # Gets the queries the resolver did not answer (Add-DnsUnread)
        [System.Collections.IList]$Unread
    )

    $dns = @{}
    if ($DnsServer) { $dns['Server'] = $DnsServer }

    try {
        $dmarcName = "_dmarc.$Domain"
        $txtRecords = Resolve-DnsName -Name $dmarcName -Type TXT -ErrorAction Stop @dns |
            Where-Object { $_.QueryType -eq 'TXT' }

        $dmarcRecord = $txtRecords | Where-Object {
            $_.Strings -join '' -match '^v=DMARC1'
        } | Select-Object -First 1

        if (-not $dmarcRecord) {
            Write-Warning "No DMARC record found for '$Domain'."
            return [PSCustomObject]@{
                Domain          = $Domain
                Record          = $null
                Policy          = $null
                SubdomainPolicy = $null
                Percentage      = $null
                ReportUri       = $null
                ForensicUri     = $null
                DkimAlignment   = $null
                SpfAlignment    = $null
            }
        }

        $raw = ($dmarcRecord.Strings -join '')

        $policy          = if ($raw -match '\bp=([^;]+)')    { $Matches[1].Trim() } else { $null }
        $subPolicy       = if ($raw -match '\bsp=([^;]+)')   { $Matches[1].Trim() } else { $null }
        $pct             = if ($raw -match '\bpct=([^;]+)')  { $Matches[1].Trim() } else { $null }
        # A malformed record was read all the same
        if ($null -ne $pct) { $pct = if ($null -ne ($pct -as [int])) { [int]$pct } else { "$pct (not a number)" } }
        $rua             = if ($raw -match '\brua=([^;]+)')  { $Matches[1].Trim() } else { $null }
        $ruf             = if ($raw -match '\bruf=([^;]+)')  { $Matches[1].Trim() } else { $null }
        $adkim           = if ($raw -match '\badkim=([^;]+)') { $Matches[1].Trim() } else { $null }
        $aspf            = if ($raw -match '\baspf=([^;]+)')  { $Matches[1].Trim() } else { $null }

        return [PSCustomObject]@{
            Domain          = $Domain
            Record          = $raw
            Policy          = $policy
            SubdomainPolicy = $subPolicy
            Percentage      = $pct
            ReportUri       = $rua
            ForensicUri     = $ruf
            DkimAlignment   = $adkim
            SpfAlignment    = $aspf
        }
    }
    catch {
        Add-DnsUnread -Unread $Unread -Part 'DMARC' -ErrorRecord $_
        Write-Warning "Failed to query DMARC for '$Domain': $_"
        return [PSCustomObject]@{
            Domain          = $Domain
            Record          = $null
            Policy          = $null
            SubdomainPolicy = $null
            Percentage      = $null
            ReportUri       = $null
            ForensicUri     = $null
            DkimAlignment   = $null
            SpfAlignment    = $null
        }
    }
}

function Get-DnsAutodiscoverRecord {
    <#
    .SYNOPSIS
        Resolve Autodiscover records for a domain:
        autodiscover.<domain> (A/CNAME) and _autodiscover._tcp.<domain> (SRV).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Domain,

        [string]$DnsServer,

        # Gets the queries the resolver did not answer (Add-DnsUnread)
        [System.Collections.IList]$Unread
    )

    $dns = @{}
    if ($DnsServer) { $dns['Server'] = $DnsServer }

    $hostName = "autodiscover.$Domain"
    $cname = $null
    $ips = @()
    try {
        $res = Resolve-DnsName -Name $hostName -Type A -ErrorAction Stop @dns
        $cname = ($res | Where-Object { $_.QueryType -eq 'CNAME' } | Select-Object -First 1).NameHost
        $ips = @($res | Where-Object { $_.QueryType -in @('A', 'AAAA') } | ForEach-Object { $_.IPAddress })
    }
    catch {
        Add-DnsUnread -Unread $Unread -Part 'Autodiscover' -ErrorRecord $_
        Write-Verbose "No A/CNAME record for '$hostName': $_"
    }

    $srv = $null
    try {
        $srvRec = Resolve-DnsName -Name "_autodiscover._tcp.$Domain" -Type SRV -ErrorAction Stop @dns |
            Where-Object { $_.Type -eq 'SRV' } | Select-Object -First 1
        if ($srvRec) {
            $srv = [PSCustomObject]@{
                Target   = $srvRec.NameTarget
                Port     = $srvRec.Port
                Priority = $srvRec.Priority
            }
        }
    }
    catch {
        Add-DnsUnread -Unread $Unread -Part 'Autodiscover' -ErrorRecord $_
        Write-Verbose "No SRV record for '_autodiscover._tcp.$Domain': $_"
    }

    return [PSCustomObject]@{
        Domain      = $Domain
        HostName    = $hostName
        CName       = $cname
        IPAddresses = $ips
        SRV         = $srv
        Found       = ([bool]$cname -or $ips.Count -gt 0 -or $null -ne $srv)
    }
}

function Get-DnsErrorKind {
    <#
    .SYNOPSIS
        What a failed Resolve-DnsName means: NoName and NoRecord are answers of the
        resolver, Unread is none (time out, refused, server failure).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$ErrorRecord)

    # 9003 DNS_ERROR_RCODE_NAME_ERROR, 9501 DNS_INFO_NO_RECORDS
    $code = $ErrorRecord.Exception.NativeErrorCode
    if ($code -eq 9003 -or $ErrorRecord.FullyQualifiedErrorId -match 'RCODE_NAME_ERROR') { 'NoName' }
    elseif ($code -eq 9501 -or $ErrorRecord.FullyQualifiedErrorId -match 'INFO_NO_RECORDS') { 'NoRecord' }
    else { 'Unread' }
}

function Add-DnsUnread {
    # Note a query without an answer: Part of the check and Reason. Without a list nothing
    [CmdletBinding()]
    param([AllowNull()][System.Collections.IList]$Unread, [Parameter(Mandatory)][string]$Part, [Parameter(Mandatory)]$ErrorRecord)
    if ($null -eq $Unread -or (Get-DnsErrorKind -ErrorRecord $ErrorRecord) -ne 'Unread') { return }
    [void]$Unread.Add([PSCustomObject]@{ Part = $Part; Reason = $(if ("$ErrorRecord") { "$ErrorRecord" } else { 'no answer' }) })
}

function Get-DomainMailRead {
    <#
    .SYNOPSIS
        Test-DomainMailHealth that tells an answer from silence: Result, or Error when
        the resolver does not answer about the domain at all; Reached says that it was
        there but refused or failed. A name it does not know has the health
        'No such name', a check with unread parts 'Incomplete'.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Domain, [string]$DnsServer)

    $dns = @{}
    if ($DnsServer) { $dns['Server'] = $DnsServer }
    $kind = ''
    # Asked once before the rest: every query to a silent resolver waits for its time out
    try { $null = Resolve-DnsName -Name $Domain -Type MX -ErrorAction Stop @dns }
    catch {
        $kind = Get-DnsErrorKind -ErrorRecord $_
        if ($kind -eq 'Unread') {
            # 9001 to 9018 are the reply codes of a DNS server
            $reached = $_.FullyQualifiedErrorId -match 'DNS_ERROR_RCODE' -or $_.Exception.NativeErrorCode -in 9001..9018
            return @{ Result = $null; Error = $(if ("$_") { "$_" } else { 'no answer' }); Reached = $reached }
        }
    }
    $unread = New-Object System.Collections.ArrayList
    $result = Test-DomainMailHealth -Domain $Domain -DnsServer $DnsServer -Unread $unread
    if ($unread.Count -gt 0) { $result.Health = 'Incomplete' }
    elseif ($kind -eq 'NoName') { $result.Health = 'No such name' }
    @{ Result = $result; Error = $null }
}

function Test-DomainMailHealth {
    <#
    .SYNOPSIS
        Run all DNS mail checks (MX, SPF, DKIM, DMARC, Autodiscover) and return
        a health assessment.
    .PARAMETER Domain
        The domain to check.
    .PARAMETER DkimSelector
        DKIM selector to use (default: tries common selectors).
    .PARAMETER DnsServer
        Optional DNS server for the lookup (e.g. 8.8.8.8 for the external view;
        omit to use the system resolver - the internal view).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Domain,

        [string]$DkimSelector = 'default',

        [string]$DnsServer,

        # Gets the queries the resolver did not answer; their parts are not called missing
        [System.Collections.IList]$Unread
    )

    $dns = @{ Unread = $Unread }
    if ($DnsServer) { $dns['DnsServer'] = $DnsServer }
    $missing = { param($part, $text) if (@($Unread | Where-Object { $_.Part -eq $part }).Count -gt 0) { "$part not read" } else { $text } }

    $mx    = Get-DnsMxRecord    -Domain $Domain @dns
    $spf   = Get-DnsSpfRecord   -Domain $Domain @dns
    $dkim  = Get-DnsDkimRecord  -Domain $Domain -Selector $DkimSelector @dns
    $dmarc = Get-DnsDmarcRecord -Domain $Domain @dns
    $autod = Get-DnsAutodiscoverRecord -Domain $Domain @dns

    # --- Health assessment ---
    $issues = @()

    $hasMx = ($mx | Measure-Object).Count -gt 0
    if (-not $hasMx) { $issues += & $missing 'MX' 'No MX records' }

    $hasSpf = [bool]$spf.Record
    if (-not $hasSpf) {
        $issues += & $missing 'SPF' 'No SPF record'
    }
    elseif ($spf.Qualifier -eq '+') {
        $issues += 'SPF too permissive (+all)'
    }

    $hasDkim = [bool]$dkim.Record
    if (-not $hasDkim) { $issues += & $missing 'DKIM' 'No DKIM record found' }

    $hasDmarc = [bool]$dmarc.Record
    if (-not $hasDmarc) {
        $issues += & $missing 'DMARC' 'No DMARC record'
    }
    elseif ($dmarc.Policy -eq 'none') {
        $issues += 'DMARC policy is none (monitor only)'
    }

    if (-not $autod.Found) {
        $issues += & $missing 'Autodiscover' 'No Autodiscover record (A/CNAME or SRV)'
    }

    $health = if ($issues.Count -eq 0) {
        'Good'
    }
    elseif (-not $hasMx -or ($hasSpf -and $spf.Qualifier -eq '+') -or (-not $hasDmarc)) {
        'Bad'
    }
    else {
        'Warning'
    }

    return [PSCustomObject]@{
        Domain       = $Domain
        DnsServer    = $DnsServer
        MX           = $mx
        SPF          = $spf
        DKIM         = $dkim
        DMARC        = $dmarc
        Autodiscover = $autod
        Health       = $health
        Issues       = $issues
        Unread       = @($Unread | Where-Object { $_ })
    }
}

# ===============================================================================
# TRANSPORT RULES
# ===============================================================================

function Get-ExchangeTransportRules {
    <#
    .SYNOPSIS
        Retrieve Exchange transport rules with formatted details.
    #>
    [CmdletBinding()]
    param()

    try {
        $rules = Get-TransportRule -ErrorAction Stop

        if (-not $rules) {
            Write-Warning "No transport rules found."
            return @()
        }

        $results = foreach ($rule in $rules) {
            # Format conditions
            $conditions = @()
            if ($rule.SentTo)                { $conditions += "SentTo: $($rule.SentTo -join ', ')" }
            if ($rule.SentToScope)           { $conditions += "SentToScope: $($rule.SentToScope)" }
            if ($rule.From)                  { $conditions += "From: $($rule.From -join ', ')" }
            if ($rule.FromScope)             { $conditions += "FromScope: $($rule.FromScope)" }
            if ($rule.SubjectContainsWords)  { $conditions += "SubjectContains: $($rule.SubjectContainsWords -join ', ')" }
            if ($rule.FromMemberOf)          { $conditions += "FromMemberOf: $($rule.FromMemberOf -join ', ')" }
            if ($rule.SentToMemberOf)        { $conditions += "SentToMemberOf: $($rule.SentToMemberOf -join ', ')" }
            if ($rule.HeaderContainsMessageHeader) {
                $conditions += "HeaderContains: $($rule.HeaderContainsMessageHeader)=$($rule.HeaderContainsWords -join ', ')"
            }

            # Format actions
            $actions = @()
            if ($rule.RejectMessageReasonText)   { $actions += "Reject: $($rule.RejectMessageReasonText)" }
            if ($rule.AddToRecipients)           { $actions += "AddRecipient: $($rule.AddToRecipients -join ', ')" }
            if ($rule.CopyTo)                    { $actions += "CopyTo: $($rule.CopyTo -join ', ')" }
            if ($rule.BlindCopyTo)               { $actions += "BccTo: $($rule.BlindCopyTo -join ', ')" }
            if ($rule.RedirectMessageTo)         { $actions += "Redirect: $($rule.RedirectMessageTo -join ', ')" }
            if ($rule.PrependSubject)             { $actions += "PrependSubject: $($rule.PrependSubject)" }
            if ($rule.SetHeaderName)             { $actions += "SetHeader: $($rule.SetHeaderName)=$($rule.SetHeaderValue)" }
            if ($rule.ApplyClassification)       { $actions += "Classification: $($rule.ApplyClassification)" }
            if ($rule.SetSCL -ne $null)          { $actions += "SetSCL: $($rule.SetSCL)" }
            if ($rule.DeleteMessage)             { $actions += "DeleteMessage" }

            # Format exceptions
            $exceptions = @()
            if ($rule.ExceptIfSentTo)           { $exceptions += "ExceptSentTo: $($rule.ExceptIfSentTo -join ', ')" }
            if ($rule.ExceptIfFrom)             { $exceptions += "ExceptFrom: $($rule.ExceptIfFrom -join ', ')" }
            if ($rule.ExceptIfSubjectContainsWords) {
                $exceptions += "ExceptSubject: $($rule.ExceptIfSubjectContainsWords -join ', ')"
            }

            [PSCustomObject]@{
                Name                = $rule.Name
                State               = $rule.State
                Priority            = $rule.Priority
                Mode                = $rule.Mode
                SentTo              = $rule.SentTo
                SentToScope         = $rule.SentToScope
                From                = $rule.From
                FromScope           = $rule.FromScope
                SubjectContainsWords = $rule.SubjectContainsWords
                Actions             = ($actions -join '; ')
                Conditions          = ($conditions -join '; ')
                Exceptions          = ($exceptions -join '; ')
            }
        }
        return $results
    }
    catch {
        # An empty list would read as 'no rules' (B4)
        throw "Failed to get transport rules: $(Get-FailureReason $_)"
    }
}

function Get-TransportRuleReport {
    <#
    .SYNOPSIS
        Generate a text report of Exchange transport rules.
    #>
    [CmdletBinding()]
    param()

    $rules = Get-ExchangeTransportRules
    $sb = [System.Text.StringBuilder]::new()

    [void]$sb.AppendLine("=" * 70)
    [void]$sb.AppendLine("TRANSPORT RULES REPORT")
    [void]$sb.AppendLine("Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    [void]$sb.AppendLine("=" * 70)

    if (-not $rules -or ($rules | Measure-Object).Count -eq 0) {
        [void]$sb.AppendLine("`nNo transport rules found.")
        return $sb.ToString()
    }

    $total    = ($rules | Measure-Object).Count
    $enabled  = ($rules | Where-Object { $_.State -eq 'Enabled' } | Measure-Object).Count
    $disabled = $total - $enabled

    [void]$sb.AppendLine("`nSummary:")
    [void]$sb.AppendLine("  Total rules : $total")
    [void]$sb.AppendLine("  Enabled     : $enabled")
    [void]$sb.AppendLine("  Disabled    : $disabled")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("-" * 70)

    foreach ($rule in $rules) {
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("Rule: $($rule.Name)")
        [void]$sb.AppendLine("  State      : $($rule.State)")
        [void]$sb.AppendLine("  Priority   : $($rule.Priority)")
        [void]$sb.AppendLine("  Mode       : $($rule.Mode)")

        if ($rule.Conditions) {
            [void]$sb.AppendLine("  Conditions : $($rule.Conditions)")
        }
        if ($rule.Actions) {
            [void]$sb.AppendLine("  Actions    : $($rule.Actions)")
        }
        if ($rule.Exceptions) {
            [void]$sb.AppendLine("  Exceptions : $($rule.Exceptions)")
        }
        [void]$sb.AppendLine("  " + ("-" * 66))
    }

    return $sb.ToString()
}

# ===============================================================================
# CERTIFICATE MONITORING
# ===============================================================================

function Get-ExchangeCertificates {
    <#
    .SYNOPSIS
        Get Exchange certificates with expiry status.
    .PARAMETER ExpiryWarningDays
        Number of days before expiry to flag as 'Expiring' (default: 30).
    .PARAMETER Server
        Whose certificates. Without it those of the server the session runs on.
    #>
    [CmdletBinding()]
    param(
        [int]$ExpiryWarningDays = 30,

        [string]$Server
    )

    $from = @{}
    if ($Server) { $from['Server'] = $Server }
    try {
        $certs = Get-ExchangeCertificate -ErrorAction Stop @from

        if (-not $certs) {
            Write-Warning "No Exchange certificates found."
            return @()
        }

        $now = Get-Date
        $results = foreach ($cert in $certs) {
            $daysUntil = ($cert.NotAfter - $now).Days
            $status = if ($daysUntil -lt 0) {
                'Expired'
            }
            elseif ($daysUntil -le $ExpiryWarningDays) {
                'Expiring'
            }
            else {
                'Valid'
            }

            [PSCustomObject]@{
                Thumbprint     = $cert.Thumbprint
                Subject        = $cert.Subject
                Issuer         = $cert.Issuer
                NotBefore      = $cert.NotBefore
                NotAfter       = $cert.NotAfter
                DaysUntilExpiry = $daysUntil
                Status         = $status
                Services       = $cert.Services
                IsSelfSigned   = $cert.IsSelfSigned
            }
        }
        return $results
    }
    catch {
        # An empty list would read as 'no certificates' (B4)
        throw "Failed to get Exchange certificates: $(Get-FailureReason $_)"
    }
}

function Get-ConnectorCertificateBindings {
    <#
    .SYNOPSIS
        Show certificate bindings for Send and Receive connectors. What could not
        be read is a warning and, when given, added to the -Failures list.
    .PARAMETER Server
        Whose certificates. Without it those of the server the session runs on.
    #>
    [CmdletBinding()]
    param([System.Collections.IList]$Failures, [string]$Server)

    $from = @{}
    if ($Server) { $from['Server'] = $Server }
    try {
        $certs = Get-ExchangeCertificate -ErrorAction Stop @from
        $certLookup = @{}
        foreach ($cert in $certs) {
            $certLookup[$cert.Thumbprint] = $cert
        }
    }
    catch {
        Write-Warning "Failed to get certificates: $_"
        if ($null -ne $Failures) { [void]$Failures.Add("Failed to get certificates: $(Get-FailureReason $_)") }
        $certLookup = @{}
    }

    $bindings = @()

    # Send connectors
    try {
        $sendConnectors = Get-SendConnector -ErrorAction Stop
        foreach ($conn in $sendConnectors) {
            $tlsCertName = $conn.TlsCertificateName
            $matchedCert = $null

            if ($tlsCertName) {
                # TlsCertificateName format: <I>issuer<S>subject
                $issuer  = $null
                $subject = $null
                if ($tlsCertName -match '<I>(.+)<S>(.+)') {
                    $issuer  = $Matches[1]
                    $subject = $Matches[2]
                }

                foreach ($cert in $certs) {
                    if ($cert.Issuer -eq $issuer -and $cert.Subject -eq $subject) {
                        $matchedCert = $cert
                        break
                    }
                }
            }

            $bindings += [PSCustomObject]@{
                ConnectorType    = 'Send'
                ConnectorName    = $conn.Name
                TlsCertName      = $tlsCertName
                CertThumbprint   = if ($matchedCert) { $matchedCert.Thumbprint } else { $null }
                CertSubject      = if ($matchedCert) { $matchedCert.Subject }    else { $null }
                CertExpiry       = if ($matchedCert) { $matchedCert.NotAfter }   else { $null }
                CertStatus       = if ($matchedCert) {
                    $days = ($matchedCert.NotAfter - (Get-Date)).Days
                    if ($days -lt 0) { 'Expired' } elseif ($days -le 30) { 'Expiring' } else { 'Valid' }
                } else { 'Unknown' }
            }
        }
    }
    catch {
        Write-Warning "Failed to get send connectors: $_"
        if ($null -ne $Failures) { [void]$Failures.Add("Failed to get send connectors: $(Get-FailureReason $_)") }
    }

    # Receive connectors
    try {
        $recvConnectors = Get-ReceiveConnector -ErrorAction Stop
        foreach ($conn in $recvConnectors) {
            $tlsCertName = $conn.TlsCertificateName
            $matchedCert = $null

            if ($tlsCertName) {
                $issuer  = $null
                $subject = $null
                if ($tlsCertName -match '<I>(.+)<S>(.+)') {
                    $issuer  = $Matches[1]
                    $subject = $Matches[2]
                }

                foreach ($cert in $certs) {
                    if ($cert.Issuer -eq $issuer -and $cert.Subject -eq $subject) {
                        $matchedCert = $cert
                        break
                    }
                }
            }

            $bindings += [PSCustomObject]@{
                ConnectorType    = 'Receive'
                ConnectorName    = $conn.Identity
                TlsCertName      = $tlsCertName
                CertThumbprint   = if ($matchedCert) { $matchedCert.Thumbprint } else { $null }
                CertSubject      = if ($matchedCert) { $matchedCert.Subject }    else { $null }
                CertExpiry       = if ($matchedCert) { $matchedCert.NotAfter }   else { $null }
                CertStatus       = if ($matchedCert) {
                    $days = ($matchedCert.NotAfter - (Get-Date)).Days
                    if ($days -lt 0) { 'Expired' } elseif ($days -le 30) { 'Expiring' } else { 'Valid' }
                } else { 'Unknown' }
            }
        }
    }
    catch {
        Write-Warning "Failed to get receive connectors: $_"
        if ($null -ne $Failures) { [void]$Failures.Add("Failed to get receive connectors: $(Get-FailureReason $_)") }
    }

    return $bindings
}

function Get-CertificateReport {
    <#
    .SYNOPSIS
        Generate a text report of Exchange certificates and connector bindings.
    #>
    [CmdletBinding()]
    param(
        [int]$ExpiryWarningDays = 30
    )

    $certs    = Get-ExchangeCertificates -ExpiryWarningDays $ExpiryWarningDays
    $bindings = Get-ConnectorCertificateBindings

    $sb = [System.Text.StringBuilder]::new()

    [void]$sb.AppendLine("=" * 70)
    [void]$sb.AppendLine("EXCHANGE CERTIFICATE REPORT")
    [void]$sb.AppendLine("Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    [void]$sb.AppendLine("=" * 70)

    # --- Certificates ---
    [void]$sb.AppendLine("`nCERTIFICATES")
    [void]$sb.AppendLine("-" * 70)

    if (-not $certs -or ($certs | Measure-Object).Count -eq 0) {
        [void]$sb.AppendLine("  No certificates found.")
    }
    else {
        $expired  = ($certs | Where-Object { $_.Status -eq 'Expired' }  | Measure-Object).Count
        $expiring = ($certs | Where-Object { $_.Status -eq 'Expiring' } | Measure-Object).Count
        $valid    = ($certs | Where-Object { $_.Status -eq 'Valid' }    | Measure-Object).Count

        [void]$sb.AppendLine("  Total: $(($certs | Measure-Object).Count)  |  Valid: $valid  |  Expiring: $expiring  |  Expired: $expired")
        [void]$sb.AppendLine("")

        foreach ($cert in $certs) {
            $flag = switch ($cert.Status) {
                'Expired'  { '[!!!]' }
                'Expiring' { '[!]  ' }
                default    { '     ' }
            }
            [void]$sb.AppendLine("  $flag $($cert.Subject)")
            [void]$sb.AppendLine("        Thumbprint : $($cert.Thumbprint)")
            [void]$sb.AppendLine("        Issuer     : $($cert.Issuer)")
            [void]$sb.AppendLine("        Valid      : $($cert.NotBefore.ToString('yyyy-MM-dd')) - $($cert.NotAfter.ToString('yyyy-MM-dd'))  ($($cert.DaysUntilExpiry) days left)")
            [void]$sb.AppendLine("        Services   : $($cert.Services)")
            [void]$sb.AppendLine("        SelfSigned : $($cert.IsSelfSigned)")
            [void]$sb.AppendLine("")
        }
    }

    # --- Connector bindings ---
    [void]$sb.AppendLine("CONNECTOR CERTIFICATE BINDINGS")
    [void]$sb.AppendLine("-" * 70)

    if (-not $bindings -or ($bindings | Measure-Object).Count -eq 0) {
        [void]$sb.AppendLine("  No connector bindings found.")
    }
    else {
        foreach ($b in $bindings) {
            $flag = switch ($b.CertStatus) {
                'Expired'  { '[!!!]' }
                'Expiring' { '[!]  ' }
                'Unknown'  { '[?]  ' }
                default    { '     ' }
            }
            [void]$sb.AppendLine("  $flag [$($b.ConnectorType)] $($b.ConnectorName)")
            if ($b.CertThumbprint) {
                [void]$sb.AppendLine("        Certificate : $($b.CertSubject) (expires $($b.CertExpiry.ToString('yyyy-MM-dd')))")
            }
            elseif ($b.TlsCertName) {
                [void]$sb.AppendLine("        TlsCertName : $($b.TlsCertName)  (certificate NOT matched)")
            }
            else {
                [void]$sb.AppendLine("        Certificate : (none configured)")
            }
        }
    }

    # --- Warnings ---
    $warnings = @()
    if ($certs) {
        $certs | Where-Object { $_.Status -eq 'Expired' }  | ForEach-Object { $warnings += "EXPIRED: $($_.Subject) expired on $($_.NotAfter.ToString('yyyy-MM-dd'))" }
        $certs | Where-Object { $_.Status -eq 'Expiring' } | ForEach-Object { $warnings += "EXPIRING: $($_.Subject) expires in $($_.DaysUntilExpiry) days" }
    }
    if ($bindings) {
        $bindings | Where-Object { $_.CertStatus -eq 'Expired' }  | ForEach-Object { $warnings += "CONNECTOR '$($_.ConnectorName)' uses an EXPIRED certificate" }
        $bindings | Where-Object { $_.CertStatus -eq 'Expiring' } | ForEach-Object { $warnings += "CONNECTOR '$($_.ConnectorName)' uses an EXPIRING certificate" }
        $bindings | Where-Object { $_.CertStatus -eq 'Unknown' -and $_.TlsCertName } | ForEach-Object {
            $warnings += "CONNECTOR '$($_.ConnectorName)' references a certificate that could not be matched"
        }
    }

    if ($warnings.Count -gt 0) {
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("WARNINGS")
        [void]$sb.AppendLine("-" * 70)
        foreach ($w in $warnings) {
            [void]$sb.AppendLine("  * $w")
        }
    }

    return $sb.ToString()
}

# Connectivity log parsing lives in lib/Core.ps1 (Parse-ConnectivityLog).
