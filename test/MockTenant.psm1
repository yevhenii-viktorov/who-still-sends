# In-memory stand-in for the Exchange Online and Microsoft Graph commands who-still-sends.ps1 uses.
# It proves the script's own logic, not how Microsoft's services behave. What is taken from Microsoft's
# docs and what is an assumption is written down in README.md.

function Reset-Tenant {
    $global:T = @{
        TenantId = 'aaaaaaaa-0000-0000-0000-000000000001'; GraphTenantId = 'aaaaaaaa-0000-0000-0000-000000000001'
        OrgName = 'Contoso'; OrgOff = $true; RejectDirectSend = $false; DefaultPolicy = ''; Policies = @(); Mailboxes = [Collections.Generic.List[object]]::new()
        SignIns = [Collections.Generic.List[object]]::new(); PageSize = 1000; OldSignIns = @('interactiveUser', 'nonInteractiveUser'); CutAfterPages = 0; LoopPages = $false; NullHalf = ''
        Usage = [Collections.Generic.List[object]]::new(); HideNames = $false; UsageText = $null; SecurityDefaults = $false
        Trace = @{}; Domains = @('contoso.com')
        Fail = @{}      # command or Graph path -> error text
        FailBody = @{}  # Graph path -> error body
        Busy = @{}      # command or Graph path -> how many times to answer "too busy" first
        Missing = @()   # commands that behave as if the module wasn't there
        Answer = 'y'; Asked = [Collections.Generic.List[string]]::new(); Calls = [Collections.Generic.List[string]]::new()
        Slept = 0; Connections = @(); BlankExchangeTenant = $false; GraphOpen = $false
        NotInGetUser = @(); NotInGetMailbox = @()
    }
}
function Add-Mailbox($Upn, $Name = '', $Own = $null, $Type = 'UserMailbox', $Smtp = $Upn, $Policy = '', $Aliases = @()) {
    $T.Mailboxes.Add([pscustomobject]@{ Upn = $Upn; Name = $Name; Own = $Own; Type = $Type; Smtp = $Smtp; Policy = $Policy; Aliases = $Aliases })
}
function Add-SignIn($User, $Ip = '203.0.113.7', $DaysAgo = 1, $Code = 0, $Kind = 'interactiveUser', $Client = 'Authenticated SMTP', $When = $null) {
    if (-not $When) { $When = [datetime]::UtcNow.AddDays(-$DaysAgo).ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) }
    $T.SignIns.Add(@{ id = [guid]::NewGuid().ToString(); userPrincipalName = $User; ipAddress = $Ip; createdDateTime = $When; clientAppUsed = $Client; status = @{ errorCode = $Code }; kind = $Kind })
}
function Add-Usage($User, $Smtp = 'Yes', $Outlook = 'No') { $T.Usage.Add([pscustomobject]@{ User = $User; Smtp = $Smtp; Outlook = $Outlook }) }

function Step-Call([string]$Name, [string]$Body = '') {
    $T.Calls.Add($Name)
    foreach ($k in @($T.Busy.Keys)) { if ($Name -like "*$k*" -and $T.Busy[$k] -gt 0) { $T.Busy[$k]--; throw 'Response status code does not indicate success: TooManyRequests (Too Many Requests).' } }
    foreach ($k in $T.Fail.Keys) {
        if ($Name -like "*$k*") {
            $record = [Management.Automation.ErrorRecord]::new([Exception]::new($T.Fail[$k]), 'mock', 'NotSpecified', $null)
            if ($T.FailBody[$k]) { $record.ErrorDetails = [Management.Automation.ErrorDetails]::new($T.FailBody[$k]) }
            throw $record
        }
    }
    if ($T.Missing -contains $Name) { throw [Management.Automation.CommandNotFoundException]::new("The term '$Name' is not recognized") }
}

function Read-Host($Prompt) { $T.Asked.Add("$Prompt"); $T.Answer }
function Start-Sleep($Seconds) { $T.Slept += $Seconds }

function Connect-ExchangeOnline { [CmdletBinding()] param([switch]$ShowBanner, [string[]]$CommandName) Step-Call 'Connect-ExchangeOnline'; $T.Connections += 'mine'; $T.Loaded = $CommandName }
function Disconnect-ExchangeOnline { [CmdletBinding()] param([string[]]$ConnectionId, [switch]$Confirm) $T.Calls.Add('Disconnect-ExchangeOnline'); $T.Connections = @(if ($ConnectionId) { $T.Connections | Where-Object { $_ -notin $ConnectionId } }) }
function Get-ConnectionInformation { [CmdletBinding()] param() foreach ($c in $T.Connections) { [pscustomobject]@{ ConnectionId = $c; State = 'Connected'; TenantID = $(if ($T.BlankExchangeTenant) { '' } else { $T.TenantId }); IsEopSession = $c -eq 'compliance' } } }
function Get-TransportConfig { [CmdletBinding()] param() Step-Call 'Get-TransportConfig'; [pscustomobject]@{ SmtpClientAuthenticationDisabled = $T.OrgOff } }
function Get-OrganizationConfig { [CmdletBinding()] param() Step-Call 'Get-OrganizationConfig'; [pscustomobject]@{ DisplayName = $T.OrgName; RejectDirectSend = $T.RejectDirectSend; DefaultAuthenticationPolicy = $T.DefaultPolicy } }
function Get-AuthenticationPolicy { [CmdletBinding()] param() Step-Call 'Get-AuthenticationPolicy'; $T.Policies | ForEach-Object { [pscustomobject]$_ } }
function Get-User { [CmdletBinding()] param($ResultSize) Step-Call 'Get-User'; $T.Mailboxes | Where-Object { $_.Upn -notin $T.NotInGetUser } | ForEach-Object { [pscustomobject]@{ UserPrincipalName = $_.Upn; AuthenticationPolicy = $_.Policy } } }
function Get-CASMailbox { [CmdletBinding()] param($ResultSize) Step-Call 'Get-CASMailbox'
    foreach ($m in $T.Mailboxes) { if ("$($m.Own)" -ne 'lost') { [pscustomobject]@{ PrimarySmtpAddress = $m.Smtp; SmtpClientAuthenticationDisabled = $m.Own } } }
}
function Get-EXOMailbox { [CmdletBinding()] param($ResultSize) Step-Call 'Get-EXOMailbox'
    foreach ($m in $T.Mailboxes) {
        if ($m.Upn -in $T.NotInGetMailbox) { continue }
        [pscustomobject]@{ UserPrincipalName = $m.Upn; PrimarySmtpAddress = $m.Smtp; DisplayName = $m.Name; RecipientTypeDetails = $m.Type
            EmailAddresses = @("SMTP:$($m.Smtp)") + @($m.Aliases | ForEach-Object { "smtp:$_" }) + 'SPO:SPO_0000@SPO_0000' }
    }
}
function Get-AcceptedDomain { [CmdletBinding()] param() Step-Call 'Get-AcceptedDomain'; $T.Domains | ForEach-Object { [pscustomobject]@{ DomainName = $_ } } }
function Get-MessageTraceV2 { [CmdletBinding()] param($SenderAddress, $StartDate, $EndDate, $ResultSize) Step-Call 'Get-MessageTraceV2'; $T.Trace["$SenderAddress".ToLowerInvariant()] }

function Connect-MgGraph { [CmdletBinding()] param([string[]]$Scopes, $ContextScope, [switch]$NoWelcome) Step-Call 'Connect-MgGraph'; $T.GraphOpen = $true; $T.Scopes = $Scopes }
function Disconnect-MgGraph { [CmdletBinding()] param() $T.Calls.Add('Disconnect-MgGraph'); $T.GraphOpen = $false }
function Get-MgContext { [CmdletBinding()] param() if ($T.GraphOpen) { [pscustomobject]@{ Account = 'admin@contoso.com'; TenantId = $T.GraphTenantId; Scopes = $T.Scopes } } }

function Invoke-MgGraphRequest { [CmdletBinding()] param([string]$Method, [string]$Uri, [string]$OutputFilePath)
    $plain = [uri]::UnescapeDataString($Uri)
    Step-Call "$Method $plain"
    if ($plain -match 'getEmailAppUsageUserDetail') {
        if ($null -ne $T.UsageText) { [IO.File]::WriteAllText($OutputFilePath, $T.UsageText); return }
        $lines = @('Report Refresh Date,User Principal Name,Display Name,Is Deleted,Deleted Date,Last Activity Date,Mail For Mac,Outlook For Mac,Outlook For Windows,Outlook For Mobile,Other For Mobile,Outlook For Web,POP3 App,IMAP4 App,SMTP App,Report Period')
        foreach ($u in $T.Usage) {
            $name = if ($T.HideNames) { 'F6E8A1C0' + [Math]::Abs($u.User.GetHashCode()) } else { $u.User }
            $lines += "2026-12-23,$name,Someone,False,,2026-12-22,No,No,$($u.Outlook),No,No,No,No,No,$($u.Smtp),180"
        }
        [IO.File]::WriteAllText($OutputFilePath, [char]0xFEFF + ($lines -join "`n")); return
    }
    if ($plain -match 'identitySecurityDefaults') { return @{ isEnabled = $T.SecurityDefaults } }
    # Beta answers with interactive sign-ins only, unless the filter names the kind.
    $kind = if ($plain -match "t eq '(\w+)'") { $Matches[1] } elseif ($plain -match 'kind=(\w+)') { $Matches[1] } else { 'interactiveUser' }
    if ($plain -match 'top=1&') { return @{ value = @(if ($kind -in $T.OldSignIns) { @{ id = 'x' } }) } }
    if ($T.NullHalf -eq $kind) { return @{ value = $null } }
    $skip = if ($plain -match 'skip=(\d+)') { [int]$Matches[1] } else { 0 }
    # Like the real filter: only the client names that were asked for.
    $all = @($T.SignIns | Where-Object { $_.kind -eq $kind -and $_.clientAppUsed -in 'Authenticated SMTP', 'SMTP' })
    if ($T.CutAfterPages -and $skip / $T.PageSize -ge $T.CutAfterPages) { return $null }
    $page = @{ value = @($all | Select-Object -Skip $skip -First $T.PageSize) }
    if ($skip + $T.PageSize -lt $all.Count) { $page['@odata.nextLink'] = "https://graph.microsoft.com/beta/auditLogs/signIns?kind=$kind&skip=$(if ($T.LoopPages) { $skip } else { $skip + $T.PageSize })" }
    $page
}
# The real Graph module brings these aliases, and an alias wins over a script's own function.
Set-Alias Connect-Graph Connect-MgGraph
Set-Alias Disconnect-Graph Disconnect-MgGraph
Set-Alias Invoke-GraphRequest Invoke-MgGraphRequest
Set-Alias Invoke-MgRestMethod Invoke-MgGraphRequest
Export-ModuleMember -Function * -Alias *
