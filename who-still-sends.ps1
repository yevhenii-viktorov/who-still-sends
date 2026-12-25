<#
.SYNOPSIS
Shows which mailboxes and devices still send mail through Microsoft 365 with a password (Basic SMTP AUTH).

.DESCRIPTION
Microsoft starts turning Basic SMTP AUTH off for existing tenants in late January 2027. This script
collects what your tenant can tell you about who still uses it, and writes a list on screen, a CSV
file and one HTML page.

It only reads. It changes no setting, sends nothing to anyone but Microsoft's own sign-in, Exchange
and Graph addresses, and installs nothing. The files stay in the folder you choose. They hold
mailbox names and IP addresses, so treat them as internal.

Where it looks, each part optional:
  - Exchange Online: which mailboxes are allowed to sign in over SMTP.
  - Microsoft Graph: the email app usage report (180 days) and, with Entra ID P1 or P2, the sign-in log.
  - Files you export by hand. These work on every licence:
      the SMTP AUTH clients report from the Exchange admin center, the only source that tells
      passwords from OAuth, and the sign-in log from the Entra admin center.

When it can't read something, it says so and never counts it as "nothing found".

.PARAMETER SmtpReport
The CSV file from Exchange admin center > Reports > Mail flow > SMTP AUTH clients report.
Set the date range to 90 days before you export: the page starts at 7.

.PARAMETER SignInExport
One or more CSV files from Entra admin center > Monitoring & health > Sign-in logs > Download.
Take one from the interactive tab and one from the non-interactive tab.

.PARAMETER NoExchange
Don't sign in to Exchange Online.

.PARAMETER NoGraph
Don't sign in to Microsoft Graph. With -NoExchange as well, the script only reads your files.

.PARAMETER ReadSubjects
For each sender it found, look at the last 10 days of message trace for a copier's name in the
subject line, and for recipients outside your organization. Subjects are not written to the report.

.PARAMETER CheckSecurityDefaults
Also ask Graph whether security defaults are on. Needs one more permission, Policy.Read.All.

.PARAMETER Days
How many days of the sign-in log to read through Graph, 1 to 30.

.PARAMETER OutputFolder
Where to write the CSV and HTML files. The current folder if you leave it out.

.PARAMETER Yes
Don't ask before each sign-in.

.EXAMPLE
.\who-still-sends.ps1 -SmtpReport .\smtp-auth-clients.csv
Everything the tenant can tell. It explains each sign-in and asks first.

.EXAMPLE
.\who-still-sends.ps1 -SmtpReport .\smtp.csv -SignInExport .\interactive.csv, .\noninteractive.csv -NoExchange -NoGraph
No sign-in at all. Works only from the files.
#>
[CmdletBinding()]
param(
    [string]$SmtpReport,
    [string[]]$SignInExport,
    [switch]$NoExchange,
    [switch]$NoGraph,
    [switch]$ReadSubjects,
    [switch]$CheckSecurityDefaults,
    [ValidateRange(1, 30)][int]$Days = 30,
    [string]$OutputFolder = (Get-Location).Path,
    [switch]$Yes
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$factsChecked = [datetime]::new(2026, 12, 25, 0, 0, 0, [DateTimeKind]::Utc)
$changeStarts = [datetime]::new(2027, 1, 20, 0, 0, 0, [DateTimeKind]::Utc)
$exemptionEnds = [datetime]::new(2027, 4, 1, 0, 0, 0, [DateTimeKind]::Utc)
$now = [datetime]::UtcNow
$inv = [Globalization.CultureInfo]::InvariantCulture

# ---------------------------------------------------------------- small helpers

# Reads a field from a hashtable (Graph answers) or an object, and gives $null when it isn't there.
function Get-Field($Object, [string]$Name) {
    if ($null -eq $Object) { return $null }
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] } else { return $null } }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

# Only accepts dates that can be read one way. 05/12/2026 is May or December, so it gives $null.
function ConvertTo-Utc($Value) {
    if ($Value -is [DateTimeOffset]) { return $Value.UtcDateTime }
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq [DateTimeKind]::Unspecified) { return [datetime]::SpecifyKind($Value, [DateTimeKind]::Utc) }
        return $Value.ToUniversalTime()
    }
    if ("$Value" -notmatch '^\s*\d{4}-\d{2}-\d{2}([T ,]|$)') { return $null }
    $parsed = [DateTimeOffset]::MinValue
    if ([DateTimeOffset]::TryParse("$Value", $inv, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return $parsed.UtcDateTime }
    return $null
}

function Format-Utc($Date) { if ($Date) { $Date.ToString('yyyy-MM-dd HH:mm', $inv) + ' UTC' } else { '' } }
function Format-Day($Date) { if ($Date) { $Date.ToString('yyyy-MM-dd', $inv) } else { '' } }
function Format-Count($Number, [string]$One, [string]$Many) { if ($Number -eq 1) { "1 $One" } else { $Number.ToString('N0', $inv) + " $Many" } }

function ConvertTo-Count([string]$Text) {
    $t = $Text.Trim()
    if ($t -match '^\d{1,3}([.,\s\u00a0\u202f'']\d{3})+$') { $t = $t -replace '\D', '' }
    $n = 0L
    if ([long]::TryParse($t, [Globalization.NumberStyles]::Integer, $inv, [ref]$n)) { return $n }
    return $null
}

# Opens a file even while Excel has it open.
function Read-File([string]$Path) {
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    try {
        $stream = [IO.File]::Open($full, 'Open', 'Read', 'ReadWrite, Delete')
        $reader = [IO.StreamReader]::new($stream, $true)
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
    } catch { throw "I can't open $full. If it is open in another program, close it there and run this again. Nothing was signed in to. $($_.Exception.Message)" }
    [pscustomobject]@{ Leaf = Split-Path $full -Leaf; Saved = (Get-Item -LiteralPath $full).LastWriteTimeUtc; Text = $text }
}

# Import-Csv stops at repeated column names, which the sign-in export has, and guesses the encoding
# differently in Windows PowerShell. This one returns Headers (tidied) and Rows.
function Read-Csv([string]$Text) {
    $text = $Text.Trim([char[]](0xFEFF, 13, 10, 32))
    if (-not $text) { return $null }
    $firstLine = ($text -split "`r?`n", 2)[0]
    $delimiter = ','
    foreach ($d in ';', "`t") { if ($firstLine.Split($d).Count -gt $firstLine.Split($delimiter).Count) { $delimiter = $d } }
    $names = @(1..300 | ForEach-Object { "c$_" })
    $head = $firstLine | ConvertFrom-Csv -Delimiter $delimiter -Header $names
    $headers = [Collections.Generic.List[string]]::new()
    foreach ($n in $names) {
        $h = $head.$n
        if ($null -eq $h) { break }
        $h = ($h -replace '\s+', ' ').Trim()
        $unique = $h; $i = 2
        while (-not $unique -or $headers -contains $unique) { $unique = "$h ($i)"; $i++ }
        $headers.Add($unique)
    }
    $rows = @($text | ConvertFrom-Csv -Delimiter $delimiter -Header $headers.ToArray() | Select-Object -Skip 1)
    [pscustomobject]@{ Headers = $headers.ToArray(); Rows = $rows; Lines = @($text -split '\r\n|\r|\n' | Where-Object { $_.Trim() }).Count - 1 }
}

function Find-Header([string[]]$Headers, [string[]]$Patterns) {
    foreach ($p in $Patterns) { foreach ($h in $Headers) { if ($h -match $p) { return $h } } }
    return $null
}

function Get-ErrorText($ErrorRecord) {
    $details = if ($ErrorRecord.ErrorDetails) { $ErrorRecord.ErrorDetails.Message } else { '' }
    "$($ErrorRecord.Exception.Message) $details"
}

# Runs a read, and waits and tries again when Microsoft says "too busy".
function Invoke-Patiently([scriptblock]$Read) {
    foreach ($wait in 10, 30, 60, 120, 0) {
        try { $answer = @(& $Read); return $answer } catch {
            $text = Get-ErrorText $_
            $busy = $text -match '\b(429|503|504)\b|TooManyRequests|Too many requests|throttl|ServiceUnavailable|GatewayTimeout|timed? ?out|server (is )?busy|temporarily'
            if (-not $busy -or $wait -eq 0) { throw }
            $response = Get-Field $_.Exception 'Response'
            $after = Get-Field (Get-Field (Get-Field $response 'Headers') 'RetryAfter') 'Delta'
            if ($after) { $wait = [int][Math]::Min(300, [Math]::Ceiling($after.TotalSeconds) + 1) }
            Write-Host "  Microsoft is busy. Trying again in $wait seconds."
            Start-Sleep -Seconds $wait
        }
    }
}

# ---------------------------------------------------------------- what was read, and what wasn't

# State: Read (all of it), Part (some of it), No (nothing). Only "Read" can support "nobody seen".
$sources = [ordered]@{}
function Add-Source([string]$Key, [string]$Name, [string]$Misses, [string]$Fix) {
    $sources[$Key] = [pscustomobject]@{ Name = $Name; State = 'No'; Covers = ''; Detail = ''; Misses = $Misses; Fix = $Fix }
    $sources[$Key]
}

$reportSource = Add-Source 'Report' 'SMTP AUTH clients report (your file)' `
    'IP addresses and dates. The file also doesn''t say which days it covers, or whether the admin center left rows out.' `
    'Exchange admin center > Reports > Mail flow (https://admin.exchange.microsoft.com/#/reports/mailflowreportsmain) > SMTP AUTH clients report. Change the date range from 7 to 90 days, export, and run this again with -SmtpReport <file>. Free on every licence.'
$logSource = Add-Source 'Log' 'Entra sign-in log (through Graph)' `
    'Anything older than 30 days, and usually the last few hours. It counts sign-ins, not messages.' `
    'It needs Entra ID P1 or P2 and the Reports Reader role. Without P1, download the log by hand instead (next line).'
$fileSource = Add-Source 'LogFile' 'Entra sign-in log (your files)' `
    'Anything outside the dates in the files. Without Entra ID P1, Microsoft keeps 7 days.' `
    'Entra admin center (entra.microsoft.com) > Monitoring & health > Sign-in logs. Filter Client app to Authenticated SMTP, download a CSV from both the interactive and the non-interactive tab, and pass them with -SignInExport <file>, <file>. Free on every licence.'
$usageSource = Add-Source 'Usage' 'Email app usage report, 180 days (through Graph)' `
    'How often, from where, and whether a password was used. Shared mailboxes can be missing from it.' `
    'It needs the Reports Reader role. No Entra ID P1.'
$settingsSource = Add-Source 'Settings' 'SMTP settings of every mailbox (Exchange)' `
    'Who really sends: this only shows who is allowed to. It can''t show mailboxes you exempted from Microsoft''s change either.' `
    'It needs the Global Reader role, or View-Only Organization Management in Exchange.'

function Set-Failure($Source, $ErrorRecord) {
    $text = Get-ErrorText $ErrorRecord
    $Source.State = 'No'
    if ($text -match 'NonPremiumTenant|premium license') {
        $Source.Detail = 'Your tenant has no Entra ID P1 or P2, and Microsoft only gives this log to scripts with one of them.'
    } elseif ($ErrorRecord.Exception -is [Management.Automation.CommandNotFoundException]) {
        $Source.Detail = "Exchange didn't give your account the command $($ErrorRecord.Exception.CommandName). That normally means the account's role doesn't allow it."
    } elseif ($text -match '\b(401|403)\b|Forbidden|Unauthorized|Authorization_RequestDenied|S2SUnauthorized|access.{0,3}denied|insufficient|isn''t authorized|not authorized|permission') {
        $Source.Detail = 'Microsoft refused: your account''s role, or the permissions of this session, don''t allow it.'
    } else {
        $Source.Detail = 'It failed: ' + (($text -replace '\s+', ' ').Trim() -replace '^(.{300}).+$', '$1...')
    }
}

# ---------------------------------------------------------------- one record per account

$accounts = @{}
$aliases = @{}
$primaries = @{}
# The sign-in log names an account by its user name, the report by a mail address. One mailbox's user
# name can be another one's address, so -ByAddress looks at primary addresses first.
function Get-Account([string]$Address, [switch]$ByAddress) {
    $key = $Address.Trim().ToLowerInvariant()
    if ($ByAddress -and $primaries.ContainsKey($key)) { $key = $primaries[$key] }
    elseif ($aliases.ContainsKey($key)) { $key = $aliases[$key] }
    if (-not $accounts.ContainsKey($key)) {
        $accounts[$key] = [pscustomobject]@{
            Account = $Address.Trim(); Address = ''; Name = ''; Type = ''; Known = $false
            Allowed = $null; AllowedWhy = ''; PolicyBlocks = $null
            InReport = $false; Basic = $false; OAuth = $false; OtherMethod = $false; Messages = $null; OAuthMessages = $null
            SignIns = 0; Refused = 0; LastSeen = $null; LastRefused = $null; RefusedCode = ''; Ips = @{}
            SmtpApp = $false; OtherApps = $false; Outside = $null; SubjectClue = ''
            Verdict = ''; Kind = ''; KindWhy = ''; Todo = ''
        }
    }
    $accounts[$key]
}

$seenIds = [Collections.Generic.HashSet[string]]::new()
function Add-SignIn([string]$User, [string]$Id, $When, [string]$Ip, [bool]$Ok, [string]$Code) {
    if ($Id -and -not $seenIds.Add("$Id|$User|$When|$Ok")) { return }
    if (-not $User.Trim()) { $User = '(no name in the log)' }
    $a = Get-Account $User
    $ipKey = if ($Ip.Trim()) { $Ip.Trim() } else { 'address not in the log' }
    if (-not $a.Ips.ContainsKey($ipKey)) { $a.Ips[$ipKey] = [pscustomobject]@{ Ip = $ipKey; Ok = 0; Refused = 0; Last = $null } }
    $place = $a.Ips[$ipKey]
    if ($Ok) {
        $a.SignIns++; $place.Ok++
        if ($When -and ($null -eq $a.LastSeen -or $When -gt $a.LastSeen)) { $a.LastSeen = $When }
        if ($When -and ($null -eq $place.Last -or $When -gt $place.Last)) { $place.Last = $When }
    } else {
        $a.Refused++; $place.Refused++
        if ($null -eq $a.LastRefused -or ($When -and $When -gt $a.LastRefused)) { $a.LastRefused = $When; $a.RefusedCode = $Code }
    }
}

# ---------------------------------------------------------------- the files

function Read-SmtpReport($File) {
    $csv = Read-Csv $File.Text
    if (-not $csv) { $reportSource.Detail = 'The file is empty, without even a header line. Export it again.'; return }
    if (Find-Header $csv.Headers '^Client app$', '^Sign-in error code$') {
        $reportSource.Detail = 'This file is a sign-in log. Pass it with -SignInExport instead.'; return
    }
    $from = Find-Header $csv.Headers '^sender ?address$', '^sender'
    $method = @($csv.Headers | Where-Object { $_ -match '^auth' })
    $count = Find-Header $csv.Headers '^messages? sent$', '^(msg|messages?) ?(count)?$'
    if (-not $from) {
        $reportSource.Detail = "I don't recognise this file: no `"Sender address`" column. Its columns are: $($csv.Headers -join ', '). If your admin center isn't in English, switch it to English and export again."
        return
    }
    $blank = 0
    foreach ($row in $csv.Rows) {
        $address = "$($row.$from)".Trim()
        $m = if ($method) { ($method | ForEach-Object { "$($row.$_)".Trim() } | Select-Object -Unique) -join ', ' } else { '' }
        if (-not $address) { $blank++; if (-not $m.Trim()) { continue }; $address = '(no address in the report)' }
        $a = Get-Account $address -ByAddress
        $a.InReport = $true
        $isBasic = $m -match 'TlsAuthLogin|Basic|\bLOGIN\b|\bPLAIN\b'
        $isOAuth = $m -match '^\W*((TlsAuth)?X?OAuth( ?2(\.0)?)?|Modern( Auth(entication)?)?)\W*$'
        if ($isBasic) { $a.Basic = $true }
        if ($isOAuth) { $a.OAuth = $true }
        if (-not $isBasic -and -not $isOAuth) { $a.OtherMethod = $true }
        $n = if ($count) { ConvertTo-Count "$($row.$count)" } else { $null }
        if ($null -eq $n) { continue }
        if ($isOAuth -and -not $isBasic) { $a.OAuthMessages = [long]$a.OAuthMessages + $n } else { $a.Messages = [long]$a.Messages + $n }
    }
    $reportSource.State = 'Read'
    $reportSource.Covers = "the dates you picked before exporting; file saved $(Format-Utc $File.Saved)"
    $reportSource.Detail = (Format-Count $csv.Rows.Count 'row' 'rows') + ' in the file. Check that the admin center shows the same number.'
    if (-not $method) { $reportSource.State = 'Part'; $reportSource.Detail += ' There is no column that says password or OAuth.' }
    if ($blank) { $reportSource.State = 'Part'; $reportSource.Detail += " $(Format-Count $blank 'row has' 'rows have') no sender address." }
    if (-not $csv.Rows.Count) { $reportSource.State = 'Part'; $reportSource.Detail = 'The file has a header and no rows. That can mean nobody sends, or a filter or date range that left everyone out.' }
    if ($csv.Lines -ne $csv.Rows.Count) { $reportSource.State = 'Part'; $reportSource.Detail += " The file has $(Format-Count $csv.Lines 'line' 'lines') below its header, so I may have misread some. Open it and compare." }
    if (($now - $File.Saved).TotalDays -gt 7) { $reportSource.State = 'Part'; $reportSource.Detail += ' The file is more than a week old, so newer senders are missing.' }
}

function Read-SignInFiles($Files) {
    $rows = 0; $smtp = 0; $first = $null; $last = $null; $badDates = 0; $cut = $false; $unread = @()
    foreach ($file in $Files) {
        $leaf = $file.Leaf
        $csv = Read-Csv $file.Text
        if (-not $csv) { $unread += "$leaf is empty, without even a header line."; continue }
        $user = Find-Header $csv.Headers '^Username$', '^User principal name$'
        $client = Find-Header $csv.Headers '^Client app$', '^Client app used$'
        if (-not $user -or -not $client) {
            $unread += "I don't recognise $leaf`: it needs the columns `"Username`" and `"Client app`". If your Entra admin center isn't in English, switch it to English and download again."
            continue
        }
        $date = Find-Header $csv.Headers '^Date \(UTC\)$', '^Date'
        $ip = Find-Header $csv.Headers '^IP address$'
        $status = Find-Header $csv.Headers '^Status$'
        $code = Find-Header $csv.Headers '^Sign-in error code$'
        $id = Find-Header $csv.Headers '^Request ID$'
        $rows += $csv.Rows.Count
        if ($csv.Rows.Count -ge 100000) { $cut = $true }
        foreach ($row in $csv.Rows) {
            $when = if ($date) { ConvertTo-Utc $row.$date } else { $null }
            if (-not $when) { $badDates++ }
            elseif ($null -eq $first) { $first = $when; $last = $when }
            elseif ($when -lt $first) { $first = $when }
            elseif ($when -gt $last) { $last = $when }
            if ("$($row.$client)".Trim() -notmatch '\bSMTP\b') { continue }
            $smtp++
            $c = if ($code) { "$($row.$code)".Trim() } else { '' }
            $s = if ($status) { "$($row.$status)".Trim() } else { '' }
            # A status I don't know counts as a sign-in that worked, so it gets a look.
            $ok = $s -match '^succe' -or $c -eq '0' -or (-not $c -and $s -notmatch '^(fail|interrupt)')
            $idText = if ($id) { "$($row.$id)".Trim() } else { '' }
            $ipText = if ($ip) { "$($row.$ip)" } else { '' }
            Add-SignIn "$($row.$user)" $idText $when $ipText $ok $c
        }
    }
    $fileSource.Detail = "$(Format-Count $rows 'row' 'rows') in $(Format-Count $Files.Count 'file' 'files'), $($smtp.ToString('N0', $inv)) of them SMTP."
    if ($unread.Count -eq $Files.Count) { $fileSource.Detail = $unread -join ' '; return }
    $fileSource.State = 'Read'
    if ($first) { $fileSource.Covers = "$(Format-Day $first) to $(Format-Day $last)" }
    if ($Files.Count -lt 2) { $fileSource.State = 'Part'; $fileSource.Detail += ' The log has two tabs, interactive and non-interactive, and this is only one file.' }
    if (-not $rows) { $fileSource.State = 'Part'; $fileSource.Detail += ' No rows at all can also mean a filter or date range that left everyone out.' }
    if ($last -and ($now - $last).TotalDays -gt 7) { $fileSource.State = 'Part'; $fileSource.Detail += ' The newest sign-in is more than a week old, so newer senders are missing.' }
    if ($cut) { $fileSource.State = 'Part'; $fileSource.Detail += ' A file has 100,000 rows, which is where Microsoft cuts it off. Filter to Authenticated SMTP and download again.' }
    if ($badDates) { $fileSource.State = 'Part'; $fileSource.Detail += " $(Format-Count $badDates 'row has' 'rows have') a date I can't read safely, so `"last seen`" can be wrong." }
    if ($unread) { $fileSource.State = 'Part'; $fileSource.Detail += ' ' + ($unread -join ' ') }
}

# ---------------------------------------------------------------- Microsoft Graph

$securityDefaults = $null

function Read-SignInLog {
    $since = $now.AddDays(-$Days)
    $stamp = $since.ToString('yyyy-MM-ddTHH:mm:ssZ', $inv)
    $found = 0; $problems = @()
    foreach ($kind in 'interactiveUser', 'nonInteractiveUser') {
        $label = if ($kind -eq 'interactiveUser') { 'interactive' } else { 'non-interactive' }
        # Microsoft's docs use both names for the same client.
        $filter = "createdDateTime ge $stamp and (clientAppUsed eq 'Authenticated SMTP' or clientAppUsed eq 'SMTP') and signInEventTypes/any(t: t eq '$kind')"
        $uri = 'https://graph.microsoft.com/beta/auditLogs/signIns?$top=1000&$filter=' + [uri]::EscapeDataString($filter)
        $visited = [Collections.Generic.HashSet[string]]::new()
        try {
            while ($uri) {
                if (-not $visited.Add($uri)) { throw 'Microsoft sent the same page twice, so I stopped reading.' }
                $page = Invoke-Patiently { Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop }
                if ($page -isnot [Collections.IDictionary] -or $null -eq $page['value']) { throw 'Microsoft''s answer was cut off.' }
                foreach ($e in @($page['value'])) {
                    if ($null -eq $e) { continue }
                    $found++
                    $code = "$(Get-Field (Get-Field $e 'status') 'errorCode')"
                    Add-SignIn "$(Get-Field $e 'userPrincipalName')" "$(Get-Field $e 'id')" (ConvertTo-Utc (Get-Field $e 'createdDateTime')) `
                        "$(Get-Field $e 'ipAddress')" ($code -eq '0' -or $code -eq '') $code
                }
                $uri = Get-Field $page '@odata.nextLink'
                if ($visited.Count % 10 -eq 0) { Write-Host "  $found SMTP sign-ins so far" }
            }
        } catch {
            Set-Failure $logSource $_
            $problems += "The $label part stopped early. $($logSource.Detail)"
        }
    }
    $logSource.Covers = "$(Format-Day $since) to $(Format-Day $now)"
    $logSource.Detail = (Format-Count $found 'SMTP sign-in' 'SMTP sign-ins') + '.'
    if ($problems.Count -eq 2 -and $found -eq 0) {
        $logSource.State = 'No'; $logSource.Covers = ''; $logSource.Detail = $problems[0] -replace '^The .+? stopped early\. ', ''
        return
    }
    if ($problems) { $logSource.State = 'Part'; $logSource.Detail += ' ' + ($problems -join ' '); return }
    $logSource.State = 'Read'
    if ($Days -lt 30) { $logSource.State = 'Part'; $logSource.Detail += " You asked for $(Format-Count $Days 'day' 'days'), and the log can go back 30." }
    # An empty or young log also gives "no SMTP sign-ins". Look for any sign-in near the start of the window, in both parts.
    $early = $since.AddDays([Math]::Min(3, $Days / 2)).ToString('yyyy-MM-ddTHH:mm:ssZ', $inv)
    foreach ($kind in 'interactiveUser', 'nonInteractiveUser') {
        $filter = "createdDateTime ge $stamp and createdDateTime le $early and signInEventTypes/any(t: t eq '$kind')"
        try {
            $probe = Invoke-Patiently { Invoke-MgGraphRequest -Method GET -Uri ('https://graph.microsoft.com/beta/auditLogs/signIns?$top=1&$filter=' + [uri]::EscapeDataString($filter)) -ErrorAction Stop }
            if (@(Get-Field $probe 'value' | Where-Object { $_ })) { continue }
        } catch { Write-Verbose "$_" }
        $logSource.State = 'Part'
        $logSource.Detail += " I found no $(if ($kind -eq 'interactiveUser') { 'interactive' } else { 'non-interactive' }) sign-ins of any kind before $($early.Substring(0, 10)), so that part of the log may be younger than $Days days or empty."
    }
}

# Accounts with a line in the usage report. No line means "not known", not "no".
$inUsage = [Collections.Generic.HashSet[string]]::new()
function Read-UsageReport {
    $temp = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N') + '.csv')
    try {
        Invoke-Patiently { Invoke-MgGraphRequest -Method GET -OutputFilePath $temp -ErrorAction Stop `
                -Uri "https://graph.microsoft.com/v1.0/reports/getEmailAppUsageUserDetail(period='D180')" } | Out-Null
        $csv = if (Test-Path -LiteralPath $temp) { Read-Csv (Read-File $temp).Text } else { $null }
    } finally { Remove-Item -LiteralPath $temp -ErrorAction SilentlyContinue }
    $user = if ($csv) { Find-Header $csv.Headers '^User Principal Name$' }
    $smtp = if ($csv) { Find-Header $csv.Headers '^SMTP App$' }
    if (-not $user -or -not $smtp) { throw 'Microsoft''s answer was cut off or has changed its columns.' }
    $others = @($csv.Headers | Where-Object { $_ -match '^(Mail For|Outlook For|Other For|POP3|IMAP4)' })
    $used = 0; $hidden = 0; $refreshed = ''
    foreach ($row in $csv.Rows) {
        $refreshed = "$(Get-Field $row 'Report Refresh Date')"
        $name = "$($row.$user)".Trim().ToLowerInvariant()
        if ($aliases.ContainsKey($name)) { $name = $aliases[$name] }
        [void]$inUsage.Add($name)
        if ("$($row.$smtp)".Trim() -match '^(No|False|0)?$') { continue }
        $used++
        if ("$($row.$user)" -notmatch '@') { $hidden++; continue }
        $a = Get-Account $row.$user
        $a.SmtpApp = $true
        $a.OtherApps = @($others | Where-Object { "$($row.$_)".Trim() -notmatch '^(No|False|0)?$' }).Count -gt 0
    }
    $usageSource.State = if ($csv.Rows.Count -and -not $hidden) { 'Read' } else { 'Part' }
    $usageSource.Covers = "180 days, up to $refreshed"
    $usageSource.Detail = "$(Format-Count $csv.Rows.Count 'account' 'accounts') in the report, $($used.ToString('N0', $inv)) used an SMTP app."
    if (-not $csv.Rows.Count) { $usageSource.Covers = ''; $usageSource.Detail = 'The report has no accounts in it at all, so it says nothing about who sends.' }
    $mailboxes = @($accounts.Values | Where-Object { $_.Known })
    $absent = @($mailboxes | Where-Object { -not $inUsage.Contains($_.Account.ToLowerInvariant()) }).Count
    if ($absent -and $csv.Rows.Count -and -not $hidden) { $usageSource.Detail += " $($absent.ToString('N0', $inv)) of your $(Format-Count $mailboxes.Count 'mailbox has' 'mailboxes have') no line in it, so it says nothing about those." }
    if ($hidden) {
        $usageSource.Detail += " Microsoft hides the names of $hidden of them. A Global Administrator can show them: Microsoft 365 admin center > Settings > Org settings > Reports."
    }
}

# ---------------------------------------------------------------- Exchange Online

$directSendRejected = $null
$orgName = ''

function Read-MailboxSettings {
    $org = "$(Get-Field (Invoke-Patiently { Get-TransportConfig -ErrorAction Stop }) 'SmtpClientAuthenticationDisabled')"
    $notes = @()

    # An authentication policy can block passwords even where SMTP sign-in is allowed.
    $policies = $null; $default = ''; $policyOf = @{}
    try {
        $orgConfig = Invoke-Patiently { Get-OrganizationConfig -ErrorAction Stop }
        $script:orgName = "$(Get-Field $orgConfig 'DisplayName')"
        $reject = Get-Field $orgConfig 'RejectDirectSend'
        if ($reject -is [bool]) { $script:directSendRejected = $reject }
        $default = "$(Get-Field $orgConfig 'DefaultAuthenticationPolicy')"
        $list = @(Invoke-Patiently { Get-AuthenticationPolicy -ErrorAction Stop } | Where-Object { $_ })
        if ($list) {
            foreach ($u in Invoke-Patiently { Get-User -ResultSize Unlimited -ErrorAction Stop }) {
                $p = "$(Get-Field $u 'AuthenticationPolicy')"
                $policyOf["$(Get-Field $u 'UserPrincipalName')".ToLowerInvariant()] = $p
            }
        }
        $policies = @{}
        foreach ($p in $list) { $policies["$(Get-Field $p 'Name')".ToLowerInvariant()] = Get-Field $p 'AllowBasicAuthSmtp' }
    } catch {
        $notes += 'I couldn''t read the authentication policies, so a mailbox shown as allowed may be blocked by one.'
    }

    $cas = @{}
    foreach ($c in Invoke-Patiently { Get-CASMailbox -ResultSize Unlimited -ErrorAction Stop }) {
        $p = $c.PSObject.Properties['SmtpClientAuthenticationDisabled']
        if ($p) { $cas["$($c.PrimarySmtpAddress)".ToLowerInvariant()] = "$($p.Value)" }
    }
    $mailboxes = @(Invoke-Patiently { Get-EXOMailbox -ResultSize Unlimited -ErrorAction Stop })
    if (-not $mailboxes) { throw 'Exchange returned no mailboxes at all. That points to a missing role, not to an empty tenant.' }

    # Mailboxes that only one of the two lists has are still mailboxes.
    $listed = @{}
    foreach ($m in $mailboxes) { $listed["$($m.PrimarySmtpAddress)".ToLowerInvariant()] = $true }
    $extra = @($cas.Keys | Where-Object { $_ -and -not $listed.ContainsKey($_) } | Sort-Object)
    if ($extra) { $notes += "$(Format-Count $extra.Count 'mailbox is' 'mailboxes are') in one of Exchange's lists and not in the other: $(($extra | Select-Object -First 5) -join ', ')$(if ($extra.Count -gt 5) { ' and others' }). I may have missed details about them." }
    $mailboxes += @($extra | ForEach-Object { [pscustomobject]@{ PrimarySmtpAddress = $_; UserPrincipalName = ''; EmailAddresses = @(); DisplayName = ''; RecipientTypeDetails = '' } })

    $unknown = 0; $noPolicy = 0
    foreach ($m in $mailboxes) {
        $primary = "$($m.PrimarySmtpAddress)".ToLowerInvariant()
        $upn = "$($m.UserPrincipalName)"
        $key = if ($upn) { $upn.ToLowerInvariant() } else { $primary }
        $aliases[$key] = $key
        $primaries[$primary] = $key
        foreach ($e in @($primary) + @($m.EmailAddresses)) {
            $e = "$e" -replace '^smtp:', ''
            if ($e -and $e -notmatch '^\w+:' -and -not $aliases.ContainsKey($e.ToLowerInvariant())) { $aliases[$e.ToLowerInvariant()] = $key }
        }
        $a = Get-Account $key
        $a.Account = if ($upn) { $upn } else { $primary }
        $a.Address = "$($m.PrimarySmtpAddress)"; $a.Name = "$($m.DisplayName)"; $a.Type = "$($m.RecipientTypeDetails)"; $a.Known = $true

        $own = if ($cas.ContainsKey($primary)) { $cas[$primary] } else { 'missing' }
        switch ($own) {
            'False' { $a.Allowed = $true; $a.AllowedWhy = 'mailbox setting' }
            'True' { $a.Allowed = $false; $a.AllowedWhy = 'mailbox setting' }
            '' { if ($org -in 'True', 'False') { $a.Allowed = $org -eq 'False'; $a.AllowedWhy = 'organization setting' } else { $unknown++ } }
            default { $unknown++ }
        }
        if ($null -ne $policies) {
            $p = if ($policyOf[$key]) { $policyOf[$key] } else { $default }
            $p = $p.ToLowerInvariant()
            if (-not $policies.ContainsKey($p)) { $p = $p -replace '^cn=([^,]+),.*$', '$1' -replace '^.*[\\/]', '' }
            if ($policies.Count -and -not $policyOf.ContainsKey($key)) { $noPolicy++ }
            elseif (-not $p) { $a.PolicyBlocks = $false }
            elseif ($policies.ContainsKey($p)) { $a.PolicyBlocks = "$($policies[$p])" -eq 'False' }
            else { $noPolicy++ }
        }
    }
    if ($unknown) { $notes += "The setting of $(Format-Count $unknown 'mailbox' 'mailboxes') didn't come back." }
    if ($noPolicy) { $notes += "I don't know which authentication policy $(Format-Count $noPolicy 'mailbox has' 'mailboxes have')." }
    $settingsSource.State = if ($notes) { 'Part' } else { 'Read' }
    $settingsSource.Covers = 'the settings as they are now'
    $orgText = switch ($org) { 'True' { 'off' } 'False' { 'on' } default { 'not known' } }
    $settingsSource.Detail = "$(Format-Count $mailboxes.Count 'mailbox' 'mailboxes'). For the organization, SMTP sign-in is $orgText." + (($notes | ForEach-Object { " $_" }) -join '')
}

$subjectClues = 'KMBT\w*|bizhub|imageRUNNER|iR-ADV|Xerox|WorkCentre|VersaLink|AltaLink|LaserJet|OfficeJet|Ricoh|Aficio|TASKalfa|ECOSYS|Kyocera|Lexmark|MFC-\w+|DCP-\w+|e-STUDIO|Epson|scanned (from|image|document)|scan from|scan to e-?mail|attached image'

function Read-Subjects($Senders) {
    $domains = @(Invoke-Patiently { Get-AcceptedDomain -ErrorAction Stop } | ForEach-Object { "$($_.DomainName)".ToLowerInvariant() })
    foreach ($a in $Senders) {
        $address = if ($a.Address) { $a.Address } else { $a.Account }
        $mail = @(Invoke-Patiently { Get-MessageTraceV2 -SenderAddress $address -StartDate $now.AddDays(-10) -EndDate $now -ResultSize 1000 -ErrorAction Stop })
        if (-not $mail) { continue }
        $a.Outside = @($mail | Where-Object { "$($_.RecipientAddress)".Split('@')[-1].ToLowerInvariant() -notin $domains }).Count
        # At 1,000 rows the list is cut, so "none outside" isn't known.
        if (-not $a.Outside -and $mail.Count -ge 1000) { $a.Outside = $null }
        foreach ($m in $mail) { if ("$($m.Subject)" -match $subjectClues) { $a.SubjectClue = $Matches[0]; break } }
    }
}

# ---------------------------------------------------------------- signing in

function Confirm-SignIn([string]$Question) {
    if ($Yes) { return $true }
    (Read-Host "$Question [y/N]") -match '^\s*y(es)?\s*$'
}

# Not "Connect-Graph": Microsoft's module has an alias with that name, and an alias wins over a function.
function Open-GraphSession {
    $scopes = @('Reports.Read.All', 'AuditLog.Read.All')
    if ($CheckSecurityDefaults) { $scopes += 'Policy.Read.All' }
    Write-Host ''
    Write-Host 'Microsoft Graph: who sent with an SMTP app, and from which address' -ForegroundColor White
    Write-Host '  Role needed:  Reports Reader. You don''t need Global Administrator.'
    if ($CheckSecurityDefaults) { Write-Host '                Security defaults need a role that may read policies, such as Security Reader.' }
    Write-Host '  Permissions it asks for, all read-only:'
    Write-Host '    Reports.Read.All    the email app usage report: which accounts used SMTP in the last 180 days.'
    Write-Host '                        Microsoft offers nothing narrower. It covers all Microsoft 365 usage reports.'
    Write-Host '    AuditLog.Read.All   the sign-in log: when, and from which IP address. Needs Entra ID P1 or P2.'
    Write-Host '                        It covers the whole sign-in and audit log; I only ask for SMTP sign-ins, plus one'
    Write-Host '                        other from each half of the log to see how far back it goes.'
    if ($CheckSecurityDefaults) { Write-Host '    Policy.Read.All     whether security defaults are on.' }
    Write-Host '  These permissions need an administrator''s consent once. A Reports Reader can''t give it, so an administrator'
    Write-Host '  has to grant them for that one account first: https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-consent-single-user'
    Write-Host '  If you are the administrator, leave "Consent on behalf of your organization" unticked: then only you get them.'
    Write-Host '  What it leaves behind: that consent, for "Microsoft Graph Command Line Tools" under Enterprise applications.'
    Write-Host '  That is Microsoft''s app, not mine.'
    if (-not (Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) {
        return 'The Microsoft.Graph.Authentication module isn''t installed. To install it: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
    $context = Get-MgContext
    if ($context) {
        Write-Host "  You are already signed in as $(Get-Field $context 'Account') in tenant $(Get-Field $context 'TenantId'), so I use that session."
        $missing = @($scopes | Where-Object { $_ -notin @(Get-Field $context 'Scopes') })
        if ($missing) { Write-Host "  That session doesn't have $($missing -join ' or '), so some of this will fail. To get a fresh one, run Disconnect-MgGraph first." }
        if (Confirm-SignIn 'Read from Graph with it?') { return '' } else { return 'You chose not to read it.' }
    }
    if (-not (Confirm-SignIn 'Sign in to Microsoft Graph?')) { return 'You chose not to sign in to Graph.' }
    Connect-MgGraph -Scopes $scopes -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
    $script:graphOpened = $true
    if (-not (Get-MgContext)) { return 'The sign-in finished but left no session. On a Mac, try signing in first with: Connect-MgGraph -Scopes Reports.Read.All,AuditLog.Read.All -UseDeviceCode -ContextScope Process. A tenant with security defaults on blocks that kind of sign-in. There, use -NoGraph and download the sign-in log by hand.' }
    ''
}

function Get-ExchangeSession { @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_ -and "$(Get-Field $_ 'State')" -eq 'Connected' -and "$(Get-Field $_ 'IsEopSession')" -ne 'True' }) }

function Open-ExchangeSession {
    $commands = @('Get-TransportConfig', 'Get-OrganizationConfig', 'Get-AuthenticationPolicy', 'Get-User', 'Get-CASMailbox')
    if ($ReadSubjects) { $commands += 'Get-MessageTraceV2', 'Get-AcceptedDomain' }
    Write-Host ''
    Write-Host 'Exchange Online: which mailboxes may sign in over SMTP' -ForegroundColor White
    Write-Host '  Role needed:  Global Reader, or View-Only Organization Management in Exchange.'
    Write-Host "  Commands it loads, all read-only: $($commands -join ', '),"
    Write-Host '                Get-EXOMailbox.'
    if ($ReadSubjects) { Write-Host '  With -ReadSubjects it reads the subject lines and recipients of mail the senders sent in the last 10 days.' }
    if (-not (Get-Command Connect-ExchangeOnline -ErrorAction SilentlyContinue)) {
        return 'The ExchangeOnlineManagement module isn''t installed. To install it: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    }
    if (Get-ExchangeSession) { Write-Host '  You are already signed in, so I use that session.'; if (Confirm-SignIn 'Read from Exchange with it?') { return '' } else { return 'You chose not to read it.' } }
    if (-not (Confirm-SignIn 'Sign in to Exchange Online?')) { return 'You chose not to sign in to Exchange.' }
    $before = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | ForEach-Object { "$(Get-Field $_ 'ConnectionId')" })
    try { Connect-ExchangeOnline -ShowBanner:$false -CommandName $commands -ErrorAction Stop | Out-Null }
    finally { $script:exchangeOpened = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | ForEach-Object { "$(Get-Field $_ 'ConnectionId')" } | Where-Object { $_ -and $_ -notin $before }) }
    ''
}

# ---------------------------------------------------------------- run

$reportFile = if ($SmtpReport) { Read-File $SmtpReport } else { $null }
# The same file twice is one file, whatever its name.
$logFiles = @($SignInExport | Where-Object { $_ } | ForEach-Object { Read-File $_ } | Group-Object Text | ForEach-Object { $_.Group[0] })
$OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).ProviderPath

Write-Host 'Who still sends with a password over SMTP?' -ForegroundColor White
Write-Host 'This script only reads. It asks before each sign-in, and its files stay on this computer.'
if (-not $NoGraph -and -not $NoExchange) { Write-Host 'To read everything, one account needs two roles: Reports Reader for Graph and Global Reader for Exchange.' }

$graphOpened = $false; $exchangeOpened = @(); $tenant = ''
try {
    $skip = if ($NoGraph) { 'You chose -NoGraph.' } else { try { Open-GraphSession } catch { Set-Failure $logSource $_; "The sign-in to Graph didn't work. $($logSource.Detail)" } }
    if ($skip) { $logSource.Detail = $skip; $usageSource.Detail = $skip; Write-Host "  Not read: $skip" }
    $useGraph = -not $skip
    $skip = if ($NoExchange) { 'You chose -NoExchange.' } else { try { Open-ExchangeSession } catch { Set-Failure $settingsSource $_; "The sign-in to Exchange didn't work. $($settingsSource.Detail) Microsoft's Graph and Exchange modules can break each other in one window: open a new one and add -NoGraph, or see `"If a sign-in fails`" in the README." } }
    if ($skip) { $settingsSource.Detail = $skip; Write-Host "  Not read: $skip" }
    $useExchange = -not $skip

    $sessions = if ($useExchange) { @(Get-ExchangeSession) } else { @() }
    $tenantIds = @(@($sessions | ForEach-Object { "$(Get-Field $_ 'TenantID')" }) + @(if ($useGraph) { "$(Get-Field (Get-MgContext) 'TenantId')" }))
    $tenants = @($tenantIds | Where-Object { $_ } | Sort-Object -Unique)
    if ($tenants.Count -gt 1) { throw "You are signed in to more than one tenant: $($tenants -join ', '). Close this window, open a new one and sign in to one tenant only." }
    if ($tenants) { $tenant = "tenant $($tenants[0])" }

    Write-Host ''
    if ($useExchange) {
        Write-Host 'Reading the mailbox settings...'
        try {
            Read-MailboxSettings
            if ($tenantIds -contains '') { $settingsSource.State = 'Part'; $settingsSource.Detail += ' I couldn''t check that Exchange and Graph are signed in to the same tenant.' }
        } catch { Set-Failure $settingsSource $_ }
    }
    if ($reportFile) { Write-Host 'Reading your SMTP AUTH clients report...'; Read-SmtpReport $reportFile } else { $reportSource.Detail = 'You gave no file.' }
    if ($logFiles) { Write-Host 'Reading your sign-in log files...'; Read-SignInFiles $logFiles } else { $fileSource.Detail = 'You gave no file.' }
    if ($useGraph) {
        Write-Host 'Reading the email app usage report...'
        try { Read-UsageReport } catch { Set-Failure $usageSource $_ }
        Write-Host "Reading $Days days of the sign-in log..."
        Read-SignInLog
        if ($CheckSecurityDefaults) {
            try { $securityDefaults = Get-Field (Invoke-Patiently { Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/policies/identitySecurityDefaultsEnforcementPolicy' -ErrorAction Stop }) 'isEnabled' }
            catch { Write-Host '  I couldn''t read whether security defaults are on.' }
        }
    }

    # A file from another tenant would make every mailbox here look unused.
    $strangers = @($accounts.Values | Where-Object { $_.InReport -and -not $_.Known -and $_.Account -match '@' } | ForEach-Object { $_.Account.Split('@')[-1].ToLowerInvariant() } | Sort-Object -Unique)
    if ($settingsSource.State -ne 'No' -and $strangers) {
        $ours = @($aliases.Keys | ForEach-Object { $_.Split('@')[-1] } | Sort-Object -Unique)
        $strangers = @($strangers | Where-Object { $_ -notin $ours })
        if ($strangers) { $reportSource.State = 'Part'; $reportSource.Detail += " It has senders at $(($strangers | Select-Object -First 3) -join ', '), and no mailbox here uses that domain. Is the file from another tenant?" }
    }

    if ($orgName) { $tenant = "$orgName, $tenant" }
    $sending = @($accounts.Values | Where-Object { $_.InReport -or $_.SignIns -or $_.SmtpApp })
    $subjectNote = ''
    if ($ReadSubjects -and $useExchange -and $sending) {
        Write-Host 'Looking at the last 10 days of mail from those senders...'
        # Microsoft allows 100 of these requests in 5 minutes.
        $asked = @($sending | Select-Object -First 90)
        if ($sending.Count -gt 90) { $subjectNote = "I looked at the mail of 90 of the $($sending.Count) senders." }
        try { Read-Subjects $asked } catch { $subjectNote = 'I couldn''t finish looking at the mail those senders sent (message trace).' }
    }
} finally {
    if ($graphOpened) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null }
    if ($exchangeOpened) { Disconnect-ExchangeOnline -ConnectionId $exchangeOpened -Confirm:$false -ErrorAction SilentlyContinue | Out-Null }
}

# ---------------------------------------------------------------- verdicts

$looked = $reportSource.State -eq 'Read' -or $logSource.State -eq 'Read'

$copierWords = '(^|[^a-z])(scan(s|ner|ners|ning|ned)?|scan2\w*|scanto\w*|mfp|mfc|copier|copiers|copy|printer|printers|print|fax|kopierer|drucker|imprimante|bizhub|kyocera|ricoh|xerox|konica|lexmark|laserjet)([^a-z]|$)'
$programWords = '(^|[^a-z])(no-?reply|do-?not-?reply|alerts?|monitor(ing)?|backups?|veeam|notifications?|notify|erp|crm|sql|nas|synology|qnap|ups|servers?|svc|service|app|apps|web|website|wordpress|smtp|relay|mailer|system|reports?|invoices?|billing)([^a-z]|$)'

function Set-Kind($a) {
    $label = "$($a.Address) $($a.Account) $($a.Name)" -replace '@\S+', ''
    if ($a.SubjectClue) { $a.Kind = 'Probably a copier or scanner'; $a.KindWhy = "a subject line says `"$($a.SubjectClue)`"" }
    elseif ($label -match $copierWords -or $label -match '(\w*)(scanner|copier|printer)') { $a.Kind = 'Probably a copier or scanner'; $a.KindWhy = "the mailbox name has `"$($Matches[2])`" in it" }
    elseif ($label -match $programWords) { $a.Kind = 'Probably a program or server'; $a.KindWhy = "the mailbox name has `"$($Matches[2])`" in it" }
    elseif ($a.OtherApps) { $a.Kind = 'Probably a person''s mailbox that a device or program also uses'; $a.KindWhy = 'the same account reads mail in Outlook or another mail app' }
    else { $a.Kind = 'Can''t tell what it is'; $a.KindWhy = 'neither the name nor the logs give a clue' }
}

function Set-Verdict($a) {
    $signsIn = $a.SignIns -gt 0
    $a.Verdict = if ($a.Basic) { 'Stops' }
    elseif ($signsIn -and $a.OAuth) { 'Check' }
    elseif ($signsIn) { 'Probably stops' }
    elseif ($a.OtherMethod -or ($a.SmtpApp -and -not $a.OAuth)) { 'Check' }
    elseif ($a.OAuth) { 'OAuth only' }
    elseif ($a.Refused) { 'Already refused' }
    elseif ($null -eq $a.Allowed) { 'Setting not read' }
    elseif (-not $a.Allowed -or $a.PolicyBlocks) { 'Off' }
    elseif ($looked) { 'Allowed, not seen' }
    else { 'Allowed, not checked' }
    $sent = $a.Verdict -in 'Stops', 'Probably stops', 'Check'
    if ($sent -and ($a.Allowed -eq $false -or $a.PolicyBlocks)) { $a.Verdict = 'Sent, now off' }

    $ips = @($a.Ips.Values | Where-Object { $_.Ok } | Sort-Object Ok -Descending | ForEach-Object { $_.Ip } | Where-Object { $_ -match '[.:]' })
    $find = if ($ips) { "Look for the device or program at $($ips[0])$(if ($ips.Count -gt 1) { " and $($ips.Count - 1) more" })." } else { 'Find the device or program that has this mailbox''s password.' }
    $move = 'Move it to OAuth if its maker supports that, or to a connector.'
    if ($a.Outside -gt 0) { $move += ' It sent to outside addresses in the last 10 days, so Direct Send and High Volume Email don''t cover everything.' }
    elseif ($a.Outside -eq 0) { $move += ' In the last 10 days it only wrote to your own domains, so Direct Send or High Volume Email could be enough.' }
    $a.Todo = switch ($a.Verdict) {
        'Stops' { "$find $move" }
        'Probably stops' { "$find The log doesn't say outright that it used a password. The SMTP AUTH clients report does. $move" }
        'Check' {
            if ($signsIn) { 'The report shows OAuth, but the sign-in log also has SMTP sign-ins that look like a password. Check every device that uses this mailbox.' }
            elseif ($a.InReport) { 'It sent over SMTP, but the report doesn''t say in a way I know whether it used a password. Look at its line in the admin center.' }
            elseif ($reportSource.State -ne 'No') { 'It used SMTP in the last 180 days, but isn''t in the report you exported. It may send rarely, or the report covers fewer days. Find out what it was for.' }
            else { 'It sent over SMTP, but I can''t see whether with a password. The SMTP AUTH clients report shows that.' }
        }
        'Sent, now off' {
            $how = if ($a.Allowed -eq $false) { 'SMTP sign-in is off for this mailbox now' } else { 'An authentication policy blocks passwords for this mailbox now' }
            if ($signsIn) { "$how, and the log shows this account signing in itself before. It has probably stopped sending already. $find $move" }
            else { "$how. Either it has stopped sending already, or another account signs in and sends as this address, and then that account will stop. Find out which. $move" }
        }
        'OAuth only' { "The report shows only OAuth for the dates you exported, and Microsoft isn't turning OAuth off.$(if ($reportSource.State -ne 'Read') { ' But I couldn''t rely on all of that report, so check it.' })" }
        'Already refused' { "No sign-in worked$(if ($a.RefusedCode) { ", last error $($a.RefusedCode)" }). It's a device that already fails, or a stranger guessing passwords. If you don't know the IP address, it's probably the second.$(if ($now -ge $changeStarts) { ' It can also be a device that Microsoft''s change has stopped.' })" }
        'Allowed, not seen' { 'I saw no use. Before you turn it off, make sure it isn''t for something that sends once a quarter, or that signs in here and sends as another address: the report lists senders, not sign-ins.' }
        'Allowed, not checked' { 'It may send over SMTP. I couldn''t check whether it does.' }
        'Setting not read' { 'Exchange didn''t give me this mailbox''s setting, so look at it by hand.' }
        default { '' }
    }
    if ($sent -and $settingsSource.State -ne 'No' -and -not $a.Known) { $a.Todo = "This isn't a mailbox I found here. It can be an address that another account sends as, or a deleted account. $($a.Todo)" }
    # Many refusals and then a success is also what a guessed password looks like.
    $guessed = @($a.Ips.Values | Where-Object { $_.Ok -and $_.Refused -ge 10 })
    if ($guessed) { $a.Todo = "First check $($guessed[0].Ip): it was refused $(Format-Count $guessed[0].Refused 'time' 'times') and also got in. If you don't know that address, treat the password as stolen: reset it and revoke the account's sessions. $($a.Todo)" }
}

$order = 'Stops', 'Probably stops', 'Check', 'Sent, now off', 'OAuth only', 'Already refused', 'Setting not read', 'Allowed, not checked', 'Allowed, not seen', 'Off'
foreach ($a in $accounts.Values) { Set-Kind $a; Set-Verdict $a }
$all = @($accounts.Values | Sort-Object { [array]::IndexOf($order, $_.Verdict) }, { - [long]$_.Messages }, { - $_.SignIns }, Account)
# Windows PowerShell has no .Count on a single object, so every list below is wrapped in @().
function Select-Verdict([string[]]$Names) { $all | Where-Object { $_.Verdict -in $Names } }
$stops = @(Select-Verdict 'Stops', 'Probably stops')
$check = @(Select-Verdict 'Check', 'Sent, now off')
$fine = @(Select-Verdict 'OAuth only')
$refused = @(Select-Verdict 'Already refused')
$allowed = @(Select-Verdict 'Allowed, not seen', 'Allowed, not checked', 'Setting not read')
$off = @(Select-Verdict 'Off')

$hiddenNames = $usageSource.Detail -match 'hides the names'
$mayUsePassword = @($accounts.Values | Where-Object { $_.Known -and $_.Allowed -ne $false -and $_.PolicyBlocks -ne $true })
$everyoneOff = $settingsSource.State -eq 'Read' -and -not $mayUsePassword
$known = @($accounts.Values | Where-Object { $_.Known }).Count
$needed = @($sources.Keys | Where-Object { $_ -ne 'LogFile' -or $logFiles } | ForEach-Object { $sources[$_] })
$gaps = @($needed | Where-Object { $_.State -ne 'Read' } | ForEach-Object { $_.Name })
# The best result there is, and still no green light: the report can't prove its own dates or filter.
# It needs every source read in full, and Microsoft's change not started: later, a stopped device looks like no device.
$allRead = -not $gaps -and $now -lt $changeStarts

if ($stops) {
    $probably = if (@(Select-Verdict 'Probably stops')) { ', or probably send,' } else { '' }
    $headline = "$(Format-Count $stops.Count "account sends$($probably -replace 'send', 'sends')" "accounts send$probably") with a password and will stop"
    $summary = 'They stop when Microsoft''s change reaches your tenant, unless you move them or exempt the mailbox first.'
    if ($check) { $summary += " $(Format-Count $check.Count 'more account needs' 'more accounts need') a look." }
    if ($gaps) { $summary += ' There may be others: I couldn''t read everything, see "What I looked at".' }
} elseif ($check -or $hiddenNames) {
    $headline = if ($check) { "$(Format-Count $check.Count 'account' 'accounts') sent over SMTP and $(if ($check.Count -eq 1) { 'needs' } else { 'need' }) a look" } else { 'Someone sends over SMTP, but Microsoft hides who' }
    $summary = 'Whatever still sends with a password stops when Microsoft''s change reaches your tenant. The SMTP AUTH clients report shows who used one.'
} elseif ($everyoneOff) {
    $headline = "SMTP sign-in with a password is off for the $(Format-Count $known 'mailbox' 'mailboxes') I could see"
    $summary = 'That is what the settings say now. If your role covers only part of the organization, there may be mailboxes I didn''t get.'
} elseif ($allRead) {
    $headline = 'No password senders in the report or in 30 days of sign-ins'
    $summary = 'I could read every source, and none shows one. Three things can still hide a sender: the report has only the dates and the filter you picked, Microsoft''s pages don''t agree on the name the log gives these sign-ins, and a device that sends once a quarter may be in neither.'
} elseif ($looked) {
    $headline = 'I found no password senders, but this is not an all-clear'
    $summary = if ($reportSource.State -eq 'Read') { 'There are none in the report you exported. The file doesn''t show which dates or filter you picked, and the page starts at 7 days, so check both.' } else { '' }
    if ($logSource.State -eq 'Read') { $summary += ' There are no SMTP sign-ins in 30 days of the sign-in log. Microsoft''s pages don''t agree on the name it gives them, so that alone doesn''t prove nobody sends.' }
} else {
    $headline = 'I can''t tell who sends'
    $summary = 'This is not an all-clear. I couldn''t read a source that shows password senders, so there may be some.'
}
if (-not $stops -and -not $check) {
    if ($gaps) { $summary += " I didn't get all of: $($gaps -join ', '). `"What I looked at`" says how to." }
    if ($now -ge $changeStarts) { $summary += ' Microsoft''s change may already have reached you. A device it stopped shows up as a refused sign-in, or not at all.' }
}
if ($refused) { $summary += " $(Format-Count $refused.Count 'account' 'accounts') had only refused sign-ins, listed further down." }
if ($securityDefaults -eq $true) { $summary += ' Security defaults are on. Microsoft says they block password sign-in over SMTP, but I didn''t see that for myself, so don''t rely on it alone.' }
$summary = $summary.Trim()

$ways = @(
    , @('OAuth on the device', 'Free. Same server and port, and mail can go anywhere.', 'The device or program must support it, sometimes only after a firmware update, and SMTP sign-in must stay allowed for the mailbox. Somebody signs in once per device, and again if it expires.')
    , @('Connector (SMTP relay)', 'Free. Mail can go anywhere and needs no mailbox.', 'Port 25 must be open, and you need a fixed public IP address that is only yours, or a certificate on the device. Dynamic addresses aren''t allowed.')
    , @('Direct Send', 'Free. No sign-in.', ('Only reaches people in your own organization. Needs port 25, and mail is filtered like any mail from outside.' + $(if ($directSendRejected -eq $true) { ' Your organization has it turned off (RejectDirectSend is on).' } elseif ($directSendRejected -eq $false) { ' It isn''t turned off in your organization.' })))
    , @('High Volume Email', 'Still takes a password, until September 2028.', 'Only reaches people in your own organization. Not free: $42 per million recipients, billed through an Azure subscription. Security defaults have to be off to use a password.')
)
if ($now -lt $exemptionEnds) {
    $ways += , @('Exempt the mailbox', 'Free. The device stays as it is.', 'Only until March 31, 2027, and at most 50 mailboxes. A Global or Exchange Administrator does it at https://aka.ms/SMTPBasicAuthDiag, 10 at a time. Setting SmtpClientAuthenticationDisabled to False doesn''t exempt anything.')
} else {
    $ways += , @('Exempt the mailbox', 'Microsoft offered this until March 31, 2027.', 'Check whether it still exists: https://aka.ms/SMTPBasicAuthDiag')
}
$change = 'Microsoft starts turning password sign-in over SMTP off for existing tenants in late January 2027 and expects to finish by mid-March 2027. It hasn''t published dates per tenant. It will announce the final removal date in the second half of 2027.'
$stale = if (($now - $factsChecked).TotalDays -gt 45) { "I last checked these dates and limits on $(Format-Day $factsChecked), so look for newer news from Microsoft." } else { "Checked on $(Format-Day $factsChecked)." }

# ---------------------------------------------------------------- the files it writes

function Get-Often($a) {
    $parts = @()
    if ($null -ne $a.Messages) { $parts += Format-Count $a.Messages 'message' 'messages' }
    if ($null -ne $a.OAuthMessages) { $parts += (Format-Count $a.OAuthMessages 'message' 'messages') + ' with OAuth' }
    if ($a.SignIns) { $parts += Format-Count $a.SignIns 'sign-in' 'sign-ins' }
    if ($a.Refused) { $parts += "$($a.Refused.ToString('N0', $inv)) refused" }
    if (-not $parts -and $a.SmtpApp) { $parts += 'at least once in 180 days' }
    if ($parts) { $parts -join ', ' } else { 'not shown' }
}
function Get-Places($a) {
    @($a.Ips.Values | Sort-Object { - $_.Ok }, { - $_.Refused }, Ip | ForEach-Object {
            $n = @(if ($_.Ok) { $_.Ok.ToString('N0', $inv) }) + @(if ($_.Refused) { "$($_.Refused.ToString('N0', $inv)) refused" })
            "$($_.Ip) ($($n -join ', '))"
        })
}
# Excel runs a cell that starts with one of these as a formula.
function Protect-Cell($Value) { $t = "$Value" -replace '[\x00-\x08\x0b\x0c\x0e-\x1f]', ''; if ($t -match '^[=+\-@\t\r]') { "'$t" } else { $t } }

$base = Join-Path $OutputFolder ('who-still-sends-' + (Get-Date).ToString('yyyy-MM-dd-HHmmss', $inv))
$utf8 = [Text.UTF8Encoding]::new($true)
$table = $all | Select-Object @{ n = 'Account'; e = { Protect-Cell $_.Account } }, @{ n = 'Primary address'; e = { Protect-Cell $_.Address } },
@{ n = 'Name'; e = { Protect-Cell $_.Name } }, @{ n = 'Mailbox type'; e = { $_.Type } }, @{ n = 'Result'; e = { $_.Verdict } },
@{ n = 'Messages with a password'; e = { if ($_.Basic) { $_.Messages } } }, @{ n = 'Messages with OAuth'; e = { $_.OAuthMessages } }, @{ n = 'Messages, method not shown'; e = { if (-not $_.Basic) { $_.Messages } } }, @{ n = 'Sign-ins that worked'; e = { $_.SignIns } }, @{ n = 'Sign-ins refused'; e = { $_.Refused } },
@{ n = 'Last seen (UTC)'; e = { Format-Utc $_.LastSeen } }, @{ n = 'From'; e = { Protect-Cell ((Get-Places $_) -join '; ') } },
@{ n = 'Used an SMTP app in 180 days'; e = { if ($_.SmtpApp) { 'yes' } elseif ($usageSource.State -eq 'Read' -and $inUsage.Contains($_.Account.ToLowerInvariant())) { 'no' } else { 'not known' } } },
@{ n = 'SMTP sign-in allowed'; e = { if ($null -eq $_.Allowed) { 'not known' } elseif ($_.Allowed) { "yes ($($_.AllowedWhy))" } else { "no ($($_.AllowedWhy))" } } },
@{ n = 'Password blocked by a policy'; e = { if ($null -eq $_.PolicyBlocks) { 'not known' } elseif ($_.PolicyBlocks) { 'yes' } else { 'no' } } },
@{ n = 'Kind'; e = { $_.Kind } }, @{ n = 'Why I think so'; e = { Protect-Cell $_.KindWhy } }, @{ n = 'What to do'; e = { Protect-Cell $_.Todo } }
$lines = @("# $headline. $summary") + @($sources.Values | ForEach-Object { "# $($_.Name): $(switch ($_.State) { 'Read' { 'read' } 'Part' { 'partly read' } default { 'NOT READ' } }). $($_.Detail)" })
$csvLines = @($table | ConvertTo-Csv | Where-Object { $_ -notlike '#TYPE *' })
if (-not $csvLines) { $csvLines = @('"Account","Result"') }
$noteLines = @($lines | ForEach-Object { '"' + ($_ -replace '\s+', ' ' -replace '"', '""') + '"' })
[IO.File]::WriteAllText("$base.csv", (($csvLines + '' + $noteLines) -join "`r`n") + "`r`n", $utf8)

function ConvertTo-SafeText([string]$Text) { [Net.WebUtility]::HtmlEncode(($Text -replace '[\x00-\x08\x0b\x0c\x0e-\x1f]', '')) }

function Get-Row($a) {
    $class = switch ($a.Verdict) { 'Stops' { 'stop' } 'Probably stops' { 'stop' } 'OAuth only' { 'ok' } default { 'ask' } }
    $places = @(Get-Places $a)
    $from = if ($places) { (@($places | Select-Object -First 5 | ForEach-Object { ConvertTo-SafeText $_ }) + @(if ($places.Count -gt 5) { "and $($places.Count - 5) more, in the CSV file" })) -join '<br>' } else { 'not shown' }
    $last = if ($a.LastSeen) { Format-Utc $a.LastSeen } elseif ($a.LastRefused) { "refused $(Format-Utc $a.LastRefused)" } else { 'not shown' }
    $extra = @(@($a.Name) + @(if ($a.Type -match 'Shared') { 'shared mailbox' }) + @(if ($a.Address -and $a.Address -ne $a.Account) { $a.Address }) | Where-Object { $_ }) -join ', '
    "<tbody><tr class=""$class""><td class=""res"">$(ConvertTo-SafeText $a.Verdict)</td><th scope=""row"">$(ConvertTo-SafeText $a.Account)<span>$(ConvertTo-SafeText $extra)</span></th>" +
    "<td data-l=""How often"">$(ConvertTo-SafeText (Get-Often $a))</td><td data-l=""Last seen"">$(ConvertTo-SafeText $last)</td><td data-l=""From"">$from</td></tr>" +
    "<tr class=""todo""><td></td><td colspan=""4""><b>$(ConvertTo-SafeText $a.Kind)</b>, because $(ConvertTo-SafeText $a.KindWhy). $(ConvertTo-SafeText $a.Todo)</td></tr></tbody>"
}
function Get-Table($List, [string]$Caption) {
    $shown = @($List | Select-Object -First 500)
    $more = if ($List.Count -gt 500) { "<p>The other $(($List.Count - 500).ToString('N0', $inv)) are in the CSV file.</p>" } else { '' }
    "<table class=""log""><caption>$(ConvertTo-SafeText $Caption)</caption><thead><tr><th>Result</th><th>Account</th><th>How often</th><th>Last seen</th><th>From</th></tr></thead>$(($shown | ForEach-Object { Get-Row $_ }) -join "`n")</table>$more"
}
function Get-NameList($List) {
    $shown = @($List | Select-Object -First 1000 | ForEach-Object { "<li>$(ConvertTo-SafeText $_.Account)</li>" })
    if ($List.Count -gt 1000) { $shown += "<li>and $(($List.Count - 1000).ToString('N0', $inv)) more, in the CSV file</li>" }
    "<ul class=""names"">$($shown -join '')</ul>"
}

$tone = if ($stops) { 'stop' } elseif ($allRead -and -not $check -and -not $hiddenNames) { 'plain' } else { 'ask' }
$html = [Collections.Generic.List[string]]::new()
$html.Add(@"
<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<title>SMTP password report</title>
<style>
:root{--ink:#1b1f1c;--muted:#4b5550;--rule:#d9dcd6;--red:#b42318;--green:#166534;--serif:"IBM Plex Serif",Georgia,"Times New Roman",serif;--sans:"IBM Plex Sans","Segoe UI",system-ui,sans-serif;--mono:"IBM Plex Mono",Consolas,Menlo,monospace}
*{box-sizing:border-box}
body{margin:0;background:#fbfbf8;color:var(--ink);font:16px/1.55 var(--sans)}
main{max-width:64rem;margin:0 auto;padding:2rem 16px 3rem}
.slip{font:13px/1.7 var(--mono);border-top:3px solid var(--ink);border-bottom:1px dashed var(--muted);padding:.8rem 0;margin:0 0 2rem;display:grid;grid-template-columns:max-content 1fr;gap:0 1.5rem}
.slip dt{text-transform:uppercase;color:var(--muted)}.slip dd{margin:0;overflow-wrap:anywhere}
h1{font:600 2.1rem/1.2 var(--serif);letter-spacing:-.01em;margin:0 0 .7rem;max-width:26ch}
h1.stop{color:var(--red)}
h2{font:600 1.3rem/1.3 var(--serif);margin:2.6rem 0 .7rem}
p{max-width:70ch;margin:0 0 .9rem}table+p,details+p{margin-top:1.1rem}a{color:var(--green)}
table{width:100%;border-collapse:collapse;font-size:.92rem}
caption{text-align:left;color:var(--muted);padding-bottom:.5rem}
thead th{font:500 .74rem/1.4 var(--mono);text-transform:uppercase;letter-spacing:.05em;color:var(--muted);text-align:left;padding:.4rem .8rem .4rem 0;border-bottom:1px solid var(--ink)}
td,tbody th{text-align:left;vertical-align:top;padding:.7rem .8rem .2rem 0;font-weight:400}
.log tbody{border-bottom:1px solid var(--rule)}
.log .res{font:600 .82rem/1.8 var(--mono);text-transform:uppercase;width:7rem}
.stop .res,.src .no{color:var(--red)}.ok .res,.src .read{color:var(--green)}
.log tbody th{font-weight:600;overflow-wrap:anywhere;width:34%}.log th span{display:block;font-weight:400;color:var(--muted);font-size:.86rem}
.log .todo td{padding:.1rem .8rem .8rem 0;max-width:none;color:var(--muted)}.todo b{color:var(--ink);font-weight:600}
.src tr{border-bottom:1px solid var(--rule)}.src td,.src th{padding-bottom:.7rem}.src th{width:30%;font-weight:600}
.src .state{font:600 .82rem/1.8 var(--mono);text-transform:uppercase;width:8rem}
.src small{display:block;font-size:.88rem;color:var(--muted);margin-top:.2rem}
details{border-top:1px solid var(--rule)}details:last-of-type{border-bottom:1px solid var(--rule)}
summary{cursor:pointer;font-weight:600;padding:.75rem 0}
.names{columns:18rem;font-size:.9rem;padding-left:1.1rem;margin:0 0 1rem}.names li{overflow-wrap:anywhere}
.foot{max-width:none;margin-top:2.6rem;border-top:3px solid var(--ink);padding-top:.9rem;font-size:.88rem;color:var(--muted)}
@media(max-width:699px){h1{font-size:1.6rem}thead{display:none}table,tbody,tr,td,tbody th{display:block;width:auto!important}
.log td,.log tbody th,.src td,.src th{padding:.1rem 0}.log tbody,.src tr{padding:.8rem 0}.log td[data-l]::before{content:attr(data-l) ": ";color:var(--muted)}.log .todo td:first-child{display:none}.log .todo td{padding:.3rem 0 0}}
@media print{body{background:#fff;font-size:12px}tbody,tr{break-inside:avoid}}
</style></head><body><main>
<dl class="slip"><dt>Report</dt><dd>Who sends with a password over SMTP</dd>$(if ($tenant) { "<dt>Company</dt><dd>$(ConvertTo-SafeText $tenant)</dd>" })<dt>Run</dt><dd>$(Format-Utc $now)</dd><dt>Times</dt><dd>all in UTC</dd></dl>
<h1 class="$tone">$(ConvertTo-SafeText $headline)</h1>
<p>$(ConvertTo-SafeText $summary)</p>
"@)
$senders = @($stops) + @($check) + @($fine)
if ($senders) { $html.Add('<h2>Who sends</h2>' + (Get-Table $senders '"Messages" come from the SMTP AUTH clients report, "sign-ins" from the sign-in log. A device can send many messages in one sign-in. If you don''t know an IP address, someone may have the password, so change the password before you do anything else.')) }
if ($subjectNote) { $html.Add("<p>$(ConvertTo-SafeText $subjectNote)</p>") }
$html.Add('<h2>What I looked at</h2><table class="src"><tbody>')
foreach ($s in $sources.Values) {
    $state = switch ($s.State) { 'Read' { 'Read' } 'Part' { 'Partly read' } default { 'Not read' } }
    $covers = if ($s.Covers) { " Covers $($s.Covers)." } else { '' }
    $tail = if ($s.State -eq 'Read') { "Can't show: $($s.Misses)" } else { "Can't show: $($s.Misses) To read it: $($s.Fix)" }
    $html.Add("<tr><th scope=""row"">$(ConvertTo-SafeText $s.Name)</th><td class=""state $(switch ($s.State) { 'Read' { 'read' } 'Part' { 'part' } default { 'no' } })"">$state</td><td>$(ConvertTo-SafeText "$($s.Detail)$covers")<small>$(ConvertTo-SafeText $tail)</small></td></tr>")
}
$html.Add('</tbody></table>')
if ($refused -or $allowed -or $off) {
    $html.Add('<h2>The other accounts</h2>')
    if ($refused) { $html.Add("<details><summary>Every SMTP sign-in was refused: $($refused.Count.ToString('N0', $inv))</summary>$(Get-Table $refused 'Devices that already fail, or strangers guessing passwords.')</details>") }
    foreach ($group in 'Setting not read', 'Allowed, not checked', 'Allowed, not seen') {
        $list = @(Select-Verdict $group)
        if (-not $list) { continue }
        $title = switch ($group) { 'Setting not read' { 'I couldn''t read the setting' } 'Allowed, not checked' { 'May sign in over SMTP, and I couldn''t check whether they do' } default { 'May sign in over SMTP, but I saw no use' } }
        $html.Add("<details><summary>${title}: $($list.Count.ToString('N0', $inv))</summary><p>$(ConvertTo-SafeText $list[0].Todo)</p>$(Get-NameList $list)</details>")
    }
    if ($off) { $html.Add("<p>SMTP sign-in with a password is already off for $(Format-Count $off.Count 'mailbox' 'mailboxes'), listed in the CSV file.</p>") }
}
$html.Add('<h2>Ways to keep a device sending</h2><table class="src"><tbody>')
foreach ($w in $ways) { $html.Add("<tr><th scope=""row"">$(ConvertTo-SafeText $w[0])</th><td>$(ConvertTo-SafeText $w[1])<small>$((ConvertTo-SafeText $w[2]) -replace '(https://aka\.ms/\w+)', '<a href="$1">$1</a>')</small></td></tr>") }
$html.Add(@"
</tbody></table>
<p>If a device can't do OAuth, the office has no fixed IP address and scans go to outside people, none of the free ways fits well. I make a paid relay for that case, <a href="https://stillsends.com">StillSends</a>, at `$12 a month per tenant, for US customers only at the moment. You don't need it for anything above.</p>
<h2>What Microsoft changes</h2>
<p>$(ConvertTo-SafeText $change) $(ConvertTo-SafeText $stale)</p>
<p>Sources: <a href="https://techcommunity.microsoft.com/blog/exchange/reminder-smtp-auth-basic-authentication-will-be-disabled-by-default-soon/4583078">Microsoft's reminder of December 16, 2026</a>, message MC1603745 in your Microsoft 365 message center, and <a href="https://learn.microsoft.com/en-us/exchange/mail-flow-best-practices/how-to-set-up-a-multifunction-device-or-application-to-send-email-using-microsoft-365-or-office-365">Microsoft's guide to sending from devices</a>.</p>
<p class="foot">This page loads nothing from the internet and has no scripts in it. It holds mailbox names and IP addresses, so think before you forward it. The kind of device is a guess. The CSV file has every account.</p>
</main></body></html>
"@)
[IO.File]::WriteAllText("$base.html", ($html -join "`n"), $utf8)

# ---------------------------------------------------------------- on screen

$colour = switch ($tone) { 'stop' { 'Red' } 'plain' { 'White' } default { 'Yellow' } }
Write-Host ''
Write-Host $headline -ForegroundColor $colour
Write-Host $summary
foreach ($a in $senders | Select-Object -First 25) {
    Write-Host ''
    Write-Host "  $($a.Verdict.ToUpperInvariant())  $($a.Account)"
    Write-Host "    $(Get-Often $a)$(if ($a.LastSeen) { ", last $(Format-Utc $a.LastSeen)" })"
    $places = @(Get-Places $a)
    if ($places) { Write-Host "    From $(@($places | Select-Object -First 3) -join '; ')$(if ($places.Count -gt 3) { ' and others' })" }
    Write-Host "    $($a.Kind) ($($a.KindWhy))"
    Write-Host "    $($a.Todo)"
}
if ($senders.Count -gt 25) { Write-Host ''; Write-Host "  And $($senders.Count - 25) more in the files." }
Write-Host ''
Write-Host 'What I looked at'
foreach ($s in $sources.Values) {
    $state = switch ($s.State) { 'Read' { 'READ       ' } 'Part' { 'PARTLY READ' } default { 'NOT READ   ' } }
    Write-Host "  $state  $($s.Name)" -ForegroundColor $(if ($s.State -eq 'Read') { 'Gray' } else { 'Yellow' })
    Write-Host "               $($s.Detail)"
    if ($s.State -ne 'Read') { Write-Host "               $($s.Fix)" }
}
Write-Host ''
if ($refused) { Write-Host "$(Format-Count $refused.Count 'account' 'accounts') had only refused SMTP sign-ins." }
if ($allowed) { Write-Host "$(Format-Count $allowed.Count 'more mailbox' 'more mailboxes') may sign in over SMTP$(if (-not $looked) { ', and I couldn''t check whether they do' })." }
if ($subjectNote) { Write-Host $subjectNote }
Write-Host "Report: $base.html"
Write-Host "Table:  $base.csv"
