# Runs the whole script against a made-up tenant (MockTenant.psm1). Nothing here signs in to anything.
#   pwsh -NoProfile -c "Invoke-Pester ./test"        (Pester 5 or 6)
BeforeAll {
    $script:target = Join-Path $PSScriptRoot '../who-still-sends.ps1'
    Import-Module (Join-Path $PSScriptRoot 'MockTenant.psm1') -Force
    $script:allClear = '^No password senders in|<h1 class="plain"'

    function Invoke-Checker([hashtable]$With = @{}) {
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        [void](New-Item -ItemType Directory $folder)
        $console = & $script:target -OutputFolder $folder @With *>&1 | Out-String -Width 4000
        $csvPath = Get-ChildItem $folder -Filter *.csv | Select-Object -First 1
        $htmlPath = Get-ChildItem $folder -Filter *.html | Select-Object -First 1
        $csvText = [IO.File]::ReadAllText($csvPath.FullName)
        $html = [IO.File]::ReadAllText($htmlPath.FullName)
        $rows = @(($csvText -split "`r`n`r`n")[0] | ConvertFrom-Csv)
        [pscustomobject]@{
            Console = $console; Html = $html; CsvText = $csvText; CsvPath = $csvPath.FullName; Rows = $rows
            Headline = [regex]::Match($html, '<h1[^>]*>(.*?)</h1>').Groups[1].Value
        }
    }
    function New-File([string]$Name, [string[]]$Lines) {
        $path = Join-Path $TestDrive "$([guid]::NewGuid().ToString('N'))-$Name"
        [IO.File]::WriteAllText($path, ($Lines -join "`r`n"), [Text.UTF8Encoding]::new($true)); $path
    }
    function New-CleanReport { New-SmtpReport 'boss@contoso.com,contoso.com,Modern Auth,0,0,100,3' }
    # Runs the script as if today were another day.
    function Invoke-CheckerOn([string]$Day, [hashtable]$With = @{}) {
        $copy = Join-Path $TestDrive "on-$Day.ps1"; $was = $script:target
        [IO.File]::WriteAllText($copy, [IO.File]::ReadAllText((Resolve-Path $was)).Replace('$now = [datetime]::UtcNow', "`$now = [datetime]::SpecifyKind([datetime]'$Day', 'Utc')"))
        $script:target = $copy; try { Invoke-Checker $With } finally { $script:target = $was }
    }
    function New-SmtpReport([string[]]$Lines) { New-File 'smtp.csv' (@('Sender address,Domain,Authentication Protocol,TLS 1.0,TLS 1.1,TLS 1.2,Messages sent') + $Lines) }
    # The columns of a real download, with the repeated "Incoming token type".
    function New-SignInFile([string[]]$Lines) { New-File 'signins.csv' (@('"Date (UTC)","Request ID","User","Username","Incoming token type","IP address","Status","Sign-in error code","Client app","Incoming token type"') + $Lines) }
    function Get-Result($Run, [string]$Account) { ($Run.Rows | Where-Object Account -EQ $Account).Result }
}

Describe 'What it is allowed to do' {
    BeforeAll {
        $ast = [Management.Automation.Language.Parser]::ParseFile((Resolve-Path $script:target), [ref]$null, [ref]$null)
        $script:commands = $ast.FindAll({ $args[0] -is [Management.Automation.Language.CommandAst] }, $true)
        $script:own = $ast.FindAll({ $args[0] -is [Management.Automation.Language.FunctionDefinitionAst] }, $true).Name
        $script:source = [IO.File]::ReadAllText((Resolve-Path $script:target))
    }
    It 'calls only commands on this list' {
        $known = 'Connect-ExchangeOnline', 'Disconnect-ExchangeOnline', 'Get-ConnectionInformation', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Get-MgContext', 'Invoke-MgGraphRequest',
        'Get-TransportConfig', 'Get-OrganizationConfig', 'Get-AuthenticationPolicy', 'Get-User', 'Get-CASMailbox', 'Get-EXOMailbox', 'Get-AcceptedDomain', 'Get-MessageTraceV2',
        'Set-StrictMode', 'Write-Verbose', 'Group-Object', 'Get-Location', 'Get-Command', 'Get-Date', 'Get-Item', 'Join-Path', 'Split-Path', 'Resolve-Path', 'Test-Path', 'Remove-Item', 'Read-Host', 'Write-Host', 'Start-Sleep', 'Out-Null',
        'ForEach-Object', 'Where-Object', 'Select-Object', 'Sort-Object', 'ConvertFrom-Csv', 'ConvertTo-Csv'
        $used = $script:commands | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ } | Sort-Object -Unique
        $used | Where-Object { $_ -notin $known -and $_ -notin $script:own } | Should -BeNullOrEmpty
    }
    It 'has no function that a command or alias of Microsoft''s modules can replace' {
        $script:own | Where-Object { Get-Alias $_ -ErrorAction SilentlyContinue } | Should -BeNullOrEmpty
        $script:own | Where-Object { $_ -match '^(Connect|Disconnect|Invoke)-' -and $_ -notin 'Invoke-Patiently' } | Should -BeNullOrEmpty
    }
    It 'only ever sends GET to Graph' {
        $graph = @($script:commands | Where-Object { $_.GetCommandName() -eq 'Invoke-MgGraphRequest' })
        $graph.Count | Should -BeGreaterThan 2
        $graph | Where-Object { $_.Extent.Text -notmatch '-Method GET' } | Should -BeNullOrEmpty
    }
    It 'deletes nothing but its own temporary file' {
        $removes = @($script:commands | Where-Object { $_.GetCommandName() -eq 'Remove-Item' })
        $removes.Count | Should -Be 1
        $removes[0].Extent.Text | Should -Match '-LiteralPath \$temp '
    }
    It 'contacts no address but Microsoft Graph' {
        [regex]::Matches($script:source, "-Uri[^\r\n]*?https?://([^/'`"]+)") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique | Should -Be 'graph.microsoft.com'
        $script:source | Should -Not -Match 'WebClient|HttpClient|Invoke-WebRequest|Invoke-RestMethod|Net\.Sockets|Invoke-Expression|Add-Type'
    }
    It 'is plain ASCII, so Windows PowerShell 5.1 reads it correctly' { $script:source | Should -Not -Match '[^\x00-\x7F]' }
    It 'asks for read permissions only, and for the policy one only when told to' {
        Reset-Tenant; Add-Mailbox 'a@contoso.com'
        [void](Invoke-Checker); $T.Scopes | Should -Be 'Reports.Read.All', 'AuditLog.Read.All'
        Reset-Tenant; Add-Mailbox 'a@contoso.com'
        [void](Invoke-Checker @{ CheckSecurityDefaults = $true }); $T.Scopes | Should -Contain 'Policy.Read.All'
        $T.Loaded | Where-Object { $_ -notlike 'Get-*' } | Should -BeNullOrEmpty
    }
    It 'leaves the temporary usage file nowhere' {
        Reset-Tenant; Add-Mailbox 'a@contoso.com'; Add-Usage 'a@contoso.com'
        $before = @(Get-ChildItem ([IO.Path]::GetTempPath()) -Filter *.csv).Count
        [void](Invoke-Checker); @(Get-ChildItem ([IO.Path]::GetTempPath()) -Filter *.csv).Count | Should -Be $before
    }
}

Describe 'Signing in' {
    BeforeEach { Reset-Tenant; Add-Mailbox 'a@contoso.com' }
    It 'explains and asks before each sign-in' {
        $r = Invoke-Checker
        $T.Asked.Count | Should -Be 2
        $r.Console | Should -Match '(?s)Role needed:  Reports Reader.+Reports\.Read\.All.+AuditLog\.Read\.All.+Role needed:  Global Reader'
    }
    It 'signs in to nothing after a no, and does not call that an all-clear' {
        $T.Answer = ''; $r = Invoke-Checker
        $T.Calls | Should -BeNullOrEmpty
        $r.Headline | Should -Be 'I can&#39;t tell who sends'
    }
    It 'signs in to nothing with -NoGraph -NoExchange' {
        $r = Invoke-Checker @{ NoGraph = $true; NoExchange = $true; SmtpReport = (New-SmtpReport 'scan@contoso.com,contoso.com,Basic Auth,0,0,100,12') }
        $T.Calls | Should -BeNullOrEmpty; $T.Asked | Should -BeNullOrEmpty
        Get-Result $r 'scan@contoso.com' | Should -Be 'Stops'
    }
    It 'closes only the sessions it opened' {
        [void](Invoke-Checker); $T.Calls | Should -Contain 'Disconnect-MgGraph'; $T.Calls | Should -Contain 'Disconnect-ExchangeOnline'
        Reset-Tenant; Add-Mailbox 'a@contoso.com'; $T.GraphOpen = $true; $T.Connections = @('theirs'); $T.Scopes = @('AuditLog.Read.All')
        $r = Invoke-Checker; $T.Calls | Where-Object { $_ -like '*connect-*' } | Should -BeNullOrEmpty
        $r.Console | Should -Match 'signed in as admin@contoso.com in tenant aaaaaaaa'; $r.Console | Should -Match 'doesn''t have Reports.Read.All'
    }
    It 'leaves an open compliance session open' {
        $T.Connections = @('compliance'); [void](Invoke-Checker)
        $T.Calls | Should -Contain 'Connect-ExchangeOnline'; $T.Calls | Should -Contain 'Disconnect-ExchangeOnline'; $T.Connections | Should -Be 'compliance'
    }
    It 'stops when the two sign-ins are for different tenants' {
        $T.GraphTenantId = 'bbbbbbbb-0000-0000-0000-000000000002'
        { Invoke-Checker } | Should -Throw '*more than one tenant*'
        $T.Calls | Should -Contain 'Disconnect-ExchangeOnline'
    }
}

Describe 'Reading who sends' {
    BeforeEach { Reset-Tenant }
    It 'says which mailbox stops, how often, last time and from where' {
        Add-Mailbox 'scans@contoso.com' 'Scans' $false 'SharedMailbox'
        Add-SignIn 'scans@contoso.com' -When '2026-12-24T06:10:00Z'; Add-SignIn 'scans@contoso.com' -When '2026-12-23T06:10:00Z'
        $r = Invoke-Checker @{ SmtpReport = (New-SmtpReport 'scans@contoso.com,contoso.com,TlsAuthLogin,0,0,100,"1,204"') }
        $row = $r.Rows | Where-Object Account -EQ 'scans@contoso.com'
        $row.Result | Should -Be 'Stops'; $row.'Messages with a password' | Should -Be '1204'; $row.'Last seen (UTC)' | Should -Be '2026-12-24 06:10 UTC'
        $row.From | Should -Be '203.0.113.7 (2)'; $row.Kind | Should -Be 'Probably a copier or scanner'
        $r.Headline | Should -Be '1 account sends with a password and will stop'
        $r.Console | Should -Match 'STOPS  scans@contoso.com'
    }
    It 'tells password from OAuth in both of Microsoft''s spellings' -ForEach @(
        @{ Text = 'Basic Auth'; Result = 'Stops' }, @{ Text = 'TlsAuthLogin'; Result = 'Stops' }, @{ Text = 'Modern Auth'; Result = 'OAuth only' }, @{ Text = 'XOAUTH2'; Result = 'OAuth only' }, @{ Text = 'Something new'; Result = 'Check' }
    ) {
        Add-Mailbox 'x@contoso.com' 'X' $false
        Get-Result (Invoke-Checker @{ SmtpReport = (New-SmtpReport "x@contoso.com,contoso.com,$Text,0,0,100,5") }) 'x@contoso.com' | Should -Be $Result
    }
    It 'joins the sign-in name, the main address and an alias of one mailbox into one row' {
        Add-Mailbox 'p.jones@contoso.onmicrosoft.com' 'Printer' $false 'UserMailbox' 'printer@contoso.com' '' @('mfp2@contoso.com')
        Add-SignIn 'P.Jones@contoso.onmicrosoft.com'; Add-Usage 'p.jones@contoso.onmicrosoft.com'
        $r = Invoke-Checker @{ SmtpReport = (New-SmtpReport 'MFP2@contoso.com,contoso.com,Basic Auth,0,0,100,9', 'printer@contoso.com,contoso.com,Basic Auth,0,0,100,1') }
        $r.Rows.Count | Should -Be 1; $r.Rows[0].'Messages with a password' | Should -Be '10'; $r.Rows[0].'Sign-ins that worked' | Should -Be '1'
    }
    It 'reads the non-interactive sign-ins too' {
        Add-Mailbox 'x@contoso.com' 'X' $false; Add-SignIn 'x@contoso.com' -Kind nonInteractiveUser
        Get-Result (Invoke-Checker) 'x@contoso.com' | Should -Be 'Probably stops'
    }
    It 'keeps refused sign-ins apart from sending' {
        Add-Mailbox 'boss@contoso.com' 'Boss' $false; 1..4 | ForEach-Object { Add-SignIn 'boss@contoso.com' '198.51.100.9' -Code 50126 }
        $r = Invoke-Checker
        Get-Result $r 'boss@contoso.com' | Should -Be 'Already refused'
        $r.Rows[0].From | Should -Be '198.51.100.9 (4 refused)'; $r.Html | Should -Match 'last error 50126'
    }
    It 'warns when the report says OAuth but the log shows SMTP sign-ins' {
        Add-Mailbox 'x@contoso.com' 'X' $false; Add-SignIn 'x@contoso.com'
        Get-Result (Invoke-Checker @{ SmtpReport = (New-SmtpReport 'x@contoso.com,contoso.com,Modern Auth,0,0,100,5') }) 'x@contoso.com' | Should -Be 'Check'
    }
    It 'warns about a guessed password before calling the sender a device' {
        Add-Mailbox 'x@contoso.com' 'X' $false; 1..50 | ForEach-Object { Add-SignIn 'x@contoso.com' '198.51.100.9' -Code 50126 }; Add-SignIn 'x@contoso.com' '198.51.100.9'
        $r = Invoke-Checker
        $r.Rows[0].'What to do' | Should -Match '^First check 198\.51\.100\.9: it was refused 50 times and also got in.+treat the password as stolen'
    }
    It 'does not promise a stop for a mailbox that is off now, and does not call it settled either' {
        Add-Mailbox 'scans@contoso.com' 'Scans' $true 'SharedMailbox'; Add-Mailbox 'svc@contoso.com' 'Service' $false
        $r = Invoke-Checker @{ NoGraph = $true; SmtpReport = (New-SmtpReport 'scans@contoso.com,contoso.com,Basic Auth,0,0,100,412') }
        Get-Result $r 'scans@contoso.com' | Should -Be 'Sent, now off'; $r.Headline | Should -Be '1 account sent over SMTP and needs a look'
        $r.Rows[0].'What to do' | Should -Match 'another account signs in and sends as this address, and then that account will stop'
        Get-Result $r 'svc@contoso.com' | Should -Be 'Allowed, not seen'; $r.Html | Should -Match 'signs in here and sends as another address'
    }
    It 'gives a report line to the mailbox with that address, not to the one with that user name' {
        Add-Mailbox 'old@contoso.com' 'Copier' $false 'UserMailbox' 'scan@contoso.com'; Add-Mailbox 'scan@contoso.com' 'Other' $true 'UserMailbox' 'other@contoso.com'
        $r = Invoke-Checker @{ NoGraph = $true; SmtpReport = (New-SmtpReport 'scan@contoso.com,contoso.com,Basic Auth,0,0,100,4') }
        Get-Result $r 'old@contoso.com' | Should -Be 'Stops'; Get-Result $r 'scan@contoso.com' | Should -Be 'Off'
    }
    It 'says "probably" in the headline when that is all it knows' {
        Add-Mailbox 'x@contoso.com' 'X' $false; Add-SignIn 'x@contoso.com'
        (Invoke-Checker).Headline | Should -Be '1 account sends, or probably sends, with a password and will stop'
    }
    It 'does not suggest Direct Send when the list of recipients was cut off' {
        Add-Mailbox 'office@contoso.com' 'Office' $false; Add-SignIn 'office@contoso.com'
        $T.Trace['office@contoso.com'] = @(1..1000 | ForEach-Object { [pscustomobject]@{ Subject = 'x'; RecipientAddress = 'a@contoso.com' } })
        (Invoke-Checker @{ ReadSubjects = $true }).Rows[0].'What to do' | Should -Not -Match 'only wrote to your own domains'
    }
    It 'follows the organization setting where a mailbox has none' {
        $T.OrgOff = $false; Add-Mailbox 'inherits@contoso.com' 'I' $null; Add-Mailbox 'off@contoso.com' 'O' $true
        $r = Invoke-Checker
        Get-Result $r 'inherits@contoso.com' | Should -Be 'Allowed, not seen'; Get-Result $r 'off@contoso.com' | Should -Be 'Off'
    }
    It 'takes an authentication policy into account' {
        $T.OrgOff = $false; $T.DefaultPolicy = 'Block'; $T.Policies = @(@{ Name = 'Block'; AllowBasicAuthSmtp = $false }, @{ Name = 'Let'; AllowBasicAuthSmtp = $true })
        Add-Mailbox 'a@contoso.com'; Add-Mailbox 'b@contoso.com' '' $null 'UserMailbox' 'b@contoso.com' 'Let'
        $r = Invoke-Checker
        Get-Result $r 'a@contoso.com' | Should -Be 'Off'; Get-Result $r 'b@contoso.com' | Should -Be 'Allowed, not seen'
    }
    It 'reads the copier''s name and outside recipients from message trace, and writes down no subject' {
        Add-Mailbox 'office@contoso.com' 'Office' $false; Add-SignIn 'office@contoso.com'
        $T.Trace['office@contoso.com'] = @([pscustomobject]@{ Subject = 'Secret merger - Message from KMBT_C360'; RecipientAddress = 'x@fabrikam.com' })
        $r = Invoke-Checker @{ ReadSubjects = $true }
        $r.Rows[0].Kind | Should -Be 'Probably a copier or scanner'; $r.Rows[0].'What to do' | Should -Match 'outside addresses'
        $r.Html + $r.CsvText + $r.Console | Should -Not -Match 'Secret merger'
        Reset-Tenant; Add-Mailbox 'office@contoso.com' 'Office' $false; Add-SignIn 'office@contoso.com'
        [void](Invoke-Checker); $T.Calls | Should -Not -Contain 'Get-MessageTraceV2'
    }
    It 'reads sign-in downloads without Entra ID P1' {
        Add-Mailbox 'scans@contoso.com' 'Scans' $false
        $file = New-SignInFile '"2026-12-24T23:30:00Z","r1","Scans","scans@contoso.com","none","203.0.113.7","Success","0","Authenticated SMTP","none"',
        '"2026-12-24T23:40:00Z","r2","Scans","scans@contoso.com","none","203.0.113.7","Failure","50126","Authenticated SMTP","none"',
        '"2026-12-25T01:00:00Z","r3","Boss","boss@contoso.com","none","203.0.113.7","Success","0","Browser","none"'
        # The same file twice must not count twice.
        $r = Invoke-Checker @{ NoGraph = $true; SignInExport = $file, $file }
        $r.Rows[0].Account | Should -Be 'scans@contoso.com'; $r.Rows[0].'Sign-ins that worked' | Should -Be '1'; $r.Rows[0].'Sign-ins refused' | Should -Be '1'
        $r.Rows | Where-Object Account -EQ 'boss@contoso.com' | Should -BeNullOrEmpty
        $r.Html | Should -Match 'Covers 2026-12-24 to 2026-12-25'
    }
}

Describe 'Never a wrong all-clear' {
    BeforeEach { Reset-Tenant; Add-Mailbox 'scans@contoso.com' 'Scans' $false; Add-Mailbox 'boss@contoso.com' 'Boss' $true; Add-Usage 'boss@contoso.com' 'No' 'Yes' }

    It 'says "no password senders" only when it read every source in full' {
        $r = Invoke-Checker @{ SmtpReport = (New-CleanReport) }
        $r.Headline | Should -Be 'No password senders in the report or in 30 days of sign-ins'; $r.Html | Should -Match '<h1 class="plain"'; $r.Html | Should -Match 'once a quarter may be in neither'
        $r.Html | Should -Not -Match '<h1 class="ok"'
    }
    # Header and quoting copied from a real export on 2026-12-25. Its names differ from the ones on Microsoft's help page.
    It 'reads the columns of a real export, and does not take a TLS column for the message count' {
        $f = New-File 'real.csv' 'SenderAddress,SenderDomain,AuthMethod,Tls10Count,Tls11Count,Tls12Count,Tls13Count,MsgCount,key', '"boss@contoso.com","contoso.com","Modern Authentication","0%","0%","0%","100%","6","0"', '"scans@contoso.com","contoso.com","Basic Authentication","0%","0%","100%","0%","12","1"'
        $r = Invoke-Checker @{ NoGraph = $true; NoExchange = $true; SmtpReport = $f }
        Get-Result $r 'scans@contoso.com' | Should -Be 'Stops'; Get-Result $r 'boss@contoso.com' | Should -Be 'OAuth only'
        ($r.Rows | Where-Object Account -EQ 'scans@contoso.com').'Messages with a password' | Should -Be '12'
        ($r.Rows | Where-Object Account -EQ 'boss@contoso.com').'Messages with OAuth' | Should -Be '6'
    }
    It 'does not say "no" for a mailbox the usage report has no line for' {
        Add-Mailbox 'desk@contoso.com' 'Desk' $true 'SharedMailbox'
        $r = Invoke-Checker
        ($r.Rows | Where-Object Account -EQ 'desk@contoso.com').'Used an SMTP app in 180 days' | Should -Be 'not known'
        ($r.Rows | Where-Object Account -EQ 'boss@contoso.com').'Used an SMTP app in 180 days' | Should -Be 'no'
        $r.Html | Should -Match '2 of your 3 mailboxes have no line in it'
    }
    It 'reads both when the report has two method columns' {
        $f = New-File 'two.csv' 'Sender address,Authentication Protocol,Authentication Protocol,Messages sent', 'scans@contoso.com,Modern Auth,Basic Auth,4'
        Get-Result (Invoke-Checker @{ SmtpReport = $f }) 'scans@contoso.com' | Should -Be 'Stops'
    }
    It 'says what it did read when it can''t give one' {
        $r = Invoke-Checker
        $r.Headline | Should -Be 'I found no password senders, but this is not an all-clear'; $r.Html | Should -Match 'I didn&#39;t get all of: SMTP AUTH clients report'
        $r = Invoke-Checker @{ NoGraph = $true; SmtpReport = (New-CleanReport) }
        $r.Headline | Should -Be 'I found no password senders, but this is not an all-clear'; $r.Html | Should -Match 'which dates or filter you picked'
    }
    It 'gives none once Microsoft''s change has started, when a stopped device looks like no device' {
        $r = Invoke-CheckerOn '2027-03-20' @{ SmtpReport = (New-CleanReport) }
        $r.Html | Should -Not -Match '<h1 class="plain"'; $r.Html | Should -Match 'may already have reached you'
    }
    It 'names a password sender even when the report has no address for it' {
        $r = Invoke-Checker @{ SmtpReport = (New-SmtpReport ',contoso.com,Basic Auth,0,0,100,412', 'boss@contoso.com,contoso.com,Modern Auth,0,0,100,3') }
        Get-Result $r '(no address in the report)' | Should -Be 'Stops'
    }
    It 'does not lose a sign-in that shares its ID with a refused one, or has a status it does not know' {
        $a = New-SignInFile '"2026-12-24T23:30:00Z","r1","S","scans@contoso.com","none","1.2.3.4","Interrupted","50140","Authenticated SMTP","none"', '"2026-12-24T23:30:04Z","r1","S","scans@contoso.com","none","1.2.3.4","Success","0","Authenticated SMTP","none"'
        Get-Result (Invoke-Checker @{ NoGraph = $true; SignInExport = $a }) 'scans@contoso.com' | Should -Be 'Probably stops'
        $a = New-File 's.csv' 'Date (UTC),Request ID,Username,Status,Client app', '2026-12-24T23:30:00Z,r1,scans@contoso.com,Fine,Other clients; SMTP'
        Get-Result (Invoke-Checker @{ NoGraph = $true; SignInExport = $a }) 'scans@contoso.com' | Should -Be 'Probably stops'
    }
    It 'gives no all-clear: <Name>' -ForEach @(
        @{ Name = 'the report and the settings'; Break = { }; With = @{ NoGraph = $true } }
        @{ Name = 'the report alone'; Break = { }; With = @{ NoGraph = $true; NoExchange = $true } }
        @{ Name = 'no Entra P1'; With = @{}; Break = {
                $T.Fail['signIns'] = 'Response status code does not indicate success: Forbidden (Forbidden).'
                $T.FailBody['signIns'] = '{"error":{"code":"Authentication_RequestFromNonPremiumTenantOrB2CTenant","message":"Neither tenant is B2C or tenant doesn''t have premium license"}}' } }
        @{ Name = 'no permission for the log'; With = @{}; Break = { $T.Fail['signIns'] = 'Response status code does not indicate success: Forbidden (Forbidden).' } }
        @{ Name = 'one half of the log fails'; With = @{}; Break = { $T.Fail["t eq 'nonInteractiveUser'"] = 'Response status code does not indicate success: InternalServerError.' } }
        @{ Name = 'the log is empty or young'; With = @{}; Break = { $T.OldSignIns = @() } }
        @{ Name = 'only the interactive half is old enough'; With = @{}; Break = { $T.OldSignIns = @('interactiveUser') } }
        @{ Name = 'one half of the log is null'; With = @{}; Break = { $T.NullHalf = 'nonInteractiveUser' } }
        @{ Name = 'one day of the log'; With = @{ Days = 1 }; Break = { Add-SignIn 'scans@contoso.com' -DaysAgo 2 } }
        @{ Name = 'Exchange hides its tenant'; With = @{}; Break = { $T.BlankExchangeTenant = $true } }
        @{ Name = 'a mailbox only one Exchange list has'; With = @{}; Break = { $T.NotInGetMailbox = @('scans@contoso.com') } }
        @{ Name = 'busy for ever'; With = @{}; Break = { $T.Busy['signIns'] = 9999 } }
        @{ Name = 'an answer that is no answer'; With = @{}; Break = { $T.CutAfterPages = 1; $T.PageSize = 1; 1..3 | ForEach-Object { Add-SignIn 'boss@contoso.com' -Code 50126 } } }
        @{ Name = 'the sign-in to Graph fails'; With = @{}; Break = { $T.Fail['Connect-MgGraph'] = 'User canceled authentication.' } }
        @{ Name = 'an empty SMTP report'; With = { @{ NoGraph = $true; SmtpReport = (New-File 'e.csv' '') } }; Break = { } }
        @{ Name = 'an SMTP report with no rows'; With = { @{ SmtpReport = (New-SmtpReport) } }; Break = { } }
        @{ Name = 'an SMTP report with a stray quote that hides a line'; With = { @{ SmtpReport = (New-SmtpReport 'boss@contoso.com,contoso.com,Modern Auth,0,0,100,"3', 'scans@contoso.com,contoso.com,Basic Auth,0,0,100,412', 'boss@contoso.com,contoso.com,Modern Auth,0,0,100,1') } }; Break = { } }
        @{ Name = 'an SMTP report with a strange method'; With = { @{ SmtpReport = (New-SmtpReport 'boss@contoso.com,contoso.com,Legacy (non-OAuth),0,0,100,3') } }; Break = { } }
        @{ Name = 'an SMTP report where only some senders are from here'; With = { @{ SmtpReport = (New-SmtpReport 'boss@contoso.com,contoso.com,Modern Auth,0,0,100,3', 'x@fabrikam.com,fabrikam.com,Modern Auth,0,0,100,3') } }; Break = { } }
        @{ Name = 'a sign-in download from October'; With = { @{ SmtpReport = (New-CleanReport); SignInExport = (New-SignInFile '"2026-10-01T23:30:00Z","r1","S","a@contoso.com","none","1.2.3.4","Success","0","Browser","none"'), (New-SignInFile) } }; Break = { } }
        @{ Name = 'an SMTP report in another language'; With = { @{ NoGraph = $true; SmtpReport = (New-File 'd.csv' 'Absenderadresse,Protokoll', 'a@contoso.com,Basic Auth') } }; Break = { } }
        @{ Name = 'a sign-in log given as the SMTP report'; With = { @{ NoGraph = $true; SmtpReport = (New-SignInFile '"2026-12-24T23:30:00Z","r1","S","scans@contoso.com","none","1.2.3.4","Success","0","Browser","none"') } }; Break = { } }
        @{ Name = 'an SMTP report from another tenant'; With = { @{ NoGraph = $true; SmtpReport = (New-SmtpReport 'x@fabrikam.com,fabrikam.com,Modern Auth,0,0,100,3') } }; Break = { } }
        @{ Name = 'an SMTP report without the method column'; With = { @{ NoGraph = $true; SmtpReport = (New-File 'm.csv' 'Sender address,Messages sent', 'boss@contoso.com,3') } }; Break = { } }
        @{ Name = 'an SMTP report from last month'; With = { $f = New-SmtpReport 'boss@contoso.com,contoso.com,Modern Auth,0,0,100,3'; (Get-Item $f).LastWriteTime = (Get-Date).AddDays(-30); @{ NoGraph = $true; SmtpReport = $f } }; Break = { } }
        @{ Name = 'empty sign-in downloads'; With = { @{ NoGraph = $true; SignInExport = (New-SignInFile), (New-SignInFile) } }; Break = { } }
        @{ Name = 'hidden names in the usage report'; With = @{}; Break = { $T.HideNames = $true; Add-Usage 'scans@contoso.com' } }
        @{ Name = 'the usage report alone'; With = @{}; Break = { $T.Fail['signIns'] = 'Forbidden'; Add-Usage 'boss@contoso.com' 'No' } }
    ) {
        & $Break
        $with = if ($With -is [scriptblock]) { & $With } else { $With.Clone() }
        # So that each case fails for its own reason and not for the missing report.
        if (-not $with.ContainsKey('SmtpReport')) { $with.SmtpReport = New-CleanReport }
        $r = Invoke-Checker $with
        $r.Headline | Should -Not -Match $script:allClear
        $r.Console | Should -Not -Match $script:allClear
        $r.CsvText | Should -Not -Match $script:allClear
        $r.Html | Should -Not -Match '<h1 class="plain"'
    }
    It 'says why, for a tenant without P1, and how to get the log anyway' {
        $T.Fail['signIns'] = 'Forbidden'; $T.FailBody['signIns'] = 'Neither tenant is B2C or tenant doesn''t have premium license'
        $r = Invoke-Checker
        $r.Console | Should -Match 'no Entra ID P1 or P2'; $r.Console | Should -Match 'NOT READ     Entra sign-in log'; $r.Console | Should -Match 'Free on every licence'
        $r.CsvText | Should -Match 'NOT READ'
    }
    It 'still reports what it found when the rest fails' {
        Add-SignIn 'scans@contoso.com'; $T.Fail["t eq 'nonInteractiveUser'"] = 'boom'; $T.Fail['Get-CASMailbox'] = 'access denied'
        $r = Invoke-Checker
        $r.Headline | Should -Match 'with a password and will stop'; $r.Html | Should -Match 'There may be others'
    }
    It 'says "off" only for the mailboxes it could see, and drops the warning colour only when it read the rest too' {
        Reset-Tenant; Add-Mailbox 'a@contoso.com' '' $true; Add-Mailbox 'boss@contoso.com'; Add-Usage 'boss@contoso.com' 'No' 'Yes'
        $r = Invoke-Checker @{ NoGraph = $true }
        $r.Headline | Should -Be 'SMTP sign-in with a password is off for the 2 mailboxes I could see'; $r.Html | Should -Not -Match '<h1 class="plain"'
        (Invoke-Checker @{ SmtpReport = (New-CleanReport) }).Html | Should -Match '<h1 class="plain"'
        Add-Mailbox 'c@contoso.com' '' 'lost'
        (Invoke-Checker @{ NoGraph = $true }).Headline | Should -Be 'I can&#39;t tell who sends'
    }
    It 'does not guess the policy of a mailbox that Get-User left out' {
        Reset-Tenant; $T.OrgOff = $false; $T.DefaultPolicy = 'Block'; $T.Policies = @(@{ Name = 'Block'; AllowBasicAuthSmtp = $false }, @{ Name = 'EU/Scanners'; AllowBasicAuthSmtp = $true }, @{ Name = 'Scanners'; AllowBasicAuthSmtp = $false })
        Add-Mailbox 'scans@contoso.com' '' $false 'UserMailbox' 'scans@contoso.com' 'EU/Scanners'; Add-Mailbox 'a@contoso.com'
        Get-Result (Invoke-Checker @{ NoGraph = $true }) 'scans@contoso.com' | Should -Be 'Allowed, not checked'
        $T.NotInGetUser = @('scans@contoso.com'); $r = Invoke-Checker @{ NoGraph = $true }
        Get-Result $r 'scans@contoso.com' | Should -Be 'Allowed, not checked'; $r.Headline | Should -Be 'I can&#39;t tell who sends'
    }
    It 'treats <Command> missing or refused as not read' -ForEach @(@{ Command = 'Get-CASMailbox' }, @{ Command = 'Get-EXOMailbox' }, @{ Command = 'Get-TransportConfig' }) {
        Reset-Tenant; Add-Mailbox 'a@contoso.com' '' $true; $T.Missing = @($Command)
        $r = Invoke-Checker @{ NoGraph = $true }
        $r.Headline | Should -Be 'I can&#39;t tell who sends'; $r.Console | Should -Match "didn't give your account the command|NOT READ"
        Reset-Tenant
        (Invoke-Checker @{ NoGraph = $true }).Console | Should -Match 'returned no mailboxes at all'
    }
    It 'does not say "off" when the authentication policies could not be read but a mailbox is allowed' {
        Reset-Tenant; Add-Mailbox 'a@contoso.com' '' $false; $T.Fail['Get-AuthenticationPolicy'] = 'access denied'
        (Invoke-Checker @{ NoGraph = $true }).Headline | Should -Be 'I can&#39;t tell who sends'
    }
}

Describe 'Hard conditions' {
    BeforeEach { Reset-Tenant }
    It 'handles thousands of mailboxes and many pages of sign-ins' {
        $T.OrgOff = $false; $T.PageSize = 500
        1..6000 | ForEach-Object { Add-Mailbox "user$_@contoso.com" "User $_" }
        1..2600 | ForEach-Object { Add-SignIn "user$($_ % 40 + 1)@contoso.com" "203.0.113.$($_ % 7)" }
        $clock = [Diagnostics.Stopwatch]::StartNew(); $r = Invoke-Checker; $clock.Stop()
        $r.Rows.Count | Should -Be 6000
        ($r.Rows | Measure-Object 'Sign-ins that worked' -Sum).Sum | Should -Be 2600
        $r.Headline | Should -Match '^40 accounts'; $r.Html.Length | Should -BeLessThan 1MB
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 120
    }
    It 'waits and carries on when Microsoft is busy' {
        Add-Mailbox 'a@contoso.com' '' $false; Add-SignIn 'a@contoso.com'; $T.Busy['signIns'] = 2; $T.Busy['Get-EXOMailbox'] = 1
        $r = Invoke-Checker
        Get-Result $r 'a@contoso.com' | Should -Be 'Probably stops'; $r.Rows.Count | Should -Be 1; $T.Slept | Should -Be 50
    }
    It 'stops at a page that repeats, and says the log is only partly read' {
        $T.PageSize = 1; $T.LoopPages = $true; 1..3 | ForEach-Object { Add-SignIn 'a@contoso.com' }
        (Invoke-Checker).Console | Should -Match 'PARTLY READ  Entra sign-in log \(through Graph\)'
    }
    It 'shows odd names as text, in the page and in Excel' {
        $odd = "o'brien+<script>alert(1)</script>@contoso.com"
        $cyr = -join [char[]](0x0421, 0x043A, 0x0430, 0x043D, 0x0435, 0x0440)
        Add-Mailbox $odd "=HYPERLINK(`"http://x`") `"$cyr`"" $false; Add-SignIn $odd
        $r = Invoke-Checker
        $r.Html | Should -Not -Match '<script'; $r.Html | Should -Match '&lt;script&gt;'; $r.Html | Should -Match $cyr
        $r.Rows[0].Name | Should -Be "'=HYPERLINK(`"http://x`") `"$cyr`""
        [IO.File]::ReadAllBytes($r.CsvPath)[0..2] | Should -Be 0xEF, 0xBB, 0xBF
    }
    It 'does not lose a sign-in without a name' {
        Add-SignIn ''; $r = Invoke-Checker
        Get-Result $r '(no name in the log)' | Should -Be 'Probably stops'
    }
    It 'sorts times from different zones correctly and shows UTC, in any culture' {
        Add-Mailbox 'a@contoso.com' '' $false
        Add-SignIn 'a@contoso.com' -When '2026-12-24T23:30:00-08:00'; Add-SignIn 'a@contoso.com' -When '2026-12-25T01:00:00+02:00'
        Add-SignIn 'a@contoso.com' -When ([datetime]::new(2026, 12, 25, 7, 0, 0, [DateTimeKind]::Utc))
        $was = [Threading.Thread]::CurrentThread.CurrentCulture
        try { [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::new('ar-SA'); $r = Invoke-Checker } finally { [Threading.Thread]::CurrentThread.CurrentCulture = $was }
        $r.Rows[0].'Last seen (UTC)' | Should -Be '2026-12-25 07:30 UTC'
    }
    It 'does not guess at dates that can be read two ways' {
        $f = New-SignInFile '"05/12/2026, 10:00:00","r1","S","a@contoso.com","none","1.2.3.4","Success","0","Authenticated SMTP","none"'
        $r = Invoke-Checker @{ NoGraph = $true; NoExchange = $true; SignInExport = $f }
        $r.Rows[0].'Last seen (UTC)' | Should -BeNullOrEmpty; $r.Console | Should -Match 'date I can''t read safely'
    }
    It 'reads a report saved again by Excel with semicolons' {
        $f = New-File 'x.csv' 'Sender address;Domain;Authentication Protocol;Messages sent', 'a@contoso.com;contoso.com;Basic Auth;1.204'
        $r = Invoke-Checker @{ NoGraph = $true; NoExchange = $true; SmtpReport = $f }
        $r.Rows[0].Result | Should -Be 'Stops'; $r.Rows[0].'Messages with a password' | Should -Be '1204'
    }
    It 'stops before any sign-in when a file does not exist' {
        { Invoke-Checker @{ SmtpReport = (Join-Path $TestDrive 'nope.csv') } } | Should -Throw
        $T.Calls | Should -BeNullOrEmpty
    }
    It 'stops before any sign-in when a file is locked, and reads one that another program only has open' {
        Add-Mailbox 'a@contoso.com' '' $false; $f = New-SmtpReport 'a@contoso.com,contoso.com,Basic Auth,0,0,100,4'
        $lock = [IO.File]::Open($f, 'Open', 'ReadWrite', 'None')
        try { { Invoke-Checker @{ SmtpReport = $f } } | Should -Throw '*open in another program*' } finally { $lock.Dispose() }
        $T.Calls | Should -BeNullOrEmpty
        $open = [IO.File]::Open($f, 'Open', 'ReadWrite', 'Read')
        try { Get-Result (Invoke-Checker @{ SmtpReport = $f }) 'a@contoso.com' | Should -Be 'Stops' } finally { $open.Dispose() }
    }
}

Describe 'The page' {
    It 'loads nothing, runs nothing, and mentions StillSends once' {
        Reset-Tenant; Add-Mailbox 'scans@contoso.com' 'Scans' $false; Add-SignIn 'scans@contoso.com'; $T.RejectDirectSend = $true
        $html = (Invoke-Checker).Html
        $html | Should -Not -Match '<script|<img|<link|url\(|@import|src='
        [regex]::Matches($html, 'StillSends</a>').Count | Should -Be 1
        $html | Should -Match 'March 31, 2027'; $html | Should -Match 'RejectDirectSend is on'
    }
}
