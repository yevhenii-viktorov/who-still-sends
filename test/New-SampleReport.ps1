# Writes the sample report shown on the site: the real script, run on a made-up company without Entra ID P1.
#   pwsh -NoProfile -File ./test/New-SampleReport.ps1 <file to write>
param([Parameter(Mandatory)][string]$Path)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'MockTenant.psm1') -Force
Reset-Tenant
$T.OrgName = 'Contoso (made-up example)'; $T.OrgOff = $true; $T.TenantId = $T.GraphTenantId = '00000000-0000-0000-0000-000000000000'
Add-Mailbox 'scans@contoso.com' 'Scans' $false 'SharedMailbox'
Add-Mailbox 'warehouse-mfp@contoso.com' 'Warehouse MFP' $false
Add-Mailbox 'backup@contoso.com' 'Backup server' $false
Add-Mailbox 'invoices@contoso.com' 'Invoices' $false 'SharedMailbox'
Add-Mailbox 'dana.reed@contoso.com' 'Dana Reed' $false
Add-Mailbox 'office@contoso.com' 'Office' $false
Add-Mailbox 'old-copier@contoso.com' 'Copier 2nd floor' $false
1..27 | ForEach-Object { Add-Mailbox "employee$_@contoso.com" "Employee $_" }
'scans', 'warehouse-mfp', 'backup', 'invoices' | ForEach-Object { Add-Usage "$_@contoso.com" }
Add-Usage 'dana.reed@contoso.com' 'Yes' 'Yes'
1..27 | ForEach-Object { Add-Usage "employee$_@contoso.com" 'No' 'Yes' }
$T.Fail['signIns'] = 'Response status code does not indicate success: Forbidden (Forbidden).'
$T.FailBody['signIns'] = 'Neither tenant is B2C or tenant doesn''t have premium license'

$folder = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory $folder)
try {
    $smtp = Join-Path $folder 'smtp.csv'
    @('Sender address,Domain,Authentication Protocol,TLS 1.0,TLS 1.1,TLS 1.2,Messages sent'
        'scans@contoso.com,contoso.com,Basic Auth,0,0,100,412', 'warehouse-mfp@contoso.com,contoso.com,Basic Auth,0,0,100,96'
        'backup@contoso.com,contoso.com,Basic Auth,0,0,100,90', 'invoices@contoso.com,contoso.com,Modern Auth,0,0,100,1310') | Set-Content $smtp
    $today = [datetime]::UtcNow.Date
    function Row($DaysAgo, $Time, $User, $Ip, $Code) {
        $status = if ($Code) { 'Failure' } else { 'Success' }
        '"{0}T{1}Z","{2}","{3}","{4}","{5}","{6}","Authenticated SMTP"' -f $today.AddDays(-$DaysAgo).ToString('yyyy-MM-dd'), $Time, [guid]::NewGuid(), $User, $Ip, $status, $Code
    }
    $head = '"Date (UTC)","Request ID","Username","IP address","Status","Sign-in error code","Client app"'
    $one = Join-Path $folder 'interactive.csv'; $two = Join-Path $folder 'noninteractive.csv'
    $head | Set-Content $one; $head | Set-Content $two
    1..7 | ForEach-Object { $d = $_
        1..4 | ForEach-Object { Row $d "1$($_):0$($_):12" 'scans@contoso.com' '203.0.113.7' 0 }
        Row $d '02:00:07' 'backup@contoso.com' '203.0.113.7' 0
        if ($d % 3 -eq 1) { Row $d '15:42:30' 'warehouse-mfp@contoso.com' '198.51.100.24' 0 }
        1..9 | ForEach-Object { Row $d "04:1$($_):00" 'office@contoso.com' "192.0.2.$($_ * 20)" 50126 }
    } | Add-Content $one
    & (Join-Path $PSScriptRoot '../who-still-sends.ps1') -SmtpReport $smtp -SignInExport $one, $two -OutputFolder $folder -Yes
    $page = [IO.File]::ReadAllText((Get-ChildItem $folder -Filter *.html).FullName)
    # Keeps Cloudflare from scrambling the example addresses.
    $page = $page.Replace('<main>', '<!--email_off--><main>').Replace('</main>', '</main><!--/email_off-->')
    [IO.File]::WriteAllText($Path, $page, [Text.UTF8Encoding]::new($false))
} finally { Remove-Item $folder -Recurse -Force }
