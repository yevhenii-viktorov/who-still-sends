# Who still sends with a password through Microsoft 365?

From late January 2027 Microsoft turns off password sign-in for sending mail (Basic SMTP AUTH) in existing Microsoft 365 tenants. Copiers, scanners, backup servers and old programs that sign in to `smtp.office365.com` with a username and password then stop sending.

This PowerShell script shows an admin which mailboxes that will hit: who sends, how often, when they last did, from which IP address, what kind of device it probably is, and what you can do about it. You get a list on screen, a CSV file and one HTML page.

It only reads. It changes no setting, installs nothing and sends your data nowhere. It also works in a tenant without Entra ID P1.

I've run it on one small real tenant, without Entra ID P1 and with no password senders. Everything else I tested on a made-up one. See [What I haven't tested](#what-i-havent-tested).

## Run it

1. Export the report that tells passwords from OAuth. Microsoft gives no way to read it from a script. In the Exchange admin center, open [Reports > Mail flow](https://admin.exchange.microsoft.com/#/reports/mailflowreportsmain) (the Reports menu, not the separate Mail flow menu), then SMTP AUTH clients report, change the date range from 7 to 90 days, and export it.
2. If you don't have Entra ID P1 or P2, download the sign-in log too, because it has the IP addresses. In the [Entra admin center](https://entra.microsoft.com), open Monitoring & health > Sign-in logs, filter Client app to Authenticated SMTP, and download a CSV from both the interactive and the non-interactive tab. Without P1 it goes back 7 days.
3. Read the script, then run it in PowerShell 7.6 or later, or in the Windows PowerShell 5.1 that comes with Windows:

```powershell
Unblock-File .\who-still-sends.ps1
.\who-still-sends.ps1 -SmtpReport .\smtp.csv -SignInExport .\interactive.csv, .\noninteractive.csv
```

It explains each sign-in and asks before it opens one. You can say no to either and still get a report from the rest. To use only the files and sign in to nothing, add `-NoGraph -NoExchange`.

If Windows refuses to run it, `Set-ExecutionPolicy -Scope Process RemoteSigned` allows it for that window only.

For the sign-ins you need Microsoft's own modules, once:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -RequiredVersion 2.41.2
```

### If a sign-in fails

Microsoft's Graph and Exchange modules can break each other when one window uses both. On Windows PowerShell 5.1, people [report](https://github.com/microsoftgraph/msgraph-sdk-powershell/issues/3576) that version 2.42.0 of the Graph module breaks the Exchange sign-in and that 2.41.2 works, which is why the line above names it. On PowerShell 7.7 the same thread says both work.

If the Exchange sign-in still fails, open two new windows. Run the script with `-NoGraph` in one and `-NoExchange` in the other, and read the two reports side by side.

## What it asks for

| Sign-in | Role that is enough | What it reads |
|---|---|---|
| Exchange Online | Global Reader, or View-Only Organization Management in Exchange | whether SMTP sign-in is on for the organization and each mailbox, authentication policies, whether Direct Send is off |
| Microsoft Graph | Reports Reader, plus an administrator's consent the first time | the email app usage report (`Reports.Read.All`) and, with Entra ID P1 or P2, the sign-in log (`AuditLog.Read.All`) |

To read everything, one account needs both roles. For the two exports you make by hand, Security Reader is enough.

Both Graph permissions cover more than I use, but Microsoft offers nothing narrower. The script loads only `Get-` commands from Exchange and sends only GET requests to Graph, and a test checks both.

A Reports Reader can't accept the Graph permissions alone. An administrator has to consent to them once, for "Microsoft Graph Command Line Tools", which is Microsoft's own app:

- If you're the administrator, leave "Consent on behalf of your organization" unticked on the consent page. The consent then covers only your account.
- If somebody else runs the script, [grant it for that one user](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-consent-single-user) first.

### What it leaves behind

- That consent. If the app wasn't in your tenant before, you can delete it under Enterprise applications afterwards. If it was, other people may use it, so remove only the consent you added.
- On your computer, signing out of Graph also clears the account Microsoft's module remembered, so your next `Connect-MgGraph` may ask you to pick one again. If you were already signed in to Graph or Exchange, the script uses that session and leaves it open.

Two switches ask for more. `-ReadSubjects` looks at the last 10 days of message trace for the senders it found, because copiers often put their model in the subject line. It writes down the matching word, never the subject. `-CheckSecurityDefaults` adds `Policy.Read.All`.

The output files hold mailbox names and IP addresses, so think before you forward them.

## What it can't see

- **Who sends, without one of the logs.** Settings only show who may sign in over SMTP. If the script can't read the SMTP AUTH clients report or the sign-in log, it says "I can't tell who sends".
- **That nobody sends.** The best result you can get is "No password senders in the report or in 30 days of sign-ins", and only if the script could read every source in full. If anything was missing, the headline says it isn't an all-clear. Once Microsoft's change has started, it always says that, because a device that was stopped looks the same as no device.
- **Which account signed in, from the report alone.** The report lists the address mail was sent from. If a service account sends as `scans@`, you see `scans@`.
- **Rare senders.** The report covers at most 90 days and the sign-in log 30, or 7 without P1. A device that sends once a year is in neither.
- **Which days your exported report covers.** The file doesn't say. If you left the page on its default, that's 7 days.
- **Names in the usage report.** Microsoft hides them by default. A Global Administrator can show them in the Microsoft 365 admin center, under Settings > Org settings > Reports.
- **Which mailboxes you exempted.** Microsoft shows that only in its [diagnostic](https://aka.ms/SMTPBasicAuthDiag).
- **When the change reaches your tenant.** Microsoft hasn't published dates per tenant.
- **The device itself.** An IP address points to an office, not to a machine, and the kind of device is a guess from the mailbox name.
- **GCC High, DoD and 21Vianet.** The sign-ins are for the worldwide service. In GCC High and DoD the exported report doesn't exist either.

## Other free tools

Two other scripts do most of this, and one of them may suit you better. I read their code on December 25, 2026, and didn't run them.

- [EWS-SMTPAUTH-Readiness](https://github.com/Mohamed-Zeghlache/EWS-SMTPAUTH-Readiness) is good if you have Entra ID P1. It also covers Exchange Web Services, Conditional Access and national clouds, which mine doesn't, and it flags accounts where somebody may have guessed the password. Without P1 it shows no IP address or last use.
- [Find-SmtpAuthSenders](https://github.com/Donrulezz/Find-SmtpAuthSenders) also uses the 180-day usage report. If you run it without extra switches, it reads only settings and can print "0 account(s) need action" without having looked at who sends.

Mine adds the downloaded sign-in files, so you get IP addresses without P1. It also puts a mailbox's sign-in name, address and aliases on one line, and has the dates and the exemption Microsoft announced in December 2026.

## What I haven't tested

- The sign-in log on a tenant with Entra ID P1 or P2. The tests use made-up answers based on Microsoft's documentation.
- How a password shows up in a real SMTP AUTH clients report. I have run the script on one real export, and it had only OAuth senders. If the script meets a label it doesn't know, it lists the sender under "Check". If it doesn't recognise your file at all, please open an issue with the header line, without the rows.
- Which tab of the sign-in log SMTP sign-ins land in. Microsoft doesn't say, so the script reads both.
- Whether shared mailboxes are ever in the email app usage report. On the real tenant none of the four was, though one of them had sent over SMTP. The script says "not known" for a mailbox that isn't in it.
- Windows PowerShell 5.1 with a real sign-in. All the tests pass in it on Windows, but they sign in to nothing.
- The sign-in windows Microsoft's two modules open, one after the other. On the real tenant I signed in to both beforehand, and reading from both in one window worked. See [If a sign-in fails](#if-a-sign-in-fails).

## Tests

```powershell
Invoke-Pester ./test
Invoke-ScriptAnalyzer ./who-still-sends.ps1 -Settings ./test/PSScriptAnalyzerSettings.psd1
```

The tests run the whole script against a made-up tenant and sign in to nothing. The second line checks it against the commands that Windows PowerShell 5.1 has.

## Who made this

I make [StillSends](https://stillsends.com), a paid relay for devices that can't use OAuth. The script mentions it once, at the end of the report, after the free ways out.
