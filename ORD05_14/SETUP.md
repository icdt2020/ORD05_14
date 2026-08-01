# ORD05-14 — Setup Procedure

Full one-time setup required before the report will run, either manually or via Task Scheduler.

## 1. Deploy the stored procedure

Run `sql/_cmsp_ORD05-14_OpenSalesOrdersWithTotalAndGPDetail.sql` in SSMS against the target database. If an older-named version of the proc already exists on the server (e.g. from an earlier naming convention), drop it first:

```sql
DROP PROCEDURE IF EXISTS dbo.usp_ORD05_14_OpenSalesOrdersWithTotalAndGPDetail;
GO
```

Test it runs cleanly:

```sql
EXEC dbo._cmsp_ORD05_14_OpenSalesOrdersWithTotalAndGPDetail
    @StartBranch = '01', @EndBranch = '99', @OrderNum = '000000';
```

## 2. Create the SQL login credential (AES-key based, not DPAPI)

DPAPI (`Export-Clixml`) does **not** work under Task Scheduler's "run whether user is logged on or not" mode — it throws `Key not valid for use in specified state`. Use the AES-key approach instead, which is portable across session types.

```powershell
# Generate a random AES key (run once)
$key = New-Object byte[] 32
[Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($key)
[System.IO.File]::WriteAllBytes("\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlkey.bin", $key)

# Encrypt the SQL password using that key
$key = [System.IO.File]::ReadAllBytes("\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlkey.bin")
$securePwd = Read-Host -AsSecureString "Enter SQL password for SysproReporting"
$encrypted = ConvertFrom-SecureString -SecureString $securePwd -Key $key
$encrypted | Set-Content -Path "\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlcred.txt"
```

**Security note:** anyone who can read both `sqlkey.bin` and `sqlcred.txt` can decrypt the password. Restrict NTFS permissions on that folder to only the accounts that need it.

To rotate the password later, just re-run the second block above (no need to regenerate the key unless it may have been exposed).

## 3. Confirm folder structure and permissions

The script writes to, and reads from, this shared UNC path:

```
\\corporate.steeler.com\Steeler\Public\Syspro_report\ORD05-14\        <- HTML/PDF output + run log
\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\    <- sqlkey.bin, sqlcred.txt
```

Confirm the account that will run the script (interactively or via Task Scheduler) has **read/write** access to both.

## 4. Confirm Microsoft Edge is installed

The script uses headless Edge to convert HTML to PDF. Default path expected:

```
C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe
```

If installed elsewhere, update `$EdgePath` at the top of the script.

## 5. Confirm SMTP relay settings

This report sends through an internal anonymous relay, not Office 365 directly (Office 365 SMTP AUTH was found to be disabled at the tenant level, and is being phased out entirely by Microsoft in late 2026 anyway).

Confirmed working configuration:
```powershell
$SmtpServer = "STLRSVR-EXC.corporate.steeler.com"
$SmtpPort   = 25
$SmtpUseSsl = $false
$SmtpUser   = $null       # anonymous relay - do NOT set credentials, this relay only supports NTLM auth
                          # which .NET SmtpClient doesn't speak; sending credentials causes a hang.
$SmtpPassword = $null
```

**Important constraint discovered during setup:** this relay only forwards to **internal recipients** (`@steeler.com`). External addresses (e.g. personal Gmail) get rejected with `5.7.1 Unable to relay`. If external delivery is ever needed, this requires either NTLM authentication (`$smtp.UseDefaultCredentials = $true`) or a different relay path — not yet implemented.

## 6. Test manually before scheduling

```powershell
powershell.exe -ExecutionPolicy Bypass -File ".\powershell\Send-ORD05-14-Report_v8.ps1" -StartBranch "01" -EndBranch "99" -OrderNum "000000" -MailTo "youraddress@steeler.com"
```

Confirm:
- The run log shows `=== Run completed successfully ===`
- You receive the email with a working link
- The linked PDF actually opens and looks correct

## 7. Set up Task Scheduler

1. **General tab:** Run whether user is logged on or not; Run with highest privileges
2. **Triggers tab:** Daily, 4:00 AM
3. **Actions tab:**
   - Program: `powershell.exe`
   - Arguments: `-NoProfile -ExecutionPolicy Bypass -File "\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\Send-ORD05-14-Report_v8.ps1" -StartBranch "01" -EndBranch "99" -OrderNum "000000" -MailTo "recipient1@steeler.com","recipient2@steeler.com"`
   - **Use the UNC path, not a mapped drive letter (`P:\`)** — mapped drives are not visible to Task Scheduler's background session and will fail with "the directory name is invalid" (error `0x8007010B`).
4. **Settings tab:** enable "run task as soon as possible after a scheduled start is missed"; consider enabling automatic restart on failure
5. Save, then right-click → **Run** to test it end-to-end exactly as it will run at 4am

## Known open items / not yet resolved

- **Headless Edge intermittent instability**: has hung and crashed inconsistently on this server, unrelated to script logic (`pinned_sites`, `secondary_tile_client`, `windows_user_activity` errors — all Edge-internal, tied to this being a Windows Server environment). The script mitigates this with automatic leftover-process cleanup, an isolated per-run profile, a 60-second timeout, and one automatic retry — but if this keeps recurring, switching to `wkhtmltopdf` (a lightweight dedicated tool, no browser engine) was proposed as a more robust long-term fix.
- **SSRS was not used for this report** — the organization's Reporting Services instance had an expired Evaluation license (`Installation has expired` in `RSManagement_*.log`), and IT was not asked to renew it since this workaround was found instead.
- **Login used for Task Scheduler is a personal account**, not a dedicated service account. This works but is fragile — if this account's domain password expires or the account is otherwise disabled, the scheduled task will silently fail. A calendar reminder to update the Task Scheduler credential alongside any password change is recommended until a proper service account is provisioned.
