<#
============================================================================
 Send-ORD05-14-Report.ps1

 Purpose : Runs the ORD05-14 "Open Sales Orders with Total & GP Detail"
           stored procedure, builds a formatted PDF, and emails it.
           No SSRS / Report Server dependency - self-contained.

 Requires: - PowerShell 5.1+ (built into Windows)
           - Microsoft Edge installed (used headless to convert HTML -> PDF;
             built into Windows 10/11 and most current Windows Server builds)
           - Network access to your SQL Server and SMTP server
           - NO extra PowerShell modules need to be installed (uses .NET
             System.Data.SqlClient directly, so this runs fine even under
             a scheduled task with a minimal PowerShell profile)

 Schedule: Run daily via Windows Task Scheduler at 4:00 AM (see notes at
           the bottom of this file for exact Task Scheduler setup steps).
============================================================================
#>

param(
    [string]$StartBranch = "01",
    [string]$EndBranch   = "99",
    [string]$OrderNum    = "000000",
    [string[]]$MailTo    = @("charlesm@steeler.com")
)

# ============================================================================
# CONFIG - edit these values for your environment
# ============================================================================
$SqlServer      = "STEUSAPSQL01"                 # your SQL Server instance name
$Database       = "SysproCompanyS"               # <-- EDIT: real database name
$ProcName       = "dbo._cmsp_ORD05_14_OpenSalesOrdersWithTotalAndGPDetail"

# SQL Authentication (used instead of Windows/Integrated auth)
$SqlUser        = "SysproReporting"              # <-- EDIT if different
$SqlPasswordFile = "\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlcred.txt"   # <-- see setup notes below for how this is created
$SqlKeyFile      = "\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlkey.bin"    # <-- AES key file, see setup notes

# Report parameters (matching the proc's @StartBranch/@EndBranch/@OrderNum)
# NOTE: these now come from the param() block above, with the same defaults
# as before. Override them from the command line without editing this file -
# see examples further down. This section intentionally left as a reminder
# of what feeds these three values; no need to set them again here.

# Output locations
$WorkDir        = "\\corporate.steeler.com\Steeler\Public\Syspro_report\ORD05-14"   # <-- EDIT: folder must exist or will be created
$HtmlPath       = Join-Path $WorkDir "ORD05-14_$(Get-Date -Format 'yyyyMMdd_HHmmss').html"
$PdfPath        = Join-Path $WorkDir "ORD05-14_$(Get-Date -Format 'yyyyMMdd_HHmmss').pdf"
$LogPath        = Join-Path $WorkDir "ORD05-14_run.log"

# Shared/network location recipients can browse to (used for the email LINK when
# the PDF is too large to attach). This should be a UNC path or mapped drive path
# that your recipients can actually reach - e.g. the same P:\ drive you've been
# using to run this script, or a proper \\server\share\ path. If $WorkDir above
# is already on a shared location reachable by your recipients, you can just set
# this to the same folder.
$SharedLinkFolder = "\\corporate.steeler.com\Steeler\Public\Syspro_report\ORD05-14"   # <-- EDIT: must be reachable by email recipients

# PDF is always linked, never attached, due to size limits on this mail route (see below).

# Path to Edge (adjust if installed elsewhere)
$EdgePath       = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

# Email settings
$SmtpServer     = "STLRSVR-EXC.corporate.steeler.com"         # <-- EDIT
$SmtpPort       = 25                             # <-- EDIT if different (587 for TLS, etc.)
$SmtpUseSsl     = $false                          # <-- EDIT to $true if your SMTP requires TLS
$SmtpUser       = $null                           # <-- EDIT if SMTP requires auth, else leave $null
$SmtpPassword   = $null                           # <-- EDIT if SMTP requires auth, else leave $null
$MailFrom       = "charlesm@steeler.com"      # <-- EDIT
# $MailTo now comes from the param() block above - override via -MailTo at the command line
$MailSubject    = "ORD05-14 - Open Sales Orders with Total & GP Detail - $(Get-Date -Format 'yyyy-MM-dd')"

# ============================================================================
# SETUP - logging + working folder
# ============================================================================
if (-not (Test-Path $WorkDir)) { New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null }

function Write-Log {
    param([string]$Message)
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - $Message"
    Add-Content -Path $LogPath -Value $line
    Write-Host $line
}

try {
    Write-Log "=== Run started ==="

    # ============================================================================
    # STEP 1 - Query the stored procedure via ADO.NET (no SqlServer module needed)
    # ============================================================================
    Write-Log "Connecting to SQL Server $SqlServer / $Database ..."

    # Load the SQL password using AES-key based encryption (portable across
    # session types - unlike DPAPI/Export-Clixml, this works identically whether
    # run interactively or via Task Scheduler's "run whether logged on or not").
    if (-not (Test-Path $SqlPasswordFile)) {
        throw "Credential file not found at $SqlPasswordFile - run the one-time setup command in the notes at the bottom of this script first."
    }
    if (-not (Test-Path $SqlKeyFile)) {
        throw "Key file not found at $SqlKeyFile - run the one-time setup command in the notes at the bottom of this script first."
    }
    $aesKey = [System.IO.File]::ReadAllBytes($SqlKeyFile)
    $encryptedText = Get-Content -Path $SqlPasswordFile -Raw
    $secureString = ConvertTo-SecureString -String $encryptedText.Trim() -Key $aesKey
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureString)
    $sqlPasswordPlain = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)
    [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)

    $connString = "Server=$SqlServer;Database=$Database;User Id=$SqlUser;Password=$sqlPasswordPlain;TrustServerCertificate=True;"
    $conn = New-Object System.Data.SqlClient.SqlConnection($connString)
    $conn.Open()

    $cmd = $conn.CreateCommand()
    $cmd.CommandType = [System.Data.CommandType]::StoredProcedure
    $cmd.CommandText = $ProcName
    $cmd.CommandTimeout = 120

    $cmd.Parameters.AddWithValue("@StartBranch", $StartBranch) | Out-Null
    $cmd.Parameters.AddWithValue("@EndBranch", $EndBranch) | Out-Null
    $cmd.Parameters.AddWithValue("@OrderNum", $OrderNum) | Out-Null

    $adapter = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
    $dataset = New-Object System.Data.DataSet
    $adapter.Fill($dataset) | Out-Null
    $conn.Close()

    $table = $dataset.Tables[0]
    Write-Log "Query returned $($table.Rows.Count) rows."

    if ($table.Rows.Count -eq 0) {
        Write-Log "No rows returned - report will show 'no data' state, but will still be generated and sent."
    }

    # ============================================================================
    # STEP 2 - Build the HTML report (grouped by SalesOrder, with subtotals + report total)
    # ============================================================================
    Write-Log "Building HTML report..."

    function Format-Money($val) {
        if ($null -eq $val -or $val -eq [DBNull]::Value) { return "0.00" }
        return [decimal]$val
    }

    # Truncate-to-1-decimal helper - matches the validated legacy report behavior
    # (confirmed against real report output: truncates toward zero, does not round)
    function Truncate-GP($value, $decimals = 1) {
        $factor = [math]::Pow(10, $decimals)
        if ($value -ge 0) {
            return [math]::Floor($value * $factor) / $factor
        } else {
            return [math]::Ceiling($value * $factor) / $factor
        }
    }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine(@"
<html>
<head>
<meta charset="utf-8">
<style>
    @page { size: landscape; margin: 0.4in; }
    body { font-family: Arial, sans-serif; font-size: 10px; color: #222; }
    h1 { font-size: 14px; margin-bottom: 2px; }
    .meta { font-size: 10px; color: #555; margin-bottom: 12px; }
    table { border-collapse: collapse; width: 100%; margin-bottom: 4px; }
    th { background-color: #2c3e50; color: white; padding: 4px 6px; text-align: left; font-size: 9px; }
    td { padding: 3px 6px; border-bottom: 1px solid #ddd; font-size: 9px; }
    .order-header { background-color: #eaeff2; font-weight: bold; }
    .order-header td { padding: 6px; font-size: 10px; }
    .subtotal-row { background-color: #f5f5f5; font-weight: bold; }
    .subtotal-row td { border-top: 2px solid #2c3e50; }
    .report-total-row { background-color: #2c3e50; color: white; font-weight: bold; font-size: 11px; }
    .num { text-align: right; }
    .negative { color: #c0392b; }
</style>
</head>
<body>
<h1>Open Sales Orders with Total &amp; GP Detail</h1>
<div class="meta">
    Report: ORD05-14 &nbsp;|&nbsp; Prepared: $(Get-Date -Format 'MM/dd/yyyy HH:mm') &nbsp;|&nbsp;
    Start Branch: $StartBranch &nbsp; End Branch: $EndBranch &nbsp;|&nbsp;
    CONFIDENTIAL - Property of Company
</div>
"@)

    $orderGroups = $table.Rows | Group-Object SalesOrder

    $reportValue = 0.0
    $reportCost  = 0.0

    foreach ($group in $orderGroups) {
        $firstRow = $group.Group[0]
        $orderValue = 0.0
        $orderCost  = 0.0

        [void]$sb.AppendLine("<table>")
        [void]$sb.AppendLine(@"
<tr class="order-header">
    <td colspan="9">
        S/O <b>$($firstRow.SalesOrder)</b> &nbsp; $($firstRow.CustomerName) &nbsp;|&nbsp;
        Type: $($firstRow.OrderType) &nbsp; Status: $($firstRow.OrderStatus) &nbsp;
        Entry: $($firstRow.EntrySystemDate) &nbsp; Req Ship: $($firstRow.ReqShipDate) &nbsp;
        PO: $($firstRow.CustomerPoNumber) &nbsp; Ship Inst: $($firstRow.ShippingInstrs)
    </td>
</tr>
<tr>
    <th>Line</th><th>Stock Code / Comment</th><th>Description</th>
    <th class="num">Price</th><th class="num">Order Qty</th><th class="num">Ship Qty</th>
    <th class="num">BackOrd Qty</th><th class="num">Line Total</th><th class="num">GP%</th>
</tr>
"@)

        foreach ($row in $group.Group) {
            $lineTotal = [decimal]$row.'%OrdLineTotal'
            $lineCost  = [decimal]$row.'%OrdLineCostTot'
            $lineGP    = [decimal]$row.'%LineGP'
            $orderValue += $lineTotal
            $orderCost  += $lineCost

            $gpClass = if ($lineGP -lt 0) { "negative" } else { "" }
            $stockOrComment = if ([string]::IsNullOrWhiteSpace($row.MStockCode)) { $row.NComment } else { $row.MStockCode }

            [void]$sb.AppendLine(@"
<tr>
    <td>$($row.SalesOrderLine)</td>
    <td>$stockOrComment</td>
    <td>$($row.MStockDes)</td>
    <td class="num">$([decimal]$row.MPrice)</td>
    <td class="num">$([decimal]$row.MOrderQty)</td>
    <td class="num">$([decimal]$row.MShipQty)</td>
    <td class="num">$([decimal]$row.MBackOrderQty)</td>
    <td class="num">$($lineTotal.ToString("N2"))</td>
    <td class="num $gpClass">$($lineGP.ToString("N1"))</td>
</tr>
"@)
        }

        $orderMargin = $orderValue - $orderCost
        $orderGP = if ($orderValue -ne 0) { Truncate-GP -value (($orderMargin / $orderValue) * 100) } else { 0 }
        $orderGPClass = if ($orderGP -lt 0) { "negative" } else { "" }

        [void]$sb.AppendLine(@"
<tr class="subtotal-row">
    <td colspan="7">Order Totals:</td>
    <td class="num">$($orderValue.ToString("N2"))</td>
    <td class="num $orderGPClass">$($orderGP.ToString("N1"))</td>
</tr>
</table>
"@)

        $reportValue += $orderValue
        $reportCost  += $orderCost
    }

    $reportMargin = $reportValue - $reportCost
    $reportGP = if ($reportValue -ne 0) { Truncate-GP -value (($reportMargin / $reportValue) * 100) } else { 0 }

    [void]$sb.AppendLine(@"
<table>
<tr class="report-total-row">
    <td style="width:80%">Report Totals:</td>
    <td class="num" style="width:10%">$($reportValue.ToString("N2"))</td>
    <td class="num" style="width:10%">$($reportGP.ToString("N1"))</td>
</tr>
</table>
</body>
</html>
"@)

    $sb.ToString() | Out-File -FilePath $HtmlPath -Encoding utf8
    Write-Log "HTML written to $HtmlPath"

    # ============================================================================
    # STEP 3 - Convert HTML to PDF using headless Edge
    # ============================================================================
    Write-Log "Converting HTML to PDF via headless Edge..."

    if (-not (Test-Path $EdgePath)) {
        throw "Microsoft Edge not found at $EdgePath - update `$EdgePath at the top of this script."
    }

    # Kill any leftover msedge.exe processes before starting - a stuck process from
    # a previous failed run can lock the profile folder and cause the next run to
    # crash or hang unpredictably.
    Get-Process -Name "msedge" -ErrorAction SilentlyContinue | ForEach-Object {
        Write-Log "Killing leftover msedge.exe process (PID $($_.Id)) before starting."
        try { $_.Kill() } catch {}
    }
    Start-Sleep -Seconds 1

    # Unique profile folder per run (timestamped) - avoids any lock conflict with
    # a previous run's profile, even if that process didn't fully clean up.
    $edgeProfileDir = Join-Path $env:TEMP "EdgeHeadlessProfile_ORD05-14_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
    if (-not (Test-Path $edgeProfileDir)) { New-Item -ItemType Directory -Path $edgeProfileDir -Force | Out-Null }

    $maxAttempts = 2
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        if ($attempt -gt 1) {
            Write-Log "Retry attempt $attempt of $maxAttempts - killing any leftover Edge processes and using a fresh profile."
            Get-Process -Name "msedge" -ErrorAction SilentlyContinue | ForEach-Object { try { $_.Kill() } catch {} }
            Start-Sleep -Seconds 2
            $edgeProfileDir = Join-Path $env:TEMP "EdgeHeadlessProfile_ORD05-14_$(Get-Date -Format 'yyyyMMdd_HHmmss')_retry$attempt"
            New-Item -ItemType Directory -Path $edgeProfileDir -Force | Out-Null
        }

        $edgeArgs = @(
            "--headless=new"
            "--disable-gpu"
            "--no-first-run"
            "--no-sandbox"
            "--disable-background-networking"
            "--disable-sync"
            "--disable-features=msEdgeSecondaryTileManager,msPinnedTabsWebApp,PinnedTabs"
            "--user-data-dir=`"$edgeProfileDir`""
            "--print-to-pdf=`"$PdfPath`""
            "`"file:///$($HtmlPath -replace '\\','/')`""
        )

        $proc = Start-Process -FilePath $EdgePath -ArgumentList $edgeArgs -PassThru -NoNewWindow
        $finished = $proc.WaitForExit(60000)
        if (-not $finished) {
            Write-Log "WARNING: Edge did not exit within 60 seconds (attempt $attempt) - killing the process."
            try { $proc.Kill() } catch {}
        }

        Start-Sleep -Seconds 2

        if (Test-Path $PdfPath) {
            Write-Log "PDF created successfully on attempt $attempt."
            break
        } else {
            Write-Log "WARNING: PDF was not created on attempt $attempt."
            if ($attempt -eq $maxAttempts) {
                throw "PDF was not created at $PdfPath after $maxAttempts attempts - check Edge headless output/permissions."
            }
        }
    }

    Write-Log "PDF created: $PdfPath"

    $pdfSizeMB = (Get-Item $PdfPath).Length / 1MB
    Write-Log "PDF size: $([math]::Round($pdfSizeMB,1)) MB"

    # ============================================================================
    # STEP 4 - Email the PDF (always as a link, never attached - see notes above)
    # ============================================================================
    Write-Log "Sending email to $($MailTo -join ', ')..."

    $mail = New-Object System.Net.Mail.MailMessage
    $mail.From = $MailFrom
    foreach ($recipient in $MailTo) { $mail.To.Add($recipient) }
    $mail.Subject = $MailSubject

    # Always copy to the shared location and link to it - never attach. This
    # sidesteps both the 19MB mailbox limit AND the smaller, unknown route-level
    # limit we kept hitting, permanently, regardless of how large future reports
    # grow to.
    if (-not (Test-Path $SharedLinkFolder)) { New-Item -ItemType Directory -Path $SharedLinkFolder -Force | Out-Null }
    $sharedPdfPath = Join-Path $SharedLinkFolder (Split-Path $PdfPath -Leaf)
    if ($PdfPath -ne $sharedPdfPath) {
        Copy-Item -Path $PdfPath -Destination $sharedPdfPath -Force
        Write-Log "Copied PDF to shared location: $sharedPdfPath"
    } else {
        Write-Log "PDF already in the shared location - skipping copy."
    }

    # Build a proper file:// URI (forward slashes, file:/// prefix) - much more
    # reliably clickable in Outlook than a raw \\server\share\... path in plain text.
    $fileUri = "file:///" + ($sharedPdfPath -replace '\\','/')

    $mail.IsBodyHtml = $true
    $mail.Body = @"
<html><body style="font-family:Arial,sans-serif;font-size:13px;">
<p>Today's Open Sales Orders with Total &amp; GP Detail report (ORD05-14) is ready ($([math]::Round($pdfSizeMB,1)) MB).</p>
<p><a href="$fileUri">Click here to open the report</a></p>
<p style="font-size:11px;color:#666;">If the link doesn't open directly, copy this path into a File Explorer address bar:<br>
$sharedPdfPath</p>
<p style="font-size:11px;color:#666;">This email was generated automatically - please do not reply.</p>
</body></html>
"@

    $smtp = New-Object System.Net.Mail.SmtpClient($SmtpServer, $SmtpPort)
    $smtp.Timeout = 15000   # 15 seconds instead of the 100-second default, for faster failure feedback while testing
    $smtp.EnableSsl = $SmtpUseSsl
    if ($SmtpUser) {
        $smtp.Credentials = New-Object System.Net.NetworkCredential($SmtpUser, $SmtpPassword)
    }
    $smtp.Send($mail)
    $mail.Dispose()

    Write-Log "Email sent successfully."
    Write-Log "=== Run completed successfully ==="
}
catch {
    Write-Log "ERROR: $($_.Exception.Message)"
    if ($_.Exception.InnerException) {
        Write-Log "INNER ERROR: $($_.Exception.InnerException.Message)"
        if ($_.Exception.InnerException.InnerException) {
            Write-Log "INNER INNER ERROR: $($_.Exception.InnerException.InnerException.Message)"
        }
    }
    Write-Log "STACK: $($_.ScriptStackTrace)"
    # Optional: send a failure-notification email here so you know it silently broke
    throw
}

<#
============================================================================
 ONE-TIME SETUP - creating the AES key + encrypted SQL password file
============================================================================
 Run this ONCE, manually, in PowerShell. Unlike the old DPAPI/Export-Clixml
 approach, this does NOT need to be run under the same account that will
 later run the scheduled task - the AES key file itself is what makes
 decryption possible, not the Windows logon session. This means it works
 correctly under Task Scheduler's "run whether user is logged on or not"
 mode, which DPAPI-based encryption did not.

 STEP 1 - generate a random AES key (creates sqlkey.bin):

     $key = New-Object byte[] 32
     [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($key)
     [System.IO.File]::WriteAllBytes("\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlkey.bin", $key)

 STEP 2 - encrypt the SQL password using that key (creates sqlcred.txt):

     $key = [System.IO.File]::ReadAllBytes("\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlkey.bin")
     $securePwd = Read-Host -AsSecureString "Enter SQL password for SysproReporting"
     $encrypted = ConvertFrom-SecureString -SecureString $securePwd -Key $key
     $encrypted | Set-Content -Path "\\corporate.steeler.com\Steeler\Public\Syspro_report\SQL\ORD05-14\sqlcred.txt"

 IMPORTANT SECURITY NOTE: unlike DPAPI, this key file is what protects the
 password - anyone who can read BOTH sqlkey.bin and sqlcred.txt could
 decrypt the password. Make sure NTFS permissions on that shared folder
 restrict read access to only the accounts that legitimately need it (you,
 and whichever account runs the scheduled task). This is a real trade-off
 versus DPAPI's stronger, session-tied protection - acceptable here because
 the folder is already access-controlled, but worth knowing.

 If you ever need to change the password, just re-run STEP 2 (no need to
 regenerate the key unless you suspect it's been exposed).
============================================================================
#>

<#
============================================================================
 TASK SCHEDULER SETUP (one-time)
============================================================================
1. Open Task Scheduler (taskschd.msc)
2. Action -> Create Task (not "Basic Task", so you get full options)
3. General tab:
     - Name: ORD05-14 Daily Report
     - Run whether user is logged on or not
     - Run with highest privileges (recommended)
4. Triggers tab -> New:
     - Daily, Start time 4:00:00 AM, Recur every 1 day
5. Actions tab -> New:
     - Action: Start a program
     - Program/script: powershell.exe
     - Add arguments:
         -NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Send-ORD05-14-Report.ps1"
       (adjust path to wherever you save this script)
6. Conditions/Settings tabs: adjust as needed (e.g. uncheck "Start the task only if
   the computer is on AC power" if this runs on a server)
7. Save - you'll be prompted for the account's password (the account needs SQL
   read access to the stored procedure and network access to the SMTP server)
============================================================================
#>