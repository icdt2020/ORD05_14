# ORD05-14 — Open Sales Orders with Total & GP Detail

Automated daily report: queries the ORD05-14 dataset, renders a PDF, and emails a link to it (never as an attachment, due to mail-route size limits — see notes in the script).

## Contents

- `sql/_cmsp_ORD05-14_OpenSalesOrdersWithTotalAndGPDetail.sql`
  Stored procedure. Validated against real report output (orders B12690, B14039) — see inline comments for which formulas are confirmed vs. inferred.

- `powershell/Send-ORD05-14-Report.ps1`
  Standalone automation script (no SSRS dependency). Queries the proc, builds an HTML report, converts to PDF via headless Edge, and emails a link to the shared output location.

## Running it

```powershell
powershell.exe -ExecutionPolicy Bypass -File ".\powershell\Send-ORD05-14-Report.ps1" `
    -StartBranch "01" -EndBranch "99" -OrderNum "000000" `
    -MailTo "recipient1@steeler.com","recipient2@steeler.com"
```

## One-time setup required before first run

The script authenticates to SQL using an AES-encrypted credential file (portable across interactive and Task Scheduler sessions — see comments at the bottom of the .ps1 for the exact setup commands). You'll need to generate `sqlkey.bin` and `sqlcred.txt` once before the script can connect.

## Scheduled execution

Runs daily via Windows Task Scheduler at 4:00 AM. See setup notes at the bottom of the .ps1 file for the exact trigger/action configuration.

## Known constraints (worth knowing before modifying)

- Email is always sent as a **link**, never an attachment — the mail route has an undocumented size limit stricter than the org's general 19MB mailbox limit, so attaching was abandoned entirely rather than continuing to guess a safe threshold.
- PDF generation uses headless Microsoft Edge, which has shown intermittent instability on this server (hangs, crashes) unrelated to the script logic itself — the script includes automatic process cleanup and a retry attempt to compensate. If this keeps recurring, switching to a dedicated tool like `wkhtmltopdf` was proposed as a more robust alternative.
- A handful of calculated fields in the stored procedure (non-stock item costing, the divide-branch of the price/cost mul-div logic) were not exercised by the two validated test orders and should be spot-checked against real data if they come up.
