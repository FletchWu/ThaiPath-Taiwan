# Thai Taiwan Job Monitor

Python tool for a Thai-speaking foreign worker in Taiwan. It parses job-alert emails or imported files, extracts likely job postings, scores them by fit, and exports ranked CSV and Excel files.

It is intentionally local-first. It does not scrape LinkedIn or bot-restricted job boards. Preferred inputs are Gmail messages fetched over IMAP with your own credentials, exported `.eml`/`.mbox`/`.html`/`.txt` email files, CSV exports, RSS-derived CSVs, or company career-page data you are allowed to access.

## Setup

```powershell
python -m pip install -r requirements.txt
```

## Quick Start

```powershell
python main.py --input samples/sample_job_alerts.txt --output-dir output
```

The tool creates:

- `output/ranked_jobs.csv`
- `output/ranked_jobs.xlsx`

## IMBA Graduate Alerts

Use the stricter IMBA profile when you only want business-relevant professional roles, not entry-level support, hourly, internship, assistant, restaurant, counter-service, or translator-only postings:

```powershell
python main.py --input inputs --output-dir output\imba --profile imba --write-excluded
```

The IMBA profile keeps roles with signals such as strategy, business development, partnerships, product/market ownership, growth, international sales, export sales, marketing operations, e-commerce operations, country/region ownership, manager, senior, or lead scope. It also rejects clear salaries below the configured Taiwan foreign professional salary threshold and keeps the alert Taiwan/remote focused.

When `--write-excluded` is set, the tool also writes `excluded_jobs.csv` so you can see exactly why weak matches were not sent.

To exclude manager-title roles located in Taiwan from the IMBA alert:

```powershell
python main.py --input inputs --output-dir output\imba --profile imba --exclude-taiwan-manager-roles --write-excluded
```

## Email Notifications

The script can send alerts by SMTP so the notice is not only logged in Codex:

```powershell
$env:SMTP_HOST="smtp.gmail.com"
$env:SMTP_PORT="587"
$env:SMTP_USER="your.address@gmail.com"
$env:SMTP_PASSWORD="your-gmail-app-password"
$env:JOB_ALERT_EMAIL_TO="recipient@example.com"

python main.py --input inputs --output-dir output\imba --profile imba --send-email --email-attach-outputs
```

For Gmail SMTP, use a Gmail app password rather than your normal account password. You can also send alerts through the Codex Gmail connector, but the scheduled job still needs a recipient address.

## Scheduled Alerts

The primary schedule is GitHub Actions, so the weekday job alert can run even when the laptop is shut down or logged out.

- Workflow: `.github/workflows/imba-job-alert.yml`
- Schedule: weekdays at 9:00 AM Taiwan time
- Recipient: `ahctia@gmail.com`
- CC: `fletcher1019@gmail.com`
- Required GitHub Secrets: `SMTP_USER`, `SMTP_PASSWORD`
- Cloud input source: Gmail IMAP job-alert emails using the same Gmail app password

See `GITHUB_ACTIONS_SETUP.md` for the GitHub setup and manual test steps.

Local `inputs/` exports are ignored by git so private job-alert files are not published to the public GitHub repository.

The Windows Scheduled Task is kept only as a local backup:

- Task name: `ThaiPath Taiwan IMBA Job Alert`
- Script: `run_scheduled_imba_alert.ps1`

## Input Formats

Supported imported files:

- `.txt` structured or semi-structured email text
- `.html` / `.htm` exported email HTML
- `.eml` saved email messages
- `.mbox` mailbox exports, such as Google Takeout mail exports
- `.csv` files with columns such as `Job Title`, `Company`, `Location`, `Salary`, `Job URL`, `Description`, `Languages`

You can pass one file, multiple files, or a folder:

```powershell
python main.py --input inbox_exports job_alerts.csv samples/sample_job_alerts.txt
```

## Optional Gmail IMAP

Gmail access uses IMAP with a Gmail app password. Enable IMAP in Gmail, create an app password, then run:

```powershell
$env:GMAIL_USER="your.address@gmail.com"
$env:GMAIL_APP_PASSWORD="your-app-password"
python main.py --gmail --gmail-query 'SINCE "01-May-2026"' --gmail-limit 50
```

You can combine Gmail and imported files:

```powershell
python main.py --gmail --input samples/sample_job_alerts.txt --output-dir output
```

## Output Columns

`Date Found`, `Platform`, `Job Title`, `Company`, `Location`, `Salary`, `Job URL`, `Required Languages`, `Industry`, `Work Permit Mentioned`, `Match Score`, `Risk Level`, `Notes`

## Scoring

Adds points for:

- Thai, Thailand, Thai market, SEA, or Southeast Asia signals
- E-commerce, SaaS, app, game, travel, export/import, logistics
- Customer success, support, localization, Thai translator, international/export sales, marketing, import/export coordinator roles
- Thai language requirement
- Salary that appears to meet or exceed the Taiwan foreign professional monthly salary threshold
- Visa, ARC, or work permit support
- Taipei, New Taipei, remote, or hybrid location

Deducts points for:

- Part-time work
- Hourly wage
- Restaurant, cashier, or general counter-service roles
- Unclear salary
- Unclear job description
- Missing title or company

The default salary threshold is `NT$47,971/month`, based on Taiwan Workforce Development Agency guidance for specialized or technical work. Check the latest rule for your exact work-permit category and override when needed:

```powershell
python main.py --input samples/sample_job_alerts.txt --salary-threshold 47971
```

Reference: [EZ Work Taiwan salary FAQ](https://ezworktaiwan.wda.gov.tw/en/News_Content.aspx?n=35C4C6202979ECD0&s=5C637FF59CAC15D7&sms=2D58889BB41F75D7)

## Notes

This is a ranking assistant, not legal advice. Work-permit eligibility depends on category, education, experience, employer, job description, salary, and current Taiwan rules. Treat `Risk Level` as a triage signal and verify details before applying.
