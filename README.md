# Thai Taiwan Job Monitor

Python tool for a Thai-speaking foreign worker in Taiwan. It searches public job sources or parses explicitly provided local files, extracts likely job postings, scores them by fit, and exports ranked CSV and Excel files.

It is intentionally privacy-first. The scheduled alert does not inspect Gmail inbox content for job leads; Gmail is used only as the SMTP sender when email delivery is enabled. Job leads should come from public web sources such as company career pages and public job platforms, then each direct job URL is checked before emailing.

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

For Gmail SMTP, use a Gmail app password rather than your normal account password. Gmail is used only to send the alert email; it is not used as a job-search source.

To replace an expired local Gmail app password without exposing it in the terminal history, run:

```powershell
.\set_local_smtp_password.ps1
```

For GitHub Actions, replace the repository secret named `SMTP_PASSWORD` with the same new app password.

## Scheduled Alerts

The primary schedule is GitHub Actions, so the weekday job alert can run even when the laptop is shut down or logged out.

- Workflow: `.github/workflows/imba-job-alert.yml`
- Schedule: weekdays at 9:00 AM Taiwan time
- Recipient: `fletcher1019@gmail.com`
- CC: none
- Required GitHub Secrets: `SMTP_USER`, `SMTP_PASSWORD`
- Cloud input source: public web job searches across LinkedIn public job pages, 104, Cake, Yourator, Indeed, and similar direct public job pages

See `GITHUB_ACTIONS_SETUP.md` for the GitHub setup and manual test steps.

Local `inputs/` exports are ignored by git so private files are not published to the public GitHub repository. The scheduled alert no longer reads those exports by default.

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

## Public Web Search

Use `--public-web` to search public job sources instead of private inbox content:

```powershell
python main.py --public-web --output-dir output\imba --profile imba --validate-links --write-excluded
```

You can pass specific public search queries:

```powershell
python main.py --public-web --public-query "Thai business development Taiwan" --public-query "Thailand marketing operations Taiwan"
```

The email workflow validates each direct job page and excludes postings when the URL is missing, points to a generic search/category page, fails to open, or shows closed-role wording such as `This role is now closed`, `no longer accepting applications`, `職缺已關閉`, or similar messages.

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
