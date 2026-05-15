# GitHub Actions Job Alert Setup

This project now has a cloud schedule in `.github/workflows/imba-job-alert.yml`.

It runs every weekday at 9:00 AM Taiwan time:

- GitHub cron: `0 1 * * 1-5`
- Taiwan time: Monday-Friday, 9:00 AM
- Recipient: `ahctia@gmail.com`
- CC: `fletcher1019@gmail.com`
- Sender: Gmail SMTP user from GitHub Secrets
- Input source: Gmail IMAP job-alert emails, using the same Gmail app password secret

## Required GitHub Secrets

In the GitHub repository, go to:

`Settings` -> `Secrets and variables` -> `Actions` -> `New repository secret`

Create these secrets:

- `SMTP_USER`: `fletcher1019@gmail.com`
- `SMTP_PASSWORD`: your Gmail App Password

The workflow hardcodes the Gmail SMTP host and recipient addresses:

- `SMTP_HOST`: `smtp.gmail.com`
- `SMTP_PORT`: `587`
- `JOB_ALERT_EMAIL_TO`: `ahctia@gmail.com`
- `JOB_ALERT_EMAIL_CC`: `fletcher1019@gmail.com`

The workflow intentionally does not commit local `inputs/` exports to the public repository. It fetches user-owned Gmail job-alert emails over IMAP instead.

## Manual Test

After pushing this workflow to GitHub, open:

`Actions` -> `IMBA Taiwan Job Alert` -> `Run workflow`

The workflow should:

1. Install Python dependencies.
2. Fetch Gmail job-alert emails with the IMBA non-manager profile.
3. Validate links.
4. Send the email through Gmail SMTP.
5. Upload the generated output folder as a workflow artifact.

## Local Backup

The Windows Scheduled Task remains the backup:

- Task name: `ThaiPath Taiwan IMBA Job Alert`
- Script: `run_scheduled_imba_alert.ps1`
- Schedule: weekdays at 9:00 AM

The local backup depends on the laptop being available. The GitHub Actions workflow is the primary schedule because it runs independently from the laptop.
