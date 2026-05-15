$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $Root "config\smtp_settings.json"
$Stamp = Get-Date -Format "yyyy-MM-dd"
$LogDir = Join-Path $Root "logs"
$LogPath = Join-Path $LogDir ("imba_alert_{0}.log" -f $Stamp)
$OutputDir = Join-Path $Root ("output\imba_{0}" -f $Stamp)
$InputDir = Join-Path $Root "inputs"
$Python = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"

if (-not (Test-Path -LiteralPath $LogDir)) {
    New-Item -ItemType Directory -Path $LogDir | Out-Null
}

Start-Transcript -Path $LogPath -Append | Out-Null

try {
    if (-not (Test-Path -LiteralPath $ConfigPath)) {
        throw "SMTP config not found: $ConfigPath"
    }
    if (-not (Test-Path -LiteralPath $InputDir)) {
        throw "Input folder was not found: $InputDir"
    }

    $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    $secretPath = $config.passwordSecretPath
    if (-not [System.IO.Path]::IsPathRooted($secretPath)) {
        $secretPath = Join-Path $Root $secretPath
    }
    $keyPath = $config.passwordKeyPath
    if (-not [System.IO.Path]::IsPathRooted($keyPath)) {
        $keyPath = Join-Path $Root $keyPath
    }
    if (-not (Test-Path -LiteralPath $secretPath)) {
        throw "SMTP password secret not found: $secretPath"
    }
    if (-not (Test-Path -LiteralPath $keyPath)) {
        throw "SMTP password key not found: $keyPath"
    }

    $key = [byte[]](Get-Content -LiteralPath $keyPath | ForEach-Object { [byte]$_ })
    $securePassword = Get-Content -LiteralPath $secretPath | ConvertTo-SecureString -Key $key
    $smtpPassword = [System.Net.NetworkCredential]::new("", $securePassword).Password

    $env:SMTP_HOST = $config.smtpHost
    $env:SMTP_PORT = [string]$config.smtpPort
    $env:SMTP_USER = $config.smtpUser
    $env:SMTP_PASSWORD = $smtpPassword
    $env:JOB_ALERT_EMAIL_FROM = $config.emailFrom
    $env:JOB_ALERT_EMAIL_TO = $config.emailTo
    $env:JOB_ALERT_EMAIL_CC = $config.emailCc

    try {
        if (-not (Test-Path -LiteralPath $Python)) {
            throw "Python was not found at $Python"
        }

        & $Python (Join-Path $Root "main.py") `
            --input $InputDir `
            --output-dir $OutputDir `
            --profile imba `
            --exclude-taiwan-manager-roles `
            --min-score 30 `
            --write-excluded `
            --validate-links `
            --send-email `
            --email-attach-outputs
    } catch {
        Write-Warning ("Python monitor failed; falling back to PowerShell monitor. Error: " + $_.Exception.Message)

        & (Join-Path $Root "ps_monitor.ps1") `
            -InputPath $InputDir `
            -OutputDir $OutputDir `
            -SalaryThreshold 47971 `
            -ExcludeTaiwanManagers `
            -ValidateLinks `
            -SendEmail `
            -EmailAttachOutputs
    }

    if ($LASTEXITCODE -ne 0) {
        throw "Job monitor exited with code $LASTEXITCODE"
    }
} finally {
    Remove-Item Env:SMTP_PASSWORD -ErrorAction SilentlyContinue
    Stop-Transcript | Out-Null
}
