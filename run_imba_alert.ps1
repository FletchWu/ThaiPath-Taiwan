$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$Python = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"
$Stamp = Get-Date -Format "yyyy-MM-dd"
$OutputDir = Join-Path $Root "output\imba_$Stamp"
$InputDir = Join-Path $Root "inputs"

if (-not (Test-Path -LiteralPath $InputDir)) {
    throw "Input folder was not found at $InputDir"
}

try {
    if (-not (Test-Path -LiteralPath $Python)) {
        throw "Python was not found at $Python"
    }

    & $Python (Join-Path $Root "main.py") `
        --input $InputDir `
        --output-dir $OutputDir `
        --profile imba `
        --exclude-taiwan-manager-roles `
        --write-excluded `
        --email-to "ahctia@gmail.com" `
        --email-cc "fletcher1019@gmail.com" `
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
        -EmailAttachOutputs `
        -EmailTo "ahctia@gmail.com" `
        -EmailCc "fletcher1019@gmail.com"
}
