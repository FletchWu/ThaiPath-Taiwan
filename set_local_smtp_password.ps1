$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $Root "config\smtp_settings.json"

if (-not (Test-Path -LiteralPath $ConfigPath)) {
    throw "SMTP config not found: $ConfigPath"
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

if (-not (Test-Path -LiteralPath $keyPath)) {
    throw "SMTP password key not found: $keyPath"
}

$securePassword = Read-Host "Enter the new Gmail app password" -AsSecureString
$key = [byte[]](Get-Content -LiteralPath $keyPath | ForEach-Object { [byte]$_ })
$encryptedPassword = ConvertFrom-SecureString -SecureString $securePassword -Key $key
Set-Content -LiteralPath $secretPath -Value $encryptedPassword -Encoding ASCII

Write-Host "Local SMTP password updated: $secretPath"
Write-Host "Also replace the GitHub Actions secret named SMTP_PASSWORD with the same app password."
