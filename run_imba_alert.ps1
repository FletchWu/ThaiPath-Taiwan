$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$Python = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"
$Stamp = Get-Date -Format "yyyy-MM-dd"
$OutputDir = Join-Path $Root "output\imba_$Stamp"

if (-not (Test-Path -LiteralPath $Python)) {
    throw "Python was not found at $Python"
}

& $Python (Join-Path $Root "main.py") `
    --public-web `
    --public-query "Thai business development Taiwan" `
    --public-query "Thai Thailand market Taiwan" `
    --public-query "Southeast Asia growth Taiwan" `
    --public-query "Thailand marketing operations Taiwan" `
    --public-max-pages 40 `
    --output-dir $OutputDir `
    --profile imba `
    --exclude-taiwan-manager-roles `
    --write-excluded `
    --validate-links `
    --email-to "fletcher1019@gmail.com" `
    --send-email `
    --email-attach-outputs
