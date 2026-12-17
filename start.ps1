# Outlook Email startup script
$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot

$keyPath = Join-Path $PSScriptRoot "secret_key.txt"
$existingKey = ""
if (Test-Path -LiteralPath $keyPath) {
    $existingKey = (Get-Content -LiteralPath $keyPath -Raw -ErrorAction SilentlyContinue)
}

if ([string]::IsNullOrWhiteSpace($existingKey)) {
    Write-Host "First run: generating SECRET_KEY..." -ForegroundColor Yellow
    $generatedKey = (& python -c "import secrets; print(secrets.token_hex(32))")
    if ($LASTEXITCODE -ne 0 -or [string]::IsNullOrWhiteSpace($generatedKey)) {
        throw "Failed to generate SECRET_KEY via Python."
    }
    $tmpPath = "$keyPath.tmp"
    $generatedKey.Trim() | Out-File -LiteralPath $tmpPath -Encoding ascii -NoNewline
    Move-Item -LiteralPath $tmpPath -Destination $keyPath -Force
    Write-Host "SECRET_KEY saved to secret_key.txt" -ForegroundColor Green
    Write-Host ""
}

# Read and set SECRET_KEY.
$env:SECRET_KEY = (Get-Content -LiteralPath $keyPath -Raw).Trim()
if ([string]::IsNullOrWhiteSpace($env:SECRET_KEY)) {
    throw "SECRET_KEY in secret_key.txt is empty."
}

Write-Host "=====================================" -ForegroundColor Cyan
Write-Host "Outlook Email Web App" -ForegroundColor Cyan
Write-Host "=====================================" -ForegroundColor Cyan
Write-Host "URL: http://127.0.0.1:5000" -ForegroundColor Green
Write-Host "Press Ctrl+C to stop the server" -ForegroundColor Yellow
Write-Host "=====================================" -ForegroundColor Cyan
Write-Host ""

# Start the app.
python web_outlook_app.py
