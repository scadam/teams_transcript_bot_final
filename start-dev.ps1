# Quick Start Script for Local Development
# This script helps you get started with local development

param(
    [switch]$Setup,
    [switch]$Start,
    [switch]$Stop,
    [switch]$Package
)

$ErrorActionPreference = "Stop"

function Show-Usage {
    Write-Host "`nTeams Transcript Bot - Quick Start Script" -ForegroundColor Cyan
    Write-Host "========================================`n" -ForegroundColor Cyan
    Write-Host "Usage:" -ForegroundColor Yellow
    Write-Host "  .\start-dev.ps1 -Setup     # Initial setup (venv, dependencies)" -ForegroundColor White
    Write-Host "  .\start-dev.ps1 -Start     # Start dev tunnel and functions" -ForegroundColor White
    Write-Host "  .\start-dev.ps1 -Package   # Package Teams app for upload" -ForegroundColor White
    Write-Host ""
}

if ($Setup) {
    Write-Host "`n=== Setting Up Development Environment ===" -ForegroundColor Cyan
    
    # Check if .venv exists
    if (-not (Test-Path ".venv")) {
        Write-Host "[1/3] Creating virtual environment..." -ForegroundColor Yellow
        python -m venv .venv
        Write-Host "✓ Virtual environment created" -ForegroundColor Green
    } else {
        Write-Host "[1/3] Virtual environment already exists" -ForegroundColor Green
    }
    
    # Activate and install dependencies
    Write-Host "[2/3] Installing dependencies..." -ForegroundColor Yellow
    & .venv\Scripts\Activate.ps1
    pip install -r requirements.txt --quiet
    Write-Host "✓ Dependencies installed" -ForegroundColor Green
    
    # Check configuration
    Write-Host "[3/3] Checking configuration..." -ForegroundColor Yellow
    if (-not (Test-Path "local.settings.json")) {
        Write-Host "⚠ local.settings.json not found" -ForegroundColor Yellow
        Write-Host "  Creating from template..." -ForegroundColor Yellow
        Copy-Item ".env.example" "local.settings.json"
        Write-Host "  Please edit local.settings.json with your credentials" -ForegroundColor Yellow
    } else {
        Write-Host "✓ local.settings.json exists" -ForegroundColor Green
    }
    
    Write-Host "`n=== Setup Complete ===" -ForegroundColor Green
    Write-Host "Next steps:" -ForegroundColor Yellow
    Write-Host "1. Edit local.settings.json with your credentials" -ForegroundColor White
    Write-Host "2. Update manifest.json with your Bot App ID" -ForegroundColor White
    Write-Host "3. Run: .\start-dev.ps1 -Start" -ForegroundColor White
    Write-Host ""
    
} elseif ($Start) {
    Write-Host "`n=== Starting Development Environment ===" -ForegroundColor Cyan
    
    # Check if virtual environment exists
    if (-not (Test-Path ".venv")) {
        Write-Host "✗ Virtual environment not found. Run: .\start-dev.ps1 -Setup" -ForegroundColor Red
        exit 1
    }
    
    Write-Host "[1/2] Checking dev tunnel..." -ForegroundColor Yellow
    try {
        $tunnelInfo = devtunnel show 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-Host "✓ Dev tunnel exists" -ForegroundColor Green
        }
    } catch {
        Write-Host "⚠ No dev tunnel found" -ForegroundColor Yellow
        Write-Host "  Creating dev tunnel..." -ForegroundColor Yellow
        devtunnel create --allow-anonymous
        devtunnel port create -p 7071
    }
    
    Write-Host "[2/2] Starting function app..." -ForegroundColor Yellow
    Write-Host "`nIMPORTANT:" -ForegroundColor Yellow
    Write-Host "1. In a separate terminal, run: devtunnel host" -ForegroundColor White
    Write-Host "2. Copy the HTTPS URL from dev tunnel output" -ForegroundColor White
    Write-Host "3. Update WEBHOOK_URL in local.settings.json" -ForegroundColor White
    Write-Host "4. Update Azure Bot messaging endpoint" -ForegroundColor White
    Write-Host "`nPress Enter when ready to start functions..." -ForegroundColor Cyan
    Read-Host
    
    & .venv\Scripts\Activate.ps1
    func start
    
} elseif ($Package) {
    Write-Host "`n=== Packaging Teams App ===" -ForegroundColor Cyan
    
    # Create app_package directory
    if (-not (Test-Path "app_package")) {
        New-Item -ItemType Directory -Path "app_package" | Out-Null
    }
    
    # Copy files
    Write-Host "[1/2] Copying manifest and icons..." -ForegroundColor Yellow
    Copy-Item "manifest.json" "app_package\" -Force
    Copy-Item "color.png" "app_package\" -Force -ErrorAction SilentlyContinue
    Copy-Item "outline.png" "app_package\" -Force -ErrorAction SilentlyContinue
    Write-Host "✓ Files copied" -ForegroundColor Green
    
    # Create zip
    Write-Host "[2/2] Creating zip package..." -ForegroundColor Yellow
    if (Test-Path "transcript-bot.zip") {
        Remove-Item "transcript-bot.zip" -Force
    }
    Compress-Archive -Path "app_package\*" -DestinationPath "transcript-bot.zip" -Force
    Write-Host "✓ Package created: transcript-bot.zip" -ForegroundColor Green
    
    Write-Host "`n=== Package Ready ===" -ForegroundColor Green
    Write-Host "Upload transcript-bot.zip to Teams:" -ForegroundColor Yellow
    Write-Host "1. Teams → Apps → Manage your apps" -ForegroundColor White
    Write-Host "2. Upload a custom app" -ForegroundColor White
    Write-Host "3. Select transcript-bot.zip" -ForegroundColor White
    Write-Host ""
    
} else {
    Show-Usage
}
