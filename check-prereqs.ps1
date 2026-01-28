# Prerequisites Checker for Teams Transcript Bot
Write-Host "`n=== Teams Transcript Bot - Environment Check ===" -ForegroundColor Cyan
Write-Host "`nChecking prerequisites...`n" -ForegroundColor Yellow

$allGood = $true

# Check Python
Write-Host "[ ] Checking Python 3.11..." -NoNewline
$pythonCheck = Get-Command python -ErrorAction SilentlyContinue
if ($pythonCheck) {
    $pythonVersion = python --version 2>&1
    if ($pythonVersion -match "Python 3\.(1[1-9]|[2-9][0-9])") {
        Write-Host "`r[OK] Python 3.11+ installed: $pythonVersion" -ForegroundColor Green
    } else {
        Write-Host "`r[NO] Python 3.11+ required. Found: $pythonVersion" -ForegroundColor Red
        $allGood = $false
    }
} else {
    Write-Host "`r[NO] Python not found" -ForegroundColor Red
    $allGood = $false
}

# Check Azure Functions Core Tools
Write-Host "[ ] Checking Azure Functions Core Tools..." -NoNewline
$funcCheck = Get-Command func -ErrorAction SilentlyContinue
if ($funcCheck) {
    $funcVersion = func --version 2>&1
    if ($funcVersion -match "^4\.") {
        Write-Host "`r[OK] Azure Functions Core Tools v4: $funcVersion" -ForegroundColor Green
    } else {
        Write-Host "`r[NO] Azure Functions Core Tools v4 required" -ForegroundColor Red
        $allGood = $false
    }
} else {
    Write-Host "`r[NO] Azure Functions Core Tools not found" -ForegroundColor Red
    $allGood = $false
}

# Check Dev Tunnels
Write-Host "[ ] Checking Dev Tunnels CLI..." -NoNewline
$tunnelCheck = Get-Command devtunnel -ErrorAction SilentlyContinue
if ($tunnelCheck) {
    Write-Host "`r[OK] Dev Tunnels CLI installed" -ForegroundColor Green
} else {
    Write-Host "`r[NO] Dev Tunnels CLI not found" -ForegroundColor Red
    $allGood = $false
}

# Check Virtual Environment
Write-Host "[ ] Checking virtual environment..." -NoNewline
if (Test-Path ".venv") {
    Write-Host "`r[OK] Virtual environment exists (.venv)" -ForegroundColor Green
} else {
    Write-Host "`r[!!] Virtual environment not found" -ForegroundColor Yellow
}

# Check local.settings.json
Write-Host "[ ] Checking configuration..." -NoNewline
if (Test-Path "local.settings.json") {
    Write-Host "`r[OK] local.settings.json exists" -ForegroundColor Green
} else {
    Write-Host "`r[!!] local.settings.json not found" -ForegroundColor Yellow
}

# Check manifest.json
Write-Host "[ ] Checking Teams app manifest..." -NoNewline
if (Test-Path "manifest.json") {
    Write-Host "`r[OK] manifest.json exists" -ForegroundColor Green
} else {
    Write-Host "`r[NO] manifest.json not found" -ForegroundColor Red
}

# Check icons
Write-Host "[ ] Checking app icons..." -NoNewline
$hasColorIcon = Test-Path "color.png"
$hasOutlineIcon = Test-Path "outline.png"
if ($hasColorIcon -and $hasOutlineIcon) {
    Write-Host "`r[OK] App icons exist" -ForegroundColor Green
} else {
    Write-Host "`r[!!] App icons missing" -ForegroundColor Yellow
}

# Check requirements.txt
Write-Host "[ ] Checking dependencies..." -NoNewline
if (Test-Path "requirements.txt") {
    Write-Host "`r[OK] requirements.txt exists" -ForegroundColor Green
} else {
    Write-Host "`r[NO] requirements.txt not found" -ForegroundColor Red
}

# Summary
Write-Host "`n=== Summary ===" -ForegroundColor Cyan
if ($allGood) {
    Write-Host "[OK] All core prerequisites installed!" -ForegroundColor Green
    Write-Host "`nNext steps:" -ForegroundColor Yellow
    Write-Host "1. Run: .\start-dev.ps1 -Setup" -ForegroundColor White
    Write-Host "2. Configure local.settings.json" -ForegroundColor White
    Write-Host "3. Update manifest.json with Bot App ID" -ForegroundColor White
    Write-Host "4. Run: .\start-dev.ps1 -Start" -ForegroundColor White
} else {
    Write-Host "[NO] Some prerequisites are missing" -ForegroundColor Red
    Write-Host "Install the missing tools and run this script again" -ForegroundColor Yellow
}
Write-Host ""
