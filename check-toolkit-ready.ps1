# M365 Agents Toolkit Readiness Checker
Write-Host "`n╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
Write-Host "║   Teams Transcript Bot - M365 Toolkit Readiness Check   ║" -ForegroundColor Cyan
Write-Host "╚═══════════════════════════════════════════════════════════╝`n" -ForegroundColor Cyan

$allGood = $true
$warnings = @()

# Check M365 Agents Toolkit Extension
Write-Host "[1/8] Checking M365 Agents Toolkit Extension..." -NoNewline
$extensionCheck = code --list-extensions 2>$null | Select-String "TeamsDevApp.ms-teams-vscode-extension"
if ($extensionCheck) {
    Write-Host " ✓" -ForegroundColor Green
} else {
    Write-Host " ✗" -ForegroundColor Red
    Write-Host "      Install from: https://marketplace.visualstudio.com/items?itemName=TeamsDevApp.ms-teams-vscode-extension" -ForegroundColor Yellow
    $allGood = $false
}

# Check Python
Write-Host "[2/8] Checking Python 3.11+..." -NoNewline
$pythonCheck = Get-Command python -ErrorAction SilentlyContinue
if ($pythonCheck) {
    $pythonVersion = python --version 2>&1
    if ($pythonVersion -match "Python 3\.(1[1-9]|[2-9][0-9])") {
        Write-Host " ✓ ($pythonVersion)" -ForegroundColor Green
    } else {
        Write-Host " ✗ Found: $pythonVersion" -ForegroundColor Red
        $allGood = $false
    }
} else {
    Write-Host " ✗ Not found" -ForegroundColor Red
    $allGood = $false
}

# Check Azure Functions Core Tools
Write-Host "[3/8] Checking Azure Functions Core Tools v4..." -NoNewline
$funcCheck = Get-Command func -ErrorAction SilentlyContinue
if ($funcCheck) {
    $funcVersion = func --version 2>&1
    if ($funcVersion -match "^4\.") {
        Write-Host " ✓ ($funcVersion)" -ForegroundColor Green
    } else {
        Write-Host " ⚠ Found: $funcVersion" -ForegroundColor Yellow
        $warnings += "Azure Functions Core Tools v4 recommended"
    }
} else {
    Write-Host " ✗ Not found" -ForegroundColor Red
    $allGood = $false
}

# Check Project Files
Write-Host "[4/8] Checking project files..." -NoNewline
$requiredFiles = @(
    "m365agents.local.yml",
    ".vscode\launch.json",
    ".vscode\tasks.json",
    "env\.env.local",
    "appPackage\manifest.json"
)
$missingFiles = @()
foreach ($file in $requiredFiles) {
    if (-not (Test-Path $file)) {
        $missingFiles += $file
    }
}
if ($missingFiles.Count -eq 0) {
    Write-Host " ✓" -ForegroundColor Green
} else {
    Write-Host " ✗" -ForegroundColor Red
    $missingFiles | ForEach-Object { Write-Host "      Missing: $_" -ForegroundColor Red }
    $allGood = $false
}

# Check Environment Configuration
Write-Host "[5/8] Checking environment configuration..." -NoNewline
if (Test-Path "env\.env.local") {
    $envContent = Get-Content "env\.env.local" -Raw
    $unconfigured = @()
    
    if ($envContent -notmatch "SECRET_AZURE_OPENAI_API_KEY=.+") { $unconfigured += "SECRET_AZURE_OPENAI_API_KEY" }
    if ($envContent -notmatch "AZURE_OPENAI_ENDPOINT=https://.+") { $unconfigured += "AZURE_OPENAI_ENDPOINT" }
    if ($envContent -notmatch "SALESFORCE_CLIENT_ID=.+") { $unconfigured += "SALESFORCE_CLIENT_ID" }
    if ($envContent -notmatch "SECRET_SALESFORCE_CLIENT_SECRET=.+") { $unconfigured += "SECRET_SALESFORCE_CLIENT_SECRET" }
    
    if ($unconfigured.Count -eq 0) {
        Write-Host " ✓" -ForegroundColor Green
    } else {
        Write-Host " ⚠" -ForegroundColor Yellow
        Write-Host "      Configure these in env\.env.local:" -ForegroundColor Yellow
        $unconfigured | ForEach-Object { Write-Host "      - $_" -ForegroundColor Yellow }
        $warnings += "Environment variables need configuration"
    }
} else {
    Write-Host " ✗ env\.env.local not found" -ForegroundColor Red
    $allGood = $false
}

# Check App Icons
Write-Host "[6/8] Checking app icons..." -NoNewline
$hasColor = Test-Path "appPackage\color.png"
$hasOutline = Test-Path "appPackage\outline.png"
if ($hasColor -and $hasOutline) {
    Write-Host " ✓" -ForegroundColor Green
} else {
    Write-Host " ⚠" -ForegroundColor Yellow
    if (-not $hasColor) { Write-Host "      Missing: appPackage\color.png (192x192)" -ForegroundColor Yellow }
    if (-not $hasOutline) { Write-Host "      Missing: appPackage\outline.png (32x32)" -ForegroundColor Yellow }
    $warnings += "App icons missing - see appPackage\ICONS_README.md"
}

# Check Virtual Environment
Write-Host "[7/8] Checking Python virtual environment..." -NoNewline
if (Test-Path ".venv") {
    Write-Host " ✓" -ForegroundColor Green
} else {
    Write-Host " ⚠ Not created yet" -ForegroundColor Yellow
    Write-Host "      Will be created automatically on first F5" -ForegroundColor Gray
}

# Check Requirements
Write-Host "[8/8] Checking requirements.txt..." -NoNewline
if (Test-Path "requirements.txt") {
    Write-Host " ✓" -ForegroundColor Green
} else {
    Write-Host " ✗ Not found" -ForegroundColor Red
    $allGood = $false
}

# Summary
Write-Host "`n╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
Write-Host "║                        SUMMARY                           ║" -ForegroundColor Cyan
Write-Host "╚═══════════════════════════════════════════════════════════╝`n" -ForegroundColor Cyan

if ($allGood -and $warnings.Count -eq 0) {
    Write-Host "✓ ALL CHECKS PASSED!" -ForegroundColor Green
    Write-Host "`nYou're ready to press F5 and start debugging!`n" -ForegroundColor Green
    Write-Host "Next steps:" -ForegroundColor Cyan
    Write-Host "1. Open VS Code: code ." -ForegroundColor White
    Write-Host "2. Sign in to M365 and Azure (Teams Toolkit sidebar)" -ForegroundColor White
    Write-Host "3. Press F5 to start debugging" -ForegroundColor White
    Write-Host "`nRead GETTING_STARTED.md for complete instructions.`n" -ForegroundColor Gray
} elseif ($allGood -and $warnings.Count -gt 0) {
    Write-Host "⚠ READY WITH WARNINGS" -ForegroundColor Yellow
    Write-Host "`nWarnings:" -ForegroundColor Yellow
    $warnings | ForEach-Object { Write-Host "  • $_" -ForegroundColor Yellow }
    Write-Host "`nYou can still press F5, but address warnings for best experience." -ForegroundColor Gray
    Write-Host "Read TOOLKIT_SETUP.md for configuration details.`n" -ForegroundColor Gray
} else {
    Write-Host "✗ SETUP INCOMPLETE" -ForegroundColor Red
    Write-Host "`nPlease address the issues above before pressing F5." -ForegroundColor Red
    Write-Host "Read TOOLKIT_SETUP.md for complete setup instructions.`n" -ForegroundColor Gray
}

# Additional Info
Write-Host "=============================================================" -ForegroundColor Cyan
Write-Host "                    HELPFUL COMMANDS                         " -ForegroundColor Cyan
Write-Host "=============================================================`n" -ForegroundColor Cyan
Write-Host "Configure environment:  code env\.env.local" -ForegroundColor White
Write-Host "Create venv manually:   python -m venv .venv" -ForegroundColor White
Write-Host "Install dependencies:   .venv\Scripts\Activate.ps1; pip install -r requirements.txt" -ForegroundColor White
Write-Host "Open VS Code:           code ." -ForegroundColor White
Write-Host "View setup guide:       code TOOLKIT_SETUP.md" -ForegroundColor White
Write-Host ""
