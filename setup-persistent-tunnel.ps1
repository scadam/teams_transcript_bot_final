#!/usr/bin/env pwsh
<#
.SYNOPSIS
    Create a persistent dev tunnel for the Teams bot
#>

$ErrorActionPreference = "Stop"
$env:Path = "C:\Users\scadam\AppData\Local\Microsoft\WinGet\Packages\Microsoft.devtunnel_Microsoft.Winget.Source_8wekyb3d8bbwe;" + $env:Path

Write-Host "`n=== Setting up Persistent Dev Tunnel ===" -ForegroundColor Cyan

# Check if we already have a tunnel
$tunnelId = Get-Content ".vscode\tunnel-id.txt" -ErrorAction SilentlyContinue

if ($tunnelId) {
    Write-Host "Found existing tunnel ID: $tunnelId" -ForegroundColor Yellow
    Write-Host "Checking if tunnel exists..."
    
    try {
        $tunnelInfo = devtunnel show $tunnelId 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-Host "✅ Tunnel exists and is valid" -ForegroundColor Green
        } else {
            Write-Host "⚠️  Tunnel not found, will create new one" -ForegroundColor Yellow
            $tunnelId = $null
        }
    } catch {
        $tunnelId = $null
    }
}

if (-not $tunnelId) {
    Write-Host "Creating new persistent tunnel..." -ForegroundColor Green
    
    # Create tunnel
    $output = devtunnel create --allow-anonymous 2>&1 | Out-String
    
    # Extract tunnel ID from output (format: "Tunnel ID : <id>")
    if ($output -match "Tunnel ID\s*:\s*(\S+)") {
        $tunnelId = $matches[1]
        $tunnelId | Out-File ".vscode\tunnel-id.txt" -NoNewline
        Write-Host "✅ Tunnel created: $tunnelId" -ForegroundColor Green
    } else {
        Write-Host "❌ Failed to extract tunnel ID" -ForegroundColor Red
        Write-Host $output
        exit 1
    }
    
    # Add port
    devtunnel port create $tunnelId -p 7071 --protocol https | Out-Null
    Write-Host "✅ Port 7071 added to tunnel" -ForegroundColor Green
}

# Get tunnel URL
Write-Host "Getting tunnel URL..." -ForegroundColor Green
$output = devtunnel show $tunnelId 2>&1 | Out-String

# For a tunnel that hasn't been hosted yet, we need to construct the URL
if ($output -match "Tunnel ID\s*:\s*(\S+)") {
    $fullTunnelId = $matches[1]
    # Extract region from tunnel ID (format: name-region.suffix or just name.region)
    if ($fullTunnelId -match "\.([^.]+)$") {
        $region = $matches[1]
        $tunnelUrl = "https://$fullTunnelId-7071.$region.devtunnels.ms"
    } else {
        $tunnelUrl = "https://$fullTunnelId-7071.devtunnels.ms"
    }
    
    $tunnelUrl | Out-File ".vscode\tunnel-url.txt" -NoNewline
    Write-Host "✅ Tunnel URL: $tunnelUrl" -ForegroundColor Green
    
    # Update Azure Bot endpoint
    Write-Host "Updating Azure Bot endpoint..." -ForegroundColor Green
    az bot update --resource-group TranscriptBot-rg --name TranscriptBot-local --endpoint "$tunnelUrl/api/messages" --only-show-errors | Out-Null
    Write-Host "✅ Azure Bot endpoint updated" -ForegroundColor Green
    
    Write-Host "`n=== Persistent Tunnel Ready ===" -ForegroundColor Green
    Write-Host "Tunnel ID: $tunnelId" -ForegroundColor Cyan
    Write-Host "Tunnel URL: $tunnelUrl" -ForegroundColor Cyan
    Write-Host "`nNext steps:" -ForegroundColor Yellow
    Write-Host "1. Start backend: .\.venv\Scripts\Activate.ps1; func start --port 7071" -ForegroundColor White
    Write-Host "2. Start tunnel: devtunnel host $tunnelId" -ForegroundColor White
} else {
    Write-Host "❌ Failed to get tunnel info" -ForegroundColor Red
    Write-Host $output
    exit 1
}
