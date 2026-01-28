#!/usr/bin/env pwsh
<#
.SYNOPSIS
    Clear Teams cache to force reload of sideloaded app
.DESCRIPTION
    This script stops Teams, clears the cache, and restarts it.
    Use this when sideloaded apps don't update properly.
#>

Write-Host "`n=== Teams Cache Clear ===" -ForegroundColor Cyan
Write-Host "This will close Teams and clear its cache.`n" -ForegroundColor Yellow

# Stop Teams
Write-Host "1. Stopping Teams..." -ForegroundColor Green
Get-Process -Name "ms-teams" -ErrorAction SilentlyContinue | Stop-Process -Force
Get-Process -Name "Teams" -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 3

# Clear cache directories
Write-Host "2. Clearing Teams cache..." -ForegroundColor Green
$cachePaths = @(
    "$env:APPDATA\Microsoft\Teams\Cache"
    "$env:APPDATA\Microsoft\Teams\blob_storage"
    "$env:APPDATA\Microsoft\Teams\databases"
    "$env:APPDATA\Microsoft\Teams\GPUcache"
    "$env:APPDATA\Microsoft\Teams\IndexedDB"
    "$env:APPDATA\Microsoft\Teams\Local Storage"
    "$env:APPDATA\Microsoft\Teams\tmp"
)

foreach ($path in $cachePaths) {
    if (Test-Path $path) {
        Write-Host "   Clearing: $path" -ForegroundColor Gray
        Remove-Item -Path $path -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "`n3. Cache cleared successfully!" -ForegroundColor Green
Write-Host "`nNext steps:" -ForegroundColor Cyan
Write-Host "1. Start Teams manually" -ForegroundColor White
Write-Host "2. Go to Apps > Manage your apps" -ForegroundColor White
Write-Host "3. Find 'Transcript Bot' and DELETE it completely" -ForegroundColor White
Write-Host "4. Upload the NEW appPackage.zip (v1.0.4)" -ForegroundColor White
Write-Host "5. Add bot and test with 'hello' message`n" -ForegroundColor White
