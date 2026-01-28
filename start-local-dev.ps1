# Start Local Development Script
# This script starts the backend, dev tunnel, and updates the app package

Write-Host "`n=== Starting Local Development Environment ===" -ForegroundColor Cyan

# Step 0: Cleanup any existing processes
Write-Host "`n[0/6] Cleaning up existing processes..." -ForegroundColor Yellow
Get-Process -Name func, devtunnel -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Get-Process -Name python -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "*teams_transcript_bot_final*" } | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

# Check port 7071
$portCheck = netstat -ano | findstr :7071 | findstr LISTENING
if ($portCheck) {
    Write-Host "   Port 7071 is in use, attempting to free it..." -ForegroundColor Yellow
    $portCheck | ForEach-Object {
        $pid = ($_ -split '\s+')[-1]
        Stop-Process -Id $pid -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Seconds 2
}
Write-Host "   ✅ Cleanup complete" -ForegroundColor Green

# Step 1: Start Dev Tunnel
Write-Host "[1/6] Starting dev tunnel..." -ForegroundColor Yellow
$devtunnel = "C:\Users\scadam\AppData\Local\Microsoft\WinGet\Packages\Microsoft.devtunnel_Microsoft.Winget.Source_8wekyb3d8bbwe\devtunnel.exe"

# Check if we have a persistent tunnel ID
$tunnelIdFile = "$PWD\.vscode\tunnel-id.txt"
$tunnelId = $null
function Normalize-TunnelId($raw) {
    if (-not $raw) { return $null }
    $clean = ($raw -replace '[^a-zA-Z0-9\.-]', '').Trim()
    if (-not $clean) { return $null }
    return $clean
}
if (Test-Path $tunnelIdFile) {
    $rawId = (Get-Content $tunnelIdFile -ErrorAction SilentlyContinue) -join ""
    $rawId = $rawId.Trim([char]0xFEFF).Trim()
    $tunnelId = Normalize-TunnelId $rawId
    if ($tunnelId) {
        Write-Host "   Found persistent tunnel: $tunnelId" -ForegroundColor Cyan
    } else {
        Write-Host "   ⚠️  Saved tunnel ID was invalid; ignoring it." -ForegroundColor Yellow
    }
}

# [2/4] Start dev tunnel
Write-Host "[1/6] Starting ngrok tunnel..." -ForegroundColor Cyan

# Start ngrok tunnel
$tunnelProcess = Start-Process -FilePath "powershell.exe" `
    -ArgumentList "-NoExit", "-Command", "ngrok http 7071 --log=stdout" `
    -PassThru `
    -WindowStyle Normal

# Give tunnel time to start
Start-Sleep -Seconds 5

# Get ngrok URL from API (retry a few times)
$tunnelUrl = $null
for ($i = 1; $i -le 3; $i++) {
    try {
        $ngrokApi = Invoke-RestMethod -Uri "http://localhost:4040/api/tunnels" -Method Get
        $tunnelUrl = ($ngrokApi.tunnels | Select-Object -First 1).public_url
        if ($tunnelUrl) { $tunnelUrl = $tunnelUrl.Trim() }
        if ($tunnelUrl) { break }
    } catch {
        Start-Sleep -Seconds 1
    }
}

if ($tunnelUrl) {
    Write-Host "   ✅ Tunnel URL: $tunnelUrl" -ForegroundColor Green
} else {
    Write-Host "   ⚠️  Could not auto-detect URL, check ngrok window" -ForegroundColor Yellow
}

if (-not $tunnelUrl -or -not $tunnelUrl.Trim()) {
    Write-Host "   ❌ Failed to get tunnel URL" -ForegroundColor Red
    Write-Host "   Trying devtunnel as a fallback..." -ForegroundColor Yellow

    # Start devtunnel for bot endpoint
    $botTunnelIdFile = "$PWD\.vscode\tunnel-id.txt"
    $botTunnelId = $null
    if (Test-Path $botTunnelIdFile) {
        $rawBotId = (Get-Content $botTunnelIdFile -ErrorAction SilentlyContinue) -join ""
        $rawBotId = $rawBotId.Trim([char]0xFEFF).Trim()
        $botTunnelId = Normalize-TunnelId $rawBotId
        if (-not $botTunnelId) {
            Write-Host "   ⚠️  Saved bot tunnel ID was invalid; ignoring it." -ForegroundColor Yellow
        }
    }

    $botHostCommand = if ($botTunnelId) {
        "$devtunnel host $botTunnelId --allow-anonymous"
    } else {
        "$devtunnel host --port-numbers 7071 --allow-anonymous"
    }

    $botTunnelProcess = Start-Process -FilePath "powershell.exe" `
        -ArgumentList "-NoExit", "-Command", $botHostCommand `
        -PassThru `
        -WindowStyle Normal

    Start-Sleep -Seconds 4

    # Resolve devtunnel URL
    $tunnelUrl = $null
    try {
        if ($botTunnelId) {
            $details = & $devtunnel show $botTunnelId --json | ConvertFrom-Json
        } else {
            $details = & $devtunnel show --json | ConvertFrom-Json
        }
        if ($details.tunnel -and $details.tunnel.ports) {
            $p = $details.tunnel.ports | Where-Object { $_.portNumber -eq 7071 } | Select-Object -First 1
            if ($p -and $p.portUri) {
                $tunnelUrl = $p.portUri.TrimEnd('/')
            }
        }
    } catch {
        $tunnelUrl = $null
    }

    if ($tunnelUrl) {
        Write-Host "   ✅ Devtunnel URL: $tunnelUrl" -ForegroundColor Green
    } else {
        Write-Host "   ❌ Failed to get tunnel URL" -ForegroundColor Red
        Write-Host "   Check the ngrok window (auth required or no tunnels active), or restart ngrok." -ForegroundColor Yellow
        return
    }
}

if ($tunnelUrl -and $tunnelUrl.Trim()) {
    Write-Host "   Saving tunnel URL..." -ForegroundColor Cyan
    $tunnelUrl | Out-File -FilePath ".vscode\tunnel-url.txt" -NoNewline

    # Step 2: Update configuration files
    Write-Host "[2/6] Updating configuration files..." -ForegroundColor Yellow
    $tunnelDomain = $tunnelUrl -replace 'https://', ''

    # Update manifest.json
    $manifestPath = ".\appPackage\manifest.json"
    $manifest = Get-Content $manifestPath -Raw | ConvertFrom-Json
    $manifest.validDomains = @($tunnelDomain, "*.devtunnels.ms")
    $manifest | ConvertTo-Json -Depth 10 -Compress:$false | 
        ForEach-Object { $_ -replace '(?m)^  ', '  ' } | 
        Set-Content $manifestPath -Encoding UTF8

    # Step 2b: Provision/update Teams app using m365agents.yml
    Write-Host "[2b/6] Provisioning/updating Teams app from m365agents.yml..." -ForegroundColor Yellow
    try {
        atk provision --env local
        Write-Host "   ✅ Teams app provisioned/updated from m365agents.yml" -ForegroundColor Green
    } catch {
        Write-Host "   ⚠️  Failed to provision/update Teams app. Ensure 'atk' CLI is installed and configured." -ForegroundColor Red
    }
    
    # Update .env.local
    $envPath = ".\env\.env.local"
    $envContent = Get-Content $envPath
    $envContent = $envContent -replace 'BOT_ENDPOINT=.*', "BOT_ENDPOINT=$tunnelUrl" `
                               -replace 'BOT_DOMAIN=.*', "BOT_DOMAIN=$tunnelDomain" `
                               -replace 'WEBHOOK_URL=.*', "WEBHOOK_URL=$tunnelUrl" `
                               -replace 'ENABLE_TRANSCRIPT_SUBSCRIPTION=.*', "ENABLE_TRANSCRIPT_SUBSCRIPTION=true"
    if (-not ($envContent -match '^WEBHOOK_URL=')) {
        $envContent += "WEBHOOK_URL=$tunnelUrl"
    }
    if (-not ($envContent -match '^ENABLE_TRANSCRIPT_SUBSCRIPTION=')) {
        $envContent += "ENABLE_TRANSCRIPT_SUBSCRIPTION=true"
    }
    $envContent | Set-Content $envPath

    # Update local.settings.json for webhook URL (Graph subscription validation)
    $localSettingsPath = ".\local.settings.json"
    if (Test-Path $localSettingsPath) {
        try {
            $localSettings = Get-Content $localSettingsPath -Raw | ConvertFrom-Json
        } catch {
            $localSettings = @{ IsEncrypted = $false; Values = @{} }
        }
        try {
            if (-not $localSettings.Values) { $localSettings | Add-Member -MemberType NoteProperty -Name Values -Value @{} }
            $localSettings.Values.WEBHOOK_URL = $tunnelUrl
            $localSettings.Values.ENABLE_TRANSCRIPT_SUBSCRIPTION = "true"
            $localSettings | ConvertTo-Json -Depth 10 | Set-Content $localSettingsPath -Encoding UTF8
        } catch {
            Write-Host "   ⚠️  Failed to update local.settings.json with WEBHOOK_URL" -ForegroundColor Yellow
        }
    }
    
    # Update Azure Bot endpoint
    Write-Host "   Updating Azure Bot endpoint..." -ForegroundColor Gray
    az bot update --resource-group TranscriptBot-rg --name TranscriptBot-local --endpoint "$tunnelUrl/api/messages" --query "properties.endpoint" -o tsv | Out-Null
    
    # Step 3: Start Backend (after config updates)
    Write-Host "[3/6] Starting Azure Functions backend..." -ForegroundColor Yellow
    $backendProcess = Start-Process -FilePath "powershell.exe" `
        -ArgumentList "-NoExit", "-Command", "Set-Location '$PWD'; .\.venv\Scripts\Activate.ps1; func start --port 7071" `
        -PassThru `
        -WindowStyle Normal

    Start-Sleep -Seconds 8

    # Check if backend started
    $funcProcess = Get-Process -Name func -ErrorAction SilentlyContinue
    if ($funcProcess) {
        Write-Host "   ✅ Backend started (PID: $($funcProcess.Id))" -ForegroundColor Green
    } else {
        Write-Host "   ❌ Backend failed to start" -ForegroundColor Red
        Write-Host "   Check the backend window for errors" -ForegroundColor Yellow
        Read-Host "Press Enter to continue anyway or Ctrl+C to abort"
    }

    # Verify port 7071 is listening
    Start-Sleep -Seconds 2
    $portListening = netstat -ano | findstr :7071 | findstr LISTENING
    if ($portListening) {
        Write-Host "   ✅ Port 7071 is now listening" -ForegroundColor Green
    } else {
        Write-Host "   ⚠️  Port 7071 is not yet listening - backend may still be starting" -ForegroundColor Yellow
    }

    # Step 4: Build app package
    Write-Host "[4/6] Building Teams app package..." -ForegroundColor Yellow
    Compress-Archive -Path ".\appPackage\manifest.json", ".\appPackage\declarativeAgent.json", ".\appPackage\sf192.png", ".\appPackage\sf32.png" `
                     -DestinationPath ".\appPackage\build\TranscriptBot.zip" -Force
    
    Write-Host "[5/6] Starting MCP server (HTTP)..." -ForegroundColor Yellow
    $mcpProcess = Start-Process -FilePath "powershell.exe" `
        -ArgumentList "-NoExit", "-Command", "Set-Location '$PWD'; .\.venv\Scripts\Activate.ps1; python -m mcp_server --http --transport streamable-http --host 127.0.0.1 --port 7072 --path /mcp" `
        -PassThru `
        -WindowStyle Normal

    Write-Host "[6/6] Starting MCP dev tunnel..." -ForegroundColor Yellow
    $mcpTunnelIdFile = "$PWD\.vscode\mcp-tunnel-id.txt"
    $mcpTunnelId = $null
    if (Test-Path $mcpTunnelIdFile) {
        $mcpTunnelId = Get-Content $mcpTunnelIdFile -ErrorAction SilentlyContinue
        if ($mcpTunnelId) {
            Write-Host "   Found saved MCP tunnel ID: $mcpTunnelId" -ForegroundColor Cyan
        }
    }

    function Get-ExpirationHours($exp) {
        if (-not $exp) { return 0 }
        $m = [regex]::Match($exp, '([0-9]+(\.[0-9]+)?)\s*(day|days|hour|hours|h|d)', 'IgnoreCase')
        if (-not $m.Success) { return 0 }
        $value = [double]$m.Groups[1].Value
        $unit = $m.Groups[3].Value.ToLower()
        switch -Regex ($unit) {
            '^d|day' { return $value * 24 }
            '^h|hour' { return $value }
            default { return 0 }
        }
    }

    $selectedTunnel = $null
    $selectedPortCount = $null
    try {
        $existing = & $devtunnel list --json | ConvertFrom-Json
        if ($mcpTunnelId -and $existing.tunnels) {
            $selectedTunnel = $existing.tunnels | Where-Object { $_.tunnelId -eq $mcpTunnelId } | Select-Object -First 1
            if (-not $selectedTunnel) {
                Write-Host "   ⚠️  Saved MCP tunnel ID not found. Selecting a long-expiry tunnel instead." -ForegroundColor Yellow
                $mcpTunnelId = $null
            } else {
                $selectedPortCount = $selectedTunnel.portCount
            }
        }

        if (-not $selectedTunnel -and $existing.tunnels) {
            $selectedTunnel = $existing.tunnels | Sort-Object { Get-ExpirationHours $_.tunnelExpiration } -Descending | Select-Object -First 1
            $mcpTunnelId = $selectedTunnel.tunnelId
            $selectedPortCount = $selectedTunnel.portCount
            if ($mcpTunnelId) {
                Write-Host "   Selected MCP tunnel ID: $mcpTunnelId (expires in $($selectedTunnel.tunnelExpiration))" -ForegroundColor Cyan
                $mcpTunnelId | Out-File -FilePath $mcpTunnelIdFile -NoNewline
            }
        }
    } catch {
        Write-Host "   ⚠️  Could not list tunnels. Will host an ephemeral MCP tunnel." -ForegroundColor Yellow
        $mcpTunnelId = $null
    }

    $mcpHostCommand = if ($mcpTunnelId) {
        "$devtunnel host $mcpTunnelId --allow-anonymous"
    } else {
        Write-Host "   ⚠️  No existing MCP tunnel selected. Hosting an ephemeral tunnel instead." -ForegroundColor Yellow
        "$devtunnel host --port-numbers 7072 --allow-anonymous"
    }

    $mcpTunnelProcess = Start-Process -FilePath "powershell.exe" `
        -ArgumentList "-NoExit", "-Command", $mcpHostCommand `
        -PassThru `
        -WindowStyle Normal

    # Try to resolve MCP devtunnel URL
    Start-Sleep -Seconds 3
    $mcpTunnelUrl = $null
    try {
        if ($mcpTunnelId) {
            $details = & $devtunnel show $mcpTunnelId --json | ConvertFrom-Json
        } else {
            $details = & $devtunnel show --json | ConvertFrom-Json
        }
        if ($details.tunnel -and $details.tunnel.ports) {
            $p = $details.tunnel.ports | Where-Object { $_.portNumber -eq 7072 } | Select-Object -First 1
            if ($p -and $p.portUri) {
                $mcpTunnelUrl = $p.portUri.TrimEnd('/')
            }
        }
    } catch {
        $mcpTunnelUrl = $null
    }

    Write-Host "`n✅ Local development environment ready!" -ForegroundColor Green
    Write-Host "   Backend: http://localhost:7071 (PID: $($funcProcess.Id))" -ForegroundColor White
    Write-Host "   Tunnel:  $tunnelUrl (PID: $($tunnelProcess.Id))" -ForegroundColor White
    Write-Host "   Package: .\appPackage\build\TranscriptBot.zip" -ForegroundColor White
    Write-Host "   MCP:     http://127.0.0.1:7072/mcp (PID: $($mcpProcess.Id))" -ForegroundColor White
    Write-Host "   MCP Tunnel: devtunnel (PID: $($mcpTunnelProcess.Id))" -ForegroundColor White
    if ($mcpTunnelUrl) {
        Write-Host "   MCP URL:  $mcpTunnelUrl/mcp" -ForegroundColor White
    } else {
        Write-Host "   MCP URL:  (devtunnel URL not detected - check devtunnel window)" -ForegroundColor Yellow
    }
    Write-Host "`n   Services are running in separate windows" -ForegroundColor Gray
    Write-Host "   Close those windows or press Ctrl+C here to stop all services" -ForegroundColor Gray
    
    # Keep script running and monitor processes
    try {
        while ($true) {
            Start-Sleep -Seconds 5
            # Check if processes are still running
            $backendRunning = Get-Process -Id $backendProcess.Id -ErrorAction SilentlyContinue
            $tunnelRunning = Get-Process -Id $tunnelProcess.Id -ErrorAction SilentlyContinue
            $mcpRunning = Get-Process -Id $mcpProcess.Id -ErrorAction SilentlyContinue
            $mcpTunnelRunning = Get-Process -Id $mcpTunnelProcess.Id -ErrorAction SilentlyContinue
            
            if (-not $backendRunning -or -not $tunnelRunning -or -not $mcpRunning -or -not $mcpTunnelRunning) {
                Write-Host "`n⚠️  One or more services stopped" -ForegroundColor Yellow
                if (-not $backendRunning) {
                    Write-Host "   Backend process stopped" -ForegroundColor Yellow
                }
                if (-not $tunnelRunning) {
                    Write-Host "   Tunnel process stopped" -ForegroundColor Yellow
                }
                if (-not $mcpRunning) {
                    Write-Host "   MCP process stopped" -ForegroundColor Yellow
                }
                if (-not $mcpTunnelRunning) {
                    Write-Host "   MCP tunnel process stopped" -ForegroundColor Yellow
                }
                break
            }
        }
    }
    finally {
        Write-Host "`n🛑 Stopping services..." -ForegroundColor Yellow
        Stop-Process -Id $backendProcess.Id -Force -ErrorAction SilentlyContinue
        Stop-Process -Id $tunnelProcess.Id -Force -ErrorAction SilentlyContinue
        Stop-Process -Id $mcpProcess.Id -Force -ErrorAction SilentlyContinue
        Stop-Process -Id $mcpTunnelProcess.Id -Force -ErrorAction SilentlyContinue
        Get-Process -Name func -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Get-Process -Name python -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "*teams_transcript_bot_final*" } | Stop-Process -Force -ErrorAction SilentlyContinue
        Write-Host "✅ All services stopped" -ForegroundColor Green
    }
} else {
    Write-Host "   ❌ Failed to get tunnel URL" -ForegroundColor Red
    Write-Host "   Check the ngrok window (auth required or no tunnels active), or restart ngrok." -ForegroundColor Gray
    if ($backendProcess) { Stop-Process -Id $backendProcess.Id -Force -ErrorAction SilentlyContinue }
    if ($tunnelProcess) { Stop-Process -Id $tunnelProcess.Id -Force -ErrorAction SilentlyContinue }
    exit 1
}
