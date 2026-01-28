# Teams Transcript Bot

AI-powered meeting transcript analysis bot for Microsoft Teams with Salesforce integration.

## What This Bot Does

1. **Added to a Teams meeting** → Bot becomes a meeting participant
2. **Meeting ends with transcript** → Bot receives notification via Graph API
3. **AI analyzes transcript** → Azure OpenAI extracts insights
4. **User approves** → Analysis saved to Salesforce Event

## Key Requirements

> ⚠️ **Critical Setup Notes** (based on actual testing):
> - Bot must be registered with `--location global` (not a regional location)
> - Bot must be **SingleTenant** (MultiTenant bot creation is deprecated)
> - Entra ID app must also be **SingleTenant** (`AzureADMyOrg`)
> - Teams channel must be explicitly enabled on the bot
> - Dev Tunnel is required for local testing with Teams

## Prerequisites

### Required Tools

| Tool | Installation |
|------|--------------|
| **Python 3.11+** | [Download](https://www.python.org/downloads/) |
| **VS Code** | [Download](https://code.visualstudio.com/) |
| **Azure Functions Core Tools v4** | `winget install Microsoft.Azure.FunctionsCoreTools` |
| **M365 Agents Toolkit Extension** | Install from VS Code Marketplace |

### Required Cloud Accounts

| Service | Purpose |
|---------|---------|
| **Microsoft 365** | Teams tenant with admin access |
| **Azure Subscription** | Azure OpenAI resource |
| **Salesforce** | CRM with API access |

### Verify Tools

```powershell
python --version    # 3.11+
func --version      # 4.x
```

---

## Quick Start: Local Testing with Teams

> ⚠️ **Important**: Bot Framework Emulator is NOT suitable for testing this bot. You must test in Teams because the bot requires RSC permissions, Graph API access, and meeting context.

### Testing Modes

| Mode | When to Use | Authentication |
|------|-------------|----------------|
| **Teams Mode** | Full testing with Teams | Credentials required |
| **HTTP Test Mode** | Quick bot logic verification | No auth (set `DISABLE_BOT_AUTH=true`) |

### Step 1: Configure Azure OpenAI (Keyless/Entra ID)

1. Create Azure OpenAI resource in Azure Portal
2. Deploy a GPT-4 model
3. Note the **Endpoint** and **Deployment name**
4. Assign your user **Cognitive Services OpenAI User** (or **Azure AI User**) role on the resource
5. Sign in locally with Azure CLI: `az login`

### Step 2: Configure Salesforce

1. Create a Connected App in Salesforce:
   - Setup → App Manager → New Connected App
   - Enable OAuth Settings
   - Callback URL: `https://login.salesforce.com/services/oauth2/callback`
   - Scopes: Full access, Perform requests at any time, API access
2. Note the **Consumer Key**, **Consumer Secret**
3. Have your **username** and **password** ready

### Step 3: Configure Environment

> 🔒 **Security note**: Secret files are excluded from Git by default. Do **not** commit
> `local.settings.json` or `env/.env.local`. Use placeholders in the repo and keep real
> values locally.

Create `env/.env.local` with your credentials (see env/.env.local.example):

```ini
# Azure OpenAI (REQUIRED)
AZURE_OPENAI_ENDPOINT=https://your-resource.openai.azure.com/
AZURE_OPENAI_DEPLOYMENT=gpt-4
# Force Entra ID auth locally (recommended)
AZURE_OPENAI_AUTH=aad

# Salesforce (REQUIRED)
SALESFORCE_CLIENT_ID=your-consumer-key
SECRET_SALESFORCE_CLIENT_SECRET=your-consumer-secret
SALESFORCE_USERNAME=your-username@example.com
SECRET_SALESFORCE_PASSWORD=your-password
SALESFORCE_DOMAIN=login

# Webhook Security
SECRET_CLIENT_STATE_SECRET=any-random-string-you-choose
```

### Step 4: Install Dependencies

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### Step 5: Set Up Azure Bot Registration (Required for Teams)

Before running the bot, you need to create an Azure Bot Registration. This is required for the bot to communicate with Teams.

#### 5a. Create an Entra ID App Registration

```powershell
# Create the app registration (SingleTenant is required for Bot Framework)
az ad app create --display-name "TranscriptBot-local" --sign-in-audience AzureADMyOrg

# Note the appId from the output, e.g., "4051ceb2-651a-4509-bfc6-78aa981d01ab"
```

#### 5b. Create a Client Secret

```powershell
# Create a client secret (save this - you'll need it!)
az ad app credential reset --id <YOUR-APP-ID> --append --display-name "BotSecret" --years 1
```

Save the `password` value from the output - this is your `MICROSOFT_APP_PASSWORD`.

#### 5c. Create a Resource Group

```powershell
az group create --name TranscriptBot-rg --location eastus
```

#### 5d. Set Up Dev Tunnel

You need a public URL for Teams to reach your local bot:

```powershell
# Start a dev tunnel (keep this running in a separate terminal)
devtunnel host --port-numbers 7071 --allow-anonymous
```

Note the tunnel URL (e.g., `https://abc123-7071.eun1.devtunnels.ms`).

#### 5e. Create Azure Bot Registration

**Important**: Use `--location global` for Teams channel compatibility.

```powershell
# Get your tenant ID
$tenantId = (az account show --query tenantId -o tsv)

# Create the bot (note: use YOUR app ID, tenant ID, and tunnel URL)
az bot create `
  --name TranscriptBot-local `
  --resource-group TranscriptBot-rg `
  --appid <YOUR-APP-ID> `
  --app-type SingleTenant `
  --tenant-id $tenantId `
  --endpoint "https://<YOUR-TUNNEL-URL>/api/messages" `
  --sku F0 `
  --location global
```

#### 5f. Enable Teams Channel

```powershell
az bot msteams create --name TranscriptBot-local --resource-group TranscriptBot-rg
```

#### 5g. Update Configuration Files

Create `local.settings.json` from local.settings.example.json and replace placeholders (do not commit secrets):
```json
{
  "Values": {
   "MICROSOFT_APP_ID": "<YOUR-APP-ID>",
   "MICROSOFT_APP_PASSWORD": "<YOUR-CLIENT-SECRET>",
   "MICROSOFT_TENANT_ID": "<YOUR-TENANT-ID>",
    ...
  }
}
```

Update `env/.env.local`:
```ini
BOT_ID=<YOUR-APP-ID>
SECRET_BOT_PASSWORD=<YOUR-CLIENT-SECRET>
```

Update `appPackage/manifest.json`:
- Set `"id"` in the `bots` array to your App ID

### Step 6: Run the Bot

```powershell
.\.venv\Scripts\Activate.ps1
func start --port 7071
```

### Step 7: Install in Teams

1. Build the app package:
   ```powershell
   Compress-Archive -Path appPackage\manifest.json, appPackage\sf192.png, appPackage\sf32.png -DestinationPath appPackage\build\TranscriptBot.zip -Force
   ```

2. In Teams, go to **Apps** → **Manage your apps** → **Upload a custom app**
3. Select the `appPackage\build\TranscriptBot.zip` file
4. Click **Add** to install

### Step 8: Test the Bot

1. Open the bot in Teams (search for "Transcript Bot" in Apps)
2. Send "hello" - you should get a response
3. Send "status" to see subscription info

---

## How It Works

### Architecture

```
Teams Meeting (with transcript)
       │
       ▼
Microsoft Graph API ─── Webhook notification ───▶ /api/notifications
       │                                                  │
       ▼                                                  ▼
Bot receives transcript ◄─────────────────────── Azure Functions
       │
       ▼
Azure OpenAI GPT-4 (analysis)
       │
       ▼
Adaptive Card sent to meeting chat
       │
       ▼
User clicks Approve/Reject/Edit
       │
       ▼
Salesforce Event updated (if approved)
```

### RSC Permissions

This bot uses Resource-Specific Consent (RSC) - permissions granted per-meeting, not tenant-wide:

| Permission | Purpose |
|------------|---------|
| `OnlineMeetingTranscript.Read.Chat` | Read meeting transcripts |
| `OnlineMeeting.ReadBasic.Chat` | Read meeting details |
| `ChatMessage.Read.Chat` | Read chat messages |
| `ChatMessage.Send.Chat` | Send approval cards |

### Endpoints

| Endpoint | Purpose |
|----------|---------|
| `/api/messages` | Bot Framework messages |
| `/api/notifications` | Graph API webhook notifications |
| `/api/cardactions` | Adaptive Card action handling |
| `/api/health` | Health check |

---

## Troubleshooting

### "You don't have access to this app" when installing in Teams

This usually means one of:
1. **Teams channel not enabled**: Run `az bot msteams create --name <BOT-NAME> --resource-group <RG>`
2. **Bot location mismatch**: Bot must be created with `--location global` for Teams
3. **Invalid manifest**: Check for invalid properties using Teams App Validator

### Bot receives messages but doesn't respond (Unauthorized error)

Check these in order:
1. **Tenant mismatch**: Bot registration must be SingleTenant and match your Entra ID app
2. **Invalid client secret**: Create a new one with `az ad app credential reset`
3. **Configuration mismatch**: Verify `MICROSOFT_APP_ID`, `MICROSOFT_APP_PASSWORD`, and `MICROSOFT_TENANT_ID` match

To test if your credentials are valid:
```powershell
$body = @{
    grant_type = "client_credentials"
    client_id = "<YOUR-APP-ID>"
    client_secret = "<YOUR-SECRET>"
    scope = "https://api.botframework.com/.default"
}
Invoke-RestMethod -Uri "https://login.microsoftonline.com/botframework.com/oauth2/v2.0/token" -Method Post -Body $body
```

If this fails, your secret is invalid.

### "Manifest parsing has failed"

Common invalid properties that cause this:
- `packageName` - removed in manifest v1.17+
- `webApplicationInfo` - only needed for SSO
- Empty arrays like `composeExtensions: []`

Keep the manifest minimal - only include what you actually need.

### "AADSTS700016" - Application not found

This happens when:
1. App is SingleTenant but bot expects MultiTenant (or vice versa)
2. App doesn't exist in the tenant

**Solution**: Ensure both the Entra ID app and Bot registration are SingleTenant:
```powershell
# Check/fix Entra ID app
az ad app update --id <APP-ID> --sign-in-audience AzureADMyOrg

# Verify bot is SingleTenant
az bot show --name <BOT-NAME> --resource-group <RG> --query "properties.msaAppType"
```

### "AADSTS7000215" - Invalid client secret

The secret is wrong, expired, or was never saved correctly. Create a new one:
```powershell
az ad app credential reset --id <APP-ID> --append --display-name "NewSecret" --years 1
```

Then update both `local.settings.json` and `env/.env.local` with the new secret.

### Bot doesn't respond in Teams

1. Check the terminal for errors
2. Verify Dev Tunnel is running: `devtunnel list`
3. Check bot endpoint matches tunnel URL:
   ```powershell
   az bot show --name <BOT-NAME> --resource-group <RG> --query "properties.endpoint"
   ```
4. Update if needed:
   ```powershell
   az bot update --name <BOT-NAME> --resource-group <RG> --endpoint "https://<NEW-TUNNEL>/api/messages"
   ```

### Graph API 401 Errors

1. Ensure `MICROSOFT_TENANT_ID` is set
2. Check bot has RSC permissions granted in Teams
3. Verify the bot is added as a meeting participant

### Salesforce Authentication Failed

1. Verify credentials in `env/.env.local`
2. Check Connected App is enabled (wait 2-10 min after creation)
3. Ensure OAuth scopes include full API access

### Azure OpenAI Errors

1. Verify endpoint URL includes `https://` and trailing `/`
2. Verify deployment name matches your model deployment
3. Ensure your user has **Cognitive Services OpenAI User** role on the resource
4. Run `az login` and set `AZURE_OPENAI_AUTH=aad`

---

## Deploy to Azure

### Option 1: Use M365 Agents Toolkit

1. Open VS Code Command Palette (Ctrl+Shift+P)
2. Run: `Teams: Provision`
3. Select Azure subscription and resource group
4. Run: `Teams: Deploy`

### Option 2: Manual Deployment

1. Create Azure resources:
   - Azure Function App (Python 3.11, Linux)
   - Azure Bot Service
   - User-Assigned Managed Identity

2. Configure Function App settings:
   ```
   AZURE_OPENAI_ENDPOINT=...
   AZURE_OPENAI_DEPLOYMENT=...
   AZURE_OPENAI_AUTH=aad
   SALESFORCE_CLIENT_ID=...
   SALESFORCE_CLIENT_SECRET=...
   SALESFORCE_USERNAME=...
   SALESFORCE_PASSWORD=...
   CLIENT_STATE_SECRET=...
   MICROSOFT_APP_ID=<your-bot-app-id>
   MANAGED_IDENTITY_CLIENT_ID=<your-msi-client-id>
   ```

3. Deploy code:
   ```powershell
   func azure functionapp publish <your-function-app-name>
   ```

4. Update Bot Service messaging endpoint:
   ```
   https://<your-function-app>.azurewebsites.net/api/messages
   ```

---

## Project Structure

```
├── function_app.py         # Azure Functions entry point
├── bot.py                  # Bot message handling
├── webhook.py              # Graph API webhook processing
├── graph_client.py         # Microsoft Graph API client
├── openai_processor.py     # Azure OpenAI transcript analysis
├── salesforce_client.py    # Salesforce integration
├── approval_handler.py     # Approval workflow
├── adaptive_card_templates.py  # Adaptive Card UI
├── config.py               # Configuration loading
├── appPackage/
│   └── manifest.json       # Teams app manifest
├── env/
│   └── .env.local          # Local environment variables
└── m365agents.local.yml    # M365 Agents Toolkit config
```

---

## Commands Reference

| Command | Description |
|---------|-------------|
| `.\start-local-dev.ps1` | Start backend with Dev Tunnel |
| `func start --port 7071` | Start backend only |
| `F5` in VS Code | Start with Toolkit debugging |

### Update Bot Endpoint (when tunnel URL changes)

```powershell
az bot update --name TranscriptBot-local --resource-group TranscriptBot-rg `
  --endpoint "https://<NEW-TUNNEL-URL>/api/messages"
```

Also update `appPackage/manifest.json` → `validDomains` with the new tunnel domain.

## Bot Commands

| Command | Description |
|---------|-------------|
| `hello` | Test bot is responding |
| `status` | Show active subscriptions and pending approvals |
| `help` | Show help message |

---

## License

MIT
