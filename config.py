import os
import json
from pathlib import Path

# Load environment variables from .env files for local development
try:
    from dotenv import load_dotenv
    
    # Load from env/.env.local first (M365 Agents Toolkit format)
    env_local = Path(__file__).parent / "env" / ".env.local"
    if env_local.exists():
        load_dotenv(env_local)
    
    # Also load from .env if it exists (standard format)
    load_dotenv()
except ImportError:
    pass  # dotenv not available, rely on environment variables

# Azure Functions uses local.settings.json for local development
# Load these values if running locally and not already set
local_settings_path = Path(__file__).parent / "local.settings.json"
if local_settings_path.exists():
    try:
        with open(local_settings_path) as f:
            local_settings = json.load(f)
            values = local_settings.get("Values", {})
            for key, value in values.items():
                if not os.environ.get(key):
                    os.environ[key] = str(value)
    except Exception:
        pass  # Ignore errors loading local.settings.json

# Microsoft App credentials
# Support both M365 Agents Toolkit variables and legacy names
MICROSOFT_APP_ID = os.getenv("BOT_ID") or os.getenv("MICROSOFT_APP_ID")
MICROSOFT_APP_PASSWORD = os.getenv("SECRET_BOT_PASSWORD") or os.getenv("BOT_PASSWORD") or os.getenv("MICROSOFT_APP_PASSWORD")
MICROSOFT_TENANT_ID = os.getenv("TEAMS_APP_TENANT_ID") or os.getenv("MICROSOFT_TENANT_ID")

# Azure OpenAI credentials
# Support both M365 Agents Toolkit secret prefix and legacy names
AZURE_OPENAI_ENDPOINT = os.getenv("AZURE_OPENAI_ENDPOINT")
AZURE_OPENAI_API_KEY = os.getenv("SECRET_AZURE_OPENAI_API_KEY") or os.getenv("AZURE_OPENAI_API_KEY")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT", "gpt-4")

# Salesforce OAuth credentials (preferred method)
# Support both M365 Agents Toolkit secret prefix and legacy names
SALESFORCE_CLIENT_ID = os.getenv("SALESFORCE_CLIENT_ID")
SALESFORCE_CLIENT_SECRET = os.getenv("SECRET_SALESFORCE_CLIENT_SECRET") or os.getenv("SALESFORCE_CLIENT_SECRET")
SALESFORCE_DOMAIN = os.getenv("SALESFORCE_DOMAIN", "login")
# For OAuth password flow, we still need username/password
SALESFORCE_USERNAME = os.getenv("SALESFORCE_USERNAME")
SALESFORCE_PASSWORD = os.getenv("SECRET_SALESFORCE_PASSWORD") or os.getenv("SALESFORCE_PASSWORD")
SALESFORCE_SECURITY_TOKEN = os.getenv("SALESFORCE_SECURITY_TOKEN", "")


# AI provider selection: 'openai' (default) or 'copilot'
AI_PROVIDER = os.getenv("AI_PROVIDER", "openai").lower()

# Webhook configuration
# Prefer explicit WEBHOOK_URL; fall back to BOT_ENDPOINT
BOT_ENDPOINT = os.getenv("BOT_ENDPOINT")
WEBHOOK_URL = os.getenv("WEBHOOK_URL") or BOT_ENDPOINT

# If running locally and BOT_ENDPOINT differs, prefer BOT_ENDPOINT to avoid stale tunnel URLs
if os.getenv("AZURE_FUNCTIONS_ENVIRONMENT") != "Production" and BOT_ENDPOINT and WEBHOOK_URL and BOT_ENDPOINT != WEBHOOK_URL:
    WEBHOOK_URL = BOT_ENDPOINT
    os.environ["WEBHOOK_URL"] = BOT_ENDPOINT
WEBHOOK_PORT = int(os.getenv("WEBHOOK_PORT", "7071"))

# Client state secret for webhook validation
CLIENT_STATE_SECRET = os.getenv("SECRET_CLIENT_STATE_SECRET") or os.getenv("CLIENT_STATE_SECRET", "MySecretClientState")

# Toggle Graph transcript subscriptions (default on)
ENABLE_TRANSCRIPT_SUBSCRIPTION = os.getenv("ENABLE_TRANSCRIPT_SUBSCRIPTION", "true").lower() == "true"

# Transcript polling settings (fallback when webhook is delayed)
TRANSCRIPT_POLL_ATTEMPTS = int(os.getenv("TRANSCRIPT_POLL_ATTEMPTS", "30"))
TRANSCRIPT_POLL_DELAY_SECONDS = int(os.getenv("TRANSCRIPT_POLL_DELAY_SECONDS", "20"))

# Optional certificate for encrypted notifications
NOTIFICATION_CERTIFICATE = os.getenv("NOTIFICATION_CERTIFICATE")
NOTIFICATION_CERTIFICATE_ID = os.getenv("NOTIFICATION_CERTIFICATE_ID", "MyCertId")
