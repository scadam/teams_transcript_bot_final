"""
Azure Functions entry point for Teams Transcript Bot
Handles bot messages, webhook notifications, and card actions
"""
import os
import azure.functions as func
import logging
import json
import asyncio
from datetime import datetime
from typing import Dict, Any

# Enable debugpy for VS Code debugging
if os.environ.get('FUNCTIONS_WORKER_RUNTIME') == 'python':
    try:
        import debugpy
        if not debugpy.is_client_connected():
            debugpy.listen(('0.0.0.0', 9091))
            logging.info("debugpy listening on port 9091")
    except Exception as e:
        logging.warning(f"Could not start debugpy: {e}")

# Import bot and handlers
from bot import transcript_bot
from webhook import process_transcript_notification, send_adaptive_card_to_chat
from approval_handler import approval_handler
from adaptive_card_templates import AdaptiveCardTemplates
from botbuilder.core import BotFrameworkAdapter, BotFrameworkAdapterSettings, TurnContext
from botbuilder.schema import Activity
from config import MICROSOFT_APP_ID, MICROSOFT_APP_PASSWORD, CLIENT_STATE_SECRET

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Bot Framework Adapter Configuration
# Microsoft Best Practice:
#   Local: Bot Emulator (no auth required, set APP_ID="" and APP_PASSWORD="")
#   Azure: Managed Identity (agent with Entra ID identity)

MANAGED_IDENTITY_CLIENT_ID = os.getenv("MANAGED_IDENTITY_CLIENT_ID", "e9a95c4e-9124-4b70-97d1-64581055c293")

# Detect environment and configure adapter
def create_adapter_settings():
    """Create appropriate adapter settings based on environment."""
    
    # PRODUCTION: Use Managed Identity (agent as digital worker)
    if os.getenv("AZURE_FUNCTIONS_ENVIRONMENT") == "Production":
        logger.info("🤖 Production mode: Using Managed Identity for agent authentication")
        try:
            from azure.identity import ManagedIdentityCredential
            from botframework.connector.auth import MicrosoftAppCredentials
            credentials = ManagedIdentityCredential(client_id=MANAGED_IDENTITY_CLIENT_ID)
            MicrosoftAppCredentials.set_default_credentials(credentials)
        except Exception as e:
            logger.warning(f"⚠️ Could not configure Managed Identity: {e}")
        return BotFrameworkAdapterSettings(app_id=MICROSOFT_APP_ID)
    
    # LOCAL DEVELOPMENT: Check for explicit no-auth mode or if testing without credentials
    # Set DISABLE_BOT_AUTH=true for local HTTP testing without authentication
    if os.getenv("DISABLE_BOT_AUTH", "").lower() == "true":
        logger.info("🔧 Auth disabled (DISABLE_BOT_AUTH=true) - for local HTTP testing only")
        return BotFrameworkAdapterSettings(app_id="", app_password="")
    
    # LOCAL WITH BOT EMULATOR: No authentication
    if not MICROSOFT_APP_ID or not MICROSOFT_APP_PASSWORD:
        logger.info("🔧 Bot Emulator mode (no authentication)")
        return BotFrameworkAdapterSettings(app_id="", app_password="")
    
    # LOCAL WITH CREDENTIALS: For Dev Tunnel + Teams testing
    # SingleTenant bots require the tenant ID for authentication
    from config import MICROSOFT_TENANT_ID
    logger.info(f"🔧 Teams mode with credentials (App ID: {MICROSOFT_APP_ID[:8]}..., Tenant: {MICROSOFT_TENANT_ID[:8] if MICROSOFT_TENANT_ID else 'None'}...)")
    return BotFrameworkAdapterSettings(
        app_id=MICROSOFT_APP_ID,
        app_password=MICROSOFT_APP_PASSWORD,
        channel_auth_tenant=MICROSOFT_TENANT_ID
    )

SETTINGS = create_adapter_settings()
ADAPTER = BotFrameworkAdapter(SETTINGS)

async def on_error(context: TurnContext, error: Exception):
    logger.error(f"🚨 Agent error: {error}", exc_info=True)
    try:
        await context.send_activity("Sorry, I encountered an error processing your request.")
    except Exception as send_error:
        logger.error(f"Failed to send error message: {send_error}")

ADAPTER.on_turn_error = on_error

# Create the main function app
# Use ANONYMOUS auth level for Bot Framework messages (they have their own auth)
app = func.FunctionApp(http_auth_level=func.AuthLevel.ANONYMOUS)


@app.route(route="messages", methods=["POST"])
async def bot_messages(req: func.HttpRequest) -> func.HttpResponse:
    """
    HTTP trigger for Bot Framework messages
    Endpoint: /api/messages
    """
    print("=" * 80)
    print("BOT MESSAGE ENDPOINT HIT!")
    print(f"Time: {datetime.utcnow()}")
    print(f"URL: {req.url}")
    print("=" * 80)
    
    logger.info("=== Bot message endpoint hit ===")
    logger.info(f"Request URL: {req.url}")
    logger.info(f"Request headers: {dict(req.headers)}")
    
    try:
        body = req.get_json()
        logger.info(f"Request body: {json.dumps(body, indent=2)}")
        auth_header = req.headers.get('Authorization', '')
        logger.info(f"Authorization header present: {bool(auth_header)}")
        logger.info(f"Auth header (first 50 chars): {auth_header[:50] if auth_header else 'NONE'}")
        
        logger.info(f"MICROSOFT_APP_ID: {MICROSOFT_APP_ID}")
        logger.info(f"MICROSOFT_APP_PASSWORD exists: {bool(MICROSOFT_APP_PASSWORD)}")
        
        # Create Activity object from JSON
        activity = Activity().deserialize(body)
        
        # Process bot activity
        logger.info("About to call ADAPTER.process_activity...")
        await ADAPTER.process_activity(activity, auth_header, transcript_bot.on_turn)
        
        logger.info("Bot message processed successfully")
        print("BOT MESSAGE PROCESSED SUCCESSFULLY")
        return func.HttpResponse(status_code=200)
    except ValueError as e:
        logger.error(f"Invalid JSON in request: {e}")
        print(f"ERROR: Invalid JSON - {e}")
        return func.HttpResponse("Invalid request body", status_code=400)
    except Exception as e:
        logger.error(f"Error processing bot message: {e}", exc_info=True)
        print(f"ERROR: {e}")
        print("=" * 80)
        return func.HttpResponse("Internal server error", status_code=500)


@app.route(route="notifications", methods=["GET", "POST"])
async def webhook_notifications(req: func.HttpRequest) -> func.HttpResponse:
    """
    HTTP trigger for Graph API webhook notifications
    Endpoint: /api/notifications
    Handles transcript creation notifications from Microsoft Graph
    """
    logger.info(f"Notification received: {req.method}")
    
    # Handle validation token (initial subscription setup)
    validation_token = req.params.get('validationToken')
    if validation_token:
        logger.info("Returning validation token for subscription")
        return func.HttpResponse(validation_token, status_code=200, mimetype="text/plain")
    
    # Handle POST notification
    if req.method == 'POST':
        try:
            data = req.get_json()
            
            # Validate client state
            if data.get('value'):
                for notification in data['value']:
                    client_state = notification.get('clientState')
                    if client_state != CLIENT_STATE_SECRET:
                        logger.warning(f"Invalid client state: {client_state}")
                        return func.HttpResponse(
                            json.dumps({'error': 'InvalidClientState'}),
                            status_code=401,
                            mimetype="application/json"
                        )
                    
                    # Process transcript notification
                    await process_transcript_notification(notification)
            
            return func.HttpResponse(
                json.dumps({'status': 'accepted'}),
                status_code=202,
                mimetype="application/json"
            )
        except ValueError:
            logger.error("Invalid JSON in notification")
            return func.HttpResponse("Invalid request body", status_code=400)
        except Exception as e:
            logger.error(f"Error processing notification: {e}", exc_info=True)
            return func.HttpResponse(
                json.dumps({'error': str(e)}),
                status_code=500,
                mimetype="application/json"
            )
    
    return func.HttpResponse("Method not allowed", status_code=405)


@app.route(route="cardactions", methods=["POST"])
async def card_actions(req: func.HttpRequest) -> func.HttpResponse:
    """
    HTTP trigger for Adaptive Card action submissions
    Endpoint: /api/cardactions
    Handles approve, reject, edit, and save actions
    """
    logger.info("Card action received")
    
    try:
        data = req.get_json()
        action_data = data.get('data', {})
        action_type = action_data.get('action')
        value_data = data.get('value', {})
        user_name = data.get('from', {}).get('name', 'Unknown User')
        meeting_id = action_data.get('meeting_id')
        
        logger.info(f"Processing action: {action_type} by {user_name} for meeting {meeting_id}")
        
        response_card = None
        result = {'success': False}
        
        if action_type == 'approve':
            result = approval_handler.handle_approval(meeting_id, user_name)
            response_card = AdaptiveCardTemplates.approved_card(
                action_data.get('meeting_subject', 'Meeting')
            )
        elif action_type == 'reject':
            result = approval_handler.handle_rejection(meeting_id, user_name)
            response_card = AdaptiveCardTemplates.rejected_card()
        elif action_type == 'edit':
            response_card = approval_handler.handle_edit_request(meeting_id)
            result = {'success': True}
        elif action_type == 'saveEdits':
            edited_data = {
                'summary': value_data.get('summary'),
                'sentiment': value_data.get('sentiment'),
                'topics': value_data.get('topics')
            }
            result = approval_handler.handle_save_edits(meeting_id, edited_data, user_name)
            response_card = AdaptiveCardTemplates.approved_card(
                action_data.get('meeting_subject', 'Meeting')
            )
        else:
            logger.warning(f"Unknown action type: {action_type}")
            return func.HttpResponse(
                json.dumps({'error': 'Unknown action'}),
                status_code=400,
                mimetype="application/json"
            )
        
        if not result.get('success'):
            logger.error(f"Action failed: {result.get('message', 'Unknown error')}")
        
        response = {
            'statusCode': 200,
            'type': 'application/vnd.microsoft.card.adaptive',
            'value': response_card
        }
        
        return func.HttpResponse(
            json.dumps(response),
            status_code=200,
            mimetype="application/json"
        )
    except ValueError:
        logger.error("Invalid JSON in card action")
        return func.HttpResponse("Invalid request body", status_code=400)
    except Exception as e:
        logger.error(f"Error processing card action: {e}", exc_info=True)
        return func.HttpResponse(
            json.dumps({'error': str(e)}),
            status_code=500,
            mimetype="application/json"
        )


@app.route(route="health", methods=["GET"])
def health_check(req: func.HttpRequest) -> func.HttpResponse:
    """
    HTTP trigger for health check
    Endpoint: /api/health
    """
    try:
        pending_count = approval_handler.get_pending_count()
        pending_details = approval_handler.get_pending_approvals()
        
        health_data = {
            'status': 'healthy',
            'service': 'teams-transcript-bot',
            'pending_approvals': pending_count,
            'approvals': pending_details
        }
        
        return func.HttpResponse(
            json.dumps(health_data, indent=2),
            status_code=200,
            mimetype="application/json"
        )
    except Exception as e:
        logger.error(f"Health check failed: {e}", exc_info=True)
        return func.HttpResponse(
            json.dumps({'status': 'unhealthy', 'error': str(e)}),
            status_code=500,
            mimetype="application/json"
        )


@app.route(route="", methods=["GET"])
def home(req: func.HttpRequest) -> func.HttpResponse:
    """
    HTTP trigger for root endpoint
    Endpoint: /
    """
    return func.HttpResponse(
        "Teams Transcript Bot - Azure Function App Running",
        status_code=200,
        mimetype="text/plain"
    )


@app.route(route="test", methods=["GET", "POST"])
def test_endpoint(req: func.HttpRequest) -> func.HttpResponse:
    """
    Test endpoint to verify logging and connectivity
    """
    logger.info("=" * 80)
    logger.info("TEST ENDPOINT HIT!")
    logger.info(f"Method: {req.method}")
    logger.info(f"URL: {req.url}")
    logger.info(f"Headers: {dict(req.headers)}")
    if req.method == "POST":
        try:
            body = req.get_body().decode('utf-8')
            logger.info(f"Body: {body}")
        except:
            logger.info("Could not decode body")
    logger.info("=" * 80)
    
    return func.HttpResponse(
        json.dumps({"status": "test endpoint working", "timestamp": "now"}),
        status_code=200,
        mimetype="application/json"
    )
