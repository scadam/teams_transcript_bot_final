"""
Webhook processing module for transcript notifications and adaptive card interactions
Updated for Azure Functions and RSC permissions
"""
import logging
import re
import aiohttp
from graph_client import graph_client
from openai_processor import transcript_processor
from salesforce_client import salesforce_client
from approval_handler import approval_handler
from adaptive_card_templates import AdaptiveCardTemplates
from config import CLIENT_STATE_SECRET, ENABLE_TRANSCRIPT_SUBSCRIPTION, MICROSOFT_APP_ID
from storage import MeetingConversationStore, ConversationReferenceStore
from chat_memory import chat_memory

logger = logging.getLogger(__name__)
meeting_conversation_store = MeetingConversationStore()
conversation_reference_store = ConversationReferenceStore()


def _strip_html(html_text: str) -> str:
    if not html_text:
        return ""
    text = re.sub(r"<[^>]+>", " ", html_text)
    return re.sub(r"\s+", " ", text).strip()


async def _build_chat_context(chat_id: str, max_messages: int = 500) -> str:
    if not chat_id:
        return ""
    messages = await graph_client.get_chat_messages(chat_id, max_messages=max_messages)
    if not messages:
        return ""
    messages = list(reversed(messages))
    lines = []
    for msg in messages:
        body = (msg.get("body") or {}).get("content", "")
        text = _strip_html(body)
        if not text:
            continue
        from_obj = msg.get("from") or {}
        if from_obj.get("application"):
            continue
        from_user = from_obj.get("user") or {}
        sender_name = from_user.get("displayName") or "Unknown"
        created = msg.get("createdDateTime") or ""
        lines.append(f"[{created}] {sender_name}: {text}")
    return "\n".join(lines)


async def _send_to_meeting_chat(chat_id: str, activity):
    try:
        ref_dict = meeting_conversation_store.get(chat_id)
        if not ref_dict:
            logger.warning("⚠️ No meeting chat conversation reference found")
            return False
        from botbuilder.schema import ConversationReference, Activity
        from function_app import ADAPTER
        ref = ConversationReference().deserialize(ref_dict)
        if isinstance(activity, dict):
            activity = Activity().deserialize(activity)
        async def _send(new_context):
            await new_context.send_activity(activity)
        await ADAPTER.continue_conversation(ref, _send, MICROSOFT_APP_ID)
        return True
    except Exception as e:
        logger.error(f"✗ Failed to send message to meeting chat: {e}")
        return False


async def process_transcript_notification(notification):
    """
    Process incoming transcript notification from Microsoft Graph.
    With RSC permissions, the bot receives notifications for meetings where it's a participant.
    """
    try:
        if not ENABLE_TRANSCRIPT_SUBSCRIPTION:
            logger.info("ℹ️ Transcript webhook disabled; ignoring notification.")
            return
        logger.info("🔔 Processing transcript notification")
        resource = notification.get('resource', '')
        
        # Parse resource URL to extract meeting/chat and transcript IDs
        # Formats:
        #  - chats/{chat-id}/messages/{message-id}
        #  - chats('{chat-id}')/messages('{message-id}')
        #  - communications/onlineMeetings/{meeting-id}/transcripts/{transcript-id}
        chat_id = None
        transcript_id = None
        meeting_id = None

        if "chats(" in resource:
            match = re.search(r"chats\('([^']+)'\)/messages\('([^']+)'\)", resource)
            if match:
                chat_id = match.group(1)
                transcript_id = match.group(2)
        elif resource.startswith("chats/"):
            parts = resource.split('/')
            if len(parts) >= 4:
                chat_id = parts[1]
                transcript_id = parts[3]
        elif resource.startswith("communications/"):
            parts = resource.split('/')
            if len(parts) >= 5:
                meeting_id = parts[2]
                transcript_id = parts[4]
                chat_id = await graph_client.get_meeting_chat_id(meeting_id)

        if chat_id and transcript_id:
            logger.info(f"📋 Chat-based resource: chat={chat_id}, transcript={transcript_id}")
        elif transcript_id:
            logger.info(f"📋 Meeting-based resource: transcript={transcript_id}, chat={chat_id}")
        else:
            logger.error(f"✗ Invalid resource format: {resource}")
            return
        
        if not chat_id or not transcript_id:
            logger.error("✗ Missing required IDs (chat_id or transcript_id)")
            return
        
        # Fetch transcript content (original behavior)
        logger.info("⏳ Fetching transcript content...")
        transcript_content = await graph_client.get_transcript_content(chat_id, transcript_id, meeting_id=meeting_id)

        if not transcript_content:
            logger.error("✗ Failed to fetch transcript content")
            return

        content_lower = transcript_content.lower()
        if len(transcript_content) < 200 and "<uriobject" not in content_lower and "transcript" not in content_lower and "callrecording" not in content_lower:
            logger.info("ℹ️ Notification is not a transcript message; ignoring.")
            return
        
        logger.info(f"✓ Transcript fetched ({len(transcript_content)} chars)")

        # Append meeting chat context (recent + full)
        meeting_key = meeting_id or chat_id
        recent_chat = chat_memory.get_context(meeting_key)
        if recent_chat:
            transcript_content = (
                f"{transcript_content}\n\n"
                "MEETING CHAT MESSAGES (recent):\n"
                f"{recent_chat}"
            )
            logger.info("🧩 Added recent meeting chat context to transcript analysis")

        full_chat = await _build_chat_context(chat_id)
        if full_chat:
            transcript_content = (
                f"{transcript_content}\n\n"
                "MEETING CHAT MESSAGES (full):\n"
                f"{full_chat}"
            )
            logger.info("🧩 Added full meeting chat context to transcript analysis")
        
        # Let meeting chat know we are processing the transcript
        await _send_to_meeting_chat(
            chat_id,
            "📜 Transcript received. Processing with AI…"
        )

        # Find associated Salesforce Event
        logger.info("🔍 Searching for Salesforce Event...")
        # Use chat_id as meeting identifier for Salesforce lookup
        sf_event = salesforce_client.find_event_by_meeting_url(chat_id)
        
        if not sf_event:
            logger.warning("⚠️ No Salesforce Event found for this meeting")
            return
        
        logger.info(f"✓ Found Salesforce Event: {sf_event['Id']} - {sf_event.get('Subject', 'Untitled')}")
        
        # Get Salesforce context for better analysis
        sf_context = salesforce_client.get_salesforce_context(sf_event)
        
        # Analyze transcript with AI
        logger.info("🤖 Analyzing transcript with Azure OpenAI...")
        analysis = transcript_processor.analyze_transcript(transcript_content, sf_context)
        logger.info("✓ Analysis complete")
        
        # Prepare and send approval card
        meeting_subject = sf_event.get('Subject', 'Meeting')
        approval_card = AdaptiveCardTemplates.transcript_approval_card(analysis, meeting_subject)
        
        # Add meeting metadata to card actions
        for action in approval_card.get('actions', []):
            if 'data' in action:
                action['data']['meeting_id'] = chat_id
                action['data']['meeting_subject'] = meeting_subject
        
        sent = False
        if meeting_id:
            organizer_id = await graph_client.get_meeting_organizer_id(meeting_id)
            if organizer_id:
                ref_dict = conversation_reference_store.get(organizer_id)
                if ref_dict:
                    try:
                        from botbuilder.schema import ConversationReference, Activity
                        from function_app import ADAPTER
                        organizer_ref = ConversationReference().deserialize(ref_dict)
                        approval_activity = Activity(
                            type="message",
                            attachments=[{
                                "contentType": "application/vnd.microsoft.card.adaptive",
                                "content": approval_card
                            }]
                        )
                        async def _send(new_context):
                            await new_context.send_activity(approval_activity)
                        await ADAPTER.continue_conversation(organizer_ref, _send, MICROSOFT_APP_ID)
                        sent = True
                        logger.info("✓ Approval card sent to organizer 1:1 chat")
                    except Exception as e:
                        logger.error(f"✗ Failed to send approval to organizer 1:1: {e}")

        if not sent:
            logger.info("📤 Sending approval card to meeting chat...")
            sent = await _send_to_meeting_chat(chat_id, {
                "type": "message",
                "attachments": [
                    {
                        "contentType": "application/vnd.microsoft.card.adaptive",
                        "content": approval_card
                    }
                ]
            })

        if sent:
            approval_handler.create_approval_request(
                chat_id,
                analysis,
                sf_event['Id'],
                chat_id,
                meeting_subject,
                join_url=sf_event.get('Location') or sf_event.get('Description')
            )
        else:
            logger.error("✗ Failed to send approval card")
            
    except Exception as e:
        logger.error(f"✗ Error in transcript notification processing: {e}", exc_info=True)


async def send_adaptive_card_to_chat(chat_id, card):
    """
    Send an Adaptive Card to a chat using Microsoft Graph API.
    Uses RSC permission: ChatMessage.Send.Chat
    """
    try:
        attachments = [
            {
                "id": "adaptiveCard",
                "contentType": "application/vnd.microsoft.card.adaptive",
                "content": card
            }
        ]
        
        message_id = await graph_client.send_message_to_chat(
            chat_id, 
            "<attachment id='adaptiveCard'></attachment>",
            attachments
        )
        
        return message_id
    except Exception as e:
        logger.error(f"✗ Error sending adaptive card: {e}", exc_info=True)
        return None
