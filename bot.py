"""
Teams Transcript Bot - Bot handler with RSC support
Configured as a Microsoft 365 Agent for meeting transcription
"""
import logging
import re
import json
import asyncio

from botbuilder.core import ActivityHandler, TurnContext
from botbuilder.schema import ChannelAccount, Activity, CardAction, Attachment
from botbuilder.core.teams import TeamsInfo
from graph_client import graph_client
from adaptive_card_templates import AdaptiveCardTemplates
from chat_memory import chat_memory
from config import AI_PROVIDER, TRANSCRIPT_POLL_ATTEMPTS, TRANSCRIPT_POLL_DELAY_SECONDS
from copilot_chat_processor import CopilotChatProcessor

logger = logging.getLogger(__name__)


class TranscriptBot(ActivityHandler):
    """
    Teams bot that acts as a meeting participant (agent) to capture transcripts.
    Uses RSC (Resource-Specific Consent) permissions for targeted access.
    
    When added to a meeting, the bot subscribes to transcript notifications
    and processes them with user approval before syncing to Salesforce.
    """

    @staticmethod
    def _reconstruct_conversation_reference(data):
        # Robustly rebuild nested objects for ConversationReference
        if not data:
            return None
        from botbuilder.schema import ConversationReference, ConversationAccount, ChannelAccount
        import json

        # Fix: If data is a string, parse it
        if isinstance(data, str):
            try:
                data = json.loads(data)
            except Exception:
                return None
        for key in ["conversation", "user", "bot"]:
            value = data.get(key)
            if isinstance(value, str):
                try:
                    value = json.loads(value)
                except Exception:
                    pass
            if isinstance(value, dict):
                if key == "conversation":
                    data[key] = ConversationAccount(**value)
                else:
                    data[key] = ChannelAccount(**value)
        return ConversationReference(**data)
    def __init__(self):
        super().__init__()
        self.subscriptions = {}
        self.active_meetings = {}  # Track active meetings
        from storage import ConversationReferenceStore, MeetingConversationStore
        self.conversation_reference_store = ConversationReferenceStore()
        self.meeting_conversation_store = MeetingConversationStore()
        logger.info("✓ Transcript Bot initialized as Microsoft 365 Agent")
    
    async def on_event_activity(self, turn_context: TurnContext):
        """
        Handle Teams meeting events (meetingStart, meetingEnd).
        """
        event_name = turn_context.activity.name
        value = turn_context.activity.value or {}
        
        logger.info(f"📅 Event received: {event_name}")
        logger.info(f"   Event value: {json.dumps(value, indent=2) if value else 'None'}")
        
        meeting_id = turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None
        conversation_id = turn_context.activity.conversation.id
        
        if event_name == "application/vnd.microsoft.meetingStart":
            meeting_title = value.get("Title", "Meeting")
            logger.info(f"🎬 Meeting started: {meeting_title}")

            start_time = (
                value.get("StartTime") or value.get("startTime") or
                value.get("StartDateTime") or value.get("startDateTime")
            )
            
            # Track the active meeting
            self.active_meetings[meeting_id or conversation_id] = {
                "title": meeting_title,
                "join_url": value.get("JoinUrl"),
                "start_time": start_time,
                "conversation_id": conversation_id
            }
            
            await turn_context.send_activity(
                f"🎬 **Meeting Started**: {meeting_title}\n\n"
                "I'm listening for transcripts. When the meeting ends, "
                "I'll analyze the transcript and ask for your approval before saving to Salesforce."
            )

            # Save meeting chat conversation reference for proactive messages
            try:
                chat_ref = turn_context.activity.get_conversation_reference()
                self.meeting_conversation_store.save(turn_context.activity.conversation.id, chat_ref)
                logger.info("✓ Saved meeting chat conversation reference (meetingStart)")
            except Exception:
                pass

            # Create transcript subscription on meeting start (original behavior)
            from config import ENABLE_TRANSCRIPT_SUBSCRIPTION
            if ENABLE_TRANSCRIPT_SUBSCRIPTION and meeting_id:
                if meeting_id in self.subscriptions:
                    logger.info("ℹ️ Transcript subscription already tracked for this meeting; skipping create")
                    return
                endpoint_ready = await graph_client.is_notification_endpoint_ready()
                if not endpoint_ready:
                    logger.warning("⚠️ Notification endpoint check failed; attempting subscription anyway")
                try:
                    subscription_id = await graph_client.create_transcript_subscription(meeting_id)
                    if subscription_id:
                        self.subscriptions[meeting_id] = subscription_id
                        if subscription_id == "existing":
                            logger.info("✓ Subscription already exists (meetingStart)")
                        else:
                            logger.info(f"✓ Subscription created (meetingStart): {subscription_id}")
                    else:
                        logger.error("✗ Failed to create transcript subscription on meetingStart")
                except Exception as e:
                    logger.error(f"✗ Error creating subscription on meetingStart: {e}")
            
        elif event_name == "application/vnd.microsoft.meetingEnd":
            meeting_title = value.get("Title", "Meeting")
            logger.info(f"🏁 Meeting ended: {meeting_title}")

            # Capture end time for matching Salesforce events
            end_time = (
                value.get("EndTime") or value.get("endTime") or
                value.get("EndDateTime") or value.get("endDateTime")
            )
            if meeting_id and meeting_id in self.active_meetings:
                self.active_meetings[meeting_id]["end_time"] = end_time
            elif conversation_id in self.active_meetings:
                self.active_meetings[conversation_id]["end_time"] = end_time
            
            # Keep meeting metadata for transcript processing; cleanup happens after analysis
            
            await turn_context.send_activity(
                f"🏁 **Meeting Ended**: {meeting_title}\n\n"
                "Processing transcript... Please wait."
            )

            # Fallback: poll for transcript if webhook delivery is delayed
            graph_meeting_id = None
            if meeting_id:
                try:
                    meeting_info = await TeamsInfo.get_meeting_info(turn_context, meeting_id)
                    if meeting_info and meeting_info.details:
                        details = meeting_info.details
                        if hasattr(details, "get"):
                            graph_meeting_id = details.get("msGraphResourceId") or details.get("ms_graph_resource_id")
                        else:
                            graph_meeting_id = getattr(details, "msGraphResourceId", None) or getattr(details, "ms_graph_resource_id", None)
                except Exception as e:
                    logger.warning(f"   ⚠ Could not resolve Graph meeting id for polling: {e}")

            poll_id = graph_meeting_id or meeting_id
            if poll_id:
                asyncio.create_task(self._poll_and_process_transcript(poll_id, meeting_title=meeting_title))
        
        return await super().on_event_activity(turn_context)

    async def _poll_and_process_transcript(self, meeting_id: str, attempts: int = None, delay_seconds: int = None, meeting_title: str = None):
        """
        Fallback polling for transcripts when webhook delivery is delayed.
        """
        if attempts is None:
            attempts = TRANSCRIPT_POLL_ATTEMPTS
        if delay_seconds is None:
            delay_seconds = TRANSCRIPT_POLL_DELAY_SECONDS
        logger.info(f"⏳ Polling for transcript ({attempts}x every {delay_seconds}s){' for ' + meeting_title if meeting_title else ''}")
        try:
            from webhook import process_transcript_notification
        except Exception as e:
            logger.error(f"✗ Could not import webhook processor: {e}")
            return

        for attempt in range(1, attempts + 1):
            transcript_id = await graph_client.get_latest_transcript_id(meeting_id)
            if transcript_id:
                logger.info(f"✓ Found transcript on attempt {attempt}: {transcript_id}")
                notification = {
                    "resource": f"communications/onlineMeetings/{meeting_id}/transcripts/{transcript_id}"
                }
                await process_transcript_notification(notification)
                return
            await asyncio.sleep(delay_seconds)

        logger.warning(f"⚠️ No transcript found after polling ({attempts} attempts over ~{attempts * delay_seconds}s)")
    
    async def on_invoke_activity(self, turn_context: TurnContext):
        """
        Handle Adaptive Card action invokes (approve, reject, edit).
        """
        activity = turn_context.activity
        
        # Check if this is an adaptive card action
        if activity.name == "adaptiveCard/action":
            value = activity.value or {}
            action_data = value.get("action", {}).get("data", {})
            action = action_data.get("action")
            
            logger.info(f"🎯 Adaptive Card action received: {action}")
            logger.info(f"   Action data: {json.dumps(action_data)}")
            
            if action == "approve":
                return await self._handle_approve_action(turn_context, action_data)
            elif action == "reject":
                return await self._handle_reject_action(turn_context, action_data)
            elif action == "edit":
                return await self._handle_edit_action(turn_context, action_data)
            elif action == "saveEdits":
                input_data = value.get("data", {})
                return await self._handle_save_edits_action(turn_context, action_data, input_data)
            elif action == "cancel":
                # Restore the approval card
                from approval_handler import approval_handler
                conversation_id = turn_context.activity.conversation.id
                meeting_id = action_data.get("meeting_id") or action_data.get("meetingId") or (turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None)
                approval_key = meeting_id or conversation_id
                approval = approval_handler.store.get(approval_key)
                if approval:
                    approval_card = AdaptiveCardTemplates.transcript_approval_card(approval['analysis_results'], approval.get('meeting_subject', 'Meeting'), meeting_id=approval_key)
                    await self._try_update_card(turn_context, approval_card)
                    from botbuilder.schema import InvokeResponse
                    return InvokeResponse(status=200, body={"statusCode": 200, "type": "application/vnd.microsoft.card.adaptive", "value": approval_card})
                from botbuilder.schema import InvokeResponse
                return InvokeResponse(status=200, body={"statusCode": 200, "type": "message", "value": "Cancelled"})
            else:
                logger.warning(f"   Unknown action: {action}")
        
        # Fall back to parent handler
        return await super().on_invoke_activity(turn_context)
    
    async def _handle_approve_action(self, turn_context: TurnContext, action_data: dict):
        """Handle the approve action from the adaptive card."""
        from botbuilder.schema import InvokeResponse
        from approval_handler import approval_handler
        from salesforce_client import salesforce_client
        
        logger.info("✅ Processing approval...")
        
        conversation_id = turn_context.activity.conversation.id
        meeting_id = action_data.get("meeting_id") or action_data.get("meetingId") or (turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None)
        
        # Get the pending approval for this meeting
        approval_key = meeting_id or conversation_id
        approval = approval_handler.get_approval(approval_key)
        
        if not approval:
            logger.warning(f"   No pending approval found for: {approval_key}")
            await turn_context.send_activity("⚠️ No pending approval found for this meeting.")
            return InvokeResponse(status=200, body={"statusCode": 200, "type": "message", "value": "No approval found"})
        
        # Get the analysis results
        analysis = approval.get("analysis_results", {})
        meeting_subject = approval.get("meeting_subject", "Meeting")
        
        try:
            # Create/update Salesforce event with the analysis
            logger.info(f"   Syncing to Salesforce: {meeting_subject}")

            join_url = approval.get("join_url")
            meeting_start_time = approval.get("meeting_start_time")
            meeting_end_time = approval.get("meeting_end_time")

            # Prefer existing Salesforce event if available
            existing_event_id = approval.get("salesforce_event_id")
            if not existing_event_id:
                existing_event = salesforce_client.find_event_for_meeting(
                    join_url=join_url,
                    subject=meeting_subject,
                    start_time=meeting_start_time
                )
                existing_event_id = existing_event.get("Id") if existing_event else None

            if existing_event_id:
                success = salesforce_client.update_event_with_analysis(existing_event_id, analysis)
                if success:
                    approval_handler.mark_approved(approval_key, existing_event_id)
                    approval_handler.store.delete(approval_key)
                    response_card = AdaptiveCardTemplates.approved_card(meeting_subject)
                else:
                    response_card = AdaptiveCardTemplates.approved_card(meeting_subject)
            else:
                analysis_payload = analysis if isinstance(analysis, dict) else {}
                event_data = {
                    "Subject": f"Teams Meeting: {meeting_subject}",
                    "Description": json.dumps(analysis_payload, indent=2, ensure_ascii=False),
                    "StartDateTime": meeting_start_time or approval.get("created_at", "2026-01-21T12:00:00Z"),
                    "EndDateTime": meeting_end_time or meeting_start_time or approval.get("created_at", "2026-01-21T13:00:00Z")
                }
                if join_url:
                    event_data["Location"] = join_url

                result = await salesforce_client.create_event(event_data)

                if result:
                    approval_handler.mark_approved(approval_key, result.get("id"))
                    approval_handler.store.delete(approval_key)
                    response_card = AdaptiveCardTemplates.approved_card(meeting_subject)
                else:
                    response_card = AdaptiveCardTemplates.approved_card(meeting_subject)
        except Exception as e:
            logger.error(f"   Salesforce sync error: {e}")
            response_card = AdaptiveCardTemplates.approved_card(meeting_subject)

        # Replace the adaptive card for everyone when possible
        await self._try_update_card(turn_context, response_card)
        return InvokeResponse(status=200, body={"statusCode": 200, "type": "application/vnd.microsoft.card.adaptive", "value": response_card})
    
    async def _handle_reject_action(self, turn_context: TurnContext, action_data: dict):
        """Handle the reject action from the adaptive card."""
        from botbuilder.schema import InvokeResponse
        from approval_handler import approval_handler
        
        logger.info("❌ Processing rejection...")
        
        conversation_id = turn_context.activity.conversation.id
        meeting_id = action_data.get("meeting_id") or action_data.get("meetingId") or (turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None)
        
        approval_key = meeting_id or conversation_id
        approval_handler.mark_rejected(approval_key)
        
        response_card = AdaptiveCardTemplates.rejected_card()
        await self._try_update_card(turn_context, response_card)
        return InvokeResponse(status=200, body={"statusCode": 200, "type": "application/vnd.microsoft.card.adaptive", "value": response_card})
    
    async def _handle_edit_action(self, turn_context: TurnContext, action_data: dict):
        """Handle the edit action from the adaptive card."""
        from botbuilder.schema import InvokeResponse
        
        logger.info("✏️ Edit requested...")
        
        from approval_handler import approval_handler

        conversation_id = turn_context.activity.conversation.id
        meeting_id = action_data.get("meeting_id") or action_data.get("meetingId") or (turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None)
        approval_key = meeting_id or conversation_id
        edit_card = approval_handler.handle_edit_request(approval_key)
        if edit_card:
            await self._try_update_card(turn_context, edit_card)
            return InvokeResponse(status=200, body={"statusCode": 200, "type": "application/vnd.microsoft.card.adaptive", "value": edit_card})
        # If cancel, restore the approval card
        approval = approval_handler.store.get(approval_key)
        if approval:
            approval_card = AdaptiveCardTemplates.transcript_approval_card(approval['analysis_results'], approval.get('meeting_subject', 'Meeting'), meeting_id=approval_key)
            await self._try_update_card(turn_context, approval_card)
            return InvokeResponse(status=200, body={"statusCode": 200, "type": "application/vnd.microsoft.card.adaptive", "value": approval_card})
        return InvokeResponse(status=200, body={"statusCode": 200, "type": "message", "value": "Edit"})

    async def _handle_save_edits_action(self, turn_context: TurnContext, action_data: dict, input_data: dict):
        """Handle save edits from the adaptive card."""
        from botbuilder.schema import InvokeResponse
        from approval_handler import approval_handler

        conversation_id = turn_context.activity.conversation.id
        meeting_id = action_data.get("meeting_id") or action_data.get("meetingId") or (turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None)
        approval_key = meeting_id or conversation_id

        edited_data = {
            "summary": input_data.get("summary"),
            "sentiment": input_data.get("sentiment"),
            "positive_percentage": input_data.get("positive_percentage"),
            "neutral_percentage": input_data.get("neutral_percentage"),
            "negative_percentage": input_data.get("negative_percentage"),
            "positive_summary": input_data.get("positive_summary"),
            "neutral_summary": input_data.get("neutral_summary"),
            "negative_summary": input_data.get("negative_summary"),
            "next_action": input_data.get("next_action")
        }

        user = turn_context.activity.from_property
        user_name = user.name if user and getattr(user, "name", None) else "Unknown User"
        approval_handler.handle_save_edits(approval_key, edited_data, user_name)
        # After save, show the approval card again with updated data
        approval = approval_handler.store.get(approval_key)
        if approval:
            approval_card = AdaptiveCardTemplates.transcript_approval_card(approval['analysis_results'], approval.get('meeting_subject', 'Meeting'), meeting_id=approval_key)
        else:
            approval_card = AdaptiveCardTemplates.transcript_approval_card({"meeting_insight": edited_data}, action_data.get("meeting_subject", "Meeting"), meeting_id=approval_key)
        await self._try_update_card(turn_context, approval_card)
        return InvokeResponse(status=200, body={"statusCode": 200, "type": "application/vnd.microsoft.card.adaptive", "value": approval_card})
    
    async def on_members_added_activity(
        self, 
        members_added: list[ChannelAccount], 
        turn_context: TurnContext
    ):
        """
        Handle bot being added to a chat or meeting.
        When the bot is added as a meeting participant, it subscribes to transcripts.
        """
        for member in members_added:
            # Check if the added member is the bot itself
            if member.id != turn_context.activity.recipient.id:
                continue
            
            logger.info(f"✓ Bot added to conversation: {turn_context.activity.conversation.id}")
            logger.info(f"   Conversation type: {turn_context.activity.conversation.conversation_type}")
            
            # Send welcome message
            await turn_context.send_activity(
                "👋 Hello! I'm your meeting transcript assistant. "
                "I'll automatically analyze meeting transcripts and request approval "
                "before saving to Salesforce. No auto-save - you're in control!"
            )
            
            # Check if this is a meeting chat (groupChat indicates meeting)
            conversation_type = turn_context.activity.conversation.conversation_type
            if conversation_type in ["groupChat", "channel"]:
                # Save meeting chat conversation reference for proactive messages
                try:
                    chat_ref = turn_context.activity.get_conversation_reference()
                    self.meeting_conversation_store.save(turn_context.activity.conversation.id, chat_ref)
                    logger.info("✓ Saved meeting chat conversation reference")
                except Exception:
                    pass
            else:
                logger.info(f"   Not a meeting chat, skipping subscription")
    
    async def on_message_activity(self, turn_context: TurnContext):
        """
        Handle incoming messages to the bot.
        Detects transcript data and triggers approval flow.
        """
        # Save 1:1 conversation reference for proactive messaging
        conversation_type = turn_context.activity.conversation.conversation_type
        if conversation_type == "personal":
            # Save reference using AAD object id as key
            aad_object_id = None
            if hasattr(turn_context.activity.from_property, "aad_object_id"):
                aad_object_id = getattr(turn_context.activity.from_property, "aad_object_id", None)
            if aad_object_id:
                ref = turn_context.activity.get_conversation_reference()
                self.conversation_reference_store.save(aad_object_id, ref)
                logger.info(f"✓ Saved 1:1 conversation reference for user: {aad_object_id}")
        raw_text = turn_context.activity.text or ""
        text = self._normalize_message_text(raw_text)
        conversation_type = (turn_context.activity.conversation.conversation_type or "").lower()
        is_group = conversation_type in ["groupchat", "channel"]
        is_personal = conversation_type == "personal"
        is_mentioned = self._is_bot_mentioned(turn_context)
        channel_data = turn_context.activity.channel_data or {}
        is_meeting_chat = is_group and (channel_data.get("meeting") or channel_data.get("meetingInfo"))

        # Ignore messages sent by the bot itself
        sender = turn_context.activity.from_property
        recipient = turn_context.activity.recipient
        if sender and recipient and sender.id == recipient.id:
            return
        
        logger.info(f"📨 Message received: {text[:100]}...")
        
        # Check if this is a transcript/recording message (URIObject format)
        if "<uriobject" in text and ("callrecording" in text or "transcript" in text):
            await self._handle_transcript_message(turn_context, raw_text)
            return
        
        # Check for JSON meeting data (transcript metadata)
        if text.startswith("{") and ("storageid" in text or "callid" in text):
            logger.info("📋 Received meeting metadata JSON")
            # This is metadata about the call, not the transcript itself
            return

        # Record normal meeting chat messages for context (do not respond in group chats)
        if is_group and raw_text:
            self._record_chat_message(turn_context, raw_text)
            if not is_mentioned:
                return
        
        # Regular message handling
        if "status" in text:
            if is_group and not is_mentioned and not is_meeting_chat:
                return
            from approval_handler import approval_handler
            pending_count = approval_handler.get_pending_count()
            active_subs = len(self.subscriptions)
            
            status_message = (
                f"📊 **Bot Status**\n\n"
                f"🔔 Active transcript subscriptions: {active_subs}\n"
                f"⏳ Pending approvals: {pending_count}\n"
                f"🤖 Bot identity: Microsoft 365 Agent\n"
                f"🔐 Permissions: RSC (Resource-Specific Consent)"
            )
            await turn_context.send_activity(status_message)
            
        elif "help" in text:
            if is_group and not is_mentioned and not is_meeting_chat:
                return
            help_message = (
                "💡 **Transcript Bot Help**\n\n"
                "**How it works:**\n"
                "1. Add me to a Teams meeting as a participant\n"
                "2. I'll automatically capture and analyze transcripts\n"
                "3. You'll receive an Adaptive Card for approval\n"
                "4. Review, edit, or approve before saving to Salesforce\n\n"
                "**Commands:**\n"
                "• `status` - View bot status and pending approvals\n"
                "• `help` - Show this help message\n\n"
                "**Permissions:** Uses RSC for meeting-specific access only"
            )
            await turn_context.send_activity(help_message)
            
        else:
            if is_group and not is_mentioned:
                return
            await turn_context.send_activity(
                "👋 Hi! I'm your meeting transcript assistant.\n\n"
                "Add me to a Teams meeting to automatically capture and analyze transcripts. "
                "Type `help` for more information or `status` to check pending approvals."
            )
    
    async def _handle_transcript_message(self, turn_context: TurnContext, raw_text: str):
        """
        Handle transcript/recording URIObject messages.
        Extract transcript URL and trigger approval flow.
        """
        logger.info("📜 Processing transcript/recording message")
        
        # Parse the URIObject XML to extract transcript info
        transcript_info = self._parse_transcript_uriobject(raw_text)
        
        if not transcript_info:
            logger.warning("⚠ Could not parse transcript info from message")
            return
        
        # Check if this is a successful transcript (status="Success" or has transcript URL)
        if transcript_info.get("status") != "Success" and not transcript_info.get("transcript_url"):
            logger.info(f"📋 Transcript status: {transcript_info.get('status', 'unknown')} - waiting for completion")
            return
        
        # IMPORTANT: We need drive_id to fetch transcripts. Skip if we only have AMS URL without drive info.
        if transcript_info.get("transcript_source") == "ams" and not transcript_info.get("drive_id"):
            logger.info(f"📋 Received AMS-only message without drive info, waiting for OneDrive message...")
            logger.info(f"   (Teams sends multiple messages - OneDrive info comes in a later message)")
            return
        
        meeting_title = transcript_info.get("title", "Meeting")
        meeting_id = turn_context.activity.channel_data.get("meeting", {}).get("id") if turn_context.activity.channel_data else None
        conversation_id = turn_context.activity.conversation.id
        
        # Log full channel_data for debugging (helpful to see all available paths)
        channel_data = turn_context.activity.channel_data
        if channel_data:
            logger.info(f"   Channel data keys: {list(channel_data.keys())}")
            # Log full channel_data to see what's available
            logger.info(f"   Full channel data: {json.dumps(channel_data)[:500]}")
        
        # IMPORTANT: Pass the channel meeting ID for decoding to chat thread ID
        if meeting_id:
            transcript_info["channel_meeting_id"] = meeting_id
            logger.info(f"   Channel meeting ID: {meeting_id[:50]}...")
        
        # Strategy 1: Use Bot Framework TeamsInfo API to get meeting details
        # This is the most reliable way to translate Teams meetingId to Graph-compatible info
        join_url = None
        organizer_id = None
        
        if meeting_id:
            try:
                logger.info(f"   📞 Calling TeamsInfo.get_meeting_info...")
                meeting_info = await TeamsInfo.get_meeting_info(turn_context, meeting_id)
                logger.info(f"   Meeting info result: {meeting_info}")
                
                if meeting_info:
                    # meeting_info has: details, conversation, organizer
                    # NOTE: These are dict-like objects, use .get() not getattr()
                    details = meeting_info.details
                    if details:
                        # details is a dictionary-like object
                        if hasattr(details, 'get'):
                            # It's a dict
                            join_url = details.get('joinUrl') or details.get('JoinUrl') or details.get('join_url')
                            ms_graph_resource_id = details.get('msGraphResourceId') or details.get('ms_graph_resource_id')
                            start_time = (
                                details.get('startTime') or details.get('StartTime') or
                                details.get('startDateTime') or details.get('StartDateTime')
                            )
                            end_time = (
                                details.get('endTime') or details.get('EndTime') or
                                details.get('endDateTime') or details.get('EndDateTime')
                            )
                        else:
                            # It's an object with attributes
                            join_url = getattr(details, 'join_url', None) or getattr(details, 'joinUrl', None)
                            ms_graph_resource_id = getattr(details, 'ms_graph_resource_id', None) or getattr(details, 'msGraphResourceId', None)
                            start_time = getattr(details, 'startTime', None) or getattr(details, 'start_time', None)
                            end_time = getattr(details, 'endTime', None) or getattr(details, 'end_time', None)
                        
                        logger.info(f"   ✓ Extracted from meeting details:")
                        logger.info(f"     Join URL: {join_url[:80] if join_url else 'None'}...")
                        logger.info(f"     Graph Resource ID: {ms_graph_resource_id[:50] if ms_graph_resource_id else 'None'}...")
                        if start_time:
                            transcript_info["start_time"] = start_time
                        if end_time:
                            transcript_info["end_time"] = end_time
                        if meeting_id and meeting_id in self.active_meetings:
                            if start_time:
                                self.active_meetings[meeting_id]["start_time"] = start_time
                            if end_time:
                                self.active_meetings[meeting_id]["end_time"] = end_time
                        
                        if ms_graph_resource_id:
                            transcript_info["graph_meeting_id"] = ms_graph_resource_id
                    else:
                        logger.info(f"   Meeting info has no details property")
                        
                    # Get organizer info - also dict-like
                    organizer = meeting_info.organizer
                    if organizer:
                        if hasattr(organizer, 'get'):
                            organizer_id = organizer.get('aadObjectId') or organizer.get('aad_object_id')
                        else:
                            organizer_id = getattr(organizer, 'aad_object_id', None) or getattr(organizer, 'aadObjectId', None)
                        
                        if organizer_id:
                            logger.info(f"     Organizer AAD ID: {organizer_id}")
                            transcript_info["meeting_organizer_id"] = organizer_id
                else:
                    logger.info(f"   TeamsInfo.get_meeting_info returned None")
            except Exception as e:
                logger.warning(f"   ⚠ TeamsInfo.get_meeting_info failed: {type(e).__name__}: {e}")
        
        # Strategy 2: Extract from channel_data (multiple possible paths as per MS docs)
        if not join_url and channel_data:
            # Check all possible paths for joinUrl (from Copilot's example)
            meeting_data = channel_data.get("meeting", {})
            meeting_info_data = channel_data.get("meetingInfo", {})
            
            join_url = (
                meeting_data.get("joinUrl") or 
                meeting_data.get("JoinUrl") or 
                meeting_data.get("joinWebUrl") or
                meeting_data.get("JoinWebUrl") or
                meeting_info_data.get("joinUrl") or 
                meeting_info_data.get("JoinUrl") or
                meeting_info_data.get("joinWebUrl") or
                meeting_info_data.get("JoinWebUrl")
            )
            
            if join_url:
                logger.info(f"   ✓ Found join URL in channel_data: {join_url[:80]}...")
            
            # Also try to get organizer from channel_data
            if not organizer_id:
                org = meeting_data.get("organizer", {}) or meeting_info_data.get("organizer", {})
                organizer_id = org.get("aadObjectId") or org.get("id")
                if organizer_id:
                    logger.info(f"   ✓ Found organizer in channel_data: {organizer_id}")
                    transcript_info["meeting_organizer_id"] = organizer_id
        
        # Strategy 3: Get from tracked active meetings (stored at meetingStart)
        if not join_url:
            if meeting_id and meeting_id in self.active_meetings:
                join_url = self.active_meetings[meeting_id].get("join_url")
                logger.info(f"   ✓ Found join URL in active_meetings cache")
            elif conversation_id in self.active_meetings:
                join_url = self.active_meetings[conversation_id].get("join_url")
                logger.info(f"   ✓ Found join URL in active_meetings cache (by conversation)")
        
        if join_url:
            transcript_info["join_url"] = join_url
            logger.info(f"   Using join URL: {join_url[:80]}...")
        else:
            logger.warning(f"   ⚠ No join URL found from any source!")
            logger.info(f"   Active meetings tracked: {list(self.active_meetings.keys())}")
        
        logger.info(f"✅ Transcript ready for: {meeting_title}")
        logger.info(f"   Transcript URL: {transcript_info.get('transcript_url', 'N/A')[:100]}...")
        
        # Fetch and analyze the transcript
        await turn_context.send_activity(
            f"📜 **Transcript Available**: {meeting_title}\n\n"
            "Analyzing transcript with AI... Please wait."
        )
        
        try:
            # Get transcript content and analyze it
            transcript_content = await self._fetch_transcript_content(transcript_info)
            
            if transcript_content:
                logger.info(f"📝 Transcript content preview (first 500 chars):")
                logger.info(f"   {transcript_content[:500]}")

                # Append recent meeting chat context (if available)
                meeting_key = meeting_id or conversation_id
                chat_context = chat_memory.get_context(meeting_key)
                if chat_context:
                    transcript_content = (
                        f"{transcript_content}\n\n"
                        "MEETING CHAT MESSAGES (most recent):\n"
                        f"{chat_context}"
                    )
                    logger.info("🧩 Added meeting chat context to transcript analysis")

                # Append chat context from all meeting instances (same join URL)
                bot_id = turn_context.activity.recipient.id if turn_context.activity.recipient else None
                all_instance_chat = await self._fetch_all_instance_chat_context(transcript_info, bot_id=bot_id)
                if all_instance_chat:
                    transcript_content = (
                        f"{transcript_content}\n\n"
                        "MEETING CHAT MESSAGES (all instances):\n"
                        f"{all_instance_chat}"
                    )
                    logger.info("🧩 Added all-instance meeting chat context to transcript analysis")
                

                # Select AI provider (OpenAI or Copilot)
                if AI_PROVIDER == "copilot":
                    logger.info(f"🤖 Sending to Copilot Chat API for analysis...")
                    copilot_processor = CopilotChatProcessor()
                    # Acquire delegated Graph API token for Copilot API
                    from graph_client import graph_client
                    delegated_token = await graph_client.get_access_token()  # TODO: Replace with delegated flow, not client credentials
                    # TODO: Pass Salesforce and products/funds context when available
                    analysis_results = await asyncio.get_event_loop().run_in_executor(
                        None,
                        copilot_processor.analyze_transcript,
                        transcript_content,
                        None,
                        None,
                        delegated_token
                    )
                    logger.info(f"📊 Copilot analysis results: {json.dumps(analysis_results)[:500] if analysis_results else 'None'}")
                else:
                    from openai_processor import transcript_processor
                    logger.info(f"🤖 Sending to OpenAI for analysis...")
                    analysis_results = await asyncio.get_event_loop().run_in_executor(
                        None, 
                        transcript_processor.analyze_transcript, 
                        transcript_content
                    )
                    logger.info(f"📊 OpenAI analysis results: {json.dumps(analysis_results)[:500] if analysis_results else 'None'}")
                
                if analysis_results:
                    # Create approval request
                    from approval_handler import approval_handler
                    meeting_key = meeting_id or conversation_id
                    meeting_meta = self.active_meetings.get(meeting_key, {})
                    approval_handler.create_approval_request(
                        meeting_id=meeting_key,
                        analysis_results=analysis_results,
                        salesforce_event_id=None,  # Will be set when approved
                        conversation_id=conversation_id,
                        meeting_subject=meeting_title,
                        join_url=transcript_info.get("join_url") or meeting_meta.get("join_url"),
                        meeting_start_time=transcript_info.get("start_time") or meeting_meta.get("start_time"),
                        meeting_end_time=transcript_info.get("end_time") or meeting_meta.get("end_time")
                    )
                    
                    # Send approval card to organizer's 1:1 chat
                    approval_card = AdaptiveCardTemplates.transcript_approval_card(
                        analysis_results,
                        meeting_title,
                        meeting_id=meeting_key
                    )
                    attachment = Attachment(
                        content_type="application/vnd.microsoft.card.adaptive",
                        content=approval_card
                    )
                    message = Activity(
                        type="message",
                        attachments=[attachment]
                    )
                    organizer_id = transcript_info.get("meeting_organizer_id")
                    if organizer_id:
                        import traceback
                        try:
                            try:
                                # Try to get stored 1:1 conversation reference for organizer
                                organizer_ref_dict = self.conversation_reference_store.get(organizer_id)
                                async def send_in_1to1_chat(new_context):
                                    await new_context.send_activity(message)
                                if organizer_ref_dict:
                                    from function_app import ADAPTER
                                    from config import MICROSOFT_APP_ID
                                    organizer_ref = self._reconstruct_conversation_reference(organizer_ref_dict)
                                    await ADAPTER.continue_conversation(
                                        organizer_ref,
                                        send_in_1to1_chat,
                                        MICROSOFT_APP_ID
                                    )
                                    logger.info(f"✅ Approval card sent to organizer 1:1 chat for: {meeting_title}")
                                    await turn_context.send_activity(
                                        f"✅ The transcript approval request has been sent privately to the meeting organizer for review and approval."
                                    )
                                else:
                                    # Fallback: create 1:1 conversation and save reference for future use
                                    from botbuilder.schema.teams import TeamsChannelAccount
                                    organizer_account = TeamsChannelAccount(id=organizer_id)
                                    from botbuilder.schema import ConversationParameters
                                    conversation_parameters = ConversationParameters(
                                        is_group=False,
                                        bot=turn_context.activity.recipient,
                                        members=[organizer_account],
                                        tenant_id=turn_context.activity.conversation.tenant_id
                                    )
                                    conversation_reference = None
                                    async def capture_reference(new_context):
                                        nonlocal conversation_reference
                                        conversation_reference = new_context.activity.get_conversation_reference()

                                    from function_app import ADAPTER
                                    reference = turn_context.activity.get_conversation_reference()
                                    await ADAPTER.create_conversation(
                                        reference=reference,
                                        logic=capture_reference,
                                        conversation_parameters=conversation_parameters,
                                        channel_id="msteams",
                                        service_url=turn_context.activity.service_url
                                    )
                                    if conversation_reference:
                                        # Always save as dict
                                        ref_to_save = conversation_reference
                                        try:
                                            from botbuilder.schema import ConversationReference
                                            if isinstance(conversation_reference, ConversationReference):
                                                ref_to_save = conversation_reference.as_dict()
                                        except ImportError:
                                            pass
                                        if isinstance(ref_to_save, str):
                                            try:
                                                ref_to_save = json.loads(ref_to_save)
                                            except Exception:
                                                pass
                                        self.conversation_reference_store.save(organizer_id, ref_to_save)
                                        from function_app import ADAPTER
                                        from config import MICROSOFT_APP_ID
                                        organizer_ref = self._reconstruct_conversation_reference(ref_to_save)
                                        await ADAPTER.continue_conversation(
                                            organizer_ref,
                                            send_in_1to1_chat,
                                            MICROSOFT_APP_ID
                                        )
                                        logger.info(f"✅ Approval card sent to organizer 1:1 chat for: {meeting_title} (created new)")
                                        await turn_context.send_activity(
                                            f"✅ The transcript approval request has been sent privately to the meeting organizer for review and approval."
                                        )
                                    else:
                                        logger.error(f"✗ Failed to get or create conversation reference for organizer 1:1 chat.")
                                        await turn_context.send_activity(message)
                            except Exception as e_inner:
                                logger.error(f"✗ Failed to send approval card to organizer 1:1 chat: {e_inner}\n{traceback.format_exc()}")
                                await turn_context.send_activity(message)
                        except Exception as e_outer:
                            logger.error(f"✗ UNEXPECTED error in 1:1 chat approval logic: {e_outer}\n{traceback.format_exc()}")
                            await turn_context.send_activity(message)
                    else:
                        logger.warning("⚠️ Organizer ID not found, sending approval card to meeting chat as fallback.")
                        await turn_context.send_activity(message)
                    # Clear chat context once analysis is created
                    if meeting_key:
                        chat_memory.clear(meeting_key)
                        # Cleanup meeting metadata now that analysis is created
                        if meeting_id and meeting_id in self.active_meetings:
                            del self.active_meetings[meeting_id]
                        if conversation_id in self.active_meetings:
                            del self.active_meetings[conversation_id]
                else:
                    await turn_context.send_activity(
                        f"⚠️ Could not analyze transcript for {meeting_title}. "
                        "Please check OpenAI configuration."
                    )
            else:
                # No transcript content yet - send a simpler message
                await turn_context.send_activity(
                    f"📋 **Recording Complete**: {meeting_title}\n\n"
                    "The recording has been saved. Transcript will be available shortly."
                )
                # Retry via polling using Graph meeting id when available
                graph_meeting_id = transcript_info.get("graph_meeting_id")
                poll_id = graph_meeting_id or meeting_id
                if poll_id:
                    asyncio.create_task(self._poll_and_process_transcript(poll_id, meeting_title=meeting_title))
                else:
                    logger.warning("⚠️ Could not start polling: missing meeting id")
                
        except Exception as e:
            logger.error(f"✗ Error processing transcript: {e}")
            await turn_context.send_activity(
                f"⚠️ Error processing transcript: {str(e)}"
            )

    def _normalize_message_text(self, text: str) -> str:
        """Normalize text by removing mentions and lowercasing."""
        if not text:
            return ""
        text = re.sub(r"<at>.*?</at>", "", text, flags=re.IGNORECASE)
        return text.lower().strip()

    def _is_bot_mentioned(self, turn_context: TurnContext) -> bool:
        """Return True if the bot is mentioned in the activity entities."""
        entities = turn_context.activity.entities or []
        bot_id = turn_context.activity.recipient.id if turn_context.activity.recipient else None
        for entity in entities:
            if isinstance(entity, dict):
                if entity.get("type") != "mention":
                    continue
                mentioned = entity.get("mentioned") or {}
                if mentioned.get("id") == bot_id:
                    return True
            else:
                if getattr(entity, "type", None) != "mention":
                    continue
                mentioned = getattr(entity, "mentioned", None)
                mentioned_id = None
                if isinstance(mentioned, dict):
                    mentioned_id = mentioned.get("id")
                else:
                    mentioned_id = getattr(mentioned, "id", None)
                if mentioned_id == bot_id:
                    return True
        return False

    def _record_chat_message(self, turn_context: TurnContext, raw_text: str):
        """Record a meeting chat message for later analysis."""
        meeting_key = None
        channel_data = turn_context.activity.channel_data or {}
        meeting_key = channel_data.get("meeting", {}).get("id")
        if not meeting_key:
            meeting_key = turn_context.activity.conversation.id
        sender = turn_context.activity.from_property
        sender_name = sender.name if sender and getattr(sender, "name", None) else "Unknown"
        timestamp = turn_context.activity.timestamp
        chat_memory.add_message(meeting_key, raw_text, sender=sender_name, timestamp=timestamp)

    def _strip_html(self, html_text: str) -> str:
        if not html_text:
            return ""
        # Remove HTML tags (basic)
        import re
        text = re.sub(r"<[^>]+>", " ", html_text)
        return re.sub(r"\s+", " ", text).strip()

    async def _fetch_all_instance_chat_context(self, transcript_info: dict, bot_id: str = None, max_meetings: int = 5, max_messages_per_chat: int = 500, max_total_messages: int = 2000) -> str:
        """Fetch recent chat messages across all meeting instances sharing the same join URL."""
        organizer_id = transcript_info.get("meeting_organizer_id")
        join_url = transcript_info.get("join_url")
        if not organizer_id or not join_url:
            return ""

        try:
            chat_ids = await graph_client.get_related_meeting_chat_ids(organizer_id, join_url, max_meetings=max_meetings)
            if not chat_ids:
                return ""

            if len(chat_ids) == 1:
                logger.info("ℹ️ Only one meeting chat thread found for this join URL (recurring meetings often reuse the same chat)")

            all_messages = []
            for chat_id in chat_ids:
                msgs = await graph_client.get_chat_messages(chat_id, max_messages=max_messages_per_chat, page_size=50)
                for msg in msgs:
                    body = (msg.get("body") or {}).get("content", "")
                    text = self._strip_html(body)
                    if not text:
                        continue
                    from_obj = msg.get("from") or {}
                    # Skip messages sent by the bot or applications
                    if from_obj.get("application"):
                        continue
                    from_user = from_obj.get("user") or {}
                    sender_id = from_user.get("id")
                    if bot_id and sender_id and sender_id == bot_id:
                        continue
                    sender_name = from_user.get("displayName") or "Unknown"
                    created = msg.get("createdDateTime") or ""
                    all_messages.append(f"[{created}] {sender_name}: {text}")
                    if len(all_messages) >= max_total_messages:
                        break
                if len(all_messages) >= max_total_messages:
                    break

            return "\n".join(all_messages)
        except Exception as e:
            logger.warning(f"⚠ Failed to fetch all-instance chat context: {e}")
            return ""

    async def _try_update_card(self, turn_context: TurnContext, card_content: dict):
        """Try to update the original adaptive card message for all viewers."""
        try:
            if not turn_context.activity.reply_to_id:
                return
            updated_activity = Activity(
                type="message",
                id=turn_context.activity.reply_to_id,
                attachments=[Attachment(
                    content_type="application/vnd.microsoft.card.adaptive",
                    content=card_content
                )]
            )
            await turn_context.update_activity(updated_activity)
        except Exception as e:
            logger.warning(f"⚠️ Could not update card in place: {e}")
    
    def _parse_transcript_uriobject(self, text: str) -> dict:
        """
        Parse URIObject XML to extract transcript information.
        """
        info = {}
        
        try:
            # Extract status
            status_match = re.search(r'<recordingstatus[^>]*status="([^"]*)"', text, re.IGNORECASE)
            if status_match:
                info["status"] = status_match.group(1)
            
            # Extract title
            title_match = re.search(r'<title>([^<]*)</title>', text, re.IGNORECASE)
            if title_match:
                info["title"] = title_match.group(1)
            
            # Extract call ID
            callid_match = re.search(r'type="callid"[^>]*value="([^"]*)"', text, re.IGNORECASE)
            if callid_match:
                info["call_id"] = callid_match.group(1)
            
            # Extract meeting organizer ID (needed for Graph Communications API)
            organizer_match = re.search(r'<meetingorganizerid[^>]*value="([^"]*)"', text, re.IGNORECASE)
            if organizer_match:
                organizer_value = organizer_match.group(1)
                # Format: "8:orgid:44f6b89e-de3e-4afe-a77a-d75fdcd2785c"
                if ":" in organizer_value:
                    info["meeting_organizer_id"] = organizer_value.split(":")[-1]
                else:
                    info["meeting_organizer_id"] = organizer_value
            
            # IMPORTANT: First try to get drive info from OneDrive VIDEO element
            # This is always present even when transcript URL is missing
            od_video_full = re.search(r'type="onedriveforbusinessvideo"[^>]*', text, re.IGNORECASE)
            if od_video_full:
                full_match = od_video_full.group(0)
                # Extract video URL
                video_uri_match = re.search(r'uri="([^"]*)"', full_match, re.IGNORECASE)
                if video_uri_match:
                    info["video_url"] = video_uri_match.group(1)
                # Extract drive info from video element
                driveid_match = re.search(r'driveid="([^"]*)"', full_match, re.IGNORECASE)
                if driveid_match:
                    info["drive_id"] = driveid_match.group(1)
                driveitemid_match = re.search(r'driveitemid="([^"]*)"', full_match, re.IGNORECASE)
                if driveitemid_match:
                    info["drive_item_id"] = driveitemid_match.group(1)
                logger.info(f"📂 Extracted drive info from video element")
            
            # Try to get OneDrive transcript URL (preferred)
            od_transcript_full = re.search(r'type="onedriveforbusinesstranscript"[^>]*', text, re.IGNORECASE)
            if od_transcript_full:
                full_match = od_transcript_full.group(0)
                # Extract transcript URL
                uri_match = re.search(r'uri="([^"]*)"', full_match, re.IGNORECASE)
                if uri_match and uri_match.group(1):
                    info["transcript_url"] = uri_match.group(1)
                    info["transcript_source"] = "onedrive"
                    logger.info("📂 Using OneDrive transcript URL")
                # Override drive info with transcript element if present (more specific)
                driveid_match = re.search(r'driveid="([^"]*)"', full_match, re.IGNORECASE)
                if driveid_match:
                    info["drive_id"] = driveid_match.group(1)
                driveitemid_match = re.search(r'driveitemid="([^"]*)"', full_match, re.IGNORECASE)
                if driveitemid_match:
                    info["drive_item_id"] = driveitemid_match.group(1)
                # Extract transcript ID from the URL
                transcript_id_match = re.search(r'transcripts/([^/]+)/content', full_match, re.IGNORECASE)
                if transcript_id_match:
                    info["transcript_id"] = transcript_id_match.group(1)
            
            # Fall back to AMS transcript URL if no OneDrive URL
            if not info.get("transcript_url"):
                transcript_match = re.search(r'type="amstranscript"[^>]*uri="([^"]*)"', text, re.IGNORECASE)
                if transcript_match and transcript_match.group(1):
                    info["transcript_url"] = transcript_match.group(1)
                    info["transcript_source"] = "ams"
                    logger.info("⚠ Using AMS transcript URL (may require special auth)")
            
            # If we have drive_id but no transcript_source, we can still search for transcripts
            if info.get("drive_id") and not info.get("transcript_source"):
                info["transcript_source"] = "drive_search"
                logger.info("📂 Will search OneDrive for transcript files")
                
            logger.info(f"📋 Parsed transcript info: status={info.get('status')}, title={info.get('title')}, source={info.get('transcript_source')}, drive_id={info.get('drive_id', 'N/A')[:20] if info.get('drive_id') else 'N/A'}...")
            
        except Exception as e:
            logger.error(f"✗ Error parsing URIObject: {e}")
        
        return info
    
    async def _fetch_transcript_content(self, transcript_info: dict) -> str:
        """
        Fetch transcript content using Graph API.
        Tries multiple methods depending on available info.
        """
        drive_id = transcript_info.get("drive_id")
        drive_item_id = transcript_info.get("drive_item_id")
        transcript_id = transcript_info.get("transcript_id")
        transcript_url = transcript_info.get("transcript_url")
        transcript_source = transcript_info.get("transcript_source", "unknown")
        
        logger.info(f"📥 Attempting to fetch transcript (source: {transcript_source})")
        logger.info(f"   drive_id: {drive_id[:30] if drive_id else 'N/A'}...")
        logger.info(f"   drive_item_id: {drive_item_id}")
        logger.info(f"   transcript_id: {transcript_id}")
        
        try:
            token = await graph_client.get_access_token()
            if not token:
                logger.warning("⚠ No access token for transcript fetch")
                return None
            
            import aiohttp
            headers = {"Authorization": f"Bearer {token}"}
            
            async with aiohttp.ClientSession() as session:
                
                # Method 1: Use Graph Communications API (the proper way)
                # Requires OnlineMeetingTranscript.Read.All permission
                meeting_organizer_id = transcript_info.get("meeting_organizer_id")
                call_id = transcript_info.get("call_id")
                
                if meeting_organizer_id:
                    logger.info(f"📥 Trying Graph Communications API...")
                    logger.info(f"   Organizer: {meeting_organizer_id}")
                    logger.info(f"   Call ID: {call_id}")
                    
                    target_meeting = None
                    online_meeting_id = None
                    
                    # Method 1a: Use graph_meeting_id from TeamsInfo.get_meeting_info() if available
                    # This is the most reliable method - already translated by Bot Framework
                    graph_meeting_id = transcript_info.get("graph_meeting_id")
                    if graph_meeting_id:
                        logger.info(f"   ✓ Using Graph Meeting ID from TeamsInfo: {graph_meeting_id[:50]}...")
                        online_meeting_id = graph_meeting_id
                    
                    # Method 1b: Use join URL to filter meetings
                    join_url = transcript_info.get("join_url")
                    if not online_meeting_id and join_url:
                        filter_url = f"https://graph.microsoft.com/v1.0/users/{meeting_organizer_id}/onlineMeetings?$filter=JoinWebUrl eq '{join_url}'"
                        logger.info(f"   Filtering by join URL: {join_url[:60]}...")
                        
                        async with session.get(filter_url, headers=headers) as response:
                            if response.status == 200:
                                meetings_data = await response.json()
                                meetings = meetings_data.get("value", [])
                                if meetings:
                                    target_meeting = meetings[0]
                                    online_meeting_id = target_meeting.get("id")
                                    logger.info(f"   ✓ Found meeting via join URL: {target_meeting.get('subject', 'Unknown')}")
                            else:
                                error = await response.text()
                                logger.warning(f"   Join URL filter failed: {response.status} - {error[:200]}")
                    
                    # Method 1c: Fallback - decode channel meeting ID to chat thread ID
                    channel_meeting_id = transcript_info.get("channel_meeting_id")
                    if not online_meeting_id and channel_meeting_id:
                        try:
                            import base64
                            decoded = base64.b64decode(channel_meeting_id).decode('utf-8')
                            logger.info(f"   Decoded channel meeting ID: {decoded[:80]}...")
                            
                            # Extract the thread ID (19:meeting_...@thread.v2)
                            import re
                            thread_match = re.search(r'(19:meeting_[^#]+)', decoded)
                            if thread_match:
                                chat_thread_id = thread_match.group(1)
                                logger.info(f"   Chat thread ID: {chat_thread_id[:50]}...")
                                
                                # Use the chat endpoint to get the online meeting
                                # GET /chats/{chatId}/onlineMeeting
                                chat_url = f"https://graph.microsoft.com/v1.0/chats/{chat_thread_id}/onlineMeeting"
                                
                                async with session.get(chat_url, headers=headers) as response:
                                    if response.status == 200:
                                        target_meeting = await response.json()
                                        online_meeting_id = target_meeting.get("id")
                                        logger.info(f"   ✓ Found meeting via chat: {target_meeting.get('subject', 'Unknown')}")
                                        logger.info(f"   Online Meeting ID: {online_meeting_id[:50] if online_meeting_id else 'N/A'}...")
                                    else:
                                        error = await response.text()
                                        logger.warning(f"   Chat endpoint failed: {response.status} - {error[:200]}")
                        except Exception as e:
                            logger.warning(f"   Failed to decode channel meeting ID: {e}")
                    
                    # If we found the target meeting, get its transcripts
                    if online_meeting_id:
                        meeting_subject = target_meeting.get("subject", "Unknown") if target_meeting else "Unknown"
                        
                        # List transcripts for this specific meeting
                        transcripts_url = f"https://graph.microsoft.com/v1.0/users/{meeting_organizer_id}/onlineMeetings/{online_meeting_id}/transcripts"
                        logger.info(f"   Fetching transcripts from: {transcripts_url[:80]}...")
                        
                        async with session.get(transcripts_url, headers=headers) as t_response:
                            if t_response.status == 200:
                                transcripts_data = await t_response.json()
                                transcripts = transcripts_data.get("value", [])
                                
                                if transcripts:
                                    logger.info(f"   Found {len(transcripts)} transcript(s) for: {meeting_subject}")
                                    # Get the most recent transcript
                                    latest_transcript = transcripts[-1]
                                    t_id = latest_transcript.get("id")
                                    
                                    # Fetch the transcript content (VTT format)
                                    content_url = f"https://graph.microsoft.com/v1.0/users/{meeting_organizer_id}/onlineMeetings/{online_meeting_id}/transcripts/{t_id}/content"
                                    headers_vtt = {**headers, "Accept": "text/vtt"}
                                    
                                    async with session.get(content_url, headers=headers_vtt) as content_response:
                                        if content_response.status == 200:
                                            content = await content_response.text()
                                            logger.info(f"✅ Transcript fetched via Communications API: {len(content)} characters")
                                            return content
                                        else:
                                            error = await content_response.text()
                                            logger.warning(f"   Content fetch failed: {content_response.status} - {error[:200]}")
                                else:
                                    logger.info(f"   No transcripts yet for: {meeting_subject}")
                            else:
                                error = await t_response.text()
                                logger.warning(f"   Transcripts list failed: {t_response.status} - {error[:200]}")
                else:
                    logger.info(f"📥 Missing organizer ID for Communications API")
                
                # Method 2: Try beta Graph API for media transcripts
                if drive_id and drive_item_id and transcript_id:
                    # Beta API supports media/transcripts path
                    beta_url = f"https://graph.microsoft.com/beta/drives/{drive_id}/items/{drive_item_id}/media/transcripts/{transcript_id}/content"
                    logger.info(f"📥 Trying Graph beta media/transcripts API...")
                    
                    async with session.get(beta_url, headers=headers) as response:
                        content_type = response.headers.get('Content-Type', '')
                        logger.info(f"   Beta API response: {response.status}, Content-Type: {content_type}")
                        
                        if response.status == 200:
                            data = await response.read()
                            # Try different encodings
                            for encoding in ['utf-8', 'utf-16', 'utf-16-le', 'utf-16-be', 'latin-1']:
                                try:
                                    content = data.decode(encoding)
                                    logger.info(f"✅ Transcript fetched via beta API ({encoding}): {len(content)} characters")
                                    return content
                                except UnicodeDecodeError:
                                    continue
                            logger.warning(f"   Could not decode response with any encoding")
                        else:
                            error = await response.text()
                            logger.warning(f"   Beta API failed: {response.status} - {error[:200]}")
                
                # Method 2: Try getting transcript metadata from the drive item
                if drive_id and drive_item_id:
                    logger.info(f"📥 Checking drive item for transcript metadata...")
                    item_url = f"https://graph.microsoft.com/beta/drives/{drive_id}/items/{drive_item_id}"
                    
                    async with session.get(item_url, headers=headers) as response:
                        if response.status == 200:
                            item_data = await response.json()
                            logger.info(f"   Item: {item_data.get('name')}")
                            
                            # Check for media property
                            media = item_data.get("media")
                            if media:
                                logger.info(f"   Media metadata: {json.dumps(media)[:200]}")
                            
                            # Check for webUrl to access directly
                            web_url = item_data.get("webUrl")
                            if web_url:
                                logger.info(f"   Web URL: {web_url[:100]}")
                
                # Method 3: Try the SharePoint transcript URL with SharePoint token
                # The transcript_url requires SharePoint scope, not Graph scope
                # We need to get a token for SharePoint specifically
                if transcript_url and "sharepoint.com" in transcript_url:
                    logger.info(f"📥 Trying SharePoint URL with site-specific token...")
                    
                    # Extract the SharePoint site URL for token request
                    import re
                    site_match = re.match(r'(https://[^/]+)', transcript_url)
                    if site_match:
                        site_url = site_match.group(1)
                        logger.info(f"   SharePoint site: {site_url}")
                        
                        # Try to get a SharePoint-scoped token
                        sp_token = await graph_client.get_sharepoint_token(site_url)
                        if sp_token:
                            sp_headers = {"Authorization": f"Bearer {sp_token}"}
                            async with session.get(transcript_url, headers=sp_headers) as response:
                                if response.status == 200:
                                    data = await response.read()
                                    for encoding in ['utf-8', 'utf-16', 'utf-16-le', 'latin-1']:
                                        try:
                                            content = data.decode(encoding)
                                            logger.info(f"✅ Transcript fetched via SharePoint: {len(content)} characters")
                                            return content
                                        except UnicodeDecodeError:
                                            continue
                                else:
                                    error = await response.text()
                                    logger.warning(f"   SharePoint fetch failed: {response.status} - {error[:200]}")
                
                # Method 4: Search for transcript VTT files in OneDrive
                if drive_id and drive_item_id:
                    logger.info(f"📥 Searching OneDrive for .vtt transcript files...")
                    
                    # Search for VTT files
                    search_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root/search(q='.vtt')"
                    async with session.get(search_url, headers=headers) as response:
                        if response.status == 200:
                            results = await response.json()
                            vtt_files = [f for f in results.get("value", []) if f.get("name", "").endswith('.vtt')]
                            logger.info(f"   Found {len(vtt_files)} VTT files")
                            
                            for item in vtt_files[:5]:
                                name = item.get("name", "")
                                logger.info(f"   Trying: {name}")
                                
                                vtt_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item['id']}/content"
                                async with session.get(vtt_url, headers=headers, allow_redirects=True) as vtt_response:
                                    if vtt_response.status == 200:
                                        content = await vtt_response.text()
                                        logger.info(f"✅ Transcript fetched from VTT: {len(content)} characters")
                                        return content
                        else:
                            logger.info(f"   VTT search returned: {response.status}")
                
                # All methods failed
                logger.error("✗ All transcript fetch methods failed")
                logger.error("   The transcript may be embedded in the video and not separately accessible")
                logger.error("   Consider using OnlineMeetingTranscript.Read.All permission with Communications API")
                return None
                        
        except Exception as e:
            logger.error(f"✗ Error fetching transcript: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return None
    
    def _extract_docx_text(self, data: bytes) -> str:
        """Extract text content from a DOCX file (which is a ZIP of XML files)."""
        try:
            import zipfile
            import io
            from xml.etree import ElementTree
            
            # DOCX is a ZIP file
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                # The main content is in word/document.xml
                if 'word/document.xml' in zf.namelist():
                    with zf.open('word/document.xml') as doc_file:
                        tree = ElementTree.parse(doc_file)
                        root = tree.getroot()
                        
                        # Extract all text nodes
                        ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                        texts = []
                        for elem in root.iter():
                            if elem.tag.endswith('}t'):  # Text elements
                                if elem.text:
                                    texts.append(elem.text)
                        
                        return '\n'.join(texts)
            return None
        except Exception as e:
            logger.error(f"Error extracting DOCX text: {e}")
            return None

    async def on_conversation_update_activity(self, turn_context: TurnContext):
        """
        Handle conversation updates (e.g., bot added/removed)
        """
        logger.info(f"🔄 Conversation update: {turn_context.activity.conversation.id}")
        return await super().on_conversation_update_activity(turn_context)


# Global bot instance
transcript_bot = TranscriptBot()
