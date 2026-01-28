import aiohttp
import json
import logging
from datetime import datetime, timedelta
from config import MICROSOFT_APP_ID, MICROSOFT_APP_PASSWORD, MICROSOFT_TENANT_ID
from config import WEBHOOK_URL, CLIENT_STATE_SECRET, NOTIFICATION_CERTIFICATE, NOTIFICATION_CERTIFICATE_ID

logger = logging.getLogger(__name__)

class GraphClient:
    """
    Microsoft Graph client with support for RSC (Resource-Specific Consent) permissions.
    When using RSC, the bot is added as a meeting participant and accesses transcripts
    using its own identity, not organization-wide permissions.
    """
    def __init__(self):
        self.token = None
        self.token_expiry = None
        
    async def get_access_token(self):
        """
        Get access token for the bot identity using client credentials flow
        For RSC scenarios, the bot uses its own identity to access resources
        """
        if self.token and self.token_expiry and datetime.now() < self.token_expiry:
            return self.token
        
        # Validate required credentials
        if not MICROSOFT_APP_ID or not MICROSOFT_APP_PASSWORD or not MICROSOFT_TENANT_ID:
            logger.warning("⚠️ Missing Graph API credentials - Graph features disabled")
            logger.warning(f"   APP_ID: {'set' if MICROSOFT_APP_ID else 'missing'}")
            logger.warning(f"   PASSWORD: {'set' if MICROSOFT_APP_PASSWORD else 'missing'}")
            logger.warning(f"   TENANT_ID: {'set' if MICROSOFT_TENANT_ID else 'missing'}")
            return None
            
        url = f"https://login.microsoftonline.com/{MICROSOFT_TENANT_ID}/oauth2/v2.0/token"
        data = {
            "client_id": MICROSOFT_APP_ID,
            "client_secret": MICROSOFT_APP_PASSWORD,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials"
        }
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.post(url, data=data) as response:
                    if response.status == 200:
                        result = await response.json()
                        self.token = result["access_token"]
                        self.token_expiry = datetime.now() + timedelta(seconds=result["expires_in"] - 300)
                        logger.info("✓ Obtained Graph API access token for bot identity")
                        return self.token
                    else:
                        error = await response.text()
                        logger.error(f"✗ Failed to get access token: {error}")
                        return None
        except Exception as e:
            logger.error(f"✗ Error getting access token: {e}")
            return None
    
    async def get_sharepoint_token(self, site_url: str):
        """
        Get an access token scoped for a specific SharePoint site.
        SharePoint REST APIs require tokens with SharePoint audience.
        """
        if not MICROSOFT_APP_ID or not MICROSOFT_APP_PASSWORD or not MICROSOFT_TENANT_ID:
            logger.warning("⚠️ Missing credentials for SharePoint token")
            return None
        
        # Extract the SharePoint host from the URL
        import re
        host_match = re.match(r'https://([^/]+)', site_url)
        if not host_match:
            logger.warning(f"⚠️ Could not extract host from SharePoint URL: {site_url}")
            return None
        
        sharepoint_host = host_match.group(1)
        # SharePoint scope format: https://{tenant}.sharepoint.com/.default
        sharepoint_scope = f"https://{sharepoint_host}/.default"
        
        url = f"https://login.microsoftonline.com/{MICROSOFT_TENANT_ID}/oauth2/v2.0/token"
        data = {
            "client_id": MICROSOFT_APP_ID,
            "client_secret": MICROSOFT_APP_PASSWORD,
            "scope": sharepoint_scope,
            "grant_type": "client_credentials"
        }
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.post(url, data=data) as response:
                    if response.status == 200:
                        result = await response.json()
                        token = result["access_token"]
                        logger.info(f"✓ Obtained SharePoint token for {sharepoint_host}")
                        return token
                    else:
                        error = await response.text()
                        logger.warning(f"⚠ Could not get SharePoint token: {response.status} - {error[:200]}")
                        return None
        except Exception as e:
            logger.error(f"✗ Error getting SharePoint token: {e}")
            return None
    
    async def create_transcript_subscription(self, meeting_id, chat_id=None):
        """
        Create a subscription to transcript notifications for a specific meeting.
        With RSC permissions, the bot must be added as a participant to the meeting.
        
        Uses OnlineMeetingTranscript.Read.Chat RSC permission (meeting-specific).
        """
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot create subscription: no access token")
            return None
            
        expiration = (datetime.utcnow() + timedelta(hours=1)).strftime("%Y-%m-%dT%H:%M:%S.0000000Z")
        
        # Use meeting transcript notifications (avoid chat-wide notifications)
        if not meeting_id or str(meeting_id).startswith("19:"):
            logger.error("✗ Cannot create transcript subscription: invalid meeting_id")
            return None

        resource = f"communications/onlineMeetings/{meeting_id}/transcripts"
        
        notification_url = f"{WEBHOOK_URL}/api/notifications"
        subscription_data = {
            "changeType": "created",
            "notificationUrl": notification_url,
            "resource": resource,
            "expirationDateTime": expiration,
            "clientState": CLIENT_STATE_SECRET
        }
        
        if NOTIFICATION_CERTIFICATE:
            subscription_data["includeResourceData"] = True
            subscription_data["encryptionCertificate"] = NOTIFICATION_CERTIFICATE
            subscription_data["encryptionCertificateId"] = NOTIFICATION_CERTIFICATE_ID
        
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.post(
                    "https://graph.microsoft.com/v1.0/subscriptions", 
                    headers=headers, 
                    json=subscription_data
                ) as response:
                    if response.status == 201:
                        result = await response.json()
                        logger.info(f"✓ Created transcript subscription: {result['id']}")
                        return result["id"]
                    else:
                        error = await response.text()
                        error_lower = error.lower()
                        if "has reached its limit of '1'" in error_lower and "onlinemeetings" in error_lower and "transcripts" in error_lower:
                            logger.warning("⚠️ Transcript subscription already exists for this meeting")
                            resolved = await self._handle_existing_subscription(resource, notification_url)
                            if resolved == "existing":
                                return "existing"
                            if resolved == "deleted":
                                # Retry once after cleanup
                                return await self.create_transcript_subscription(meeting_id, chat_id)
                        logger.error(f"✗ Failed to create subscription: {error}")
                        return None
        except Exception as e:
            logger.error(f"✗ Exception creating subscription: {e}")
            return None

    async def _handle_existing_subscription(self, resource: str, notification_url: str) -> str | None:
        """
        Resolve an existing transcript subscription for the same meeting.
        Returns "existing" if a matching subscription is already pointing to the current URL,
        "deleted" if stale subscriptions were removed, otherwise None.
        """
        subs = await self._list_subscriptions()
        if not subs:
            return None

        matches = [s for s in subs if s.get("resource") == resource]
        if not matches:
            return None

        for sub in matches:
            if sub.get("notificationUrl") == notification_url:
                logger.info("✓ Existing subscription uses current notification URL")
                return "existing"

        # Delete stale subscriptions pointing to old URLs
        deleted_any = False
        for sub in matches:
            sub_id = sub.get("id")
            if not sub_id:
                continue
            if await self._delete_subscription(sub_id):
                deleted_any = True
        return "deleted" if deleted_any else None

    async def _list_subscriptions(self) -> list[dict]:
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot list subscriptions: no access token")
            return []
        headers = {"Authorization": f"Bearer {token}"}
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get("https://graph.microsoft.com/v1.0/subscriptions", headers=headers) as response:
                    if response.status == 200:
                        result = await response.json()
                        return result.get("value", [])
                    error = await response.text()
                    logger.warning(f"⚠ Could not list subscriptions: {response.status} - {error[:200]}")
                    return []
        except Exception as e:
            logger.error(f"✗ Error listing subscriptions: {e}")
            return []

    async def _delete_subscription(self, subscription_id: str) -> bool:
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot delete subscription: no access token")
            return False
        headers = {"Authorization": f"Bearer {token}"}
        try:
            async with aiohttp.ClientSession() as session:
                async with session.delete(
                    f"https://graph.microsoft.com/v1.0/subscriptions/{subscription_id}",
                    headers=headers
                ) as response:
                    if response.status in (202, 204):
                        logger.info(f"✓ Deleted subscription: {subscription_id}")
                        return True
                    error = await response.text()
                    logger.warning(f"⚠ Could not delete subscription {subscription_id}: {response.status} - {error[:200]}")
                    return False
        except Exception as e:
            logger.error(f"✗ Error deleting subscription {subscription_id}: {e}")
            return False

    async def is_notification_endpoint_ready(self) -> bool:
        """
        Validate the webhook endpoint responds to validationToken requests.
        Skips Graph subscription attempts when the endpoint isn't reachable.
        """
        if not WEBHOOK_URL:
            logger.warning("⚠️ WEBHOOK_URL is not set; cannot validate notification endpoint")
            return False

        validate_url = f"{WEBHOOK_URL}/api/notifications?validationToken=ping"
        logger.info(f"🔎 Checking notification endpoint: {validate_url}")
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(validate_url) as response:
                    if response.status == 200:
                        return True
                    body = await response.text()
                    logger.warning(f"⚠️ Notification endpoint check failed: {response.status} - {body[:200]}")
                    return False
        except Exception as e:
            logger.warning(f"⚠️ Notification endpoint check error: {e}")
            return False
    
    async def get_transcript_content(self, chat_id, transcript_id, meeting_id=None):
        """
        Get transcript content using RSC permissions.
        With RSC, the bot accesses transcripts through the chat where it's a participant.
        
        Uses: /chats/{chat-id}/messages/{message-id}/hostedContents/{hosted-content-id}/$value
        OR: /users/{user-id}/onlineMeetings/{meeting-id}/transcripts/{transcript-id}/content
        
        For bot identity with RSC, we use the bot's app ID to access via the chat.
        """
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot get transcript: no access token")
            return None
            
        headers = {"Authorization": f"Bearer {token}"}
        
        # Prefer meeting transcript endpoint when meeting_id is provided
        if meeting_id:
            url = (
                "https://graph.microsoft.com/v1.0/communications/onlineMeetings/"
                f"{meeting_id}/transcripts/{transcript_id}/content?$format=text"
            )
        else:
            # Try to get transcript via chat (RSC approach)
            url = f"https://graph.microsoft.com/v1.0/chats/{chat_id}/messages/{transcript_id}"
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(url, headers=headers) as response:
                    if response.status == 200:
                        if meeting_id:
                            content = await response.text()
                        else:
                            result = await response.json()
                            # Extract transcript content from message body or attachments
                            content = result.get("body", {}).get("content", "")
                        logger.info(f"✓ Retrieved transcript content ({len(content)} chars)")
                        return content
                    else:
                        error = await response.text()
                        logger.error(f"✗ Failed to get transcript: {error}")
                        return None
        except Exception as e:
            logger.error(f"✗ Error getting transcript: {e}")
            return None

    async def get_chat_message(self, chat_id: str, message_id: str) -> dict | None:
        """
        Fetch a specific chat message.
        """
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot fetch chat message: no access token")
            return None

        headers = {"Authorization": f"Bearer {token}"}
        url = f"https://graph.microsoft.com/v1.0/chats/{chat_id}/messages/{message_id}"

        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(url, headers=headers) as response:
                    if response.status == 200:
                        return await response.json()
                    error = await response.text()
                    logger.warning(f"⚠ Could not fetch chat message: {response.status} - {error[:200]}")
                    return None
        except Exception as e:
            logger.error(f"✗ Error fetching chat message: {e}")
            return None

    async def get_hosted_content(self, chat_id: str, message_id: str, hosted_content_id: str) -> str | None:
        """
        Fetch hosted content for a chat message.
        Uses: /chats/{chat-id}/messages/{message-id}/hostedContents/{hosted-content-id}/$value
        """
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot fetch hosted content: no access token")
            return None

        headers = {"Authorization": f"Bearer {token}"}
        url = (
            f"https://graph.microsoft.com/v1.0/chats/{chat_id}/messages/{message_id}/"
            f"hostedContents/{hosted_content_id}/$value"
        )

        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(url, headers=headers) as response:
                    if response.status == 200:
                        return await response.text()
                    error = await response.text()
                    logger.warning(f"⚠ Could not fetch hosted content: {response.status} - {error[:200]}")
                    return None
        except Exception as e:
            logger.error(f"✗ Error fetching hosted content: {e}")
            return None
    
    async def get_meeting_organizer_id(self, meeting_id):
        """
        Get the meeting organizer ID
        """
        token = await self.get_access_token()
        if not token:
            return None
            
        headers = {"Authorization": f"Bearer {token}"}
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(
                    f"https://graph.microsoft.com/v1.0/communications/onlineMeetings/{meeting_id}", 
                    headers=headers
                ) as response:
                    if response.status == 200:
                        result = await response.json()
                        organizer_id = result.get("participants", {}).get("organizer", {}).get("identity", {}).get("user", {}).get("id")
                        logger.info(f"✓ Found meeting organizer: {organizer_id}")
                        return organizer_id
                    else:
                        error = await response.text()
                        logger.warning(f"⚠ Could not get meeting organizer: {error}")
                        return None
        except Exception as e:
            logger.error(f"✗ Error getting meeting organizer: {e}")
            return None
    
    async def get_meeting_chat_id(self, meeting_id):
        """
        Get the chat thread ID associated with a meeting.
        This is crucial for RSC scenarios where the bot accesses resources through the chat.
        """
        token = await self.get_access_token()
        if not token:
            return None
            
        headers = {"Authorization": f"Bearer {token}"}
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(
                    f"https://graph.microsoft.com/v1.0/communications/onlineMeetings/{meeting_id}", 
                    headers=headers
                ) as response:
                    if response.status == 200:
                        result = await response.json()
                        chat_id = result.get("chatInfo", {}).get("threadId")
                        logger.info(f"✓ Found meeting chat ID: {chat_id}")
                        return chat_id
                    else:
                        error = await response.text()
                        logger.warning(f"⚠ Could not get meeting chat ID: {error}")
                        return None
        except Exception as e:
            logger.error(f"✗ Error getting meeting chat ID: {e}")
            return None

    async def list_transcripts(self, meeting_id: str) -> list[dict]:
        """
        List transcripts for a meeting.
        """
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot list transcripts: no access token")
            return []

        headers = {"Authorization": f"Bearer {token}"}
        url = f"https://graph.microsoft.com/v1.0/communications/onlineMeetings/{meeting_id}/transcripts"
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(url, headers=headers) as response:
                    if response.status == 200:
                        result = await response.json()
                        return result.get("value", [])
                    error = await response.text()
                    logger.warning(f"⚠ Could not list transcripts: {response.status} - {error[:200]}")
                    return []
        except Exception as e:
            logger.error(f"✗ Error listing transcripts: {e}")
            return []

    async def get_latest_transcript_id(self, meeting_id: str) -> str | None:
        """
        Get the most recent transcript id for a meeting.
        """
        transcripts = await self.list_transcripts(meeting_id)
        if not transcripts:
            return None

        def _parse_created(item: dict):
            value = item.get("createdDateTime") or item.get("createdDateTimeUtc")
            if not value:
                return None
            try:
                if value.endswith("Z"):
                    value = value.replace("Z", "+00:00")
                return datetime.fromisoformat(value)
            except Exception:
                return None

        transcripts.sort(key=lambda t: _parse_created(t) or datetime.min, reverse=True)
        return transcripts[0].get("id")
    
    async def send_message_to_chat(self, chat_id, message_content, attachments=None):
        """
        Send a message to a chat (meeting chat).
        Used for sending Adaptive Cards for approval workflow.
        
        Requires: ChatMessage.Send.Chat RSC permission
        """
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot send message: no access token")
            return None
            
        message = {
            "body": {
                "contentType": "html",
                "content": message_content or "<attachment id='adaptiveCard'></attachment>"
            }
        }
        
        if attachments:
            message["attachments"] = attachments
        
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
        url = f"https://graph.microsoft.com/v1.0/chats/{chat_id}/messages"
        
        try:
            async with aiohttp.ClientSession() as session:
                async with session.post(url, headers=headers, json=message) as response:
                    if response.status == 201:
                        result = await response.json()
                        message_id = result.get('id')
                        logger.info(f"✓ Sent message to chat: {message_id}")
                        return message_id
                    else:
                        error = await response.text()
                        logger.error(f"✗ Failed to send message: {error}")
                        return None
        except Exception as e:
            logger.error(f"✗ Error sending message: {e}")
            return None

    async def get_related_meeting_chat_ids(self, organizer_id: str, join_url: str, max_meetings: int = 5) -> list:
        """
        Get chat thread IDs for all meeting instances that share the same join URL.
        Returns a list of chat thread IDs (may be empty).
        """
        if not organizer_id or not join_url:
            return []
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot fetch meeting instances: no access token")
            return []
        headers = {"Authorization": f"Bearer {token}"}
        try:
            from urllib.parse import quote
            # OData filter must be URL-encoded
            join_url_escaped = join_url.replace("'", "''")
            filter_q = quote(f"JoinWebUrl eq '{join_url_escaped}'", safe="")
            url = f"https://graph.microsoft.com/v1.0/users/{organizer_id}/onlineMeetings?$filter={filter_q}"
            async with aiohttp.ClientSession() as session:
                async with session.get(url, headers=headers) as response:
                    if response.status != 200:
                        error = await response.text()
                        logger.warning(f"⚠ Could not list meeting instances: {response.status} - {error[:200]}")
                        return []
                    data = await response.json()
                    meetings = data.get("value", [])
                    if max_meetings and len(meetings) > max_meetings:
                        meetings = meetings[:max_meetings]
                    chat_ids = []
                    for m in meetings:
                        chat_id = (m.get("chatInfo") or {}).get("threadId")
                        if chat_id and chat_id not in chat_ids:
                            chat_ids.append(chat_id)
                    logger.info(f"✓ Found {len(chat_ids)} related meeting chat IDs")
                    return chat_ids
        except Exception as e:
            logger.error(f"✗ Error fetching related meeting chat IDs: {e}")
            return []

    async def get_chat_messages(self, chat_id: str, max_messages: int = 100, page_size: int = 50, top: int = None) -> list:
        """
        Fetch recent messages from a chat thread with pagination.
        Returns a list of message dicts (may be empty).
        """
        if not chat_id:
            return []
        if top is not None:
            max_messages = top
        token = await self.get_access_token()
        if not token:
            logger.error("✗ Cannot fetch chat messages: no access token")
            return []
        headers = {"Authorization": f"Bearer {token}"}
        if page_size < 1:
            page_size = 50
        url = f"https://graph.microsoft.com/v1.0/chats/{chat_id}/messages?$top={page_size}"
        try:
            all_messages = []
            async with aiohttp.ClientSession() as session:
                next_url = url
                while next_url and (not max_messages or len(all_messages) < max_messages):
                    async with session.get(next_url, headers=headers) as response:
                        if response.status != 200:
                            error = await response.text()
                            logger.warning(f"⚠ Could not fetch chat messages: {response.status} - {error[:200]}")
                            break
                        data = await response.json()
                        batch = data.get("value", []) or []
                        all_messages.extend(batch)
                        next_url = data.get("@odata.nextLink")
                        if max_messages and len(all_messages) >= max_messages:
                            all_messages = all_messages[:max_messages]
                            break
            return all_messages
        except Exception as e:
            logger.error(f"✗ Error fetching chat messages: {e}")
            return []

graph_client = GraphClient()
