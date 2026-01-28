import json
import logging
import os
import uuid
from datetime import datetime, timedelta, timezone
from collections import defaultdict, deque
from typing import Optional

try:
    from azure.data.tables import TableServiceClient, UpdateMode
    from azure.core.exceptions import ResourceNotFoundError
except Exception:  # pragma: no cover - optional dependency
    TableServiceClient = None
    UpdateMode = None
    ResourceNotFoundError = Exception


logger = logging.getLogger(__name__)


def _get_storage_connection_string() -> Optional[str]:
    return os.getenv("AZURE_STORAGE_CONNECTION_STRING") or os.getenv("AzureWebJobsStorage")


def _to_iso(dt: Optional[datetime]) -> Optional[str]:
    if not dt:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.isoformat().replace("+00:00", "Z")


def _parse_dt(value: Optional[str]) -> Optional[datetime]:
    if not value:
        return None
    try:
        if value.endswith("Z"):
            value = value.replace("Z", "+00:00")
        return datetime.fromisoformat(value)
    except Exception:
        return None


class TableStorageBase:
    def __init__(self, table_name: str):
        self.table_name = table_name
        self._client = None
        self._enabled = False
        conn = _get_storage_connection_string()
        if TableServiceClient and conn:
            try:
                service = TableServiceClient.from_connection_string(conn)
                service.create_table_if_not_exists(table_name)
                self._client = service.get_table_client(table_name)
                self._enabled = True
                logger.info(f"✓ Table storage enabled: {table_name}")
            except Exception as e:
                logger.warning(f"⚠️ Table storage disabled for {table_name}: {e}")
        else:
            logger.warning(f"⚠️ Table storage disabled for {table_name}: missing connection or dependency")

    @property
    def enabled(self) -> bool:
        return self._enabled

class ConversationReferenceStore(TableStorageBase):
    def __init__(self):
        super().__init__("ConversationReferences")
        self._memory = {}

    def save(self, aad_object_id: str, reference):
        if not aad_object_id or not reference:
            return
        # If reference is a ConversationReference object, convert to dict
        try:
            from botbuilder.schema import ConversationReference
            if isinstance(reference, ConversationReference):
                reference = reference.as_dict()
        except ImportError:
            pass
        # If reference is a string, try to parse as JSON
        if isinstance(reference, str):
            try:
                reference = json.loads(reference)
            except Exception:
                pass
        if not self.enabled:
            self._memory[aad_object_id] = reference
            return
        entity = {
            "PartitionKey": aad_object_id,
            "RowKey": "reference",
            "data": json.dumps(reference)
        }
        self._client.upsert_entity(entity=entity, mode=UpdateMode.REPLACE)

    def get(self, aad_object_id: str) -> Optional[dict]:
        if not aad_object_id:
            return None
        if not self.enabled:
            ref = self._memory.get(aad_object_id)
        else:
            try:
                entity = self._client.get_entity(partition_key=aad_object_id, row_key="reference")
                raw = entity.get("data")
                ref = json.loads(raw) if raw else None
            except ResourceNotFoundError:
                return None
            except Exception as e:
                logger.error(f"✗ ConversationReferenceStore get error: {e}")
                return None

        # Defensive: handle None, string, dict, and missing fields
        if not ref:
            logger.warning(f"ConversationReferenceStore.get: No reference found for {aad_object_id}")
            return None
        required = ["service_url", "channel_id", "conversation", "user", "bot"]
        # If already a dict, check for required fields
        if isinstance(ref, dict):
            for field in required:
                if field not in ref:
                    logger.error(f"ConversationReferenceStore.get: Missing field {field} in dict for {aad_object_id}")
                    return None
            return ref
        # If string, try to load as JSON (may be double-serialized)
        if isinstance(ref, str):
            try:
                ref_dict = json.loads(ref)
                # If still a string, try one more time (double-serialized)
                if isinstance(ref_dict, str):
                    ref_dict = json.loads(ref_dict)
                if isinstance(ref_dict, dict):
                    for field in required:
                        if field not in ref_dict:
                            logger.error(f"ConversationReferenceStore.get: Missing field {field} in string for {aad_object_id}")
                            return None
                    return ref_dict
                else:
                    logger.error(f"ConversationReferenceStore.get: JSON did not yield dict for {aad_object_id}")
                    return None
            except Exception as e:
                logger.error(f"ConversationReferenceStore.get: Failed to deserialize JSON: {e}")
                return None
        logger.error(f"ConversationReferenceStore.get: Unknown reference type for {aad_object_id}: {type(ref)}")
        return None


    def delete(self, aad_object_id: str):
        if not aad_object_id:
            return
        if not self.enabled:
            self._memory.pop(aad_object_id, None)
            return
        try:
            self._client.delete_entity(partition_key=aad_object_id, row_key="reference")
        except ResourceNotFoundError:
            return
        except Exception as e:
            logger.error(f"✗ ConversationReferenceStore delete error: {e}")


class ApprovalStore(TableStorageBase):
    def __init__(self):
        super().__init__("ApprovalRequests")
        self._memory = {}

    def save(self, meeting_id: str, data: dict):
        if not meeting_id:
            return
        if not self.enabled:
            self._memory[meeting_id] = data
            return
        entity = {
            "PartitionKey": meeting_id,
            "RowKey": "approval",
            "status": data.get("status", "pending"),
            "meeting_subject": data.get("meeting_subject", "Meeting"),
            "created_at": _to_iso(data.get("created_at")) or _to_iso(datetime.now(timezone.utc)),
            "data": json.dumps(data)
        }
        self._client.upsert_entity(entity=entity, mode=UpdateMode.REPLACE)

    def get(self, meeting_id: str) -> Optional[dict]:
        if not meeting_id:
            return None
        if not self.enabled:
            return self._memory.get(meeting_id)
        try:
            entity = self._client.get_entity(partition_key=meeting_id, row_key="approval")
            raw = entity.get("data")
            return json.loads(raw) if raw else None
        except ResourceNotFoundError:
            return None
        except Exception as e:
            logger.error(f"✗ ApprovalStore get error: {e}")
            return None

    def delete(self, meeting_id: str):
        if not meeting_id:
            return
        if not self.enabled:
            self._memory.pop(meeting_id, None)
            return
        try:
            self._client.delete_entity(partition_key=meeting_id, row_key="approval")
        except ResourceNotFoundError:
            return
        except Exception as e:
            logger.error(f"✗ ApprovalStore delete error: {e}")

    def list_pending(self) -> list[dict]:
        if not self.enabled:
            return [v for v in self._memory.values() if v.get("status") == "pending"]
        pending = []
        try:
            entities = self._client.query_entities("status eq 'pending'")
            for entity in entities:
                raw = entity.get("data")
                if raw:
                    pending.append(json.loads(raw))
        except Exception as e:
            logger.error(f"✗ ApprovalStore list error: {e}")
        return pending


class ChatMessageStore(TableStorageBase):
    def __init__(self, max_messages: int = 200, max_age_minutes: int = 180):
        super().__init__("MeetingChatMessages")
        self.max_messages = max_messages
        self.max_age = timedelta(minutes=max_age_minutes)
        self._memory = defaultdict(lambda: deque(maxlen=self.max_messages))

    def add_message(self, meeting_key: str, message_text: str, sender: Optional[str] = None, timestamp: Optional[datetime] = None):
        if not meeting_key or not message_text:
            return
        ts = timestamp or datetime.now(timezone.utc)
        if isinstance(ts, str):
            ts = _parse_dt(ts) or datetime.now(timezone.utc)
        if ts.tzinfo is None:
            ts = ts.replace(tzinfo=timezone.utc)

        if not self.enabled:
            self._memory[meeting_key].append({
                "text": message_text,
                "sender": sender or "Unknown",
                "timestamp": ts
            })
            self._prune_memory(meeting_key)
            return

        row_key = f"{ts.isoformat()}_{uuid.uuid4().hex}"
        entity = {
            "PartitionKey": meeting_key,
            "RowKey": row_key,
            "sender": sender or "Unknown",
            "text": message_text,
            "timestamp": _to_iso(ts)
        }
        try:
            self._client.create_entity(entity)
        except Exception as e:
            logger.error(f"✗ ChatMessageStore add error: {e}")

    def get_context(self, meeting_key: str, limit: int = 50) -> str:
        if not meeting_key:
            return ""
        if not self.enabled:
            self._prune_memory(meeting_key)
            items = list(self._memory.get(meeting_key, []))[-limit:]
            return self._format_items(items)

        try:
            entities = list(self._client.query_entities(f"PartitionKey eq '{meeting_key}'"))
            entities.sort(key=lambda e: e.get("RowKey", ""))
            items = entities[-limit:]
            return self._format_items(items)
        except Exception as e:
            logger.error(f"✗ ChatMessageStore get_context error: {e}")
            return ""

    def clear(self, meeting_key: str):
        if not meeting_key:
            return
        if not self.enabled:
            self._memory.pop(meeting_key, None)
            return
        try:
            entities = self._client.query_entities(f"PartitionKey eq '{meeting_key}'")
            for entity in entities:
                self._client.delete_entity(partition_key=meeting_key, row_key=entity.get("RowKey"))
        except Exception as e:
            logger.error(f"✗ ChatMessageStore clear error: {e}")

    def _format_items(self, items) -> str:
        lines: list[str] = []
        for item in items:
            text = (item.get("text") or "").strip()
            if not text:
                continue
            ts = item.get("timestamp")
            if isinstance(ts, datetime):
                if ts.tzinfo is None:
                    ts = ts.replace(tzinfo=timezone.utc)
                ts_str = ts.isoformat().replace("+00:00", "Z")
            else:
                ts_str = ts or ""
            sender = item.get("sender") or "Unknown"
            lines.append(f"[{ts_str}] {sender}: {text}")
        return "\n".join(lines)

    def _prune_memory(self, meeting_key: str):
        cutoff = datetime.now(timezone.utc) - self.max_age
        dq = self._memory.get(meeting_key)
        if not dq:
            return
        while dq and dq[0].get("timestamp") and dq[0]["timestamp"] < cutoff:
            dq.popleft()


class MeetingConversationStore(TableStorageBase):
    def __init__(self):
        super().__init__("MeetingConversations")
        self._memory = {}

    def save(self, chat_id: str, reference):
        if not chat_id or not reference:
            return
        try:
            from botbuilder.schema import ConversationReference
            if isinstance(reference, ConversationReference):
                reference = reference.as_dict()
        except ImportError:
            pass
        if isinstance(reference, str):
            try:
                reference = json.loads(reference)
            except Exception:
                pass
        if not self.enabled:
            self._memory[chat_id] = reference
            return
        entity = {
            "PartitionKey": chat_id,
            "RowKey": "reference",
            "data": json.dumps(reference)
        }
        self._client.upsert_entity(entity=entity, mode=UpdateMode.REPLACE)

    def get(self, chat_id: str) -> Optional[dict]:
        if not chat_id:
            return None
        if not self.enabled:
            ref = self._memory.get(chat_id)
        else:
            try:
                entity = self._client.get_entity(partition_key=chat_id, row_key="reference")
                raw = entity.get("data")
                ref = json.loads(raw) if raw else None
            except ResourceNotFoundError:
                return None
            except Exception as e:
                logger.error(f"✗ MeetingConversationStore get error: {e}")
                return None

        if not ref or not isinstance(ref, dict):
            return None
        required = ["service_url", "channel_id", "conversation", "user", "bot"]
        for field in required:
            if field not in ref:
                return None
        return ref

