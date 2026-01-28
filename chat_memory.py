from storage import ChatMessageStore


class ChatMemory(ChatMessageStore):
    """
    Chat buffer backed by Azure Table Storage when available.
    Falls back to in-memory storage if no connection is configured.
    """

    def __init__(self, max_messages: int = 200, max_age_minutes: int = 180):
        ChatMessageStore.__init__(self, max_messages=max_messages, max_age_minutes=max_age_minutes)


chat_memory = ChatMemory()
