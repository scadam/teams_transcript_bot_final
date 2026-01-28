"""
Azure OpenAI transcript processor
Analyzes meeting transcripts using GPT-4 to extract insights
"""
import logging
import json
import os
from openai import AzureOpenAI
from azure.identity import DefaultAzureCredential, get_bearer_token_provider
from config import AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_API_KEY, AZURE_OPENAI_DEPLOYMENT

logger = logging.getLogger(__name__)


class TranscriptProcessor:
    """
    Processes meeting transcripts using Azure OpenAI to extract:
    - Executive summary
    - Key entities (people, companies, products, amounts, dates)
    - Sentiment analysis
    - Action items with owners
    - Next steps
    - Main topics
    """
    
    def __init__(self):
        self.client = None
        
        # Validate required settings
        if not AZURE_OPENAI_ENDPOINT or not AZURE_OPENAI_DEPLOYMENT:
            logger.warning("⚠️ Missing Azure OpenAI settings - AI analysis disabled")
            logger.warning(f"   ENDPOINT: {'set' if AZURE_OPENAI_ENDPOINT else 'missing'}")
            logger.warning(f"   DEPLOYMENT: {'set' if AZURE_OPENAI_DEPLOYMENT else 'missing'}")
            return
        
        try:
            auth_mode = (os.getenv("AZURE_OPENAI_AUTH") or "auto").lower()
            force_aad = auth_mode in {"aad", "entra", "msi", "managedidentity"}

            # Prefer Entra ID token auth for local dev (keys may be disabled by policy)
            credential = DefaultAzureCredential()
            try:
                credential.get_token("https://cognitiveservices.azure.com/.default")
                token_provider = get_bearer_token_provider(
                    credential,
                    "https://cognitiveservices.azure.com/.default"
                )
                self.client = AzureOpenAI(
                    api_version="2024-02-01",
                    azure_endpoint=AZURE_OPENAI_ENDPOINT,
                    azure_ad_token_provider=token_provider
                )
                logger.info(f"✓ Azure OpenAI client initialized with Entra ID (deployment: {AZURE_OPENAI_DEPLOYMENT})")
            except Exception as e:
                if AZURE_OPENAI_API_KEY and not force_aad:
                    self.client = AzureOpenAI(
                        api_key=AZURE_OPENAI_API_KEY,
                        api_version="2024-02-01",
                        azure_endpoint=AZURE_OPENAI_ENDPOINT
                    )
                    logger.info(f"✓ Azure OpenAI client initialized with API key (deployment: {AZURE_OPENAI_DEPLOYMENT})")
                else:
                    raise e
        except Exception as e:
            logger.error(f"✗ Failed to initialize Azure OpenAI client: {e}")
            self.client = None
    
    def analyze_transcript(self, transcript_content, salesforce_context=None):
        """
        Analyze meeting transcript using Azure OpenAI GPT-4.
        
        Args:
            transcript_content: VTT format transcript text
            salesforce_context: Optional dict with Account/Opportunity context
            
        Returns:
            dict with analysis results (summary, entities, sentiment, action_items, etc.)
        """
        print(f"[OpenAI] analyze_transcript called with {len(transcript_content)} chars")
        print(f"[OpenAI] Client initialized: {self.client is not None}")
        logger.info(f"📥 analyze_transcript called with {len(transcript_content)} chars")
        logger.info(f"   Client initialized: {self.client is not None}")
        
        if not self.client:
            print(f"[OpenAI] ERROR: Client not initialized!")
            print(f"[OpenAI] AZURE_OPENAI_ENDPOINT: {'set' if AZURE_OPENAI_ENDPOINT else 'MISSING'}")
            print(f"[OpenAI] AZURE_OPENAI_API_KEY: {'set' if AZURE_OPENAI_API_KEY else 'MISSING'}")
            print(f"[OpenAI] AZURE_OPENAI_DEPLOYMENT: {AZURE_OPENAI_DEPLOYMENT}")
            logger.error("✗ Cannot analyze: OpenAI client not initialized")
            logger.error(f"   AZURE_OPENAI_ENDPOINT: {'set' if AZURE_OPENAI_ENDPOINT else 'MISSING'}")
            logger.error(f"   AZURE_OPENAI_API_KEY: {'set' if AZURE_OPENAI_API_KEY else 'MISSING'}")
            logger.error(f"   AZURE_OPENAI_DEPLOYMENT: {AZURE_OPENAI_DEPLOYMENT}")
            return self._get_error_response()

        system_prompt = """
You are an expert meeting analyst specializing in business meetings. Extract and structure the following information from the meeting transcript. Respond ONLY with valid JSON in this exact format:

{
    "meeting_insight": {
        "meeting_id": "string (event id, if available)",
        "summary": "string",
        "sentiment": {
            "overall": "Positive|Neutral|Negative",
            "confidence": 0.0,
            "reasoning": "string",
            "positive_percentage": 0.0,  // percentage of meeting that is positive (0-100)
            "neutral_percentage": 0.0,   // percentage of meeting that is neutral (0-100)
            "negative_percentage": 0.0,  // percentage of meeting that is negative (0-100)
            "positive_summary": "string", // short summary of what was positive
            "neutral_summary": "string",  // short summary of what was neutral
            "negative_summary": "string"  // short summary of what was negative
        },
        "sentiment_timeline": [
            {
                "start_time": "00:00",
                "end_time": "00:20",
                "sentiment": "Positive|Neutral|Negative",
                "topic": "string (main discussion topic in this segment)"
            },
            {
                "start_time": "00:21",
                "end_time": "00:43",
                "sentiment": "Negative",
                "topic": "string (main discussion topic in this segment)"
            }
        ],
        "next_action": "string (the most important next action for the meeting as a whole)"
    },
    "discussed_products_funds": [
        {
            "meeting_id": "string (event id, if available)",
            "product": "string (product or fund name)",
            "sentiment": {
                "overall": "Positive|Neutral|Negative",
                "confidence": 0.0,
                "reasoning": "string"
            },
            "asset_class": "string",
            "level_1": "string",
            "level_2": "string",
            "level_3": "string",
            "level_4": "string",
            "level_5": "string"
        }
    ]
}

Instructions:
- For meeting_insight, summarize the meeting, provide overall sentiment (for the meeting as a whole), and the most important next action for the meeting as a whole.
- For meeting_insight.sentiment, always include positive_percentage, neutral_percentage, and negative_percentage (must sum to 100%).
- Also provide short summaries for positive_summary, neutral_summary, and negative_summary.
- For meeting_insight.sentiment_timeline, break the meeting into time ranges, and for each, specify the sentiment and main topic discussed. Use transcript timestamps if available, otherwise estimate.
- For discussed_products_funds, for each product or fund discussed, extract the product name, sentiment (specific to that product/fund only), asset class, and levels 1-5 (if mentioned; otherwise use empty string).
- If a field is not available, use an empty string or null as appropriate.
- Do not include any fields not in the schema above.
"""
        
        user_prompt = f"Analyze this meeting transcript:\n\n{transcript_content}"
        
        # Add Salesforce context if available
        if salesforce_context:
            context_parts = []
            if salesforce_context.get('account_name'):
                context_parts.append(f"Account: {salesforce_context['account_name']}")
            if salesforce_context.get('opportunity_name'):
                context_parts.append(f"Opportunity: {salesforce_context['opportunity_name']}")
            if salesforce_context.get('stage'):
                context_parts.append(f"Stage: {salesforce_context['stage']}")
            
            if context_parts:
                user_prompt += f"\n\n**Salesforce Context:**\n" + "\n".join(context_parts)
        
        try:
            print(f"[OpenAI] Calling Azure OpenAI API...")
            print(f"[OpenAI] Deployment: {AZURE_OPENAI_DEPLOYMENT}")
            print(f"[OpenAI] Endpoint: {AZURE_OPENAI_ENDPOINT}")
            logger.info(f"🤖 Analyzing transcript with {AZURE_OPENAI_DEPLOYMENT}...")
            logger.info(f"   Endpoint: {AZURE_OPENAI_ENDPOINT}")
            logger.info(f"   Transcript length: {len(transcript_content)} chars")
            
            response = self.client.chat.completions.create(
                model=AZURE_OPENAI_DEPLOYMENT,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt}
                ],
                response_format={"type": "json_object"}
            )
            
            print(f"[OpenAI] Got response!")
            raw_content = response.choices[0].message.content
            print(f"[OpenAI] Raw response (first 200 chars): {raw_content[:200] if raw_content else 'None'}")
            logger.info(f"   Raw response (first 300 chars): {raw_content[:300] if raw_content else 'None'}")
            
            analysis = json.loads(raw_content)
            print(f"[OpenAI] Successfully parsed JSON")
            logger.info("✓ Transcript analysis complete")
            return analysis
            
        except json.JSONDecodeError as e:
            print(f"[OpenAI] JSON decode error: {e}")
            logger.error(f"✗ Invalid JSON response from OpenAI: {e}")
            return self._get_error_response()
        except Exception as e:
            print(f"[OpenAI] ERROR: {type(e).__name__}: {e}")
            logger.error(f"✗ Error during transcript analysis: {type(e).__name__}: {e}")
            return self._get_error_response()
    
    def _get_error_response(self):
        """Return a default error response structure for new schema."""
        return {
            "meeting_insight": {
                "meeting_id": "",
                "summary": "Error: Unable to analyze transcript. Please try again.",
                "sentiment": {
                    "overall": "Neutral",
                    "confidence": 0.0,
                    "reasoning": "Analysis failed",
                    "positive_percentage": 0.0,
                    "neutral_percentage": 0.0,
                    "negative_percentage": 0.0,
                    "positive_summary": "",
                    "neutral_summary": "",
                    "negative_summary": ""
                },
                "next_action": ""
            },
            "discussed_products_funds": []
        }


# Global processor instance
transcript_processor = TranscriptProcessor()
