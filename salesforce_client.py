from simple_salesforce import Salesforce
import json
import logging
import requests
from datetime import datetime, timedelta, timezone
from config import (
    SALESFORCE_CLIENT_ID, 
    SALESFORCE_CLIENT_SECRET, 
    SALESFORCE_DOMAIN
)

logger = logging.getLogger(__name__)

class SalesforceClient:
    def __init__(self):
        self.sf = None
        self.access_token = None
        self.instance_url = None
        self.token_expiry = None
        self._connect()
    
    def _get_oauth_token(self):
        """
        Authenticate with Salesforce using OAuth 2.0 client credentials flow
        """
        # Validate required credentials
        if not SALESFORCE_CLIENT_ID or not SALESFORCE_CLIENT_SECRET:
            logger.warning("⚠️ Missing Salesforce OAuth credentials - Salesforce features disabled")
            return False
            
        try:
            # Support custom My Domain URLs
            if '.my.salesforce.com' in SALESFORCE_DOMAIN or '.salesforce.com' in SALESFORCE_DOMAIN:
                # Full domain provided
                token_url = f"https://{SALESFORCE_DOMAIN}/services/oauth2/token"
            else:
                # Simple domain prefix (login, test, etc.)
                token_url = f"https://{SALESFORCE_DOMAIN}.salesforce.com/services/oauth2/token"
            
            # OAuth client credentials flow
            data = {
                'grant_type': 'client_credentials',
                'client_id': SALESFORCE_CLIENT_ID,
                'client_secret': SALESFORCE_CLIENT_SECRET
            }
            
            response = requests.post(token_url, data=data)
            response.raise_for_status()
            
            result = response.json()
            self.access_token = result['access_token']
            self.instance_url = result['instance_url']
            # Token expires in seconds, set expiry time
            self.token_expiry = datetime.now() + timedelta(seconds=result.get('expires_in', 3600))
            
            logger.info("✓ Successfully authenticated with Salesforce OAuth")
            return True
        except Exception as e:
            logger.error(f"✗ Salesforce OAuth authentication failed: {e}")
            return False
    
    def _ensure_valid_token(self):
        """
        Ensure we have a valid access token, refresh if needed
        """
        if not self.access_token or not self.token_expiry or datetime.now() >= self.token_expiry:
            return self._get_oauth_token()
        return True
    
    def _connect(self):
        """
        Connect to Salesforce using OAuth authentication
        """
        try:
            if self._get_oauth_token():
                self.sf = Salesforce(
                    instance_url=self.instance_url,
                    session_id=self.access_token
                )
                logger.info("✓ Connected to Salesforce with OAuth")
            else:
                self.sf = None
        except Exception as e:
            logger.error(f"✗ Salesforce connection failed: {e}")
            self.sf = None
    
    def find_event_by_meeting_url(self, meeting_url):
        """
        Find Salesforce Event by Teams meeting URL
        """
        if not self._ensure_valid_token() or not self.sf:
            return None

    def find_event_for_meeting(self, join_url=None, subject=None, start_time=None):
        """
        Try to find a Salesforce Event tied to the Teams meeting.
        Prefers join URL match in Location/Description, then falls back to subject/time window.
        """
        if not self._ensure_valid_token() or not self.sf:
            return None
        try:
            if join_url:
                join_url_escaped = self._escape_soql(join_url)
                # Build SOQL query to find matching event (Location only)
                query = (
                    "SELECT Id, Subject, StartDateTime, EndDateTime, Description, Location "
                    "FROM Event "
                    f"WHERE Location LIKE '%{join_url_escaped}%' "
                    "LIMIT 1"
                )
                result = self.sf.query(query)
                if result.get('totalSize', 0) > 0:
                    return result['records'][0]

            if subject:
                subject_escaped = self._escape_soql(subject)
                time_filter = ""
                if start_time:
                    start_dt = self._parse_datetime(start_time)
                    if start_dt:
                        window_start = self._format_datetime(start_dt - timedelta(hours=2))
                        window_end = self._format_datetime(start_dt + timedelta(hours=4))
                        time_filter = f" AND StartDateTime >= {window_start} AND StartDateTime <= {window_end}"
                query = (
                    "SELECT Id, Subject, StartDateTime, EndDateTime, Description, Location "
                    "FROM Event "
                    f"WHERE Subject LIKE '%{subject_escaped}%'"
                    f"{time_filter} "
                    "ORDER BY StartDateTime DESC LIMIT 1"
                )
                result = self.sf.query(query)
                if result.get('totalSize', 0) > 0:
                    return result['records'][0]
            return None
        except Exception as e:
            logger.error(f"✗ Error finding event for meeting: {e}")
            if "INVALID_SESSION_ID" in str(e):
                self._connect()
            return None
        # ...existing code...
    
    def update_event_with_analysis(self, event_id, analysis_results):
        """
        Update Salesforce Event with meeting analysis results (store Meeting Insight and Discussed Products/Funds as JSON)
        Uses POST to /sobjects/Event/{id} to avoid PATCH errors.
        """
        if not self._ensure_valid_token() or not self.sf:
            return False
        try:
            # Store both objects as JSON in Description
            full_description = json.dumps(analysis_results, indent=2)
            # Use REST API POST to /sobjects/Event/{id}?_HttpMethod=PATCH
            url = f"{self.sf.base_url}sobjects/Event/{event_id}?_HttpMethod=PATCH"
            headers = {
                "Authorization": f"Bearer {self.sf.session_id}",
                "Content-Type": "application/json"
            }
            import requests
            resp = requests.post(url, headers=headers, json={"Description": full_description})
            if resp.status_code in (200, 204):
                logger.info(f"✓ Updated Event {event_id} via POST+_HttpMethod=PATCH")
                return True
            else:
                logger.error(f"✗ Error updating event: {resp.status_code} {resp.text}")
                return False
        except Exception as e:
            logger.error(f"✗ Error updating event: {e}")
            # Token might have expired, try reconnecting
            if "INVALID_SESSION_ID" in str(e):
                self._connect()
            return False
    
    # Task creation removed as per requirements

    def list_events_with_analysis(self, start_date: str = None, end_date: str = None, limit: int = 200) -> list:
        """
        List Salesforce Events that have analysis JSON in the Description field.
        Optional start/end date filters (ISO 8601 strings).
        """
        if not self._ensure_valid_token() or not self.sf:
            return []
        try:
            where_clauses = []
            if start_date:
                start_dt = self._parse_datetime(start_date)
                if start_dt:
                    where_clauses.append(f"StartDateTime >= {self._format_datetime(start_dt)}")
            if end_date:
                end_dt = self._parse_datetime(end_date)
                if end_dt:
                    where_clauses.append(f"StartDateTime <= {self._format_datetime(end_dt)}")

            where_sql = " AND ".join(where_clauses)
            where_fragment = f"WHERE {where_sql} " if where_sql else ""
            soql = (
                "SELECT Id, Subject, StartDateTime, EndDateTime, Description "
                "FROM Event "
                f"{where_fragment}"
                "ORDER BY StartDateTime DESC "
                f"LIMIT {int(limit) if limit else 200}"
            )
            result = self.sf.query(soql)
            return result.get("records", []) or []
        except Exception as e:
            logger.error(f"✗ Error listing events with analysis: {e}")
            if "INVALID_SESSION_ID" in str(e):
                self._connect()
            return []
    
    def get_salesforce_context(self, event_record):
        """
        Get Salesforce context (Account, Opportunity) for the event
        """
        if not self._ensure_valid_token() or not self.sf or not event_record:
            return None
        context = {}
        try:
            if event_record.get('WhatId'):
                what_id = event_record['WhatId']
                if what_id.startswith('006'):  # Opportunity
                    opp = self.sf.Opportunity.get(what_id)
                    context['opportunity_name'] = opp.get('Name')
                    context['stage'] = opp.get('StageName')
                    if opp.get('AccountId'):
                        account = self.sf.Account.get(opp['AccountId'])
                        context['account_name'] = account.get('Name')
                elif what_id.startswith('001'):  # Account
                    account = self.sf.Account.get(what_id)
                    context['account_name'] = account.get('Name')
            return context
        except Exception as e:
            logger.error(f"✗ Context retrieval error: {e}")
            return None
    
    async def create_event(self, event_data: dict) -> dict:
        """
        Create a new Salesforce Event with the provided data.
        
        Args:
            event_data: Dictionary with event fields (Subject, Description, StartDateTime, EndDateTime, etc.)
            
        Returns:
            Dictionary with 'id' of the created event, or None if failed
        """
        if not self._ensure_valid_token() or not self.sf:
            logger.warning("⚠️ Salesforce not connected - cannot create event")
            return None

        try:
            # Ensure required fields
            if 'Subject' not in event_data:
                event_data['Subject'] = 'Teams Meeting'

            # Normalize datetime values to ISO 8601 strings for JSON serialization
            for key, value in list(event_data.items()):
                if isinstance(value, datetime):
                    if value.tzinfo is None:
                        value = value.replace(tzinfo=timezone.utc)
                    event_data[key] = value.isoformat().replace("+00:00", "Z")

            if 'DurationInMinutes' not in event_data and 'EndDateTime' not in event_data:
                event_data['DurationInMinutes'] = 60  # Default 1 hour

            logger.info(f"📤 Creating Salesforce Event: {event_data.get('Subject')}")

            # If analysis_results is present, store as JSON in Description
            analysis_results = event_data.pop('analysis_results', None)
            if analysis_results:
                event_data['Description'] = json.dumps(analysis_results, indent=2)

            result = self.sf.Event.create(event_data)

            if result.get('success'):
                event_id = result.get('id')
                logger.info(f"✓ Created Salesforce Event: {event_id}")
                return {'id': event_id, 'success': True}
            else:
                logger.error(f"✗ Salesforce Event creation failed: {result}")
                return None

        except Exception as e:
            logger.error(f"✗ Error creating Salesforce Event: {e}")
            # Token might have expired, try reconnecting and retry once
            if "INVALID_SESSION_ID" in str(e):
                self._connect()
                try:
                    if not self._ensure_valid_token() or not self.sf:
                        return None
                    retry_result = self.sf.Event.create(event_data)
                    if retry_result.get('success'):
                        event_id = retry_result.get('id')
                        logger.info(f"✓ Created Salesforce Event (retry): {event_id}")
                        return {'id': event_id, 'success': True}
                    logger.error(f"✗ Salesforce Event creation failed (retry): {retry_result}")
                except Exception as retry_error:
                    logger.error(f"✗ Retry failed creating Salesforce Event: {retry_error}")
            return None

    def _escape_soql(self, value: str) -> str:
        return value.replace("\\", "\\\\").replace("'", "\\'")

    def _parse_datetime(self, value):
        if isinstance(value, datetime):
            return value
        if isinstance(value, str):
            try:
                if value.endswith("Z"):
                    value = value.replace("Z", "+00:00")
                return datetime.fromisoformat(value)
            except Exception:
                return None
        return None

    def _format_datetime(self, value: datetime) -> str:
        if value.tzinfo is None:
            value = value.replace(tzinfo=timezone.utc)
        return value.isoformat().replace("+00:00", "Z")
        


# Global Salesforce client instance
salesforce_client = SalesforceClient()

