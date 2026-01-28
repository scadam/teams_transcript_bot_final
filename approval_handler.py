"""
Approval handler for transcript analysis workflow
Manages user approval/rejection of AI-analyzed transcripts before Salesforce sync
"""
import logging
from datetime import datetime
from adaptive_card_templates import AdaptiveCardTemplates
from storage import ApprovalStore

logger = logging.getLogger(__name__)


class ApprovalHandler:
    """
    Handles the approval workflow for transcript analysis.
    Ensures no data is saved to Salesforce without explicit user approval.
    """
    
    def __init__(self):
        self.store = ApprovalStore()
        logger.info("✓ Approval Handler initialized")
    
    def create_approval_request(
        self, 
        meeting_id, 
        analysis_results, 
        salesforce_event_id, 
        conversation_id, 
        meeting_subject="Meeting",
        join_url=None,
        meeting_start_time=None,
        meeting_end_time=None
    ):
        """
        Create a new approval request for transcript analysis.
        No auto-save - explicit approval required.
        """
        data = {
            'meeting_id': meeting_id,
            'analysis_results': analysis_results,
            'salesforce_event_id': salesforce_event_id,
            'conversation_id': conversation_id,
            'meeting_subject': meeting_subject,
            'join_url': join_url,
            'meeting_start_time': meeting_start_time,
            'meeting_end_time': meeting_end_time,
            'created_at': datetime.utcnow(),
            'status': 'pending'
        }
        self.store.save(meeting_id, data)
        logger.info(f"✓ Approval request created for meeting: {meeting_subject} (no auto-save)")
        return data
    
    def handle_approval(self, meeting_id, user_name):
        """
        Handle user approval action.
        Triggers save to Salesforce only upon explicit approval.
        """
        data = self.store.get(meeting_id)
        if not data:
            logger.warning(f"⚠ Approval not found for meeting: {meeting_id}")
            return {'success': False, 'message': 'Approval request not found'}
        
        data['status'] = 'approved'
        data['approved_by'] = user_name
        data['approved_at'] = datetime.utcnow()
        
        logger.info(f"✅ Approval granted by {user_name} for: {data['meeting_subject']}")
        
        # Now save to Salesforce
        from salesforce_client import salesforce_client
        success = salesforce_client.update_event_with_analysis(
            data['salesforce_event_id'], 
            data['analysis_results']
        )
        
        # Clean up after processing
        self.store.delete(meeting_id)
        
        message = 'Successfully saved to Salesforce' if success else 'Failed to save to Salesforce'
        logger.info(f"{'✓' if success else '✗'} {message}")
        
        return {'success': success, 'message': message}
    
    def handle_rejection(self, meeting_id, user_name):
        """
        Handle user rejection action.
        Discards analysis without saving to Salesforce.
        """
        data = self.store.get(meeting_id)
        if not data:
            logger.warning(f"⚠ Rejection - approval not found for meeting: {meeting_id}")
            return {'success': False, 'message': 'Approval request not found'}
        
        data['status'] = 'rejected'
        data['rejected_by'] = user_name
        data['rejected_at'] = datetime.utcnow()
        
        logger.info(f"❌ Analysis rejected by {user_name} for: {data['meeting_subject']}")
        
        self.store.delete(meeting_id)
        return {'success': True, 'message': 'Analysis rejected - not saved to Salesforce'}
    
    def handle_edit_request(self, meeting_id):
        """
        Handle edit request - return an Adaptive Card for editing.
        """
        data = self.store.get(meeting_id)
        if not data:
            logger.warning(f"⚠ Edit request - approval not found for meeting: {meeting_id}")
            return None
        
        logger.info(f"✏️ Edit request for: {data['meeting_subject']}")
        return AdaptiveCardTemplates.edit_card(
            data['analysis_results'],
            meeting_id=meeting_id
        )
    
    def handle_save_edits(self, meeting_id, edited_data, user_name):
        """
        Handle save after editing - update analysis with user edits and save to Salesforce.
        """
        data = self.store.get(meeting_id)
        if not data:
            logger.warning(f"⚠ Save edits - approval not found for meeting: {meeting_id}")
            return {'success': False, 'message': 'Approval request not found'}
        
        analysis = data['analysis_results'].copy()
        # Use new schema: meeting_insight
        insight = analysis.get('meeting_insight', {})
        if not insight:
            insight = analysis
        # Apply user edits
        if edited_data.get('summary') is not None:
            insight['summary'] = edited_data['summary']
        if 'sentiment' not in insight:
            insight['sentiment'] = {}
        if edited_data.get('sentiment') is not None:
            insight['sentiment']['overall'] = edited_data['sentiment']
        if edited_data.get('positive_percentage') is not None:
            insight['sentiment']['positive_percentage'] = edited_data['positive_percentage']
        if edited_data.get('neutral_percentage') is not None:
            insight['sentiment']['neutral_percentage'] = edited_data['neutral_percentage']
        if edited_data.get('negative_percentage') is not None:
            insight['sentiment']['negative_percentage'] = edited_data['negative_percentage']
        if edited_data.get('positive_summary') is not None:
            insight['sentiment']['positive_summary'] = edited_data['positive_summary']
        if edited_data.get('neutral_summary') is not None:
            insight['sentiment']['neutral_summary'] = edited_data['neutral_summary']
        if edited_data.get('negative_summary') is not None:
            insight['sentiment']['negative_summary'] = edited_data['negative_summary']
        if edited_data.get('next_action') is not None:
            insight['next_action'] = edited_data['next_action']
        analysis['meeting_insight'] = insight
        data['analysis_results'] = analysis
        data['status'] = 'approved_with_edits'
        data['edited_by'] = user_name
        data['edited_at'] = datetime.utcnow()
        logger.info(f"💾 Saving edited analysis by {user_name} for: {data['meeting_subject']}")
        # Save to Salesforce
        from salesforce_client import salesforce_client
        success = salesforce_client.update_event_with_analysis(
            data['salesforce_event_id'], 
            analysis
        )
        self.store.save(meeting_id, data)  # Do not delete, keep for approval
        message = 'Edited analysis saved to Salesforce' if success else 'Failed to save edits'
        logger.info(f"{'✓' if success else '✗'} {message}")
        return {'success': success, 'message': message}
    
    def get_pending_count(self):
        """Get count of pending approval requests."""
        return len(self.store.list_pending())
    
    def get_approval(self, meeting_id):
        """Get the approval request for a meeting."""
        return self.store.get(meeting_id)
    
    def mark_approved(self, meeting_id, salesforce_event_id=None):
        """Mark an approval as approved."""
        data = self.store.get(meeting_id)
        if data:
            data['status'] = 'approved'
            data['approved_at'] = datetime.utcnow()
            if salesforce_event_id:
                data['salesforce_event_id'] = salesforce_event_id
            self.store.save(meeting_id, data)
            logger.info(f"✅ Marked as approved: {meeting_id}")
    
    def mark_rejected(self, meeting_id):
        """Mark an approval as rejected and remove it."""
        data = self.store.get(meeting_id)
        if data:
            subject = data.get('meeting_subject', meeting_id)
            self.store.delete(meeting_id)
            logger.info(f"❌ Marked as rejected and removed: {subject}")
    
    def get_pending_approvals(self):
        """Get list of all pending approval requests with details."""
        pending = []
        for d in self.store.list_pending():
            created_at = d.get('created_at')
            if isinstance(created_at, datetime):
                created_dt = created_at
            else:
                try:
                    created_dt = datetime.fromisoformat(str(created_at)) if created_at else datetime.utcnow()
                except Exception:
                    created_dt = datetime.utcnow()
            waiting_minutes = (datetime.utcnow() - created_dt).total_seconds() / 60
            pending.append({
                'meeting_id': d.get('meeting_id'),
                'meeting_subject': d.get('meeting_subject'),
                'created_at': created_dt.isoformat(),
                'waiting_duration_minutes': round(waiting_minutes, 1)
            })
        return pending


# Global approval handler instance
approval_handler = ApprovalHandler()
