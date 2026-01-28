class AdaptiveCardTemplates:
    @staticmethod
    def transcript_approval_card(analysis_results, meeting_subject="Meeting", meeting_id=None):
        # Use new schema: analysis_results["meeting_insight"], analysis_results["discussed_products_funds"]
        insight = analysis_results.get("meeting_insight", {})
        products = analysis_results.get("discussed_products_funds", [])
        # Action items are not in new schema, so show products/funds as action items for now
        action_items_list = []
        for item in products:
            action_items_list.append({
                "type": "TextBlock",
                "text": f"• {item.get('product', 'N/A')} ({item.get('sentiment', {}).get('overall', 'N/A')})",
                "wrap": True
            })
            # Show asset class/levels if present
            details = []
            for level in ["level_1", "level_5"]:
                val = item.get(level, "")
                if val:
                    details.append(f"{level.replace('_', ' ').title()}: {val}")
            if details:
                action_items_list.append({
                    "type": "TextBlock",
                    "text": "  " + ", ".join(details),
                    "size": "Small",
                    "color": "Accent",
                    "spacing": "None"
                })
        if not action_items_list:
            action_items_list = [{"type": "TextBlock", "text": "None identified", "isSubtle": True}]

        topics_text = insight.get("summary", "None")[:80]  # No topics in new schema, show summary preview

        sentiment = insight.get('sentiment', {})
        sentiment_timeline = insight.get('sentiment_timeline', [])
        # Timeline as bulleted list
        timeline_blocks = []
        if sentiment_timeline:
            timeline_blocks.append({"type": "TextBlock", "text": "Sentiment Timeline", "weight": "Bolder", "size": "Medium", "spacing": "Medium"})
            for seg in sentiment_timeline:
                seg_text = f"{seg.get('start_time', '')}-{seg.get('end_time', '')}: {seg.get('sentiment', '')} ({seg.get('topic', '')})"
                timeline_blocks.append({"type": "TextBlock", "text": seg_text, "wrap": True, "spacing": "None", "size": "Small"})
        return {
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json", "type": "AdaptiveCard", "version": "1.4",
            "body": [
                {"type": "TextBlock", "text": "📊 Meeting Analysis Ready", "weight": "Bolder", "size": "Large"},
                {"type": "TextBlock", "text": meeting_subject, "isSubtle": True, "spacing": "None"},
                {"type": "TextBlock", "text": "⚠️ APPROVAL REQUIRED: Review before saving to Salesforce", "wrap": True, "spacing": "Medium", "color": "Warning", "weight": "Bolder"},
                {"type": "Container", "style": "emphasis", "items": [
                    {"type": "TextBlock", "text": "Summary", "weight": "Bolder", "size": "Medium"},
                    {"type": "TextBlock", "text": insight.get('summary', 'N/A'), "wrap": True}
                ], "spacing": "Medium"},
                {"type": "FactSet", "facts": [
                    {"title": "Sentiment:", "value": f"{sentiment.get('overall', 'N/A')} ({sentiment.get('confidence', 0):.0%})"},
                    {"title": "Positive %:", "value": f"{sentiment.get('positive_percentage', 0)}%"},
                    {"title": "Neutral %:", "value": f"{sentiment.get('neutral_percentage', 0)}%"},
                    {"title": "Negative %:", "value": f"{sentiment.get('negative_percentage', 0)}%"},
                    {"title": "Next Action:", "value": insight.get('next_action', '') or 'N/A'},
                    {"title": "Products/Funds:", "value": str(len(products))}
                ], "spacing": "Medium"},
                {"type": "Container", "spacing": "Small", "items": [
                    {"type": "TextBlock", "text": "Sentiment Summary", "weight": "Bolder", "size": "Medium"},
                    {"type": "TextBlock", "text": f"✅ Positive: {sentiment.get('positive_summary', '') or 'N/A'}", "wrap": True},
                    {"type": "TextBlock", "text": f"⚪ Neutral: {sentiment.get('neutral_summary', '') or 'N/A'}", "wrap": True},
                    {"type": "TextBlock", "text": f"🔴 Negative: {sentiment.get('negative_summary', '') or 'N/A'}", "wrap": True}
                ]},
                *timeline_blocks,
                {"type": "Container", "items": [{"type": "TextBlock", "text": "Products & Funds", "weight": "Bolder", "size": "Medium"}] + action_items_list}
            ],
            "actions": [
                {"type": "Action.Execute", "title": "✅ Approve", "verb": "approve", "style": "positive", "data": {"action": "approve", "meeting_id": meeting_id}},
                {"type": "Action.Execute", "title": "✏️ Edit", "verb": "edit", "data": {"action": "edit", "meeting_id": meeting_id}},
                {"type": "Action.Execute", "title": "❌ Reject", "verb": "reject", "style": "destructive", "data": {"action": "reject", "meeting_id": meeting_id}}
            ]
        }
    
    @staticmethod
    def edit_card(analysis_results, meeting_id=None):
        insight = analysis_results.get("meeting_insight")
        if not insight:
            insight = analysis_results  # fallback for legacy/flat
        sentiment = insight.get('sentiment', {})
        sentiment_timeline = insight.get('sentiment_timeline', [])
        timeline_blocks = []
        if sentiment_timeline:
            timeline_blocks.append({"type": "TextBlock", "text": "Sentiment Timeline", "weight": "Bolder", "size": "Medium", "spacing": "Medium"})
            for seg in sentiment_timeline:
                seg_text = f"{seg.get('start_time', '')}-{seg.get('end_time', '')}: {seg.get('sentiment', '')} ({seg.get('topic', '')})"
                timeline_blocks.append({"type": "TextBlock", "text": seg_text, "wrap": True, "spacing": "None", "size": "Small"})
        return {
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json", "type": "AdaptiveCard", "version": "1.4",
            "body": [
                {"type": "TextBlock", "text": "✏️ Edit Analysis", "weight": "Bolder", "size": "Large"},
                {"type": "Input.Text", "id": "summary", "label": "Summary", "isMultiline": True, "value": insight.get('summary', ''), "maxLength": 5000},
                {"type": "Input.ChoiceSet", "id": "sentiment", "label": "Sentiment", "value": sentiment.get('overall', 'Neutral'),
                 "choices": [{"title": "Positive", "value": "Positive"}, {"title": "Neutral", "value": "Neutral"}, {"title": "Negative", "value": "Negative"}]},
                {"type": "Input.Number", "id": "positive_percentage", "label": "Positive %", "value": sentiment.get('positive_percentage', 0), "min": 0, "max": 100},
                {"type": "Input.Number", "id": "neutral_percentage", "label": "Neutral %", "value": sentiment.get('neutral_percentage', 0), "min": 0, "max": 100},
                {"type": "Input.Number", "id": "negative_percentage", "label": "Negative %", "value": sentiment.get('negative_percentage', 0), "min": 0, "max": 100},
                {"type": "Input.Text", "id": "positive_summary", "label": "Positive Summary", "isMultiline": True, "value": sentiment.get('positive_summary', ''), "maxLength": 1000},
                {"type": "Input.Text", "id": "neutral_summary", "label": "Neutral Summary", "isMultiline": True, "value": sentiment.get('neutral_summary', ''), "maxLength": 1000},
                {"type": "Input.Text", "id": "negative_summary", "label": "Negative Summary", "isMultiline": True, "value": sentiment.get('negative_summary', ''), "maxLength": 1000},
                {"type": "Input.Text", "id": "next_action", "label": "Next Action", "value": insight.get('next_action', '') or ''},
                *timeline_blocks
            ],
            "actions": [
                {"type": "Action.Execute", "title": "💾 Save", "verb": "saveEdits", "style": "positive", "data": {"action": "saveEdits", "meeting_id": meeting_id}},
                {"type": "Action.Execute", "title": "Cancel", "verb": "cancel", "data": {"action": "cancel", "meeting_id": meeting_id}}
            ]
        }
    
    @staticmethod
    def approved_card(meeting_subject="Meeting"):
        return {"$schema": "http://adaptivecards.io/schemas/adaptive-card.json", "type": "AdaptiveCard", "version": "1.4",
                "body": [{"type": "TextBlock", "text": "✅ Approved", "weight": "Bolder", "size": "Large", "color": "Good"},
                         {"type": "TextBlock", "text": f"Analysis for '{meeting_subject}' saved to Salesforce.", "wrap": True}]}
    
    @staticmethod
    def rejected_card():
        return {"$schema": "http://adaptivecards.io/schemas/adaptive-card.json", "type": "AdaptiveCard", "version": "1.4",
                "body": [{"type": "TextBlock", "text": "❌ Rejected", "weight": "Bolder", "size": "Large", "color": "Attention"},
                         {"type": "TextBlock", "text": "Analysis not saved to Salesforce.", "wrap": True}]}
