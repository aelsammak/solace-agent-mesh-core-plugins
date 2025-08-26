"""
Utility functions for the Microsoft Teams Gateway component, including session ID generation,
Teams-specific formatting, and Bot Framework API call wrappers.
"""

import re
import json
import base64
import asyncio
from typing import TYPE_CHECKING, Optional, List, Dict, Any
from uuid import uuid4
from solace_ai_connector.common.log import log

if TYPE_CHECKING:
    from .component import TeamsGatewayComponent


def generate_a2a_session_id(conversation_id: str, reply_to_id: Optional[str], agent_name: str) -> str:
    """
    Generates a deterministic A2A session ID based on Teams context.
    Format: teams_{conversation_id}__{reply_to_id_sanitized}_agent_{agent_name}
    """
    if not all([conversation_id, agent_name]):
        raise ValueError(
            "Conversation ID and Agent Name are required to generate session ID."
        )
    
    # Use reply_to_id if available for threading, otherwise use conversation_id
    thread_id = reply_to_id or conversation_id
    thread_id_sanitized = thread_id.replace(":", "_").replace(";", "_").replace("=", "_")
    return f"teams_{conversation_id}__{thread_id_sanitized}_agent_{agent_name}"


def format_teams_markdown(text: str) -> str:
    """
    Formats text for Teams markdown support.
    Teams supports basic markdown but has some differences from standard markdown.
    """
    if not isinstance(text, str):
        return text

    try:
        # Teams supports basic markdown - no special conversion needed for most cases
        # But we can add Teams-specific enhancements here if needed
        return text
    except Exception as e:
        log.warning("[TeamsUtil:format_markdown] Error during formatting: %s", e)
        return text


def create_teams_adaptive_card(
    title: Optional[str] = None,
    text: Optional[str] = None,
    actions: Optional[List[Dict]] = None
) -> Dict:
    """
    Creates a basic Adaptive Card for Teams.
    """
    card = {
        "type": "AdaptiveCard",
        "version": "1.4",
        "body": []
    }
    
    if title:
        card["body"].append({
            "type": "TextBlock",
            "text": title,
            "weight": "Bolder",
            "size": "Medium"
        })
    
    if text:
        card["body"].append({
            "type": "TextBlock",
            "text": text,
            "wrap": True
        })
    
    if actions:
        card["actions"] = actions
    
    return card


def create_status_card(status_text: str, show_cancel_button: bool = False, cancel_data: Optional[Dict] = None) -> Dict:
    """
    Creates an Adaptive Card for status updates with optional cancel button.
    """
    actions = []
    
    if show_cancel_button and cancel_data:
        actions.append({
            "type": "Action.Submit",
            "title": "Cancel Request",
            "style": "destructive",
            "data": {
                "action": "cancel_request",
                **cancel_data
            }
        })
    
    return create_teams_adaptive_card(
        text=status_text,
        actions=actions if actions else None
    )


def create_feedback_card(feedback_data: Dict) -> Dict:
    """
    Creates an Adaptive Card for feedback collection (thumbs up/down).
    """
    actions = [
        {
            "type": "Action.Submit",
            "title": "👍",
            "data": {
                "action": "feedback",
                "rating": "positive",
                **feedback_data
            }
        },
        {
            "type": "Action.Submit", 
            "title": "👎",
            "data": {
                "action": "feedback",
                "rating": "negative",
                **feedback_data
            }
        }
    ]
    
    return create_teams_adaptive_card(
        text="How was my response?",
        actions=actions
    )


async def send_teams_message(
    component: "TeamsGatewayComponent",
    conversation_id: str,
    text: Optional[str] = None,
    adaptive_card: Optional[Dict] = None,
    reply_to_id: Optional[str] = None
) -> Optional[str]:
    """
    Sends a message to Teams using the Bot Framework.
    Returns the message ID if successful.
    """
    log_id = component.log_identifier
    
    try:
        from botbuilder.schema import Activity, ActivityTypes, ChannelAccount, ConversationAccount
        
        # Create activity
        activity = Activity(
            type=ActivityTypes.message,
            conversation=ConversationAccount(id=conversation_id),
            from_property=ChannelAccount(id=component.teams_app_id),
            text=text or "",
            reply_to_id=reply_to_id
        )
        
        if adaptive_card:
            from botbuilder.schema import Attachment
            activity.attachments = [
                Attachment(
                    content_type="application/vnd.microsoft.card.adaptive",
                    content=adaptive_card
                )
            ]
        
        # Send via bot framework adapter
        response = await component.send_activity(activity)
        
        if response and hasattr(response, 'id'):
            log.debug(
                "%s Successfully sent Teams message (ID: %s) to conversation %s",
                log_id,
                response.id,
                conversation_id,
            )
            return response.id
        else:
            log.error(
                "%s Teams message response missing ID. Response: %s",
                log_id,
                response,
            )
            return None
            
    except Exception as e:
        log.error(
            "%s Failed to send Teams message to conversation %s: %s",
            log_id,
            conversation_id,
            e,
        )
        return None


async def update_teams_message(
    component: "TeamsGatewayComponent",
    conversation_id: str,
    message_id: str,
    text: Optional[str] = None,
    adaptive_card: Optional[Dict] = None
):
    """
    Updates an existing Teams message.
    """
    log_id = component.log_identifier
    
    try:
        from botbuilder.schema import Activity, ActivityTypes, ChannelAccount, ConversationAccount
        
        # Create activity for update
        activity = Activity(
            type=ActivityTypes.message,
            id=message_id,
            conversation=ConversationAccount(id=conversation_id),
            from_property=ChannelAccount(id=component.teams_app_id),
            text=text or ""
        )
        
        if adaptive_card:
            from botbuilder.schema import Attachment
            activity.attachments = [
                Attachment(
                    content_type="application/vnd.microsoft.card.adaptive",
                    content=adaptive_card
                )
            ]
        
        # Update via bot framework adapter
        await component.update_activity(activity)
        
        log.debug(
            "%s Successfully updated Teams message %s in conversation %s",
            log_id,
            message_id,
            conversation_id,
        )
        
    except Exception as e:
        log.warning(
            "%s Failed to update Teams message %s in conversation %s: %s",
            log_id,
            message_id,
            conversation_id,
            e,
        )


async def handle_teams_file_upload(
    component: "TeamsGatewayComponent",
    file_attachment: Dict,
    max_file_size_mb: int = 20
) -> Optional[Dict]:
    """
    Handles file download from Teams attachment.
    Returns file info dict with content, or None if failed.
    """
    log_id = f"{component.log_identifier}[FileUpload]"
    
    try:
        from botbuilder.schema.teams import FileDownloadInfo
        import requests
        
        # Extract file info
        content = file_attachment.get("content", {})
        file_download = FileDownloadInfo().deserialize(content) if content else None
        file_name = file_attachment.get("name", "unknown_file")
        
        if not file_download or not file_download.download_url:
            log.warning("%s No download URL found for file %s", log_id, file_name)
            return None
        
        # Download file content
        response = requests.get(
            file_download.download_url, 
            allow_redirects=True, 
            timeout=30
        )
        response.raise_for_status()
        
        content_bytes = response.content
        file_size_mb = len(content_bytes) / (1024 * 1024)
        
        # Check file size
        if file_size_mb > max_file_size_mb:
            log.warning(
                "%s File %s exceeds size limit (%.2f MB > %d MB)",
                log_id,
                file_name,
                file_size_mb,
                max_file_size_mb
            )
            return None
        
        log.info(
            "%s Successfully downloaded file %s (%.2f MB)",
            log_id,
            file_name,
            file_size_mb
        )
        
        return {
            "name": file_name,
            "content": content_bytes,
            "size": len(content_bytes),
            "mime_type": getattr(file_download, 'file_type', 'application/octet-stream')
        }
        
    except Exception as e:
        log.error("%s Error downloading file %s: %s", log_id, file_name, e)
        return None


def extract_teams_user_info(activity: Dict) -> Dict[str, Any]:
    """
    Extracts user information from Teams activity for authentication.
    """
    from_info = activity.get("from", {})
    
    return {
        "id": from_info.get("aadObjectId") or from_info.get("id", "unknown"),
        "name": from_info.get("name", "Unknown User"),
        "teams_user_id": from_info.get("id"),
        "aad_object_id": from_info.get("aadObjectId"),
        "source": "teams_activity"
    }