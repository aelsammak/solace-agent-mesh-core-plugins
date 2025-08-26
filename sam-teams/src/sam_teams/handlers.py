"""
Event handlers for incoming Microsoft Teams events (messages, mentions).
Translates Teams activities into A2A task submissions.
"""

import asyncio
from typing import TYPE_CHECKING, Dict, Any, Optional
from solace_ai_connector.common.log import log
from .utils import (
    send_teams_message,
    create_status_card,
)

if TYPE_CHECKING:
    from .component import TeamsGatewayComponent


async def _process_teams_activity(
    component: "TeamsGatewayComponent", 
    activity: Dict[str, Any]
):
    """
    Common logic to process a Teams message activity.
    It calls the component's _translate_external_input method and then submits the task.
    """
    log_id = component.log_identifier
    task_id_for_ack: Optional[str] = None

    try:
        # Authenticate user from Teams activity
        user_identity = await component.authenticate_and_enrich_user(activity)
        if user_identity is None:
            log.warning("%s Teams user authentication failed. Denying request.", log_id)
            try:
                conversation_id = activity.get("conversation", {}).get("id")
                if conversation_id:
                    await send_teams_message(
                        component,
                        conversation_id,
                        text="Sorry, I could not authenticate your request. Please try again or contact support.",
                        reply_to_id=activity.get("id")
                    )
            except Exception as auth_err:
                log.error(
                    "%s Failed to send authentication error to Teams: %s",
                    log_id,
                    auth_err,
                )
            return

        log.info(
            "%s Authenticated Teams user identity: %s",
            log_id,
            user_identity.get("id", "unknown"),
        )

        # Translate external input to A2A format
        log.debug("%s Calling _translate_external_input for Teams activity...", log_id)
        target_agent_name, a2a_parts, external_request_context = (
            await component._translate_external_input(activity, user_identity)
        )
        log.info(
            "%s Translation complete. Target: %s, Parts: %d",
            log_id,
            target_agent_name,
            len(a2a_parts),
        )

        # Submit A2A task
        task_id_for_ack = await component.submit_a2a_task(
            target_agent_name=target_agent_name,
            a2a_parts=a2a_parts,
            external_request_context=external_request_context,
            user_identity=user_identity,
            is_streaming=True,
        )
        log.info(
            "%s Submitted A2A task %s for agent %s via GDK.",
            log_id,
            task_id_for_ack,
            target_agent_name,
        )

        # Track task for cancellation
        with component.context_lock:
            component.active_cancellable_tasks.add(task_id_for_ack)
        log.debug(
            "%s Added task %s to active_cancellable_tasks.", log_id, task_id_for_ack
        )

        # Send initial status message if configured
        if component.teams_initial_status_message:
            conversation_id = external_request_context.get("teams_conversation_id")
            reply_to_id = external_request_context.get("teams_reply_to_id")

            if not conversation_id:
                log.error(
                    "%s Missing conversation_id in external_request_context for ack. Cannot send.",
                    log_id,
                )
                return

            try:
                # Create status card with cancel button
                cancel_data = {
                    "task_id": task_id_for_ack,
                    "target_agent_name": target_agent_name,
                    "conversation_id": conversation_id,
                }
                
                status_card = create_status_card(
                    component.teams_initial_status_message,
                    show_cancel_button=True,
                    cancel_data=cancel_data
                )
                
                ack_message_id = await send_teams_message(
                    component=component,
                    conversation_id=conversation_id,
                    adaptive_card=status_card,
                    reply_to_id=reply_to_id,
                )
                
                if ack_message_id and task_id_for_ack:
                    component.set_status_message_id(task_id_for_ack, ack_message_id)
                    component.set_current_status(
                        task_id_for_ack, component.teams_initial_status_message
                    )
                    log.debug(
                        "%s Sent Teams acknowledgement for task %s with message ID: %s",
                        log_id,
                        task_id_for_ack,
                        ack_message_id,
                    )
                elif task_id_for_ack:
                    log.error(
                        "%s Failed to get message ID from Teams acknowledgement post for task %s.",
                        log_id,
                        task_id_for_ack,
                    )
            except Exception as ack_err:
                log.error(
                    "%s Failed to send Teams acknowledgement for task %s: %s",
                    log_id,
                    task_id_for_ack,
                    ack_err,
                )
        elif task_id_for_ack:
            component.set_status_message_id(task_id_for_ack, None)
            component.set_current_status(task_id_for_ack, None)
            log.debug(
                "%s No Teams initial status message configured for task %s. Status will be set on first update.",
                log_id,
                task_id_for_ack,
            )

    except ValueError as ve:
        log.warning("%s Input translation failed or event ignored: %s", log_id, ve)
        if "Cannot determine target agent" in str(ve):
            try:
                conversation_id = activity.get("conversation", {}).get("id")
                if conversation_id:
                    await send_teams_message(
                        component,
                        conversation_id,
                        text="Sorry, I couldn't determine which agent to send your request to.",
                        reply_to_id=activity.get("id")
                    )
            except Exception as err:
                log.error(
                    "%s Failed to send error message to Teams: %s", log_id, err
                )
                
    except PermissionError as pe:
        log.warning("%s Permission denied during task submission: %s", log_id, str(pe))
        try:
            conversation_id = activity.get("conversation", {}).get("id")
            if conversation_id:
                await send_teams_message(
                    component,
                    conversation_id,
                    text=f"Sorry, your request was denied: {str(pe)}",
                    reply_to_id=activity.get("id")
                )
        except Exception as err:
            log.error(
                "%s Failed to send permission error to Teams: %s", log_id, err
            )

    except Exception as e:
        log.exception(
            "%s Failed to process Teams activity and submit A2A task: %s", log_id, e
        )
        try:
            conversation_id = activity.get("conversation", {}).get("id")
            if conversation_id:
                await send_teams_message(
                    component,
                    conversation_id,
                    text=f"Sorry, I encountered an error processing your request: {e}",
                    reply_to_id=activity.get("id")
                )
        except Exception as err:
            log.error(
                "%s Failed to send submission error to Teams: %s", log_id, err
            )


async def handle_teams_message(
    component: "TeamsGatewayComponent", 
    activity: Dict[str, Any]
):
    """Handles message activities from Teams."""
    log_id = component.log_identifier
    
    # Check if it's a bot message (ignore our own messages)
    if activity.get("from", {}).get("id") == component.teams_app_id:
        log.debug("%s Ignoring message from bot itself.", log_id)
        return
    
    # Check if message has text or attachments
    text = activity.get("text", "").strip()
    attachments = activity.get("attachments", [])
    
    if not text and not attachments:
        log.debug("%s Ignoring empty message with no attachments.", log_id)
        return
    
    log.debug("%s Handling Teams message activity.", log_id)
    await _process_teams_activity(component, activity)


async def handle_teams_invoke(
    component: "TeamsGatewayComponent",
    activity: Dict[str, Any]
):
    """Handles invoke activities from Teams (like Adaptive Card actions)."""
    log_id = component.log_identifier
    
    activity_name = activity.get("name", "")
    activity_value = activity.get("value", {})
    
    log.debug(
        "%s Handling Teams invoke activity: %s", 
        log_id, 
        activity_name
    )
    
    # Handle different invoke types
    if activity_name == "composeExtension/query":
        # Handle compose extension queries if needed
        pass
    elif activity_name == "adaptiveCard/action":
        # Handle Adaptive Card actions
        await handle_adaptive_card_action(component, activity, activity_value)
    else:
        log.debug(
            "%s Unhandled invoke activity type: %s",
            log_id,
            activity_name
        )


async def handle_adaptive_card_action(
    component: "TeamsGatewayComponent",
    activity: Dict[str, Any],
    action_data: Dict[str, Any]
):
    """Handles Adaptive Card action submissions."""
    log_id = component.log_identifier
    
    action_type = action_data.get("action")
    
    if action_type == "cancel_request":
        await handle_cancel_request_action(component, activity, action_data)
    elif action_type == "feedback":
        await handle_feedback_action(component, activity, action_data)
    else:
        log.debug(
            "%s Unhandled Adaptive Card action: %s",
            log_id,
            action_type
        )


async def handle_cancel_request_action(
    component: "TeamsGatewayComponent",
    activity: Dict[str, Any],
    action_data: Dict[str, Any]
):
    """Handles task cancellation requests from Adaptive Cards."""
    log_id = f"{component.log_identifier}[CancelAction]"
    
    try:
        task_id = action_data.get("task_id")
        target_agent_name = action_data.get("target_agent_name")
        conversation_id = action_data.get("conversation_id")
        
        if not all([task_id, target_agent_name, conversation_id]):
            log.error(
                "%s Incomplete data in cancel action: %s",
                log_id,
                action_data,
            )
            return
            
        log.info(
            "%s Processing cancel request for Task ID: %s, Agent: %s",
            log_id,
            task_id,
            target_agent_name,
        )
        
        # Update status to show cancelling
        try:
            status_message_id = component.get_status_message_id(task_id)
            if status_message_id:
                cancel_status_card = create_status_card(
                    f"⏳ Cancelling request for task `{task_id}`..."
                )
                await component.update_teams_message(
                    conversation_id,
                    status_message_id,
                    adaptive_card=cancel_status_card
                )
        except Exception as ui_err:
            log.error(
                "%s Failed to update UI for cancel action: %s",
                log_id,
                ui_err,
            )
        
        # Send A2A cancel request
        try:
            target_topic, payload, user_properties = (
                component.core_a2a_service.cancel_task(
                    agent_name=target_agent_name,
                    task_id=task_id,
                    client_id=component.gateway_id,
                    user_id=component.gateway_id,
                )
            )
            component.publish_a2a_message(
                topic=target_topic, payload=payload, user_properties=user_properties
            )
            log.info(
                "%s A2A CancelTaskRequest sent for task %s to agent %s.",
                log_id,
                task_id,
                target_agent_name,
            )
        except Exception as cancel_err:
            log.exception(
                "%s Failed to send A2A CancelTaskRequest for task %s: %s",
                log_id,
                task_id,
                cancel_err,
            )
            # Update UI to show error
            try:
                if status_message_id:
                    error_card = create_status_card(
                        f"⚠️ Failed to send cancellation request for task `{task_id}`."
                    )
                    await component.update_teams_message(
                        conversation_id,
                        status_message_id,
                        adaptive_card=error_card
                    )
            except Exception:
                pass
            return
        
        # Remove from active tasks
        with component.context_lock:
            if task_id in component.active_cancellable_tasks:
                component.active_cancellable_tasks.remove(task_id)
                log.debug(
                    "%s Removed task %s from active_cancellable_tasks (cancel requested).",
                    log_id,
                    task_id,
                )
                
    except Exception as e:
        log.exception(
            "%s Unhandled error in handle_cancel_request_action: %s",
            log_id,
            e,
        )


async def handle_feedback_action(
    component: "TeamsGatewayComponent",
    activity: Dict[str, Any],
    action_data: Dict[str, Any]
):
    """Handles feedback submissions from Adaptive Cards."""
    log_id = f"{component.log_identifier}[FeedbackAction]"
    
    if not component.feedback_enabled:
        log.debug("%s Feedback not enabled, ignoring action.", log_id)
        return
    
    try:
        rating = action_data.get("rating")  # "positive" or "negative"
        task_id = action_data.get("task_id")
        
        log.info(
            "%s Received feedback: %s for task %s",
            log_id,
            rating,
            task_id
        )
        
        # Send feedback to external service if configured
        if component.feedback_post_url:
            import requests
            
            feedback_payload = {
                "task_id": task_id,
                "rating": rating,
                "timestamp": activity.get("timestamp"),
                "user": activity.get("from", {}).get("name"),
                "platform": "teams"
            }
            
            try:
                response = requests.post(
                    component.feedback_post_url,
                    json=feedback_payload,
                    headers=component.feedback_post_headers,
                    timeout=10
                )
                response.raise_for_status()
                log.info("%s Feedback sent successfully.", log_id)
            except Exception as post_err:
                log.error(
                    "%s Failed to post feedback: %s",
                    log_id,
                    post_err
                )
        
    except Exception as e:
        log.exception(
            "%s Error handling feedback action: %s",
            log_id,
            e
        )