"""
Custom Solace AI Connector Component to host the Microsoft Teams Gateway logic.
Connects to Teams via Bot Framework, handles activities, interacts with CoreA2AService, and processes A2A messages.
"""

import asyncio
import base64
import json
import threading
from typing import Any, Dict, Optional, List, Tuple, Union, Set
from datetime import datetime, timezone

try:
    from botbuilder.core import (
        ActivityHandler, 
        TurnContext, 
        BotFrameworkAdapter,
        BotFrameworkAdapterSettings
    )
    from botbuilder.schema import (
        Activity,
        ActivityTypes, 
        ChannelAccount,
        ConversationAccount,
        Attachment
    )
    from botbuilder.schema.teams.additional_properties import ContentType
    from botbuilder.schema.teams import FileDownloadInfo
    from flask import Flask, request
    import requests

    BOT_FRAMEWORK_AVAILABLE = True
except ImportError:
    BOT_FRAMEWORK_AVAILABLE = False
    ActivityHandler = None
    TurnContext = None
    BotFrameworkAdapter = None
    Activity = None
    Flask = None
    requests = None

from solace_ai_connector.common.log import log
from solace_agent_mesh.gateway.base.component import BaseGatewayComponent
from solace_agent_mesh.common.types import (
    Part as A2APart,
    TextPart,
    FilePart,
    DataPart,
    FileContent,
    Task,
    TaskStatusUpdateEvent,
    TaskArtifactUpdateEvent,
    JSONRPCError,
    TaskState,
)
from solace_agent_mesh.agent.utils.artifact_helpers import save_artifact_with_metadata
from .utils import (
    generate_a2a_session_id,
    send_teams_message,
    update_teams_message,
    handle_teams_file_upload,
    create_status_card,
    create_feedback_card,
    format_teams_markdown,
    extract_teams_user_info,
)

info = {
    "class_name": "TeamsGatewayComponent",
    "description": (
        "Implements the A2A Microsoft Teams Gateway, inheriting from BaseGatewayComponent. "
        "Handles communication between Teams and the A2A agent ecosystem. "
        "Connects to Teams via Bot Framework webhook, translates messages, and processes A2A responses/updates. "
        "Configuration is defined in TeamsGatewayApp's app_config."
    ),
    "config_parameters": [],
    "input_schema": {
        "type": "object",
        "description": "Not typically used; component reacts to events from its input queue or Teams.",
        "properties": {},
    },
    "output_schema": {
        "type": "object",
        "description": "Not typically used; component publishes results to Teams or A2A.",
        "properties": {},
    },
}


class TeamsGatewayComponent(BaseGatewayComponent):
    """
    SAC Component implementing the A2A Microsoft Teams Gateway, inheriting from BaseGatewayComponent.
    """

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        log.info(
            "%s Initializing Teams Gateway Component (Post-Base)...",
            self.log_identifier,
        )

        if not BOT_FRAMEWORK_AVAILABLE:
            log.error(
                f"{self.log_identifier} Bot Framework libraries not found. Please install required dependencies."
            )
            raise ImportError("Bot Framework libraries not found.")

        try:
            # Teams-specific configuration
            self.teams_app_id = self.get_config("teams_app_id")
            self.teams_app_password = self.get_config("teams_app_password")
            self.teams_listen_port = self.get_config("teams_listen_port", 3978)
            self.default_agent_name = self.get_config("default_agent_name")
            self.teams_initial_status_message = self.get_config(
                "teams_initial_status_message", "Thinking..."
            )
            self.teams_markdown_formatting = self.get_config(
                "teams_markdown_formatting", True
            )
            self.teams_max_file_size_mb = self.get_config("teams_max_file_size_mb", 20)
            self.teams_max_total_file_size_mb = self.get_config("teams_max_total_file_size_mb", 20)
            self.feedback_enabled = self.get_config("feedback_enabled", False)
            self.feedback_post_url = self.get_config("feedback_post_url")
            self.feedback_post_headers = self.get_config("feedback_post_headers", {})

            if not self.teams_app_id or not self.teams_app_password:
                raise ValueError("Teams App ID and App Password are required.")
            
            log.info("%s Teams-specific configuration retrieved.", self.log_identifier)
        except Exception as e:
            log.error(
                "%s Failed to retrieve Teams-specific configuration: %s",
                self.log_identifier,
                e,
            )
            raise ValueError(
                f"Teams-specific configuration retrieval error: {e}"
            ) from e

        try:
            # Initialize Bot Framework components
            settings = BotFrameworkAdapterSettings(
                self.teams_app_id, 
                self.teams_app_password
            )
            self.adapter = BotFrameworkAdapter(settings)
            
            # Initialize state tracking
            self.task_teams_context: Dict[str, Dict[str, str]] = {}
            self.status_message_ids: Dict[str, Optional[str]] = {}
            self.content_message_ids: Dict[str, Optional[str]] = {}
            self.content_message_buffer: Dict[str, str] = {}
            self.current_status_text: Dict[str, Optional[str]] = {}
            self.active_cancellable_tasks: Set[str] = set()
            self.context_lock = threading.Lock()
            
            # Initialize Flask webhook server
            self.flask_app = Flask(__name__)
            self.flask_thread = None
            self.setup_webhook_routes()
            
            log.info("%s Bot Framework and Flask webhook initialized.", self.log_identifier)
        except Exception as e:
            log.exception(
                "%s Teams-specific initialization failed: %s", self.log_identifier, e
            )
            raise
        
        log.info(
            "%s Teams Gateway Component initialization complete.", self.log_identifier
        )

    def setup_webhook_routes(self):
        """Setup Flask routes for Teams webhook."""
        
        @self.flask_app.route("/api/messages", methods=["POST"])
        def handle_teams_webhook():
            """Handle incoming Teams activities."""
            try:
                # Get the activity from request
                activity_data = request.get_json()
                auth_header = request.headers.get("Authorization", "")
                
                if not activity_data:
                    return "", 400
                
                # Process the activity asynchronously
                asyncio.run_coroutine_threadsafe(
                    self.process_teams_activity(activity_data, auth_header),
                    self.async_loop
                )
                
                return "", 200
                
            except Exception as e:
                log.error(
                    "%s Error in Teams webhook handler: %s",
                    self.log_identifier,
                    e
                )
                return "", 500

    async def process_teams_activity(self, activity_data: Dict, auth_header: str):
        """Process a Teams activity through the Bot Framework adapter."""
        try:
            activity = Activity().deserialize(activity_data)
            
            # Create a simple bot handler
            bot_handler = TeamsActivityBot(self)
            
            # Process through adapter
            await self.adapter.process_activity(
                activity, 
                auth_header, 
                bot_handler.on_turn
            )
            
        except Exception as e:
            log.error(
                "%s Error processing Teams activity: %s",
                self.log_identifier,
                e
            )

    async def _extract_initial_claims(
        self, external_event_data: Dict
    ) -> Optional[Dict[str, Any]]:
        """
        Extracts the primary identity claims from a Teams activity.
        Uses the Teams user information for authentication.
        """
        log_id_prefix = f"{self.log_identifier}[ExtractClaims]"
        
        if not isinstance(external_event_data, dict):
            log.error(
                "%s Expected Teams activity dictionary, got %s",
                log_id_prefix,
                type(external_event_data),
            )
            return None

        try:
            user_info = extract_teams_user_info(external_event_data)
            
            if not user_info.get("id"):
                log.warning(
                    "%s Could not determine user ID from Teams activity.",
                    log_id_prefix,
                )
                return None
            
            log.info(
                "%s Successfully extracted user identity: %s",
                log_id_prefix,
                user_info.get("name", "Unknown"),
            )
            
            return user_info
            
        except Exception as e:
            log.warning(
                "%s Could not extract user claims from Teams activity: %s",
                log_id_prefix,
                e,
            )
            return None

    def _start_listener(self) -> None:
        """Start the Teams webhook listener."""
        log.info(
            "%s [_start_listener] Starting Teams webhook server...",
            self.log_identifier,
        )
        
        try:
            # Start Flask server in a separate thread
            self.flask_thread = threading.Thread(
                target=self._run_flask_server,
                daemon=True
            )
            self.flask_thread.start()
            
            log.info(
                "%s Teams webhook server started on port %d.",
                self.log_identifier,
                self.teams_listen_port
            )
        except Exception as e:
            log.error(
                "%s Cannot start Teams webhook server: %s",
                self.log_identifier,
                e
            )
            self.stop_signal.set()

    def _run_flask_server(self):
        """Run the Flask server."""
        try:
            self.flask_app.run(
                host='0.0.0.0',
                port=self.teams_listen_port,
                debug=False,
                use_reloader=False
            )
        except Exception as e:
            log.error(
                "%s Flask server error: %s",
                self.log_identifier,
                e
            )
            self.stop_signal.set()

    def _stop_listener(self) -> None:
        """Stop the Teams webhook listener."""
        log.info(
            "%s [_stop_listener] Stopping Teams webhook server...",
            self.log_identifier,
        )
        # Note: Flask server will stop when the main thread exits
        # In production, you might want to implement proper shutdown

    async def _translate_external_input(
        self, external_event: Any, authenticated_user_identity: Dict[str, Any]
    ) -> Tuple[str, List[A2APart], Dict[str, Any]]:
        """Translate Teams activity to A2A format."""
        log_id = f"{self.log_identifier}[TranslateInput]"
        activity: Dict = external_event
        
        # Extract activity details
        conversation_id = activity.get("conversation", {}).get("id")
        activity_id = activity.get("id")
        user_id = activity.get("from", {}).get("id")
        text = activity.get("text", "")
        attachments = activity.get("attachments", [])
        
        if not conversation_id or not activity_id or not user_id:
            log.warning("%s Missing critical context in Teams activity: %s", log_id, activity)
            raise ValueError("Missing critical Teams context (conversation, id, user)")
        
        log.info(
            "%s Translating Teams activity from User: %s, Conversation: %s, Activity: %s",
            log_id,
            user_id,
            conversation_id,
            activity_id,
        )
        
        # Determine target agent
        target_agent_name = self.default_agent_name
        if not target_agent_name:
            log.error("%s No target agent determined.", log_id)
            raise ValueError("Cannot determine target agent")
        
        # Generate session ID
        reply_to_id = activity.get("replyToId")
        a2a_session_id = generate_a2a_session_id(
            conversation_id, reply_to_id, target_agent_name
        )
        
        # Build A2A parts
        a2a_parts: List[A2APart] = []
        file_metadata_summary_parts: List[str] = []
        
        # Handle file attachments
        if attachments and self.shared_artifact_service:
            log.info("%s Found %d attachment(s). Processing...", log_id, len(attachments))
            user_id_for_artifacts = authenticated_user_identity.get("id")
            total_file_size = 0
            
            for attachment in attachments:
                content_type = attachment.get("contentType")
                
                # Handle file downloads
                if content_type == ContentType.FILE_DOWNLOAD_INFO:
                    file_info = await handle_teams_file_upload(
                        self, 
                        attachment, 
                        self.teams_max_file_size_mb
                    )
                    
                    if not file_info:
                        continue
                    
                    total_file_size += file_info["size"]
                    if total_file_size > (self.teams_max_total_file_size_mb * 1024 * 1024):
                        log.warning(
                            "%s Total file size exceeds limit. Skipping remaining files.",
                            log_id
                        )
                        break
                    
                    # Save to artifact service
                    try:
                        save_result = await save_artifact_with_metadata(
                            artifact_service=self.shared_artifact_service,
                            app_name=self.gateway_id,
                            user_id=user_id_for_artifacts,
                            session_id=a2a_session_id,
                            filename=file_info["name"],
                            content_bytes=file_info["content"],
                            mime_type=file_info["mime_type"],
                            metadata_dict={
                                "source": "teams_gateway_upload",
                                "original_filename": file_info["name"],
                                "teams_user_id": user_id,
                                "teams_conversation_id": conversation_id,
                                "teams_activity_id": activity_id,
                                "upload_timestamp_utc": datetime.now(timezone.utc).isoformat(),
                                "gateway_id": self.gateway_id,
                                "a2a_session_id": a2a_session_id,
                            },
                            timestamp=datetime.now(timezone.utc),
                        )
                        
                        if save_result["status"] in ["success", "partial_success"]:
                            data_version = save_result.get("data_version", 0)
                            artifact_uri = f"artifact://{self.gateway_id}/{user_id_for_artifacts}/{a2a_session_id}/{file_info['name']}?version={data_version}"
                            
                            file_content_a2a = FileContent(
                                name=file_info["name"],
                                mimeType=file_info["mime_type"],
                                uri=artifact_uri
                            )
                            a2a_parts.append(FilePart(file=file_content_a2a))
                            
                            file_metadata_summary_parts.append(
                                f"- {file_info['name']} ({file_info['mime_type']}, {file_info['size']} bytes, URI: {artifact_uri})"
                            )
                            
                            log.info(
                                "%s Created URI for uploaded file: %s", log_id, artifact_uri
                            )
                        else:
                            log.error(
                                "%s Failed to save artifact %s: %s",
                                log_id,
                                file_info["name"],
                                save_result.get("message"),
                            )
                    except Exception as e:
                        log.exception(
                            "%s Error saving artifact %s: %s", 
                            log_id, 
                            file_info["name"], 
                            e
                        )
        
        # Build final text content
        processed_text_for_a2a = text
        if file_metadata_summary_parts:
            summary_text = "The user uploaded the following file(s):\n" + "\n".join(
                file_metadata_summary_parts
            )
            processed_text_for_a2a = f"{summary_text}\n\nUser message: {text}"
        
        # Add text part if we have content
        if processed_text_for_a2a:
            a2a_parts.append(TextPart(text=processed_text_for_a2a))
        
        if not a2a_parts:
            log.warning(
                "%s No text or successfully processed files. Cannot create A2A message.",
                log_id,
            )
            raise ValueError("No content to send to agent")
        
        # Build external request context
        external_request_context = {
            "teams_conversation_id": conversation_id,
            "teams_activity_id": activity_id,
            "teams_reply_to_id": reply_to_id,
            "teams_user_id": user_id,
            "a2a_session_id": a2a_session_id,
            "app_name_for_artifacts": self.gateway_id,
            "user_id_for_artifacts": authenticated_user_identity.get("id"),
            "user_id_for_a2a": authenticated_user_identity.get("id"),
            "target_agent_name": target_agent_name,
        }
        
        log.debug(
            "%s Translation complete. Target: %s, Parts: %d",
            log_id,
            target_agent_name,
            len(a2a_parts),
        )
        
        return target_agent_name, a2a_parts, external_request_context

    async def _send_update_to_external(
        self,
        external_request_context: Dict[str, Any],
        event_data: Union[TaskStatusUpdateEvent, TaskArtifactUpdateEvent],
        is_final_chunk_of_update: bool,
    ) -> None:
        """Send streaming updates to Teams."""
        task_id = event_data.id
        log_id = f"{self.log_identifier}[SendUpdateExt:{task_id}]"
        
        # Extract Teams context
        conversation_id = external_request_context.get("teams_conversation_id")
        if not conversation_id:
            log.error("%s Missing Teams conversation ID in context.", log_id)
            return
        
        # Process the update based on event type
        text_to_display: Optional[str] = None
        status_signal_text: Optional[str] = None
        files_to_send: List[Dict] = []
        
        if isinstance(event_data, TaskStatusUpdateEvent):
            if (
                event_data.status
                and event_data.status.message
                and event_data.status.message.parts
            ):
                for part in event_data.status.message.parts:
                    if isinstance(part, TextPart):
                        if not is_final_chunk_of_update:
                            text_content = (
                                format_teams_markdown(part.text)
                                if self.teams_markdown_formatting
                                else part.text
                            )
                            text_to_display = text_content
                    elif isinstance(part, DataPart):
                        if part.data.get("a2a_signal_type") == "agent_status_message":
                            signal_text = part.data.get("text", "[Agent status update]")
                            status_signal_text = f"🤔 {signal_text}"
        
        elif isinstance(event_data, TaskArtifactUpdateEvent):
            if event_data.artifact and event_data.artifact.parts:
                for part in event_data.artifact.parts:
                    if isinstance(part, FilePart) and part.file:
                        file_info = {
                            "name": part.file.name or f"artifact_{task_id}",
                            "mime_type": part.file.mimeType,
                            "content": None,
                            "uri": None,
                        }
                        if part.file.bytes:
                            try:
                                file_info["content"] = base64.b64decode(part.file.bytes)
                            except Exception as e:
                                log.error(
                                    "%s Failed to decode base64 bytes for artifact '%s': %s",
                                    log_id,
                                    file_info["name"],
                                    e,
                                )
                        elif part.file.uri:
                            file_info["uri"] = part.file.uri
                        
                        if file_info["content"] or file_info["uri"]:
                            files_to_send.append(file_info)
        
        # Update Teams UI
        await self._update_teams_ui_state(
            task_id,
            external_request_context,
            text_to_display,
            files_to_send,
            status_signal_text,
            is_final_event=False,
        )

    async def _send_final_response_to_external(
        self, external_request_context: Dict[str, Any], task_data: Task
    ) -> None:
        """Send final response to Teams."""
        task_id = task_data.id
        log_id = f"{self.log_identifier}[SendFinalResponseExt:{task_id}]"
        
        final_status_text = "✅ Task complete."
        if task_data.status:
            if task_data.status.state == TaskState.FAILED:
                error_message = ""
                if task_data.status.message and task_data.status.message.parts:
                    for part in task_data.status.message.parts:
                        if isinstance(part, TextPart):
                            error_message = part.text
                            break
                final_status_text = f"❌ Error: Task failed. {error_message}".strip()
            elif task_data.status.state == TaskState.CANCELED:
                final_status_text = "🛑 Task canceled."
        
        await self._update_teams_ui_state(
            task_id,
            external_request_context,
            None,
            [],
            final_status_text,
            is_final_event=True,
        )

    async def _send_error_to_external(
        self, external_request_context: Dict[str, Any], error_data: JSONRPCError
    ) -> None:
        """Send error response to Teams."""
        task_id = external_request_context.get("a2a_task_id_for_event", "unknown_task_error")
        log_id = f"{self.log_identifier}[SendErrorExt:{task_id}]"
        
        error_text = f"💥 An error occurred: {error_data.message} (Code: {error_data.code})"
        
        await self._update_teams_ui_state(
            task_id,
            external_request_context,
            None,
            [],
            error_text,
            is_final_event=True,
        )

    async def _update_teams_ui_state(
        self,
        task_id: str,
        external_request_context: Dict[str, Any],
        text_to_display: Optional[str],
        files_to_send: List[Dict],
        status_signal_text: Optional[str],
        is_final_event: bool,
    ):
        """Update the Teams UI with current state."""
        log_id = f"{self.log_identifier}[UpdateTeamsUI:{task_id}]"
        conversation_id = external_request_context.get("teams_conversation_id")
        
        if not conversation_id:
            log.error("%s Missing Teams conversation ID. Cannot update UI.", log_id)
            return
        
        # Handle files
        for file_info in files_to_send:
            if file_info.get("content"):
                # For now, just send a message about the file
                # In a full implementation, you'd handle Teams file uploads
                file_text = f"📎 File available: {file_info['name']}"
                await send_teams_message(
                    self,
                    conversation_id,
                    text=file_text
                )
            elif file_info.get("uri"):
                uri_text = f"🔗 Artifact available: {file_info['name']} - {file_info['uri']}"
                await send_teams_message(
                    self,
                    conversation_id,
                    text=uri_text
                )
        
        # Handle status updates
        if status_signal_text:
            status_message_id = self.get_status_message_id(task_id)
            
            # Create cancel button for non-final events
            show_cancel = not is_final_event and task_id in self.active_cancellable_tasks
            cancel_data = None
            if show_cancel:
                cancel_data = {
                    "task_id": task_id,
                    "target_agent_name": external_request_context.get("target_agent_name"),
                    "conversation_id": conversation_id,
                }
            
            status_card = create_status_card(
                status_signal_text,
                show_cancel_button=show_cancel,
                cancel_data=cancel_data
            )
            
            if status_message_id:
                await update_teams_message(
                    self,
                    conversation_id,
                    status_message_id,
                    adaptive_card=status_card
                )
            else:
                new_status_id = await send_teams_message(
                    self,
                    conversation_id,
                    adaptive_card=status_card
                )
                if new_status_id:
                    self.set_status_message_id(task_id, new_status_id)
            
            self.set_current_status(task_id, status_signal_text)
        
        # Handle content updates
        if text_to_display is not None and not is_final_event:
            current_buffer = self.get_content_buffer(task_id)
            new_buffer = current_buffer + text_to_display
            self.set_content_buffer(task_id, new_buffer)
            
            content_message_id = self.get_content_message_id(task_id)
            display_text = new_buffer.strip() if new_buffer else " "
            
            if content_message_id:
                await update_teams_message(
                    self,
                    conversation_id,
                    content_message_id,
                    text=display_text
                )
            else:
                new_content_id = await send_teams_message(
                    self,
                    conversation_id,
                    text=display_text
                )
                if new_content_id:
                    self.set_content_message_id(task_id, new_content_id)
        
        # Handle final event cleanup and feedback
        if is_final_event:
            # Send any remaining buffered content
            final_content = self.get_content_buffer(task_id)
            if final_content:
                content_message_id = self.get_content_message_id(task_id)
                if content_message_id:
                    await update_teams_message(
                        self,
                        conversation_id,
                        content_message_id,
                        text=final_content.strip()
                    )
                else:
                    await send_teams_message(
                        self,
                        conversation_id,
                        text=final_content.strip()
                    )
            
            # Add feedback card if enabled
            if self.feedback_enabled:
                feedback_data = {
                    "task_id": task_id,
                    "session_id": external_request_context.get("a2a_session_id"),
                    "user_id": external_request_context.get("teams_user_id"),
                }
                feedback_card = create_feedback_card(feedback_data)
                await send_teams_message(
                    self,
                    conversation_id,
                    adaptive_card=feedback_card
                )
            
            # Cleanup state
            with self.context_lock:
                if task_id in self.active_cancellable_tasks:
                    self.active_cancellable_tasks.remove(task_id)
            self.remove_teams_context(task_id)

    # Helper methods for state management
    def get_status_message_id(self, task_id: str) -> Optional[str]:
        with self.context_lock:
            return self.status_message_ids.get(task_id)

    def set_status_message_id(self, task_id: str, message_id: Optional[str]):
        with self.context_lock:
            self.status_message_ids[task_id] = message_id

    def get_content_message_id(self, task_id: str) -> Optional[str]:
        with self.context_lock:
            return self.content_message_ids.get(task_id)

    def set_content_message_id(self, task_id: str, message_id: Optional[str]):
        with self.context_lock:
            self.content_message_ids[task_id] = message_id

    def get_content_buffer(self, task_id: str) -> str:
        with self.context_lock:
            return self.content_message_buffer.get(task_id, "")

    def set_content_buffer(self, task_id: str, content: str):
        with self.context_lock:
            self.content_message_buffer[task_id] = content

    def get_current_status(self, task_id: str) -> Optional[str]:
        with self.context_lock:
            return self.current_status_text.get(task_id)

    def set_current_status(self, task_id: str, status: Optional[str]):
        with self.context_lock:
            self.current_status_text[task_id] = status

    def remove_teams_context(self, task_id: str):
        with self.context_lock:
            self.task_teams_context.pop(task_id, None)
            self.status_message_ids.pop(task_id, None)
            self.content_message_ids.pop(task_id, None)
            self.content_message_buffer.pop(task_id, None)
            self.current_status_text.pop(task_id, None)

    async def send_activity(self, activity: Activity):
        """Send an activity via Bot Framework adapter."""
        # This would need proper implementation for sending activities
        # For now, this is a placeholder
        pass

    async def update_activity(self, activity: Activity):
        """Update an activity via Bot Framework adapter."""
        # This would need proper implementation for updating activities
        # For now, this is a placeholder
        pass

    def cleanup(self):
        """Cleanup Teams Gateway Component."""
        log.info(
            "%s Cleaning up Teams Gateway Component (Pre-Base)...", 
            self.log_identifier
        )
        super().cleanup()
        
        with self.context_lock:
            self.task_teams_context.clear()
            self.status_message_ids.clear()
            self.content_message_ids.clear()
            self.content_message_buffer.clear()
            self.current_status_text.clear()
            
        log.info("%s Teams Gateway Component cleanup finished.", self.log_identifier)


class TeamsActivityBot(ActivityHandler):
    """Bot handler for processing Teams activities."""
    
    def __init__(self, gateway_component: TeamsGatewayComponent):
        super().__init__()
        self.gateway = gateway_component

    async def on_message_activity(self, turn_context: TurnContext):
        """Handle message activities."""
        activity = turn_context.activity
        
        # Convert to dict for processing
        activity_dict = {
            "type": activity.type,
            "id": activity.id,
            "timestamp": activity.timestamp.isoformat() if activity.timestamp else None,
            "conversation": {
                "id": activity.conversation.id if activity.conversation else None
            },
            "from": {
                "id": activity.from_property.id if activity.from_property else None,
                "name": activity.from_property.name if activity.from_property else None,
                "aadObjectId": getattr(activity.from_property, 'aad_object_id', None) if activity.from_property else None
            },
            "text": activity.text,
            "attachments": [
                {
                    "contentType": att.content_type,
                    "content": att.content,
                    "name": att.name
                } for att in (activity.attachments or [])
            ],
            "replyToId": activity.reply_to_id
        }
        
        # Import here to avoid circular imports
        from . import handlers
        await handlers.handle_teams_message(self.gateway, activity_dict)

    async def on_invoke_activity(self, turn_context: TurnContext):
        """Handle invoke activities (Adaptive Card actions)."""
        activity = turn_context.activity
        
        # Convert to dict for processing
        activity_dict = {
            "type": activity.type,
            "name": activity.name,
            "value": activity.value,
            "from": {
                "id": activity.from_property.id if activity.from_property else None,
                "name": activity.from_property.name if activity.from_property else None
            },
            "conversation": {
                "id": activity.conversation.id if activity.conversation else None
            }
        }
        
        # Import here to avoid circular imports
        from . import handlers
        await handlers.handle_teams_invoke(self.gateway, activity_dict)
        
        # Return empty response for invoke activities
        return {"status": 200}