"""
Custom Solace AI Connector App class for the Microsoft Teams Gateway.
Defines configuration schema and programmatically creates the TeamsGatewayComponent.
"""

from typing import Any, Dict, List
from solace_ai_connector.common.log import log
from solace_agent_mesh.gateway.base.app import (
    BaseGatewayApp,
)
from solace_agent_mesh.gateway.base.component import (
    BaseGatewayComponent,
)
from .component import TeamsGatewayComponent

info = {
    "class_name": "TeamsGatewayApp",
    "description": "Custom App class for the A2A Microsoft Teams Gateway with automatic subscription generation.",
}


class TeamsGatewayApp(BaseGatewayApp):
    """
    Custom App class for the A2A Microsoft Teams Gateway.
    - Extends BaseGatewayApp for common gateway functionalities.
    - Defines Teams-specific configuration parameters.
    """

    SPECIFIC_APP_SCHEMA_PARAMS: List[Dict[str, Any]] = [
        {
            "name": "teams_app_id",
            "required": True,
            "type": "string",
            "description": "Microsoft Teams Bot Framework App ID. Should use ${ENV_VAR}.",
        },
        {
            "name": "teams_app_password",
            "required": True,
            "type": "string",
            "description": "Microsoft Teams Bot Framework App Password/Client Secret. Should use ${ENV_VAR}.",
        },
        {
            "name": "teams_listen_port",
            "required": False,
            "type": "integer",
            "default": 3978,
            "description": "Port for the Teams webhook server.",
        },
        {
            "name": "default_agent_name",
            "required": False,
            "type": "string",
            "default": None,
            "description": "Default agent to route messages to if not specified via mention.",
        },
        {
            "name": "teams_initial_status_message",
            "required": False,
            "type": "string",
            "default": "Got it, thinking...",
            "description": "Message posted to Teams upon receiving a user request (set empty to disable).",
        },
        {
            "name": "teams_markdown_formatting",
            "required": False,
            "type": "boolean",
            "default": True,
            "description": "Enable Teams-specific markdown formatting for responses.",
        },
        {
            "name": "teams_max_file_size_mb",
            "required": False,
            "type": "integer",
            "default": 20,
            "description": "Maximum single file size in MB for uploads.",
        },
        {
            "name": "teams_max_total_file_size_mb",
            "required": False,
            "type": "integer",
            "default": 20,
            "description": "Maximum total file size in MB for all uploads in a message.",
        },
        {
            "name": "feedback_enabled",
            "required": False,
            "type": "boolean",
            "default": False,
            "description": "Enable thumbs up/down feedback buttons on final Teams messages.",
        },
        {
            "name": "feedback_post_url",
            "required": False,
            "type": "string",
            "default": None,
            "description": "URL to POST feedback results to (required if feedback_enabled is true).",
        },
        {
            "name": "feedback_post_headers",
            "required": False,
            "type": "object",
            "default": {},
            "description": "Optional HTTP headers to include in the feedback POST request.",
        },
        {
            "name": "system_purpose",
            "required": False,
            "type": "string",
            "default": "",
            "description": "Global system purpose for tasks initiated via this Teams gateway. This can be used by agents to understand the broader context of requests originating from Teams.",
        },
        {
            "name": "response_format",
            "required": False,
            "type": "string",
            "default": "",
            "description": "Global response format guidelines for tasks initiated via this Teams gateway. Agents can use this to tailor their responses appropriately for Teams.",
        },
    ]

    def __init__(self, app_info: Dict[str, Any], **kwargs):
        """
        Initializes the TeamsGatewayApp.
        Most setup is handled by BaseGatewayApp.
        """
        log.debug(
            "%s Initializing TeamsGatewayApp...",
            app_info.get("name", "TeamsGatewayApp"),
        )
        super().__init__(app_info=app_info, **kwargs)
        log.debug("%s TeamsGatewayApp initialization complete.", self.name)

    def _get_gateway_component_class(self) -> type[BaseGatewayComponent]:
        """
        Returns the specific gateway component class for this app.
        """
        return TeamsGatewayComponent