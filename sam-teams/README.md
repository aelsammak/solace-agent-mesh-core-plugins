# Teams SAM Plugin

This plugin allows you to interact with Microsoft Teams channels and messages through the Solace Agent Mesh framework. It provides a way to send and receive messages and handle events from Teams using the Bot Framework.

## Installation

Once the plugin is installed (e.g., from PyPI or a local wheel file):
```bash
sam plugin add <your-new-component-name> --plugin sam-teams
```
This will create a new component configuration at `configs/plugins/<your-new-component-name-kebab-case>.yaml`.

## Prerequisites

1. **Azure Bot Service**: Create a Bot Framework application in Azure
2. **App Registration**: Register your application in Azure AD
3. **Teams App**: Create and configure a Teams app that uses your bot
4. **Permissions**: Configure appropriate permissions for your bot to access Teams

## Required Environment Variables

- `TEAMS_APP_ID`: Your Bot Framework App ID (from Azure Bot Service)
- `TEAMS_APP_PASSWORD`: Your Bot Framework App Password/Client Secret
- `TEAMS_LISTEN_PORT`: Port for the webhook server (default: 3978)

## Configuration

The plugin supports various configuration options including:

- Custom initial status messages
- File upload/download handling
- Teams-specific formatting options
- Authentication and authorization settings
- Adaptive Card customization

## Teams Features

- **Message Reception**: Receive messages from Teams channels and direct messages
- **File Handling**: Support for file uploads and downloads with Teams consent flow
- **Adaptive Cards**: Rich interactive card support
- **Threading**: Proper Teams conversation threading
- **Streaming Responses**: Real-time streaming of agent responses
- **Status Updates**: Live status indicators during processing