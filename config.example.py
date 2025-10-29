"""
Configuration file for M365 Copilot API Explorer
Copy this file to config.py and update with your values
"""

import os
from typing import List

# Azure AD Configuration
AZURE_CLIENT_ID = os.getenv("AZURE_CLIENT_ID", "your-client-id-here")
AZURE_TENANT_ID = os.getenv("AZURE_TENANT_ID", "common")  # Use 'common' for multi-tenant

# Optional: Client secret for confidential client flows
AZURE_CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET", None)

# Token cache configuration
TOKEN_CACHE_FILE = "token_cache.pkl"

# API Configuration
DEFAULT_API_VERSION = "v1.0"
BETA_API_VERSION = "beta"  # Required for many Copilot features

# Default permission scopes
DEFAULT_SCOPES = [
    "User.Read",
    "Files.Read.All",
    "Mail.Read",
    "Sites.Read.All",
    "Chat.Read",
    "ChannelMessage.Read.All",
    "offline_access"
]

# Copilot-specific scopes
COPILOT_SCOPES = [
    "ExternalItem.Read.All",
    "SearchConfiguration.Read.All",
    "ChannelMessage.Read.All"
]

# Search configuration
DEFAULT_SEARCH_LIMIT = 25
DEFAULT_ENTITY_TYPES = ["message", "driveItem", "chatMessage", "site"]

# Copilot configuration
COPILOT_FEATURES = {
    "semantic_search": True,
    "query_understanding": True,
    "include_insights": True,
    "enable_aggregations": True
}

# Rate limiting (requests per minute)
RATE_LIMIT = 60

# Logging configuration
LOG_LEVEL = "INFO"
LOG_FILE = "m365_api_explorer.log"

# Graph Explorer token (for testing only - DO NOT commit with real token!)
GRAPH_EXPLORER_TOKEN = os.getenv("GRAPH_EXPLORER_TOKEN", None)

# Timeout settings (in seconds)
REQUEST_TIMEOUT = 30
TOKEN_REFRESH_THRESHOLD = 300  # Refresh token if expires in less than 5 minutes

# Feature flags
FEATURES = {
    "enable_copilot": True,
    "enable_external_connections": True,
    "enable_semantic_index": True,
    "enable_chat_api": False,  # Requires additional setup
    "cache_search_results": True,
    "auto_refresh_token": True
}

# External connections (Graph Connectors)
EXTERNAL_CONNECTIONS = []  # Will be populated dynamically

# User preferences
USER_PREFERENCES = {
    "default_search_scope": ["email", "files", "teams"],
    "results_per_page": 10,
    "show_relevance_scores": True,
    "show_summaries": True
}

# Error handling
MAX_RETRY_ATTEMPTS = 3
RETRY_DELAY_SECONDS = 2

# Development settings
DEBUG_MODE = os.getenv("DEBUG", "False").lower() == "true"
SAVE_API_RESPONSES = DEBUG_MODE  # Save API responses for debugging

# Authentication preferences
AUTH_METHOD_PREFERENCE = "oauth"  # "token" or "oauth"
FORCE_LOGIN = False  # Force new login even if cached token exists

# API endpoints (rarely need to change these)
GRAPH_BASE_URL = "https://graph.microsoft.com"
LOGIN_BASE_URL = "https://login.microsoftonline.com"
