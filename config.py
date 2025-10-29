"""
Configuration management for M365 Copilot APIs
"""

import os
from typing import Optional, List
from dotenv import load_dotenv

# Load environment variables from .env file if it exists
load_dotenv()


class Config:
    """Configuration manager for M365 Copilot API client"""
    
    def __init__(self):
        """Initialize configuration from environment variables or defaults"""
        
        # Azure AD Application settings
        self.client_id = os.getenv("AZURE_CLIENT_ID", "")
        self.tenant_id = os.getenv("AZURE_TENANT_ID", "common")
        self.client_secret = os.getenv("AZURE_CLIENT_SECRET", "")  # Optional, for confidential clients
        
        # Authentication settings
        self.cache_file = os.getenv("TOKEN_CACHE_FILE", "token_cache.pkl")
        self.auth_method = os.getenv("AUTH_METHOD", "oauth")  # "oauth" or "token"
        
        # API settings
        self.api_version = os.getenv("GRAPH_API_VERSION", "v1.0")
        self.base_url = os.getenv("GRAPH_BASE_URL", "https://graph.microsoft.com")
        
        # Default scopes for Copilot operations
        self.default_scopes = self._parse_scopes(os.getenv("GRAPH_SCOPES", ""))
        
        # Search settings
        self.default_search_size = int(os.getenv("SEARCH_SIZE", "25"))
        self.default_entity_types = self._parse_list(os.getenv("SEARCH_ENTITY_TYPES", ""))
        
        # Logging settings
        self.log_level = os.getenv("LOG_LEVEL", "INFO")
        self.log_file = os.getenv("LOG_FILE", "")
    
    def _parse_scopes(self, scopes_string: str) -> List[str]:
        """Parse comma-separated scopes string or return defaults"""
        if scopes_string:
            return [s.strip() for s in scopes_string.split(",")]
        
        # Default scopes for Copilot functionality
        return [
            "User.Read",
            "Files.Read.All",
            "Sites.Read.All",
            "Mail.Read",
            "Calendars.Read",
            "Chat.Read",
            "ChannelMessage.Read.All",
            "OnlineMeetings.Read",
            "People.Read",
            "Group.Read.All",
            "ExternalItem.Read.All",
            "offline_access"
        ]
    
    def _parse_list(self, list_string: str) -> List[str]:
        """Parse comma-separated list string"""
        if list_string:
            return [item.strip() for item in list_string.split(",")]
        
        # Default entity types for search
        return ["driveItem", "message", "chatMessage", "event", "person", "externalItem"]
    
    def is_configured(self) -> bool:
        """Check if minimum configuration is present"""
        if self.auth_method == "oauth":
            return bool(self.client_id)
        return True
    
    def get_missing_config(self) -> List[str]:
        """Get list of missing required configuration items"""
        missing = []
        
        if self.auth_method == "oauth" and not self.client_id:
            missing.append("AZURE_CLIENT_ID")
        
        return missing
    
    def to_dict(self) -> dict:
        """Export configuration as dictionary"""
        return {
            "client_id": self.client_id,
            "tenant_id": self.tenant_id,
            "auth_method": self.auth_method,
            "api_version": self.api_version,
            "base_url": self.base_url,
            "default_scopes": self.default_scopes,
            "default_search_size": self.default_search_size,
            "default_entity_types": self.default_entity_types,
            "log_level": self.log_level
        }


# Global config instance
config = Config()
