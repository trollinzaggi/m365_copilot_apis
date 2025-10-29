"""
Microsoft 365 Copilot API Client
Supports semantic search and chat APIs with both token and OAuth authentication
"""

import msal
import requests
import json
import os
from typing import Optional, Dict, Any, List
from datetime import datetime, timedelta
from pathlib import Path
import pickle
import logging

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


class M365CopilotClient:
    """
    Client for Microsoft 365 Copilot APIs including semantic search and chat capabilities
    """
    
    def __init__(
        self,
        client_id: Optional[str] = None,
        tenant_id: str = "common",
        cache_file: str = "token_cache.pkl"
    ):
        """
        Initialize M365 Copilot Client
        
        Args:
            client_id: Azure AD Application ID (optional if using existing token)
            tenant_id: Azure AD Tenant ID (use 'common' for multi-tenant)
            cache_file: Path for token cache storage
        """
        self.client_id = client_id
        self.tenant_id = tenant_id
        self.cache_file = cache_file
        self.authority = f"https://login.microsoftonline.com/{tenant_id}"
        self.base_url = "https://graph.microsoft.com"
        
        # Authentication state
        self.access_token = None
        self.token_expiry = None
        self.msal_app = None
        self.token_cache = None
        self.current_account = None
        
        if client_id:
            self._initialize_msal()
    
    def _initialize_msal(self):
        """Initialize MSAL application for OAuth flow"""
        self.token_cache = self._load_token_cache()
        self.msal_app = msal.PublicClientApplication(
            client_id=self.client_id,
            authority=self.authority,
            token_cache=self.token_cache
        )
    
    def _load_token_cache(self) -> msal.SerializableTokenCache:
        """Load token cache from file"""
        cache = msal.SerializableTokenCache()
        if Path(self.cache_file).exists():
            try:
                with open(self.cache_file, "rb") as cache_file:
                    cache.deserialize(pickle.load(cache_file))
            except Exception as e:
                logger.warning(f"Could not load token cache: {e}")
        return cache
    
    def _save_token_cache(self):
        """Save token cache to file"""
        if self.token_cache and self.token_cache.has_state_changed:
            try:
                with open(self.cache_file, "wb") as cache_file:
                    pickle.dump(self.token_cache.serialize(), cache_file)
                self.token_cache.has_state_changed = False
            except Exception as e:
                logger.warning(f"Could not save token cache: {e}")
    
    def use_existing_token(self, access_token: str, expires_in_hours: int = 1) -> bool:
        """
        Use an existing access token (e.g., from Graph Explorer)
        
        Args:
            access_token: Bearer token from Graph Explorer or other source
            expires_in_hours: Hours until token expires (default: 1)
        
        Returns:
            bool: True if token is valid
        """
        self.access_token = access_token
        self.token_expiry = datetime.now() + timedelta(hours=expires_in_hours)
        
        # Validate token by making a test call
        try:
            user_info = self.make_graph_request("/v1.0/me")
            logger.info(f"Token validated. User: {user_info.get('displayName', 'Unknown')}")
            return True
        except Exception as e:
            logger.error(f"Token validation failed: {e}")
            self.access_token = None
            self.token_expiry = None
            raise
    
    def authenticate_oauth(self, scopes: Optional[List[str]] = None, force_refresh: bool = False) -> Dict[str, Any]:
        """
        Authenticate using OAuth interactive flow
        
        Args:
            scopes: List of permission scopes (uses Copilot defaults if None)
            force_refresh: Force new authentication even if cached token exists
        
        Returns:
            Dict containing token information
        """
        if not self.msal_app:
            raise Exception("Client ID required for OAuth authentication. Initialize client with client_id parameter.")
        
        # Default scopes for Copilot APIs
        if scopes is None:
            scopes = self._get_default_scopes()
        
        # Ensure offline_access for refresh tokens
        if "offline_access" not in scopes:
            scopes.append("offline_access")
        
        # Try silent authentication first
        if not force_refresh:
            accounts = self.msal_app.get_accounts()
            if accounts:
                try:
                    result = self.msal_app.acquire_token_silent(scopes, account=accounts[0])
                    if result and "access_token" in result:
                        self._process_oauth_result(result)
                        logger.info("Token acquired from cache")
                        return result
                except Exception as e:
                    logger.debug(f"Silent authentication failed: {e}")
        
        # Interactive authentication
        logger.info("Initiating interactive authentication")
        result = self.msal_app.acquire_token_interactive(
            scopes=scopes,
            prompt="select_account" if force_refresh else None
        )
        
        if "access_token" in result:
            self._process_oauth_result(result)
            logger.info("Authentication successful")
            return result
        else:
            error = result.get("error", "Unknown error")
            error_description = result.get("error_description", "No description available")
            raise Exception(f"Authentication failed: {error} - {error_description}")
    
    def _get_default_scopes(self) -> List[str]:
        """Get default scopes for Copilot APIs"""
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
    
    def _process_oauth_result(self, result: Dict[str, Any]):
        """Process OAuth authentication result"""
        self.access_token = result["access_token"]
        expires_in = result.get("expires_in", 3600)
        self.token_expiry = datetime.now() + timedelta(seconds=expires_in)
        
        if self.msal_app:
            accounts = self.msal_app.get_accounts()
            self.current_account = accounts[0] if accounts else None
        
        self._save_token_cache()
    
    def refresh_token(self, scopes: Optional[List[str]] = None) -> Dict[str, Any]:
        """
        Refresh the current access token
        
        Args:
            scopes: Scopes for the new token
        
        Returns:
            Dict containing new token information
        """
        if not self.msal_app or not self.current_account:
            raise Exception("No account available for token refresh")
        
        if scopes is None:
            scopes = self._get_default_scopes()
        
        result = self.msal_app.acquire_token_silent(
            scopes=scopes,
            account=self.current_account,
            force_refresh=True
        )
        
        if result and "access_token" in result:
            self._process_oauth_result(result)
            logger.info("Token refreshed successfully")
            return result
        else:
            raise Exception(f"Token refresh failed: {result.get('error_description', 'Unknown error')}")
    
    def is_authenticated(self) -> bool:
        """Check if client has a valid authentication token"""
        if not self.access_token:
            return False
        if self.token_expiry and datetime.now() >= self.token_expiry:
            return False
        return True
    
    def make_graph_request(
        self,
        endpoint: str,
        method: str = "GET",
        data: Optional[Dict] = None,
        params: Optional[Dict] = None,
        api_version: str = "v1.0"
    ) -> Any:
        """
        Make an authenticated request to Microsoft Graph API
        
        Args:
            endpoint: API endpoint path
            method: HTTP method
            data: Request body for POST/PATCH requests
            params: Query parameters
            api_version: API version (v1.0 or beta)
        
        Returns:
            JSON response from the API
        """
        if not self.is_authenticated():
            raise Exception("Not authenticated. Use use_existing_token() or authenticate_oauth() first.")
        
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Content-Type": "application/json",
            "ConsistencyLevel": "eventual"
        }
        
        # Construct URL
        if endpoint.startswith("http"):
            url = endpoint
        else:
            url = f"{self.base_url}/{api_version}{endpoint}"
        
        try:
            response = requests.request(
                method=method,
                url=url,
                headers=headers,
                json=data,
                params=params
            )
            response.raise_for_status()
            
            if response.content:
                return response.json()
            return None
            
        except requests.exceptions.HTTPError as e:
            error_message = f"Graph API request failed: {e}"
            if e.response:
                try:
                    error_detail = e.response.json()
                    error_message += f"\nError: {error_detail.get('error', {}).get('message', '')}"
                except:
                    error_message += f"\nResponse: {e.response.text}"
            logger.error(error_message)
            raise Exception(error_message)
    
    def semantic_search(
        self,
        query: str,
        entity_types: Optional[List[str]] = None,
        from_index: int = 0,
        size: int = 25,
        fields: Optional[List[str]] = None,
        enable_query_understanding: bool = True
    ) -> Dict[str, Any]:
        """
        Perform semantic search using Microsoft Graph Search API
        
        Args:
            query: Natural language search query
            entity_types: Types to search (driveItem, message, chatMessage, event, person, externalItem)
            from_index: Starting index for pagination
            size: Number of results to return
            fields: Specific fields to return
            enable_query_understanding: Enable AI query enhancements
        
        Returns:
            Dict containing search results
        """
        if entity_types is None:
            entity_types = ["driveItem", "message", "chatMessage", "event"]
        
        if fields is None:
            fields = ["id", "name", "createdDateTime", "lastModifiedDateTime", "webUrl"]
        
        search_request = {
            "requests": [
                {
                    "entityTypes": entity_types,
                    "query": {
                        "queryString": query
                    },
                    "from": from_index,
                    "size": size,
                    "fields": fields,
                    "sortProperties": [
                        {
                            "name": "relevance",
                            "isDescending": True
                        }
                    ]
                }
            ]
        }
        
        if enable_query_understanding:
            search_request["requests"][0]["query"]["queryTemplate"] = "{searchTerms}"
            search_request["requests"][0]["enableTopResults"] = True
        
        return self.make_graph_request("/search/query", method="POST", data=search_request)
    
    def search_external_content(
        self,
        query: str,
        connection_id: Optional[str] = None,
        size: int = 25
    ) -> Dict[str, Any]:
        """
        Search external content indexed via Graph connectors
        
        Args:
            query: Search query
            connection_id: Specific Graph connector ID to search
            size: Number of results
        
        Returns:
            Dict containing search results from external sources
        """
        search_request = {
            "requests": [
                {
                    "entityTypes": ["externalItem"],
                    "query": {
                        "queryString": query
                    },
                    "size": size
                }
            ]
        }
        
        if connection_id:
            search_request["requests"][0]["contentSources"] = [
                f"/external/connections/{connection_id}"
            ]
        
        return self.make_graph_request("/search/query", method="POST", data=search_request)
    
    def get_user_profile(self) -> Dict[str, Any]:
        """Get the current user's profile information"""
        return self.make_graph_request("/me")
    
    def get_user_licenses(self) -> Dict[str, Any]:
        """Get the current user's license information including Copilot licenses"""
        return self.make_graph_request("/me/licenseDetails")
    
    def get_recent_files(self, top: int = 25) -> Dict[str, Any]:
        """
        Get user's recently accessed files
        
        Args:
            top: Number of files to return
        
        Returns:
            Dict containing recent files
        """
        return self.make_graph_request(f"/me/drive/recent?$top={top}")
    
    def get_emails(self, top: int = 25, filter_query: Optional[str] = None) -> Dict[str, Any]:
        """
        Get user's emails
        
        Args:
            top: Number of emails to return
            filter_query: OData filter query
        
        Returns:
            Dict containing email messages
        """
        endpoint = f"/me/messages?$top={top}"
        if filter_query:
            endpoint += f"&$filter={filter_query}"
        return self.make_graph_request(endpoint)
    
    def get_teams_chats(self, top: int = 25) -> Dict[str, Any]:
        """
        Get user's Teams chat conversations
        
        Args:
            top: Number of chats to return
        
        Returns:
            Dict containing Teams chats
        """
        return self.make_graph_request(f"/me/chats?$top={top}")
    
    def get_calendar_events(self, top: int = 25, start_datetime: Optional[str] = None) -> Dict[str, Any]:
        """
        Get user's calendar events
        
        Args:
            top: Number of events to return
            start_datetime: Start date filter (ISO format)
        
        Returns:
            Dict containing calendar events
        """
        endpoint = f"/me/events?$top={top}"
        if start_datetime:
            endpoint += f"&$filter=start/dateTime ge '{start_datetime}'"
        return self.make_graph_request(endpoint)
    
    def get_trending_insights(self) -> Dict[str, Any]:
        """Get AI-powered trending content insights for the user"""
        return self.make_graph_request("/me/insights/trending", api_version="beta")
    
    def get_used_insights(self) -> Dict[str, Any]:
        """Get AI-powered insights on recently used content"""
        return self.make_graph_request("/me/insights/used", api_version="beta")
    
    def get_shared_insights(self) -> Dict[str, Any]:
        """Get AI-powered insights on shared content"""
        return self.make_graph_request("/me/insights/shared", api_version="beta")
    
    def list_graph_connectors(self) -> Dict[str, Any]:
        """List all configured Graph connectors for external content"""
        return self.make_graph_request("/external/connections")
    
    def get_connector_items(self, connection_id: str, top: int = 25) -> Dict[str, Any]:
        """
        Get items from a specific Graph connector
        
        Args:
            connection_id: Graph connector ID
            top: Number of items to return
        
        Returns:
            Dict containing external items
        """
        return self.make_graph_request(f"/external/connections/{connection_id}/items?$top={top}")
