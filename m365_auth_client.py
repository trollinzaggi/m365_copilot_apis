import msal
import requests
import json
import os
from typing import Optional, Dict, Any, List
from datetime import datetime, timedelta
from pathlib import Path
import pickle
import logging
from enum import Enum

# Set up logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


class AuthMode(Enum):
    """Authentication modes"""
    EXISTING_TOKEN = "existing_token"  # Scenario 1: User provides token from Graph Explorer
    OAUTH_FLOW = "oauth_flow"          # Scenario 2: Interactive OAuth authentication


class M365Client:
    """
    Unified client for Microsoft 365 APIs supporting multiple authentication scenarios
    """
    
    def __init__(
        self,
        client_id: Optional[str] = None,
        tenant_id: str = "common",
        cache_file: str = "token_cache.pkl"
    ):
        """
        Initialize M365 Client
        
        Args:
            client_id: Azure AD App ID (required for OAuth, not needed for existing token)
            tenant_id: Tenant ID (default 'common' for multi-tenant)
            cache_file: File to cache tokens for OAuth flow
        """
        self.client_id = client_id
        self.tenant_id = tenant_id
        self.cache_file = cache_file
        self.authority = f"https://login.microsoftonline.com/{tenant_id}"
        
        # Authentication state
        self.auth_mode = None
        self.access_token = None
        self.token_expiry = None
        self.msal_app = None
        self.token_cache = None
        self.current_account = None
        
        # Initialize MSAL app if client_id provided (for OAuth scenario)
        if client_id:
            self._init_msal_app()
    
    def _init_msal_app(self):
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
    
    # ============================================
    # SCENARIO 1: Use existing token from Graph Explorer
    # ============================================
    
    def use_existing_token(self, access_token: str, expires_in_hours: int = 1):
        """
        Scenario 1: Use an existing access token (e.g., from Graph Explorer)
        
        Args:
            access_token: The access token copied from Graph Explorer or another source
            expires_in_hours: Hours until token expires (Graph Explorer tokens typically last 1 hour)
        
        Example:
            client = M365Client()
            client.use_existing_token("eyJ0eXAiOiJKV1QiLCJub25jZSI6...")
        """
        self.auth_mode = AuthMode.EXISTING_TOKEN
        self.access_token = access_token
        self.token_expiry = datetime.now() + timedelta(hours=expires_in_hours)
        
        logger.info("Using existing access token")
        logger.info(f"Token will be considered valid for {expires_in_hours} hour(s)")
        
        # Test the token and get user info
        try:
            user_info = self.get_current_user()
            logger.info(f"Token is valid. Authenticated as: {user_info.get('displayName', 'Unknown')}")
            return True
        except Exception as e:
            logger.error(f"Token validation failed: {e}")
            raise Exception("Invalid token or token lacks permissions to read user profile")
    
    # ============================================
    # SCENARIO 2: OAuth interactive authentication
    # ============================================
    
    def login_with_oauth(self, scopes: List[str] = None, force_login: bool = False) -> Dict[str, Any]:
        """
        Scenario 2: Authenticate user through OAuth flow
        
        Args:
            scopes: List of permission scopes to request
            force_login: Force new login even if cached token exists
        
        Example:
            client = M365Client(client_id="your-app-id")
            client.login_with_oauth(scopes=["User.Read", "Mail.Read"])
        """
        if not self.msal_app:
            raise Exception("Client ID required for OAuth flow. Initialize with client_id parameter.")
        
        self.auth_mode = AuthMode.OAUTH_FLOW
        
        # Default scopes if none provided
        if not scopes:
            scopes = [
                "User.Read",
                "Files.Read.All",
                "Mail.Read",
                "Sites.Read.All",
                "Chat.Read",
                "offline_access"
            ]
        
        # Add offline_access for refresh token if not present
        if "offline_access" not in scopes:
            scopes.append("offline_access")
        
        # Try to get token from cache first
        if not force_login:
            accounts = self.msal_app.get_accounts()
            if accounts:
                logger.info(f"Found cached account: {accounts[0]['username']}")
                try:
                    result = self.msal_app.acquire_token_silent(
                        scopes=scopes,
                        account=accounts[0]
                    )
                    if result and "access_token" in result:
                        logger.info("Retrieved token from cache")
                        self._process_oauth_result(result)
                        return result
                except Exception as e:
                    logger.warning(f"Silent token acquisition failed: {e}")
        
        # Interactive authentication
        logger.info("Starting interactive OAuth authentication...")
        logger.info("A browser window will open for you to sign in with your Microsoft 365 account")
        
        try:
            result = self.msal_app.acquire_token_interactive(
                scopes=scopes,
                prompt="select_account" if force_login else None
            )
            
            if "access_token" in result:
                self._process_oauth_result(result)
                logger.info(f"Successfully authenticated via OAuth")
                return result
            else:
                error = result.get('error', 'Unknown error')
                error_desc = result.get('error_description', 'No description')
                raise Exception(f"OAuth authentication failed: {error} - {error_desc}")
                
        except Exception as e:
            logger.error(f"OAuth authentication failed: {e}")
            raise
    
    def _process_oauth_result(self, result: Dict[str, Any]):
        """Process OAuth authentication result"""
        self.access_token = result["access_token"]
        expires_in = result.get("expires_in", 3600)
        self.token_expiry = datetime.now() + timedelta(seconds=expires_in)
        
        if self.msal_app:
            accounts = self.msal_app.get_accounts()
            self.current_account = accounts[0] if accounts else None
        
        self._save_token_cache()
    
    # ============================================
    # Common API methods (work with both scenarios)
    # ============================================
    
    def is_authenticated(self) -> bool:
        """Check if client has a valid token"""
        if not self.access_token:
            return False
        if self.token_expiry and datetime.now() >= self.token_expiry:
            logger.warning("Token has expired")
            return False
        return True
    
    def refresh_token_if_needed(self, scopes: List[str] = None):
        """
        Refresh token if using OAuth and token is expired/expiring soon
        """
        if self.auth_mode != AuthMode.OAUTH_FLOW:
            logger.warning("Token refresh only available for OAuth flow")
            return False
        
        if not self.msal_app or not self.current_account:
            logger.warning("No account available for token refresh")
            return False
        
        # Check if token needs refresh (expires in less than 5 minutes)
        if self.token_expiry and (self.token_expiry - datetime.now()).total_seconds() < 300:
            logger.info("Token expiring soon, refreshing...")
            
            if not scopes:
                scopes = ["User.Read", "Files.Read.All", "Mail.Read", "Sites.Read.All", "Chat.Read"]
            
            result = self.msal_app.acquire_token_silent(
                scopes=scopes,
                account=self.current_account,
                force_refresh=True
            )
            
            if result and "access_token" in result:
                self._process_oauth_result(result)
                logger.info("Token refreshed successfully")
                return True
            else:
                logger.error("Token refresh failed")
                return False
        
        return True
    
    def make_graph_call(
        self,
        endpoint: str,
        method: str = "GET",
        data: Optional[Dict] = None,
        api_version: str = "v1.0",
        full_url: Optional[str] = None
    ) -> Any:
        """
        Make an authenticated call to Microsoft Graph API
        
        Args:
            endpoint: API endpoint (e.g., "/me", "/me/messages")
            method: HTTP method
            data: Request body for POST/PATCH requests
            api_version: API version
            full_url: Full URL (overrides endpoint and api_version)
        """
        if not self.is_authenticated():
            raise Exception("Not authenticated. Please use use_existing_token() or login_with_oauth()")
        
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Content-Type": "application/json"
        }
        
        url = full_url or f"https://graph.microsoft.com/{api_version}{endpoint}"
        
        try:
            if method == "GET":
                response = requests.get(url, headers=headers)
            elif method == "POST":
                response = requests.post(url, headers=headers, json=data)
            elif method == "PATCH":
                response = requests.patch(url, headers=headers, json=data)
            elif method == "DELETE":
                response = requests.delete(url, headers=headers)
            else:
                raise ValueError(f"Unsupported method: {method}")
            
            response.raise_for_status()
            
            if response.content:
                return response.json()
            return None
            
        except requests.exceptions.HTTPError as e:
            error_detail = e.response.text if e.response else 'No response'
            logger.error(f"Graph API call failed: {e}")
            logger.error(f"Response: {error_detail}")
            raise Exception(f"API call failed: {error_detail}")
    
    def get_current_user(self) -> Dict[str, Any]:
        """Get current user information"""
        return self.make_graph_call("/me")
    
    def search(
        self,
        query: str,
        entity_types: List[str] = None,
        limit: int = 25
    ) -> Dict[str, Any]:
        """
        Search across Microsoft 365 content
        
        Args:
            query: Search query
            entity_types: Types to search (e.g., ['message', 'driveItem', 'chatMessage'])
            limit: Maximum results per type
        """
        if not entity_types:
            entity_types = ['message', 'driveItem', 'site']
        
        search_request = {
            "requests": [
                {
                    "entityTypes": entity_types,
                    "query": {
                        "queryString": query
                    },
                    "size": limit
                }
            ]
        }
        
        return self.make_graph_call("/search/query", method="POST", data=search_request)
    
    def get_emails(self, top: int = 10, search_filter: Optional[str] = None) -> Dict[str, Any]:
        """Get user's emails"""
        endpoint = f"/me/messages?$top={top}"
        if search_filter:
            endpoint += f"&$filter={search_filter}"
        return self.make_graph_call(endpoint)
    
    def get_files(self, top: int = 10) -> Dict[str, Any]:
        """Get user's recent files"""
        return self.make_graph_call(f"/me/drive/recent?$top={top}")
    
    def get_teams_chats(self, top: int = 10) -> Dict[str, Any]:
        """Get user's Teams chats"""
        return self.make_graph_call(f"/me/chats?$top={top}")
