import msal
import requests
import json
import os
from typing import Optional, Dict, Any, List, Union
from datetime import datetime, timedelta
from dataclasses import dataclass
import logging
from enum import Enum

# Set up logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


@dataclass
class CopilotSearchRequest:
    """Structure for Copilot Search API requests"""
    query: str
    entity_types: List[str] = None
    content_sources: List[str] = None
    enable_copilot_interpretation: bool = True
    include_copilot_suggestions: bool = True


class M365CopilotClient:
    """
    Client specifically for Microsoft 365 Copilot APIs
    Handles both Search and Chat capabilities with Copilot enhancements
    """
    
    def __init__(self):
        """Initialize the M365 Copilot Client"""
        self.access_token = None
        self.token_expiry = None
        self.msal_app = None
        self.client_id = None
        self.tenant_id = "common"
        self.copilot_enabled = False
        
        # Copilot-specific endpoints
        self.graph_base_url = "https://graph.microsoft.com"
        self.search_api_version = "beta"  # Copilot features often in beta
        
    def use_existing_token(self, access_token: str, expires_in_hours: int = 1):
        """
        Scenario 1: Use an existing access token from Graph Explorer
        
        Args:
            access_token: Token from Graph Explorer with Copilot permissions
            expires_in_hours: Token validity period
        """
        self.access_token = access_token
        self.token_expiry = datetime.now() + timedelta(hours=expires_in_hours)
        
        logger.info("Using existing access token")
        
        # Validate token and check Copilot permissions
        try:
            user_info = self._make_request("/me")
            logger.info(f"✓ Authenticated as: {user_info.get('displayName', 'Unknown')}")
            
            # Check if user has Copilot license
            self._check_copilot_license()
            return True
            
        except Exception as e:
            logger.error(f"Token validation failed: {e}")
            raise
    
    def login_with_oauth(self, client_id: str, tenant_id: str = "common") -> Dict[str, Any]:
        """
        Scenario 2: OAuth authentication for Copilot APIs
        
        Args:
            client_id: Azure AD App Client ID
            tenant_id: Tenant ID
        """
        self.client_id = client_id
        self.tenant_id = tenant_id
        authority = f"https://login.microsoftonline.com/{tenant_id}"
        
        # Scopes needed for Copilot APIs
        scopes = [
            "https://graph.microsoft.com/User.Read",
            "https://graph.microsoft.com/Files.Read.All",
            "https://graph.microsoft.com/Sites.Read.All",
            "https://graph.microsoft.com/Mail.Read",
            "https://graph.microsoft.com/Calendars.Read",
            "https://graph.microsoft.com/Chat.Read",
            "https://graph.microsoft.com/ChannelMessage.Read.All",
            "https://graph.microsoft.com/ExternalItem.Read.All",  # For Graph connectors
            "https://graph.microsoft.com/SearchConfiguration.Read.All",
            "offline_access"
        ]
        
        self.msal_app = msal.PublicClientApplication(
            client_id=client_id,
            authority=authority
        )
        
        logger.info("Starting OAuth authentication for Copilot APIs...")
        
        # Try silent auth first
        accounts = self.msal_app.get_accounts()
        if accounts:
            result = self.msal_app.acquire_token_silent(scopes, account=accounts[0])
            if result and "access_token" in result:
                logger.info("Token acquired from cache")
                self.access_token = result["access_token"]
                self.token_expiry = datetime.now() + timedelta(seconds=result.get("expires_in", 3600))
                self._check_copilot_license()
                return result
        
        # Interactive auth
        result = self.msal_app.acquire_token_interactive(scopes=scopes)
        
        if "access_token" in result:
            self.access_token = result["access_token"]
            self.token_expiry = datetime.now() + timedelta(seconds=result.get("expires_in", 3600))
            logger.info("✓ OAuth authentication successful")
            self._check_copilot_license()
            return result
        else:
            raise Exception(f"OAuth failed: {result.get('error_description', 'Unknown error')}")
    
    def _check_copilot_license(self):
        """Check if user has Copilot license/capabilities"""
        try:
            # Check user's service plans for Copilot
            user_licenses = self._make_request("/me/licenseDetails")
            
            copilot_plans = [
                "Microsoft_365_Copilot",
                "Microsoft_Copilot_for_Microsoft_365",
                "Copilot_for_Microsoft_365"
            ]
            
            for license_detail in user_licenses.get('value', []):
                for service_plan in license_detail.get('servicePlans', []):
                    if any(copilot in service_plan.get('servicePlanName', '') 
                           for copilot in copilot_plans):
                        self.copilot_enabled = True
                        logger.info("✓ Copilot license detected")
                        return
            
            logger.warning("⚠ No Copilot license detected - some features may be limited")
            
        except Exception as e:
            logger.warning(f"Could not verify Copilot license: {e}")
    
    def _make_request(
        self,
        endpoint: str,
        method: str = "GET",
        data: Optional[Dict] = None,
        api_version: str = "v1.0",
        full_url: Optional[str] = None
    ) -> Any:
        """Make authenticated request to Graph API"""
        if not self.access_token:
            raise Exception("Not authenticated")
        
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Content-Type": "application/json",
            "Prefer": "include-unknown-enum-members"  # For beta features
        }
        
        url = full_url or f"{self.graph_base_url}/{api_version}{endpoint}"
        
        if method == "GET":
            response = requests.get(url, headers=headers)
        elif method == "POST":
            response = requests.post(url, headers=headers, json=data)
        else:
            response = requests.request(method, url, headers=headers, json=data)
        
        response.raise_for_status()
        return response.json() if response.content else None
    
    # ========================================
    # COPILOT SEARCH API
    # ========================================
    
    def copilot_search(
        self,
        query: str,
        entity_types: List[str] = None,
        enable_copilot: bool = True,
        include_insights: bool = True,
        from_index: int = 0,
        size: int = 25
    ) -> Dict[str, Any]:
        """
        Microsoft 365 Copilot Search API
        Enhanced search with Copilot's semantic understanding
        
        Args:
            query: Natural language search query
            entity_types: Types to search ['driveItem', 'message', 'chatMessage', 'event', 'person']
            enable_copilot: Use Copilot's AI enhancement
            include_insights: Include AI-generated insights
            from_index: Pagination start
            size: Results per page
        """
        if not entity_types:
            entity_types = ['driveItem', 'message', 'chatMessage', 'event', 'site']
        
        search_request = {
            "requests": [
                {
                    "entityTypes": entity_types,
                    "query": {
                        "queryString": query
                    },
                    "from": from_index,
                    "size": size,
                    "enableTopResults": enable_copilot,  # Copilot ranking
                    "trimDuplicates": True
                }
            ]
        }
        
        # Add Copilot-specific parameters if available
        if enable_copilot and self.copilot_enabled:
            search_request["requests"][0]["enableSemanticSearch"] = True
            search_request["requests"][0]["enableQueryUnderstanding"] = True
            
            if include_insights:
                search_request["requests"][0]["aggregations"] = [
                    {
                        "field": "fileType",
                        "size": 10,
                        "bucketDefinition": {
                            "minimumCount": 1
                        }
                    }
                ]
        
        logger.info(f"🔍 Copilot Search: '{query}'")
        
        result = self._make_request(
            "/search/query",
            method="POST",
            data=search_request,
            api_version="beta"  # Copilot features in beta
        )
        
        return self._process_search_results(result)
    
    def _process_search_results(self, raw_results: Dict) -> Dict[str, Any]:
        """Process and enhance search results with Copilot insights"""
        processed = {
            "query": raw_results.get("value", [{}])[0].get("queryContext", {}).get("originalQueryString", ""),
            "results_by_type": {},
            "total_results": 0,
            "copilot_insights": {}
        }
        
        for container in raw_results.get("value", [{}])[0].get("hitsContainers", []):
            entity_type = container.get("entityType", "unknown")
            hits = container.get("hits", [])
            total = container.get("total", 0)
            
            processed["results_by_type"][entity_type] = {
                "total": total,
                "items": []
            }
            processed["total_results"] += total
            
            for hit in hits:
                item = {
                    "id": hit.get("hitId"),
                    "rank": hit.get("rank"),
                    "summary": hit.get("summary"),
                    "resource": hit.get("resource", {}),
                    "relevance_score": hit.get("score")
                }
                
                # Extract key fields based on entity type
                resource = hit.get("resource", {})
                if entity_type == "driveItem":
                    item["name"] = resource.get("name")
                    item["path"] = resource.get("parentReference", {}).get("path")
                    item["modified"] = resource.get("lastModifiedDateTime")
                    item["modified_by"] = resource.get("lastModifiedBy", {}).get("user", {}).get("displayName")
                elif entity_type == "message":
                    item["subject"] = resource.get("subject")
                    item["from"] = resource.get("from", {}).get("emailAddress", {}).get("address")
                    item["received"] = resource.get("receivedDateTime")
                    item["preview"] = resource.get("bodyPreview")
                elif entity_type == "chatMessage":
                    item["content"] = resource.get("body", {}).get("content", "")
                    item["from"] = resource.get("from", {}).get("user", {}).get("displayName")
                    item["created"] = resource.get("createdDateTime")
                
                processed["results_by_type"][entity_type]["items"].append(item)
        
        # Add Copilot insights if available
        if raw_results.get("value", [{}])[0].get("queryContext", {}).get("alteredQueryString"):
            processed["copilot_insights"]["suggested_query"] = raw_results["value"][0]["queryContext"]["alteredQueryString"]
        
        return processed
    
    # ========================================
    # COPILOT CHAT/CONVERSATION API
    # ========================================
    
    def copilot_chat_completions(
        self,
        messages: List[Dict[str, str]],
        context_files: List[str] = None,
        temperature: float = 0.7,
        max_tokens: int = 1000
    ) -> Dict[str, Any]:
        """
        Interact with Copilot Chat API for conversational AI
        Note: This requires specific Copilot Chat API access
        
        Args:
            messages: Chat history [{"role": "user", "content": "..."}]
            context_files: File IDs to include as context
            temperature: Response creativity (0-1)
            max_tokens: Maximum response length
        """
        # This endpoint may vary based on your Copilot setup
        chat_request = {
            "messages": messages,
            "temperature": temperature,
            "max_tokens": max_tokens,
            "include_sources": True
        }
        
        if context_files:
            chat_request["context"] = {
                "files": context_files
            }
        
        logger.info("💬 Sending request to Copilot Chat")
        
        # Note: The actual Copilot Chat endpoint may vary
        # This is a placeholder for the pattern
        try:
            result = self._make_request(
                "/copilot/chat/completions",
                method="POST",
                data=chat_request,
                api_version="beta"
            )
            return result
        except Exception as e:
            logger.warning(f"Copilot Chat API not available: {e}")
            return {"error": "Copilot Chat API requires additional configuration"}
    
    # ========================================
    # GRAPH CONNECTORS API (for external content)
    # ========================================
    
    def list_external_connections(self) -> Dict[str, Any]:
        """List all Graph connector external connections"""
        logger.info("📊 Listing external connections")
        return self._make_request("/external/connections", api_version="beta")
    
    def search_external_items(
        self,
        connection_id: str,
        query: str,
        size: int = 25
    ) -> Dict[str, Any]:
        """
        Search external items ingested via Graph connectors
        
        Args:
            connection_id: External connection ID
            query: Search query
            size: Number of results
        """
        search_request = {
            "requests": [
                {
                    "entityTypes": ["externalItem"],
                    "contentSources": [f"/external/connections/{connection_id}"],
                    "query": {
                        "queryString": query
                    },
                    "size": size
                }
            ]
        }
        
        logger.info(f"🔍 Searching external items in {connection_id}: '{query}'")
        
        return self._make_request(
            "/search/query",
            method="POST",
            data=search_request,
            api_version="beta"
        )
    
    # ========================================
    # SEMANTIC INDEX EXPLORATION
    # ========================================
    
    def explore_user_semantic_index(
        self,
        exploration_type: str = "topics"
    ) -> Dict[str, Any]:
        """
        Explore user's semantic index (Copilot's understanding of user's content)
        
        Args:
            exploration_type: 'topics', 'entities', 'acronyms'
        """
        endpoints = {
            "topics": "/me/insights/trending",
            "entities": "/me/insights/used",
            "acronyms": "/search/acronyms"
        }
        
        endpoint = endpoints.get(exploration_type, endpoints["topics"])
        logger.info(f"🧠 Exploring semantic index: {exploration_type}")
        
        return self._make_request(endpoint, api_version="beta")
    
    # ========================================
    # ANSWER GENERATION (Copilot Q&A)
    # ========================================
    
    def generate_answer(
        self,
        question: str,
        scope: List[str] = None
    ) -> Dict[str, Any]:
        """
        Use Copilot to generate answers based on organizational content
        
        Args:
            question: Natural language question
            scope: Limit search scope ['email', 'files', 'teams']
        """
        # First, search for relevant content
        entity_types = []
        if not scope:
            entity_types = ['driveItem', 'message', 'chatMessage']
        else:
            if 'email' in scope:
                entity_types.append('message')
            if 'files' in scope:
                entity_types.append('driveItem')
            if 'teams' in scope:
                entity_types.append('chatMessage')
        
        search_results = self.copilot_search(
            query=question,
            entity_types=entity_types,
            enable_copilot=True
        )
        
        # Format answer with sources
        answer = {
            "question": question,
            "answer_generated": datetime.now().isoformat(),
            "sources_count": search_results["total_results"],
            "sources": []
        }
        
        # Compile sources
        for entity_type, results in search_results["results_by_type"].items():
            for item in results["items"][:3]:  # Top 3 per type
                source = {
                    "type": entity_type,
                    "relevance": item.get("relevance_score", 0),
                    "summary": item.get("summary", ""),
                    "details": item
                }
                answer["sources"].append(source)
        
        # Add Copilot insights
        if search_results.get("copilot_insights"):
            answer["copilot_insights"] = search_results["copilot_insights"]
        
        return answer
    
    # ========================================
    # UTILITY METHODS
    # ========================================
    
    def get_user_copilot_profile(self) -> Dict[str, Any]:
        """Get user's Copilot-related profile and capabilities"""
        profile = {
            "user": self._make_request("/me"),
            "copilot_enabled": self.copilot_enabled,
            "accessible_content_types": [],
            "external_connections": [],
            "recent_topics": []
        }
        
        # Check accessible content
        try:
            # Check what content types user can access
            test_search = self.copilot_search("test", size=1)
            profile["accessible_content_types"] = list(test_search["results_by_type"].keys())
            
            # Get external connections
            connections = self.list_external_connections()
            profile["external_connections"] = [
                conn.get("name") for conn in connections.get("value", [])
            ]
            
            # Get trending topics
            topics = self.explore_user_semantic_index("topics")
            profile["recent_topics"] = [
                topic.get("resourceVisualization", {}).get("title")
                for topic in topics.get("value", [])[:5]
            ]
            
        except Exception as e:
            logger.warning(f"Could not fetch complete profile: {e}")
        
        return profile
