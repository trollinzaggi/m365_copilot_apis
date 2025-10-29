"""
Utility functions for M365 Copilot API data processing and analysis
"""

import json
import pandas as pd
from typing import Dict, Any, List, Optional
from datetime import datetime
import logging

logger = logging.getLogger(__name__)


class SearchResultProcessor:
    """Process and analyze search results from Copilot APIs"""
    
    @staticmethod
    def parse_search_response(response: Dict[str, Any]) -> pd.DataFrame:
        """
        Parse search API response into a pandas DataFrame
        
        Args:
            response: Raw search API response
        
        Returns:
            DataFrame with structured search results
        """
        results = []
        
        for request_result in response.get("value", []):
            for hits_container in request_result.get("hitsContainers", []):
                entity_type = hits_container.get("entityType", "unknown")
                
                for hit in hits_container.get("hits", []):
                    resource = hit.get("resource", {})
                    result = {
                        "entity_type": entity_type,
                        "id": resource.get("id"),
                        "name": resource.get("name"),
                        "created_date": resource.get("createdDateTime"),
                        "modified_date": resource.get("lastModifiedDateTime"),
                        "web_url": resource.get("webUrl"),
                        "score": hit.get("score", 0),
                        "summary": hit.get("summary", "")
                    }
                    
                    # Add type-specific fields
                    if entity_type == "driveItem":
                        result["size"] = resource.get("size")
                        result["mime_type"] = resource.get("file", {}).get("mimeType")
                    elif entity_type == "message":
                        result["subject"] = resource.get("subject")
                        result["from"] = resource.get("from", {}).get("emailAddress", {}).get("address")
                    elif entity_type == "chatMessage":
                        result["chat_id"] = resource.get("chatId")
                        result["message_type"] = resource.get("messageType")
                    
                    results.append(result)
        
        return pd.DataFrame(results)
    
    @staticmethod
    def get_search_statistics(response: Dict[str, Any]) -> Dict[str, Any]:
        """
        Get statistics from search results
        
        Args:
            response: Raw search API response
        
        Returns:
            Dictionary with search statistics
        """
        stats = {
            "total_results": 0,
            "results_by_type": {},
            "query_alterations": [],
            "more_results_available": False
        }
        
        for request_result in response.get("value", []):
            for hits_container in request_result.get("hitsContainers", []):
                entity_type = hits_container.get("entityType", "unknown")
                total = hits_container.get("total", 0)
                
                stats["results_by_type"][entity_type] = total
                stats["total_results"] += total
                
                if hits_container.get("moreResultsAvailable"):
                    stats["more_results_available"] = True
                
                # Query alterations
                if "queryAlterationResponse" in hits_container:
                    alteration = hits_container["queryAlterationResponse"]
                    stats["query_alterations"].append({
                        "original": alteration.get("originalQueryString"),
                        "modified": alteration.get("modifiedQueryString"),
                        "type": alteration.get("alterationType")
                    })
        
        return stats


class DataAnalyzer:
    """Analyze M365 data patterns and usage"""
    
    @staticmethod
    def analyze_file_distribution(files_response: Dict[str, Any]) -> pd.DataFrame:
        """
        Analyze file distribution by type and size
        
        Args:
            files_response: Response from drive/recent or similar endpoint
        
        Returns:
            DataFrame with file analysis
        """
        files = []
        
        for item in files_response.get("value", []):
            file_info = {
                "name": item.get("name"),
                "size": item.get("size", 0),
                "mime_type": item.get("file", {}).get("mimeType", "folder"),
                "created": item.get("createdDateTime"),
                "modified": item.get("lastModifiedDateTime"),
                "created_by": item.get("createdBy", {}).get("user", {}).get("displayName"),
                "modified_by": item.get("lastModifiedBy", {}).get("user", {}).get("displayName")
            }
            files.append(file_info)
        
        df = pd.DataFrame(files)
        
        if not df.empty:
            # Convert dates to datetime
            df["created"] = pd.to_datetime(df["created"], errors="coerce")
            df["modified"] = pd.to_datetime(df["modified"], errors="coerce")
            
            # Add file extension
            df["extension"] = df["name"].str.split(".").str[-1].str.lower()
        
        return df
    
    @staticmethod
    def analyze_email_patterns(emails_response: Dict[str, Any]) -> Dict[str, Any]:
        """
        Analyze email communication patterns
        
        Args:
            emails_response: Response from messages endpoint
        
        Returns:
            Dictionary with email analysis
        """
        emails = emails_response.get("value", [])
        
        analysis = {
            "total_emails": len(emails),
            "senders": {},
            "subjects": [],
            "has_attachments": 0,
            "importance_levels": {"normal": 0, "high": 0, "low": 0},
            "time_distribution": {}
        }
        
        for email in emails:
            # Sender analysis
            sender = email.get("from", {}).get("emailAddress", {}).get("address", "unknown")
            analysis["senders"][sender] = analysis["senders"].get(sender, 0) + 1
            
            # Subject
            analysis["subjects"].append(email.get("subject", ""))
            
            # Attachments
            if email.get("hasAttachments"):
                analysis["has_attachments"] += 1
            
            # Importance
            importance = email.get("importance", "normal")
            analysis["importance_levels"][importance] = analysis["importance_levels"].get(importance, 0) + 1
            
            # Time distribution
            received = email.get("receivedDateTime")
            if received:
                hour = datetime.fromisoformat(received.replace("Z", "+00:00")).hour
                analysis["time_distribution"][hour] = analysis["time_distribution"].get(hour, 0) + 1
        
        # Get top senders
        analysis["top_senders"] = sorted(
            analysis["senders"].items(),
            key=lambda x: x[1],
            reverse=True
        )[:10]
        
        return analysis
    
    @staticmethod
    def analyze_teams_activity(chats_response: Dict[str, Any]) -> Dict[str, Any]:
        """
        Analyze Teams chat activity
        
        Args:
            chats_response: Response from chats endpoint
        
        Returns:
            Dictionary with Teams activity analysis
        """
        chats = chats_response.get("value", [])
        
        analysis = {
            "total_chats": len(chats),
            "chat_types": {},
            "topics": [],
            "recent_activity": []
        }
        
        for chat in chats:
            # Chat type
            chat_type = chat.get("chatType", "unknown")
            analysis["chat_types"][chat_type] = analysis["chat_types"].get(chat_type, 0) + 1
            
            # Topic
            topic = chat.get("topic")
            if topic:
                analysis["topics"].append(topic)
            
            # Recent activity
            last_updated = chat.get("lastUpdatedDateTime")
            if last_updated:
                analysis["recent_activity"].append({
                    "topic": topic or "Unnamed chat",
                    "type": chat_type,
                    "last_updated": last_updated
                })
        
        # Sort recent activity
        analysis["recent_activity"] = sorted(
            analysis["recent_activity"],
            key=lambda x: x["last_updated"],
            reverse=True
        )[:10]
        
        return analysis


class InsightsProcessor:
    """Process and analyze AI-powered insights"""
    
    @staticmethod
    def process_trending_insights(insights_response: Dict[str, Any]) -> pd.DataFrame:
        """
        Process trending insights into a DataFrame
        
        Args:
            insights_response: Response from insights/trending endpoint
        
        Returns:
            DataFrame with trending content
        """
        trends = []
        
        for item in insights_response.get("value", []):
            resource = item.get("resourceVisualization", {})
            reference = item.get("resourceReference", {})
            
            trend = {
                "title": resource.get("title"),
                "type": resource.get("type"),
                "preview_text": resource.get("previewText"),
                "container_display_name": resource.get("containerDisplayName"),
                "web_url": reference.get("webUrl"),
                "id": reference.get("id"),
                "weight": item.get("weight", 0)
            }
            trends.append(trend)
        
        return pd.DataFrame(trends)
    
    @staticmethod
    def consolidate_insights(
        trending: Dict[str, Any],
        used: Dict[str, Any],
        shared: Dict[str, Any]
    ) -> Dict[str, Any]:
        """
        Consolidate multiple insight types into a summary
        
        Args:
            trending: Trending insights response
            used: Used insights response
            shared: Shared insights response
        
        Returns:
            Consolidated insights summary
        """
        summary = {
            "trending_count": len(trending.get("value", [])),
            "used_count": len(used.get("value", [])),
            "shared_count": len(shared.get("value", [])),
            "top_trending": [],
            "recently_used": [],
            "frequently_shared": [],
            "content_types": {}
        }
        
        # Process trending
        for item in trending.get("value", [])[:5]:
            viz = item.get("resourceVisualization", {})
            summary["top_trending"].append({
                "title": viz.get("title"),
                "type": viz.get("type")
            })
            
            # Count content types
            content_type = viz.get("type", "unknown")
            summary["content_types"][content_type] = summary["content_types"].get(content_type, 0) + 1
        
        # Process used
        for item in used.get("value", [])[:5]:
            viz = item.get("resourceVisualization", {})
            summary["recently_used"].append({
                "title": viz.get("title"),
                "type": viz.get("type")
            })
        
        # Process shared
        for item in shared.get("value", [])[:5]:
            viz = item.get("resourceVisualization", {})
            summary["frequently_shared"].append({
                "title": viz.get("title"),
                "type": viz.get("type")
            })
        
        return summary


class CopilotDataExporter:
    """Export Copilot data in various formats"""
    
    @staticmethod
    def export_to_json(data: Any, filepath: str):
        """Export data to JSON file"""
        with open(filepath, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, default=str)
        logger.info(f"Data exported to {filepath}")
    
    @staticmethod
    def export_to_csv(df: pd.DataFrame, filepath: str):
        """Export DataFrame to CSV file"""
        df.to_csv(filepath, index=False, encoding="utf-8")
        logger.info(f"Data exported to {filepath}")
    
    @staticmethod
    def create_summary_report(
        search_results: Dict[str, Any],
        user_profile: Dict[str, Any],
        insights: Dict[str, Any]
    ) -> str:
        """
        Create a text summary report
        
        Args:
            search_results: Search API results
            user_profile: User profile data
            insights: Consolidated insights
        
        Returns:
            Formatted text report
        """
        report = []
        report.append("M365 Copilot API Data Analysis Report")
        report.append("=" * 50)
        report.append("")
        
        # User information
        report.append("User Profile")
        report.append("-" * 20)
        report.append(f"Name: {user_profile.get('displayName', 'Unknown')}")
        report.append(f"Email: {user_profile.get('userPrincipalName', 'Unknown')}")
        report.append(f"Job Title: {user_profile.get('jobTitle', 'N/A')}")
        report.append("")
        
        # Search results summary
        if search_results:
            stats = SearchResultProcessor.get_search_statistics(search_results)
            report.append("Search Results")
            report.append("-" * 20)
            report.append(f"Total Results: {stats['total_results']}")
            for entity_type, count in stats["results_by_type"].items():
                report.append(f"  {entity_type}: {count}")
            report.append("")
        
        # Insights summary
        if insights:
            report.append("Content Insights")
            report.append("-" * 20)
            report.append(f"Trending Items: {insights.get('trending_count', 0)}")
            report.append(f"Recently Used: {insights.get('used_count', 0)}")
            report.append(f"Shared Items: {insights.get('shared_count', 0)}")
            report.append("")
            
            if insights.get("top_trending"):
                report.append("Top Trending Content:")
                for item in insights["top_trending"]:
                    report.append(f"  - {item['title']} ({item['type']})")
        
        report.append("")
        report.append(f"Report generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        return "\n".join(report)
