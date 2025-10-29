#!/usr/bin/env python3
"""
M365 Copilot API Explorer
Main script demonstrating both authentication scenarios and API capabilities
"""

import os
import sys
from typing import Optional
from m365_auth_client import M365Client
from m365_copilot_client import M365CopilotClient


def print_header(title: str):
    """Print formatted header"""
    print("\n" + "=" * 60)
    print(f"  {title}")
    print("=" * 60)


def explore_with_existing_token():
    """
    Scenario 1: Use existing token from Graph Explorer
    """
    print_header("SCENARIO 1: Using Graph Explorer Token")
    
    print("\nTo get a token from Graph Explorer:")
    print("1. Go to: https://developer.microsoft.com/en-us/graph/graph-explorer")
    print("2. Sign in with your M365 account")
    print("3. Run any query (e.g., GET https://graph.microsoft.com/v1.0/me)")
    print("4. Click 'Access token' tab below the response")
    print("5. Copy the token")
    
    token = input("\nPaste your Graph Explorer token here: ").strip()
    
    if not token:
        print("❌ No token provided")
        return
    
    # Initialize both clients
    general_client = M365Client()
    copilot_client = M365CopilotClient()
    
    try:
        # Authenticate with token
        print("\n🔐 Authenticating with provided token...")
        general_client.use_existing_token(token)
        copilot_client.use_existing_token(token)
        
        # Get user info
        user_info = general_client.get_current_user()
        print(f"\n✅ Successfully authenticated!")
        print(f"👤 User: {user_info['displayName']}")
        print(f"📧 Email: {user_info['userPrincipalName']}")
        
        # Show available options
        explore_apis(general_client, copilot_client)
        
    except Exception as e:
        print(f"\n❌ Error: {e}")


def explore_with_oauth():
    """
    Scenario 2: OAuth authentication flow
    """
    print_header("SCENARIO 2: OAuth Authentication")
    
    print("\nTo use OAuth, you need an Azure AD App Registration:")
    print("1. Go to: https://portal.azure.com/#blade/Microsoft_AAD_RegisteredApps")
    print("2. Register a new application")
    print("3. Add redirect URI: http://localhost")
    print("4. Grant API permissions for Microsoft Graph")
    
    client_id = os.getenv("AZURE_CLIENT_ID")
    if not client_id:
        client_id = input("\nEnter your Azure AD App Client ID: ").strip()
    
    tenant_id = os.getenv("AZURE_TENANT_ID", "common")
    
    if not client_id:
        print("❌ No Client ID provided")
        return
    
    # Initialize clients
    general_client = M365Client(client_id=client_id, tenant_id=tenant_id)
    copilot_client = M365CopilotClient()
    
    try:
        # OAuth login
        print("\n🔐 Starting OAuth authentication...")
        print("📱 A browser window will open for you to sign in")
        
        # Define scopes
        scopes = [
            "User.Read",
            "Files.Read.All",
            "Mail.Read",
            "Sites.Read.All",
            "Chat.Read",
            "ChannelMessage.Read.All",
            "ExternalItem.Read.All",
            "SearchConfiguration.Read.All",
            "offline_access"
        ]
        
        # Authenticate
        token_response = general_client.login_with_oauth(scopes=scopes)
        copilot_client.login_with_oauth(client_id, tenant_id)
        
        # Get user info
        user_info = general_client.get_current_user()
        print(f"\n✅ Successfully authenticated via OAuth!")
        print(f"👤 User: {user_info['displayName']}")
        print(f"📧 Email: {user_info['userPrincipalName']}")
        
        # Display token info
        print(f"\n🔑 Access Token (first 50 chars): {general_client.access_token[:50]}...")
        print(f"⏱️  Token expires at: {general_client.token_expiry}")
        
        # Show available options
        explore_apis(general_client, copilot_client)
        
    except Exception as e:
        print(f"\n❌ Error: {e}")


def explore_apis(general_client: M365Client, copilot_client: M365CopilotClient):
    """
    Interactive menu to explore various M365 and Copilot APIs
    """
    while True:
        print_header("M365 & Copilot API Explorer")
        print("\n1. 📧 Search Emails")
        print("2. 📁 Search Files")
        print("3. 💬 Search Teams Messages")
        print("4. 🔍 Copilot Semantic Search (AI-enhanced)")
        print("5. ❓ Generate Answer (Copilot Q&A)")
        print("6. 🧠 Explore Semantic Index")
        print("7. 📊 List External Connections")
        print("8. 👤 View Copilot Profile")
        print("9. 📨 Get Recent Emails")
        print("10. 📂 Get Recent Files")
        print("11. 🔄 Refresh Token (OAuth only)")
        print("12. ❌ Exit")
        
        choice = input("\nSelect option (1-12): ").strip()
        
        try:
            if choice == "1":
                # Search emails
                query = input("\nEnter email search query: ").strip()
                print(f"\n🔎 Searching emails for: '{query}'")
                
                results = general_client.search(query, entity_types=['message'], limit=10)
                display_search_results(results, 'message')
                
            elif choice == "2":
                # Search files
                query = input("\nEnter file search query: ").strip()
                print(f"\n🔎 Searching files for: '{query}'")
                
                results = general_client.search(query, entity_types=['driveItem'], limit=10)
                display_search_results(results, 'driveItem')
                
            elif choice == "3":
                # Search Teams messages
                query = input("\nEnter Teams search query: ").strip()
                print(f"\n🔎 Searching Teams messages for: '{query}'")
                
                results = general_client.search(query, entity_types=['chatMessage'], limit=10)
                display_search_results(results, 'chatMessage')
                
            elif choice == "4":
                # Copilot semantic search
                query = input("\nEnter search query for Copilot: ").strip()
                print(f"\n🤖 Copilot semantic search for: '{query}'")
                
                results = copilot_client.copilot_search(
                    query=query,
                    enable_copilot=True,
                    include_insights=True
                )
                
                display_copilot_search_results(results)
                
            elif choice == "5":
                # Generate answer
                question = input("\nAsk a question about your organizational content: ").strip()
                print(f"\n🤔 Generating answer for: '{question}'")
                
                answer = copilot_client.generate_answer(question)
                display_answer(answer)
                
            elif choice == "6":
                # Explore semantic index
                print("\nExplore: 1) Topics, 2) Entities, 3) Acronyms")
                exp_choice = input("Select (1-3): ").strip()
                
                exp_map = {"1": "topics", "2": "entities", "3": "acronyms"}
                exp_type = exp_map.get(exp_choice, "topics")
                
                print(f"\n🧠 Exploring {exp_type}...")
                results = copilot_client.explore_user_semantic_index(exp_type)
                
                display_semantic_index(results, exp_type)
                
            elif choice == "7":
                # List external connections
                print("\n📊 Fetching external connections...")
                connections = copilot_client.list_external_connections()
                
                if connections.get("value"):
                    print("\nExternal Connections:")
                    for conn in connections["value"]:
                        print(f"  • {conn.get('name', 'Unknown')} (ID: {conn.get('id', 'N/A')})")
                        print(f"    State: {conn.get('state', 'Unknown')}")
                else:
                    print("\nNo external connections found")
                
            elif choice == "8":
                # View Copilot profile
                print("\n👤 Fetching Copilot profile...")
                profile = copilot_client.get_user_copilot_profile()
                
                display_copilot_profile(profile)
                
            elif choice == "9":
                # Get recent emails
                print("\n📨 Fetching recent emails...")
                emails = general_client.get_emails(top=5)
                
                display_emails(emails)
                
            elif choice == "10":
                # Get recent files
                print("\n📂 Fetching recent files...")
                files = general_client.get_files(top=5)
                
                display_files(files)
                
            elif choice == "11":
                # Refresh token
                print("\n🔄 Refreshing token...")
                if general_client.refresh_token_if_needed():
                    print("✅ Token refreshed successfully")
                else:
                    print("ℹ️ Token refresh not needed or not available")
                
            elif choice == "12":
                print("\n👋 Exiting...")
                break
                
            else:
                print("\n⚠️ Invalid option. Please try again.")
                
        except Exception as e:
            print(f"\n❌ Error: {e}")
        
        input("\nPress Enter to continue...")


def display_search_results(results: dict, entity_type: str):
    """Display search results"""
    containers = results.get("value", [{}])[0].get("hitsContainers", [])
    
    for container in containers:
        if container.get("entityType") == entity_type:
            hits = container.get("hits", [])
            total = container.get("total", 0)
            
            print(f"\n📊 Found {total} results")
            
            for i, hit in enumerate(hits[:5], 1):
                resource = hit.get("resource", {})
                
                if entity_type == "message":
                    print(f"\n{i}. 📧 {resource.get('subject', 'No subject')}")
                    print(f"   From: {resource.get('from', {}).get('emailAddress', {}).get('address', 'Unknown')}")
                    print(f"   Date: {resource.get('receivedDateTime', 'Unknown')}")
                    
                elif entity_type == "driveItem":
                    print(f"\n{i}. 📄 {resource.get('name', 'Unknown')}")
                    print(f"   Modified: {resource.get('lastModifiedDateTime', 'Unknown')}")
                    print(f"   Size: {resource.get('size', 'Unknown')} bytes")
                    
                elif entity_type == "chatMessage":
                    print(f"\n{i}. 💬 From: {resource.get('from', {}).get('user', {}).get('displayName', 'Unknown')}")
                    print(f"   Date: {resource.get('createdDateTime', 'Unknown')}")
                    content = resource.get('body', {}).get('content', '')
                    print(f"   Preview: {content[:100]}..." if len(content) > 100 else f"   Content: {content}")


def display_copilot_search_results(results: dict):
    """Display Copilot search results"""
    print(f"\n📊 Total results: {results['total_results']}")
    
    for entity_type, data in results["results_by_type"].items():
        if data["total"] > 0:
            print(f"\n{entity_type.upper()} ({data['total']} results):")
            
            for item in data["items"][:3]:
                if entity_type == "driveItem":
                    print(f"  📄 {item.get('name', 'Unknown')}")
                    print(f"     Modified by: {item.get('modified_by', 'Unknown')}")
                    if item.get('summary'):
                        print(f"     Summary: {item['summary'][:100]}...")
                        
                elif entity_type == "message":
                    print(f"  📧 {item.get('subject', 'No subject')}")
                    print(f"     From: {item.get('from', 'Unknown')}")
                    if item.get('preview'):
                        print(f"     Preview: {item['preview'][:100]}...")
                        
                elif entity_type == "chatMessage":
                    print(f"  💬 From: {item.get('from', 'Unknown')}")
                    if item.get('content'):
                        print(f"     Content: {item['content'][:100]}...")
    
    # Show Copilot insights if available
    if results.get("copilot_insights", {}).get("suggested_query"):
        print(f"\n💡 Copilot suggests: '{results['copilot_insights']['suggested_query']}'")


def display_answer(answer: dict):
    """Display generated answer"""
    print(f"\n❓ Question: {answer['question']}")
    print(f"📚 Sources analyzed: {answer['sources_count']}")
    
    if answer["sources"]:
        print("\n📖 Key Sources:")
        for i, source in enumerate(answer["sources"][:5], 1):
            print(f"\n{i}. Type: {source['type']}")
            if source.get('relevance'):
                print(f"   Relevance: {source['relevance']:.2f}")
            if source.get('summary'):
                print(f"   Summary: {source['summary'][:150]}...")
    
    if answer.get("copilot_insights"):
        print("\n💡 Copilot Insights:")
        for key, value in answer["copilot_insights"].items():
            print(f"  • {key}: {value}")


def display_semantic_index(results: dict, exp_type: str):
    """Display semantic index results"""
    items = results.get("value", [])
    
    if items:
        print(f"\nFound {len(items)} {exp_type}:")
        for item in items[:10]:
            if exp_type == "topics":
                title = item.get("resourceVisualization", {}).get("title", "Unknown")
                print(f"  • {title}")
            else:
                print(f"  • {item}")
    else:
        print(f"\nNo {exp_type} found")


def display_copilot_profile(profile: dict):
    """Display Copilot profile information"""
    user = profile["user"]
    print(f"\n👤 User Profile:")
    print(f"  Name: {user.get('displayName', 'Unknown')}")
    print(f"  Email: {user.get('userPrincipalName', 'Unknown')}")
    print(f"  ID: {user.get('id', 'Unknown')}")
    
    print(f"\n🤖 Copilot Status:")
    print(f"  Enabled: {'✅ Yes' if profile['copilot_enabled'] else '❌ No'}")
    
    if profile["accessible_content_types"]:
        print(f"\n📚 Accessible Content Types:")
        for content_type in profile["accessible_content_types"]:
            print(f"  • {content_type}")
    
    if profile["external_connections"]:
        print(f"\n🔗 External Connections:")
        for connection in profile["external_connections"]:
            print(f"  • {connection}")
    
    if profile["recent_topics"]:
        print(f"\n🏷️ Recent Topics:")
        for topic in profile["recent_topics"]:
            if topic:
                print(f"  • {topic}")


def display_emails(emails: dict):
    """Display email list"""
    email_list = emails.get("value", [])
    
    if email_list:
        print(f"\n📧 Recent Emails ({len(email_list)} shown):")
        for i, email in enumerate(email_list, 1):
            print(f"\n{i}. {email.get('subject', 'No subject')}")
            print(f"   From: {email.get('from', {}).get('emailAddress', {}).get('address', 'Unknown')}")
            print(f"   Date: {email.get('receivedDateTime', 'Unknown')}")
            if email.get('bodyPreview'):
                print(f"   Preview: {email['bodyPreview'][:100]}...")
    else:
        print("\nNo emails found")


def display_files(files: dict):
    """Display file list"""
    file_list = files.get("value", [])
    
    if file_list:
        print(f"\n📁 Recent Files ({len(file_list)} shown):")
        for i, file in enumerate(file_list, 1):
            print(f"\n{i}. {file.get('name', 'Unknown')}")
            print(f"   Modified: {file.get('lastModifiedDateTime', 'Unknown')}")
            print(f"   Size: {file.get('size', 0):,} bytes")
            if file.get('createdBy', {}).get('user', {}).get('displayName'):
                print(f"   Created by: {file['createdBy']['user']['displayName']}")
    else:
        print("\nNo files found")


def main():
    """Main entry point"""
    print_header("🚀 M365 Copilot APIs Explorer")
    
    print("\nThis tool explores Microsoft 365 Copilot APIs")
    print("You can authenticate using two methods:")
    print("\n1. 🔑 Existing Token (from Graph Explorer)")
    print("2. 🔐 OAuth Flow (with Azure AD App)")
    
    choice = input("\nSelect authentication method (1 or 2): ").strip()
    
    if choice == "1":
        explore_with_existing_token()
    elif choice == "2":
        explore_with_oauth()
    else:
        print("❌ Invalid choice. Please run again and select 1 or 2.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n👋 Goodbye!")
        sys.exit(0)
    except Exception as e:
        print(f"\n❌ Unexpected error: {e}")
        sys.exit(1)
