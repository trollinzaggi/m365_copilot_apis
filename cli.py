#!/usr/bin/env python3
"""
Command-line interface for M365 Copilot API Explorer
Usage: python cli.py [command] [options]
"""

import argparse
import json
import sys
from datetime import datetime
from copilot_client import M365CopilotClient
from config import config
from utils import SearchResultProcessor, DataAnalyzer

def authenticate_client(args):
    """Authenticate the client based on provided arguments"""
    client = M365CopilotClient(
        client_id=args.client_id or config.client_id,
        tenant_id=args.tenant_id or config.tenant_id
    )
    
    if args.token:
        # Use existing token
        print("Using provided token for authentication...")
        client.use_existing_token(args.token, expires_in_hours=1)
    else:
        # Use OAuth
        print("Starting OAuth authentication...")
        client.authenticate_oauth()
    
    return client

def cmd_search(args):
    """Execute search command"""
    client = authenticate_client(args)
    
    print(f"Searching for: '{args.query}'")
    results = client.semantic_search(
        query=args.query,
        size=args.size,
        entity_types=args.types.split(',') if args.types else None
    )
    
    processor = SearchResultProcessor()
    stats = processor.get_search_statistics(results)
    
    print(f"\nResults Summary:")
    print(f"Total results: {stats['total_results']}")
    for entity_type, count in stats['results_by_type'].items():
        print(f"  {entity_type}: {count}")
    
    if args.output:
        df = processor.parse_search_response(results)
        if args.output.endswith('.csv'):
            df.to_csv(args.output, index=False)
            print(f"\nResults saved to {args.output}")
        else:
            with open(args.output, 'w') as f:
                json.dump(results, f, indent=2, default=str)
            print(f"\nRaw results saved to {args.output}")

def cmd_profile(args):
    """Get user profile"""
    client = authenticate_client(args)
    
    profile = client.get_user_profile()
    
    print("\nUser Profile:")
    print(f"Name: {profile.get('displayName')}")
    print(f"Email: {profile.get('userPrincipalName')}")
    print(f"Job Title: {profile.get('jobTitle', 'N/A')}")
    print(f"Department: {profile.get('department', 'N/A')}")
    
    if args.licenses:
        licenses = client.get_user_licenses()
        print("\nLicenses:")
        for lic in licenses.get('value', []):
            print(f"  - {lic.get('skuPartNumber')}")

def cmd_files(args):
    """Get recent files"""
    client = authenticate_client(args)
    
    print(f"Getting {args.count} recent files...")
    files = client.get_recent_files(top=args.count)
    
    analyzer = DataAnalyzer()
    df = analyzer.analyze_file_distribution(files)
    
    if not df.empty:
        print(f"\nFound {len(df)} files")
        print("\nFile type distribution:")
        print(df['extension'].value_counts().head(10))
        
        if args.output:
            df.to_csv(args.output, index=False)
            print(f"\nFile list saved to {args.output}")

def cmd_emails(args):
    """Get recent emails"""
    client = authenticate_client(args)
    
    print(f"Getting {args.count} recent emails...")
    emails = client.get_emails(top=args.count, filter_query=args.filter)
    
    analyzer = DataAnalyzer()
    analysis = analyzer.analyze_email_patterns(emails)
    
    print(f"\nEmail Analysis:")
    print(f"Total emails: {analysis['total_emails']}")
    print(f"With attachments: {analysis['has_attachments']}")
    
    print("\nTop senders:")
    for sender, count in analysis['top_senders'][:5]:
        print(f"  {sender}: {count}")
    
    if args.output:
        with open(args.output, 'w') as f:
            json.dump(emails, f, indent=2, default=str)
        print(f"\nEmails saved to {args.output}")

def cmd_insights(args):
    """Get AI insights"""
    client = authenticate_client(args)
    
    print("Getting AI-powered insights...")
    
    insights = {}
    if args.type in ['trending', 'all']:
        insights['trending'] = client.get_trending_insights()
    if args.type in ['used', 'all']:
        insights['used'] = client.get_used_insights()
    if args.type in ['shared', 'all']:
        insights['shared'] = client.get_shared_insights()
    
    for insight_type, data in insights.items():
        count = len(data.get('value', []))
        print(f"\n{insight_type.capitalize()} insights: {count} items")
        
        for item in data.get('value', [])[:5]:
            viz = item.get('resourceVisualization', {})
            print(f"  - {viz.get('title', 'Unknown')} ({viz.get('type', 'unknown')})")
    
    if args.output:
        with open(args.output, 'w') as f:
            json.dump(insights, f, indent=2, default=str)
        print(f"\nInsights saved to {args.output}")

def main():
    """Main CLI entry point"""
    parser = argparse.ArgumentParser(description='M365 Copilot API Explorer CLI')
    
    # Global arguments
    parser.add_argument('--client-id', help='Azure AD client ID')
    parser.add_argument('--tenant-id', help='Azure AD tenant ID')
    parser.add_argument('--token', help='Existing access token to use')
    
    # Subcommands
    subparsers = parser.add_subparsers(dest='command', help='Available commands')
    
    # Search command
    search_parser = subparsers.add_parser('search', help='Search M365 content')
    search_parser.add_argument('query', help='Search query')
    search_parser.add_argument('--size', type=int, default=25, help='Number of results')
    search_parser.add_argument('--types', help='Entity types (comma-separated)')
    search_parser.add_argument('--output', help='Output file (CSV or JSON)')
    
    # Profile command
    profile_parser = subparsers.add_parser('profile', help='Get user profile')
    profile_parser.add_argument('--licenses', action='store_true', help='Include licenses')
    
    # Files command
    files_parser = subparsers.add_parser('files', help='Get recent files')
    files_parser.add_argument('--count', type=int, default=25, help='Number of files')
    files_parser.add_argument('--output', help='Output CSV file')
    
    # Emails command
    emails_parser = subparsers.add_parser('emails', help='Get recent emails')
    emails_parser.add_argument('--count', type=int, default=25, help='Number of emails')
    emails_parser.add_argument('--filter', help='OData filter query')
    emails_parser.add_argument('--output', help='Output JSON file')
    
    # Insights command
    insights_parser = subparsers.add_parser('insights', help='Get AI insights')
    insights_parser.add_argument('--type', choices=['trending', 'used', 'shared', 'all'], 
                                 default='all', help='Type of insights')
    insights_parser.add_argument('--output', help='Output JSON file')
    
    args = parser.parse_args()
    
    if not args.command:
        parser.print_help()
        sys.exit(1)
    
    # Execute command
    try:
        if args.command == 'search':
            cmd_search(args)
        elif args.command == 'profile':
            cmd_profile(args)
        elif args.command == 'files':
            cmd_files(args)
        elif args.command == 'emails':
            cmd_emails(args)
        elif args.command == 'insights':
            cmd_insights(args)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()
