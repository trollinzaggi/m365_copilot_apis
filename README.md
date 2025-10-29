# Microsoft 365 Copilot API Explorer

A Python-based toolkit for exploring Microsoft 365 Copilot APIs, including semantic search and chat capabilities. This project allows you to investigate what information can be accessed through the M365 Copilot APIs using user authentication.

## Features

- Dual authentication support (existing token or OAuth flow)
- Semantic search across M365 content
- Access to emails, files, Teams chats, and calendar events
- AI-powered insights (trending, used, shared content)
- Graph Connectors for external content
- Data analysis and export capabilities
- Jupyter notebook for interactive exploration

## Prerequisites

- Python 3.8 or higher
- Azure AD Application registration (for OAuth authentication)
- Microsoft 365 account with appropriate licenses
- Access to Microsoft Graph API

## Setup

### 1. Clone or Download the Project

Place the files in your desired directory.

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

### 3. Configure Azure AD Application

If using OAuth authentication, you need an Azure AD app registration:

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to Azure Active Directory > App registrations
3. Click "New registration"
4. Configure:
   - Name: M365 Copilot API Explorer
   - Supported account types: Choose based on your needs
   - Redirect URI: Add `http://localhost` (Public client/native)
5. Note the Application (client) ID and Directory (tenant) ID

### 4. Set Up Environment Variables

Copy `.env.example` to `.env` and update with your values:

```bash
cp .env.example .env
```

Edit `.env` with your configuration:

```
AZURE_CLIENT_ID=your-app-client-id
AZURE_TENANT_ID=your-tenant-id-or-common
AUTH_METHOD=oauth
```

## Usage

### Option 1: Jupyter Notebook (Recommended)

1. Start Jupyter Notebook:
```bash
jupyter notebook
```

2. Open `exploration.ipynb`

3. Run cells sequentially to explore the APIs

### Option 2: Python Script

```python
from copilot_client import M365CopilotClient

# Initialize client
client = M365CopilotClient(
    client_id="your-client-id",
    tenant_id="common"
)

# Authenticate with OAuth
client.authenticate_oauth()

# Or use existing token from Graph Explorer
# client.use_existing_token("your-token-here")

# Search for content
results = client.semantic_search("project updates")

# Get user profile
user = client.get_user_profile()
print(f"Authenticated as: {user['displayName']}")
```

## Authentication Methods

### Method 1: Existing Token (Quick Testing)

1. Go to [Graph Explorer](https://developer.microsoft.com/en-us/graph/graph-explorer)
2. Sign in with your M365 account
3. Copy the access token
4. Use in the notebook or script:
```python
client.use_existing_token("your-token-here")
```

### Method 2: OAuth Flow (Production)

1. Configure Azure AD app as described above
2. Use OAuth authentication:
```python
client.authenticate_oauth()
```
This opens a browser for authentication and handles token management.

## API Endpoints Explored

The toolkit explores the following M365 Copilot API capabilities:

### Search APIs
- Semantic search across all content types
- Entity-specific searches (emails, files, chats)
- External content via Graph Connectors
- Query understanding and suggestions

### Content APIs
- Recent files and documents
- Email messages
- Teams chat conversations
- Calendar events

### Intelligence APIs
- Trending content insights
- Recently used items
- Frequently shared content
- AI-powered recommendations

## Data Analysis Features

The toolkit includes utilities for:

- Processing search results into DataFrames
- Analyzing file distribution and patterns
- Email communication analysis
- Teams activity tracking
- Consolidating AI insights
- Exporting data to CSV/JSON formats

## Project Structure

```
m365_copilot_apis/
├── copilot_client.py      # Main API client
├── config.py               # Configuration management
├── utils.py                # Data processing utilities
├── exploration.ipynb       # Jupyter notebook for exploration
├── requirements.txt        # Python dependencies
├── .env.example           # Environment variables template
└── README.md              # This file
```

## Security Considerations

- Never commit `.env` files or tokens to version control
- Use OAuth flow for production scenarios
- Tokens from Graph Explorer expire after 1 hour
- Be aware of data sensitivity when exploring organizational content
- Follow your organization's data governance policies

## Troubleshooting

### Authentication Issues
- Ensure your Azure AD app has the correct redirect URI
- Check that required API permissions are granted
- For OAuth, ensure pop-ups are not blocked

### Permission Errors
- Verify the user has appropriate M365 licenses
- Check API permissions in Azure AD app registration
- Some endpoints require admin consent

### Token Expiration
- Graph Explorer tokens expire after 1 hour
- OAuth tokens are automatically refreshed
- Use `client.refresh_token()` to manually refresh

## References

- [Microsoft Graph Search API](https://learn.microsoft.com/en-us/graph/api/resources/search-api-overview)
- [Microsoft 365 Copilot APIs](https://learn.microsoft.com/en-us/microsoft-365-copilot/extensibility/copilot-apis-overview)
- [Graph Connectors](https://learn.microsoft.com/en-us/graph/connecting-external-content-connectors-overview)
- [MSAL Python Documentation](https://github.com/AzureAD/microsoft-authentication-library-for-python)

## License

This is a proof of concept for educational and testing purposes. Ensure compliance with your organization's policies and Microsoft's terms of service when using these APIs.
