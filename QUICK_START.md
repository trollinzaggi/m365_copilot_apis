# Quick Start Guide

## Installation

```bash
# Navigate to the project directory
cd "/Users/bijoykarnani/VS Code/m365_copilot_apis"

# Install dependencies
pip install -r requirements.txt
```

## Option 1: Using Existing Token (Fastest)

1. Get a token from Graph Explorer:
   - Visit https://developer.microsoft.com/en-us/graph/graph-explorer
   - Sign in with your M365 account
   - Copy the access token from the "Access Token" tab

2. Test with Python:
```python
from copilot_client import M365CopilotClient

client = M365CopilotClient()
client.use_existing_token("YOUR_TOKEN_HERE")

# Test search
results = client.semantic_search("meeting")
print(f"Found results: {results}")
```

3. Or use the CLI:
```bash
python cli.py search "meeting notes" --token "YOUR_TOKEN_HERE"
```

## Option 2: OAuth Setup

1. Create Azure AD App:
   - Go to https://portal.azure.com
   - Azure Active Directory > App registrations > New registration
   - Name: M365 Copilot Explorer
   - Redirect URI: http://localhost (Public client)
   - Copy the Application ID

2. Create .env file:
```bash
cp .env.example .env
```

3. Edit .env and add your Application ID:
```
AZURE_CLIENT_ID=your-application-id-here
AZURE_TENANT_ID=common
```

4. Test authentication:
```bash
python test_setup.py
```

5. Start exploring with Jupyter:
```bash
jupyter notebook exploration.ipynb
```

## Quick CLI Examples

```bash
# Get your profile
python cli.py profile --token "YOUR_TOKEN"

# Search for documents
python cli.py search "quarterly report" --output results.csv

# Get recent files
python cli.py files --count 50 --output files.csv

# Get AI insights
python cli.py insights --type trending
```

## Troubleshooting

If you encounter issues:

1. Verify installation:
```bash
python test_setup.py
```

2. Check token validity (tokens expire after 1 hour)

3. Ensure you have the necessary M365 licenses

4. For OAuth issues, verify your Azure AD app configuration

## Next Steps

1. Open `exploration.ipynb` in Jupyter for interactive exploration
2. Review the README.md for detailed documentation
3. Customize the search queries in the notebook for your use case
