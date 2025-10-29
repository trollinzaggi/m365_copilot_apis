#!/usr/bin/env python3
"""
Setup script to create all M365 Copilot API files locally
Run this script in your desired directory to create all necessary files
"""

import os
import sys

def create_files():
    """Create all necessary files for the M365 Copilot API project"""
    
    # Create directory if it doesn't exist
    project_dir = "m365_copilot_apis"
    if not os.path.exists(project_dir):
        os.makedirs(project_dir)
        print(f"✅ Created directory: {project_dir}")
    
    # File contents dictionary
    files = {
        "requirements.txt": """# Microsoft Authentication Library
msal>=1.24.0

# HTTP requests
requests>=2.31.0

# Optional: For better console output
colorama>=0.4.6

# Optional: For environment variable management
python-dotenv>=1.0.0
""",

        ".env.example": """# Copy this file to .env and update with your actual values
# DO NOT commit .env file with real credentials!

# Azure AD App Registration
AZURE_CLIENT_ID=your-client-id-here
AZURE_TENANT_ID=common

# Optional: Graph Explorer token for testing
# GRAPH_EXPLORER_TOKEN=your-token-here

# Debug mode
DEBUG=False
""",

        ".gitignore": """# Python
__pycache__/
*.py[cod]
.Python
venv/
.env

# Token cache
token_cache.pkl
*.pkl

# IDE
.vscode/
.idea/

# Credentials
config.py
*.token
credentials.json
"""
    }
    
    # Create each file
    for filename, content in files.items():
        filepath = os.path.join(project_dir, filename)
        with open(filepath, 'w') as f:
            f.write(content)
        print(f"✅ Created: {filename}")
    
    print(f"\n📁 All files created in: {os.path.abspath(project_dir)}")
    print("\n🚀 Next steps:")
    print("1. cd m365_copilot_apis")
    print("2. pip install -r requirements.txt")
    print("3. Get the main Python files from the next output")

if __name__ == "__main__":
    create_files()
    print("\n✅ Setup complete! Now copy the main Python files from the following outputs.")
