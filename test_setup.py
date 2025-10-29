"""
Test script to verify M365 Copilot API setup
Run this script to test your configuration and authentication
"""

import sys
import os
from datetime import datetime

def test_imports():
    """Test that all required modules can be imported"""
    print("Testing imports...")
    try:
        import msal
        print("  ✓ MSAL imported successfully")
    except ImportError:
        print("  ✗ Failed to import MSAL - run: pip install msal")
        return False
    
    try:
        import requests
        print("  ✓ Requests imported successfully")
    except ImportError:
        print("  ✗ Failed to import requests - run: pip install requests")
        return False
    
    try:
        import pandas
        print("  ✓ Pandas imported successfully")
    except ImportError:
        print("  ✗ Failed to import pandas - run: pip install pandas")
        return False
    
    try:
        import dotenv
        print("  ✓ Python-dotenv imported successfully")
    except ImportError:
        print("  ✗ Failed to import dotenv - run: pip install python-dotenv")
        return False
    
    return True

def test_local_modules():
    """Test that local modules can be imported"""
    print("\nTesting local modules...")
    
    try:
        from copilot_client import M365CopilotClient
        print("  ✓ copilot_client module imported")
    except ImportError as e:
        print(f"  ✗ Failed to import copilot_client: {e}")
        return False
    
    try:
        from config import config
        print("  ✓ config module imported")
    except ImportError as e:
        print(f"  ✗ Failed to import config: {e}")
        return False
    
    try:
        from utils import SearchResultProcessor, DataAnalyzer
        print("  ✓ utils module imported")
    except ImportError as e:
        print(f"  ✗ Failed to import utils: {e}")
        return False
    
    return True

def test_configuration():
    """Test configuration settings"""
    print("\nTesting configuration...")
    
    from config import config
    
    if os.path.exists('.env'):
        print("  ✓ .env file found")
    else:
        print("  ⚠ .env file not found - using defaults or environment variables")
    
    if config.client_id and config.client_id != "":
        print(f"  ✓ Client ID configured: {config.client_id[:8]}...")
    else:
        print("  ⚠ Client ID not configured (required for OAuth)")
    
    print(f"  ℹ Tenant ID: {config.tenant_id}")
    print(f"  ℹ Auth method: {config.auth_method}")
    print(f"  ℹ API version: {config.api_version}")
    
    return True

def test_client_initialization():
    """Test client initialization"""
    print("\nTesting client initialization...")
    
    try:
        from copilot_client import M365CopilotClient
        from config import config
        
        client = M365CopilotClient(
            client_id=config.client_id if config.client_id else None,
            tenant_id=config.tenant_id
        )
        print("  ✓ Client initialized successfully")
        return True
    except Exception as e:
        print(f"  ✗ Failed to initialize client: {e}")
        return False

def main():
    """Run all tests"""
    print("="*50)
    print("M365 Copilot API Setup Test")
    print("="*50)
    print(f"Test started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    tests_passed = 0
    tests_total = 4
    
    # Run tests
    if test_imports():
        tests_passed += 1
    
    if test_local_modules():
        tests_passed += 1
    
    if test_configuration():
        tests_passed += 1
    
    if test_client_initialization():
        tests_passed += 1
    
    # Summary
    print("\n" + "="*50)
    print(f"Test Results: {tests_passed}/{tests_total} passed")
    
    if tests_passed == tests_total:
        print("✅ All tests passed! Your setup is ready.")
        print("\nNext steps:")
        print("1. If using OAuth: Ensure your Azure AD app is configured")
        print("2. If using existing token: Get a token from Graph Explorer")
        print("3. Open exploration.ipynb in Jupyter to start exploring")
    else:
        print("⚠️  Some tests failed. Please fix the issues above.")
    
    print("="*50)

if __name__ == "__main__":
    main()
