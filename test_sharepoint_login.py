"""
SharePoint Login Test Script

This script tests the SharePoint authentication and file download functionality.
It provides detailed feedback about what works and what needs to be fixed.

Usage:
    python test_sharepoint_login.py
"""

import os
import sys
from pathlib import Path
from sharepoint_auth import authenticate_sharepoint, download_file_from_sharepoint, load_credentials_from_env


def print_section(title):
    """Print a formatted section header"""
    print("\n" + "=" * 70)
    print(f"  {title}")
    print("=" * 70)


def test_credentials_loading():
    """Test if credentials can be loaded from .env file"""
    print_section("TEST 1: Loading Credentials from .env")

    try:
        client_id, client_secret, tenant_id = load_credentials_from_env()

        print("✅ Credentials loaded successfully!")
        print(f"\n📋 Credential Summary:")
        print(f"   Client ID:     {client_id}")
        print(f"   Client Secret: {client_secret[:8]}...{client_secret[-8:]} (partial)")
        print(f"   Tenant ID:     {tenant_id}")

        # Check if client secret looks like an ID (UUID format) vs a VALUE
        if len(client_secret) < 20 or '-' in client_secret:
            print("\n⚠️  WARNING: Client secret looks like a SECRET ID, not a SECRET VALUE!")
            print("   The authentication will likely fail.")
            print("   Secret IDs are short UUIDs like: '3954bb07-ead5-4e60-8785-0f529686f9e9'")
            print("   Secret VALUES are longer strings without dashes.")
            return False

        return True

    except Exception as e:
        print(f"❌ Failed to load credentials: {e}")
        return False


def test_authentication():
    """Test SharePoint authentication"""
    print_section("TEST 2: SharePoint Authentication")

    # Use the base URL from the example
    base_url = "https://srmd.sharepoint.com/sites/HindiTeam"

    try:
        print(f"🔐 Attempting to authenticate to: {base_url}")
        ctx = authenticate_sharepoint(base_url)
        print("✅ Authentication successful!")
        print("   Connection to SharePoint established.")
        return True

    except ValueError as e:
        print(f"\n{str(e)}")
        return False

    except Exception as e:
        print(f"❌ Authentication failed: {e}")
        return False


def test_file_download():
    """Test downloading a file from SharePoint shared link"""
    print_section("TEST 3: File Download from Shared Link")

    # Test URL from CLAUDE.md
    test_url = "https://srmd.sharepoint.com/:u:/s/HindiTeam/EZRigzPaJXRIh8XOi9RNca8BkEtjeNe0LvXUjf9pNAcMDw?e=WphTbT"
    output_path = "./test_download.bin"
    base_url = "https://srmd.sharepoint.com/sites/HindiTeam"

    print(f"📥 Attempting to download file...")
    print(f"   URL: {test_url[:60]}...")
    print(f"   Output: {output_path}")

    success = download_file_from_sharepoint(test_url, output_path, base_url)

    if success and os.path.exists(output_path):
        file_size = os.path.getsize(output_path)
        print(f"\n✅ File downloaded successfully!")
        print(f"   File size: {file_size} bytes")
        print(f"   Location: {Path(output_path).absolute()}")

        # Clean up test file
        try:
            os.remove(output_path)
            print(f"   Cleaned up test file.")
        except:
            pass

        return True
    else:
        print("\n❌ File download failed.")
        return False


def print_final_summary(results):
    """Print final test summary"""
    print_section("TEST SUMMARY")

    total_tests = len(results)
    passed_tests = sum(results.values())

    print(f"\nTests Passed: {passed_tests}/{total_tests}\n")

    for test_name, passed in results.items():
        status = "✅ PASS" if passed else "❌ FAIL"
        print(f"   {status}  {test_name}")

    if passed_tests == total_tests:
        print("\n🎉 All tests passed! SharePoint authentication is working correctly.")
    elif results.get("Credentials Loading", False) and not results.get("Authentication", False):
        print("\n⚠️  NEXT STEPS:")
        print("   1. The client secret in your .env is likely the SECRET ID, not VALUE")
        print("   2. Contact Amrutvaani team to provide the correct CLIENT SECRET VALUE")
        print("   3. See INSTRUCTIONS_FOR_AMRUTVAANI.md for detailed steps")
    else:
        print("\n⚠️  Some tests failed. Please review the error messages above.")


def main():
    """Run all tests"""
    print("=" * 70)
    print("  SharePoint Authentication Test Suite")
    print("  Testing connection to: srmd.sharepoint.com")
    print("=" * 70)

    # Store test results
    results = {}

    # Test 1: Credentials loading
    results["Credentials Loading"] = test_credentials_loading()

    # Only proceed with authentication test if credentials loaded
    if results["Credentials Loading"]:
        # Test 2: Authentication
        results["Authentication"] = test_authentication()

        # Only proceed with download test if authentication worked
        if results["Authentication"]:
            # Test 3: File download
            results["File Download"] = test_file_download()
        else:
            results["File Download"] = False
    else:
        results["Authentication"] = False
        results["File Download"] = False

    # Print final summary
    print_final_summary(results)

    # Exit with appropriate code
    if all(results.values()):
        sys.exit(0)
    else:
        sys.exit(1)


if __name__ == "__main__":
    main()
