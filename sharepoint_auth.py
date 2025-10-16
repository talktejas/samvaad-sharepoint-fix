"""
SharePoint Authentication and File Download Module

This module provides functions to authenticate with SharePoint using
app-only authentication (ClientCredential) and download files from shared links.

Usage:
    from sharepoint_auth import download_file_from_sharepoint

    download_file_from_sharepoint(
        file_url="https://srmd.sharepoint.com/:u:/s/HindiTeam/...",
        output_path="./downloaded_file.bin",
        base_url="https://srmd.sharepoint.com/sites/HindiTeam"
    )
"""

import os
from pathlib import Path
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential


def load_credentials_from_env():
    """
    Load SharePoint credentials from .env file or environment variables.

    Returns:
        tuple: (client_id, client_secret, tenant_id)

    Raises:
        ValueError: If required credentials are missing
    """
    # Try to load from .env file
    env_file = Path(__file__).parent / ".env"
    if env_file.exists():
        with open(env_file, 'r') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#'):
                    continue

                # Parse different formats in .env
                if 'Application (client) ID' in line or 'CLIENT_ID' in line:
                    client_id = line.split(':')[-1].strip()
                elif 'Client Secret' in line and 'client)' not in line:
                    client_secret = line.split(':')[-1].strip()
                elif 'Directory (tenant) ID' in line or 'TENANT_ID' in line:
                    tenant_id = line.split(':')[-1].strip()

    # Also check environment variables (they take precedence)
    client_id = os.getenv('SHAREPOINT_CLIENT_ID', client_id if 'client_id' in locals() else None)
    client_secret = os.getenv('SHAREPOINT_CLIENT_SECRET', client_secret if 'client_secret' in locals() else None)
    tenant_id = os.getenv('SHAREPOINT_TENANT_ID', tenant_id if 'tenant_id' in locals() else None)

    # Validate
    if not client_id:
        raise ValueError("Client ID not found. Please set SHAREPOINT_CLIENT_ID in .env or environment")
    if not client_secret:
        raise ValueError("Client Secret not found. Please set SHAREPOINT_CLIENT_SECRET in .env or environment")
    if not tenant_id:
        raise ValueError("Tenant ID not found. Please set SHAREPOINT_TENANT_ID in .env or environment")

    return client_id, client_secret, tenant_id


def authenticate_sharepoint(base_url, client_id=None, client_secret=None):
    """
    Authenticate to SharePoint using app-only authentication.

    Args:
        base_url (str): SharePoint site base URL (e.g., "https://srmd.sharepoint.com/sites/HindiTeam")
        client_id (str, optional): Application client ID. If None, loads from .env
        client_secret (str, optional): Application client secret. If None, loads from .env

    Returns:
        ClientContext: Authenticated SharePoint context

    Raises:
        ValueError: If authentication fails
    """
    try:
        # Load credentials if not provided
        if not client_id or not client_secret:
            client_id, client_secret, _ = load_credentials_from_env()

        # Create client context with app-only authentication
        credentials = ClientCredential(client_id, client_secret)
        ctx = ClientContext(base_url).with_credentials(credentials)

        return ctx

    except Exception as e:
        error_msg = str(e)

        # Provide helpful error messages
        if "AADSTS7000215" in error_msg or "Invalid client secret" in error_msg:
            raise ValueError(
                "❌ AUTHENTICATION ERROR: Invalid client secret provided.\n"
                "The client secret in your .env file is the SECRET ID, not the SECRET VALUE.\n\n"
                "To fix this:\n"
                "1. Ask the Amrutvaani team to go to Azure AD App Registration\n"
                "2. Navigate to 'Certificates & secrets'\n"
                "3. Create a NEW client secret\n"
                "4. Copy the SECRET VALUE (shown only once, not the ID)\n"
                "5. Update the 'Client Secret' line in .env file with this VALUE\n\n"
                f"Original error: {error_msg}"
            )
        elif "401" in error_msg or "Unauthorized" in error_msg:
            raise ValueError(
                "❌ AUTHENTICATION ERROR: Unauthorized access.\n"
                "Possible causes:\n"
                "1. Invalid client secret (check if it's the VALUE not ID)\n"
                "2. App doesn't have permission to access SharePoint\n"
                "3. Client ID or Tenant ID is incorrect\n\n"
                f"Original error: {error_msg}"
            )
        else:
            raise ValueError(f"❌ AUTHENTICATION ERROR: {error_msg}")


def download_file_from_sharepoint(file_url, output_path, base_url, client_id=None, client_secret=None):
    """
    Download a file from SharePoint using a shared link.

    Args:
        file_url (str): SharePoint shared link URL (e.g., "https://srmd.sharepoint.com/:u:/s/HindiTeam/...")
        output_path (str): Local path where file should be saved
        base_url (str): SharePoint site base URL (e.g., "https://srmd.sharepoint.com/sites/HindiTeam")
        client_id (str, optional): Application client ID. If None, loads from .env
        client_secret (str, optional): Application client secret. If None, loads from .env

    Returns:
        bool: True if download successful, False otherwise

    Example:
        >>> download_file_from_sharepoint(
        ...     file_url="https://srmd.sharepoint.com/:u:/s/HindiTeam/EZRigzPaJXRIh8XOi9RNca8BkEtjeNe0LvXUjf9pNAcMDw",
        ...     output_path="./downloaded_file.bin",
        ...     base_url="https://srmd.sharepoint.com/sites/HindiTeam"
        ... )
    """
    try:
        print(f"🔐 Authenticating to SharePoint...")
        ctx = authenticate_sharepoint(base_url, client_id, client_secret)
        print(f"✅ Authentication successful!")

        print(f"📥 Downloading file from: {file_url}")

        # Create output directory if it doesn't exist
        output_dir = Path(output_path).parent
        output_dir.mkdir(parents=True, exist_ok=True)

        # Download the file
        with open(output_path, "wb") as local_file:
            file = (
                ctx.web.get_file_by_guest_url(file_url)
                .download(local_file)
                .execute_query()
            )

        print(f"✅ File downloaded successfully to: {output_path}")
        return True

    except ValueError as e:
        # Re-raise authentication errors with helpful messages
        print(f"\n{str(e)}\n")
        return False

    except Exception as e:
        error_msg = str(e)

        if "404" in error_msg or "not exist" in error_msg.lower():
            print(
                f"❌ FILE NOT FOUND ERROR\n"
                f"The file does not exist or the URL is incorrect.\n"
                f"Possible causes:\n"
                f"1. The shared link has expired or been revoked\n"
                f"2. The base_url doesn't match where the file is hosted\n"
                f"3. The app doesn't have permission to access this file\n"
                f"\nProvided URL: {file_url}\n"
                f"Base URL: {base_url}\n"
                f"\nOriginal error: {error_msg}"
            )
        else:
            print(f"❌ DOWNLOAD ERROR: {error_msg}")

        return False


if __name__ == "__main__":
    # Example usage
    print("SharePoint Authentication Module")
    print("=" * 50)

    # Test with example URL from CLAUDE.md
    test_url = "https://srmd.sharepoint.com/:u:/s/HindiTeam/EZRigzPaJXRIh8XOi9RNca8BkEtjeNe0LvXUjf9pNAcMDw?e=WphTbT"
    output_file = "./downloaded_file.bin"
    sharepoint_base = "https://srmd.sharepoint.com/sites/HindiTeam"

    success = download_file_from_sharepoint(test_url, output_file, sharepoint_base)

    if success:
        print("\n✅ Test completed successfully!")
    else:
        print("\n❌ Test failed. Please check the error messages above.")
