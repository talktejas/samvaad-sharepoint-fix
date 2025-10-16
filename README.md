# SharePoint File Download - Samvaad Project

## Project Overview

This repository provides utilities for downloading files from SharePoint shared links. It supports file sharing between two projects:

- **Amrutvaani**: Takes speech video/audio and translates it into various languages
- **Samvaad**: Takes translations and converts them to voice-over in the speaker's own voice

The Amrutvaani team controls access to SharePoint and shares files with Samvaad using this codebase.

> **📁 Note**: Old/deprecated code is available in the `old/` folder for reference only.

---

## Quick Start (5 minutes)

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Setup Environment File

Copy the template and fill in credentials:
```bash
cp .env.example .env
```

Edit `.env` and add your SharePoint credentials:
```
Application (client) ID : ab492690-0f4e-4045-99c8-efbf59097421
Directory (tenant) ID : 1a9a6c3f-5a39-45a7-8211-6aaadc427846
Client Secret : [YOUR_CLIENT_SECRET_VALUE_HERE]
```

⚠️ **IMPORTANT**: Use the **SECRET VALUE**, not the SECRET ID. See "For Amrutvaani Team" section below.

### 3. Test Connection
```bash
python test_sharepoint_login.py
```

Expected output:
```
✅ Credentials loaded successfully!
✅ Authentication successful!
✅ File downloaded successfully!
```

### 4. Use in Your Code
```python
from sharepoint_auth import download_file_from_sharepoint

download_file_from_sharepoint(
    file_url="https://srmd.sharepoint.com/:u:/s/HindiTeam/...",
    output_path="./downloaded_file.bin",
    base_url="https://srmd.sharepoint.com/sites/HindiTeam"
)
```

---

## Problem & Solution

### The Error
```
AADSTS7000215: Invalid client secret provided.
Ensure the secret being sent in the request is the client secret value,
not the client secret ID
```

### Root Cause
The `.env` file contains the **Client Secret ID** (`3954bb07-ead5-4e60-8785-0f529686f9e9`), not the **Secret VALUE**.

### Understanding the Difference
When you create a client secret in Azure AD, you get TWO different values:

| Type | Format | Example | Use? |
|------|--------|---------|------|
| **Secret ID** | Short UUID | `3954bb07-ead5-4e60-8785-0f529686f9e9` | ❌ NO |
| **Secret VALUE** | Long string | `a8Q~abcdefghijklmnopqrstuvwxyz1234567890ABC` | ✅ YES |

**You must use the SECRET VALUE**, not the ID.

---

## For Amrutvaani Team: How to Get the Correct Secret

### Step 1: Access Azure AD Portal
1. Go to [Azure Portal](https://portal.azure.com)
2. Sign in with your organizational account
3. Navigate to **Azure Active Directory**
4. Click on **App registrations** in the left menu
5. Find the app with Client ID: `ab492690-0f4e-4045-99c8-efbf59097421`

### Step 2: Create a NEW Client Secret
Since the original secret VALUE was not saved, create a new one:

1. In your app registration, click **Certificates & secrets** in the left menu
2. Under **Client secrets** section, click **+ New client secret**
3. Add a description (e.g., "Samvaad SharePoint Access - Oct 2025")
4. Choose expiration: 24 months (recommended)
5. Click **Add**

### Step 3: IMMEDIATELY Copy the Secret VALUE ⚠️ CRITICAL
**The secret VALUE is shown ONLY ONCE right after creation!**

1. You'll see a new secret entry with:
   - **Secret ID** (like `a1b2c3d4-...`) - ❌ DON'T copy this
   - **Value** (like `a8Q~abc...`) - ✅ COPY THIS!

2. Click the **Copy** icon next to the **Value** field
3. The VALUE will be a long string (typically 40+ characters)
4. It may contain special characters like `~`, `.`, `-`, `_`

### Step 4: Update the .env File
Open `.env` and update:

```
# BEFORE (WRONG - this is the ID)
Client Secret : 3954bb07-ead5-4e60-8785-0f529686f9e9

# AFTER (CORRECT - this is the VALUE)
Client Secret : a8Q~abcdefghijklmnopqrstuvwxyz1234567890ABC
```

### Step 5: Test the Connection
```bash
python test_sharepoint_login.py
```

### If You Can't Access Azure AD
Contact someone with Azure AD access:
- IT administrator
- Person who originally created the app
- Ask them to create a new client secret and share the **VALUE** (not ID)

---

## Code Analysis: Why sharepoint.py Failed

### ✅ What Was Correct in sharepoint.py
The original `sharepoint.py` code was **fundamentally correct**:
- ✅ Modern authentication method (ClientCredential)
- ✅ Correct API calls (get_file_by_guest_url)
- ✅ Proper file download pattern

### ❌ Why It Failed
**Line 6 had the wrong type of secret:**
```python
client_secret = "3954bb07-ead5-4e60-8785-0f529686f9e9"  # This is the SECRET ID ❌
```

**It should have been:**
```python
client_secret = "a8Q~abcdefghijklmnopqrstuvwxyz1234567890ABC"  # This is the SECRET VALUE ✅
```

### Improvements in New Scripts
`sharepoint_auth.py` improves on the original with:

| Aspect | `sharepoint.py` | `sharepoint_auth.py` |
|--------|----------------|---------------------|
| **Authentication** | ✅ Correct | ✅ Same approach |
| **Credentials** | ❌ Hardcoded | ✅ Loads from .env |
| **Error Handling** | ❌ None | ✅ Comprehensive |
| **Error Messages** | ❌ Generic | ✅ Specific & helpful |
| **Secret Detection** | ❌ None | ✅ Detects ID vs VALUE |
| **Documentation** | ❌ Minimal | ✅ Extensive |

---

## Usage Guide

### Basic Download
```python
from sharepoint_auth import download_file_from_sharepoint

success = download_file_from_sharepoint(
    file_url="https://srmd.sharepoint.com/:u:/s/HindiTeam/EZRigzPaJXRIh8XOi9RNca8BkEtjeNe0LvXUjf9pNAcMDw",
    output_path="./downloaded_file.bin",
    base_url="https://srmd.sharepoint.com/sites/HindiTeam"
)
```

### Using Custom Credentials
```python
from sharepoint_auth import download_file_from_sharepoint

download_file_from_sharepoint(
    file_url="...",
    output_path="...",
    base_url="...",
    client_id="your-client-id",
    client_secret="your-client-secret"
)
```

### Authentication Only (No Download)
```python
from sharepoint_auth import authenticate_sharepoint

ctx = authenticate_sharepoint(
    base_url="https://srmd.sharepoint.com/sites/HindiTeam"
)
print("✅ Connected to SharePoint!")
```

---

## Common Issues & Solutions

### Issue: "Invalid client secret provided" (AADSTS7000215)
**Problem**: Using Secret ID instead of Secret VALUE
**Solution**: Follow "For Amrutvaani Team" section above

### Issue: "An error occurred while retrieving auth cookies"
**Problem**: Using deprecated user credential authentication
**Solution**: The new scripts use modern app-only authentication (fixed)

### Issue: "File not found" (404)
**Causes**:
1. Shared link has expired or been revoked
2. The `base_url` doesn't match where file is hosted
3. The app doesn't have permission to access the file

**Solution**: Verify the shared link and base URL are correct

### Issue: "Permission denied"
**Problem**: App lacks required SharePoint permissions
**Solution**: Contact Microsoft 365 tenant administrator to grant permissions:
- `Sites.Read.All` - Read site contents
- `Sites.ReadWrite.All` - Write to sites (if needed)
- `Files.Read.All` - Read files

---

## Authentication Method

**Type**: App-Only Authentication with ClientCredential
- ✅ Modern Microsoft authentication (2024/2025 compatible)
- ✅ Secure for automated/background processes
- ✅ No user interaction required
- ✅ Standard for production deployments

**Why not username/password?**
- ❌ Microsoft deprecated this authentication flow
- ❌ No longer works with current security requirements
- ❌ Requires user presence/MFA handling

---

## File Structure

### Active Files (Current, Use These)
```
├── sharepoint_auth.py           # ✅ Main module - USE THIS
├── test_sharepoint_login.py     # ✅ Test script
├── requirements.txt             # ✅ Dependencies
├── .env.example                 # ✅ Credentials template
├── .env                         # ✅ Your credentials (gitignored)
├── .gitignore                   # ✅ Git ignore rules
└── README.md                    # ✅ This file
```

### Old/Deprecated Files (Reference Only)
See `old/` folder:
```
old/
├── sharepoint.py                # ❌ Old version (hardcoded creds)
├── sharepoint_download.py       # ❌ Broken (deprecated auth)
├── README.md                    # ❌ Old documentation
└── error_log.txt                # ❌ Original error details
```

### Documentation
```
├── CLAUDE.md                    # 📚 Technical guide for AI assistants
└── sharepoint-py-analysis.md    # 📚 Code analysis reference
```

---

## Security Best Practices

1. **Never commit `.env` file** - It contains sensitive credentials
2. **Store SECRET VALUE securely** - Keep backup in password manager
3. **Rotate secrets periodically** - Create new secrets before expiration
4. **Limit access to `.env`** - Restrict who can read credentials
5. **Monitor secret expiration** - Set reminders before expiry date

---

## Testing

### Run Full Test Suite
```bash
python test_sharepoint_login.py
```

### Test Results Explained
```
✅ PASS - Credentials Loading
  • Credentials loaded from .env
  • Client ID, Tenant ID, Client Secret found
  • Secret format validated

✅ PASS - Authentication
  • Connected to SharePoint
  • Authentication token obtained
  • Ready to download files

✅ PASS - File Download
  • File accessible via shared link
  • Download completed successfully
  • File saved to specified location
```

---

## Support & Troubleshooting

### For Authentication Issues
- Contact Amrutvaani team or Azure AD administrator
- Verify client secret VALUE is correct (not ID)
- Check app has proper SharePoint permissions

### For Code Issues
- Run test script: `python test_sharepoint_login.py`
- Check error messages for specific details
- Review logs for detailed error information

### For SharePoint Permissions Issues
- Contact Microsoft 365 tenant administrator
- Verify app has `Sites.Read.All` and `Files.Read.All` permissions
- Ensure admin consent is granted

---

## Reference Links

- [Microsoft Auth Flow Changes](https://learn.microsoft.com/en-us/answers/questions/5547935/an-error-occurred-while-retrieving-auth-cookies-fr)
- [Office365-REST-Python-Client Documentation](https://pypi.org/project/Office365-REST-Python-Client/)
- [Azure AD App Registration Guide](https://learn.microsoft.com/en-us/azure/active-directory/develop/quickstart-register-app)
- [SharePoint API Permissions](https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/permission-scopes-for-sharepoint)

---

## Version History

| Version | Date | Changes |
|---------|------|---------|
| 2.0 | Oct 2025 | New app-only auth, .env loading, comprehensive error handling |
| 1.0 | Sep 2025 | Initial version with hardcoded credentials |

---

**Status**: ✅ Production Ready (pending correct client secret VALUE)
**Last Updated**: October 16, 2025
