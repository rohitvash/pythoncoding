"""
Pull data from an Excel file stored in SharePoint using Microsoft Graph API.

Requirements:
    pip install msal requests pandas openpyxl

Setup:
    1. Register an app in Azure Active Directory (Azure Portal > App registrations)
    2. Grant API permissions: Sites.Read.All (or Files.Read.All) under Microsoft Graph
    3. Create a client secret and note the values below
"""

import io
import msal
import requests
import pandas as pd


# ---------------------------------------------------------------------------
# Configuration — fill these in or load from environment variables
# ---------------------------------------------------------------------------
TENANT_ID = "your-tenant-id"           # Azure AD tenant ID
CLIENT_ID = "your-client-id"           # App (client) ID from Azure AD
CLIENT_SECRET = "your-client-secret"   # Client secret value

# SharePoint details
SHAREPOINT_HOST = "yourtenant.sharepoint.com"   # e.g. contoso.sharepoint.com
SITE_NAME = "your-site-name"                    # site path after /sites/
FILE_PATH = "/Shared Documents/yourfile.xlsx"   # server-relative path inside the site
# ---------------------------------------------------------------------------


def get_access_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    """Obtain an OAuth2 access token using client credentials flow."""
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.ConfidentialClientApplication(
        client_id,
        authority=authority,
        client_credential=client_secret,
    )
    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )
    if "access_token" not in result:
        raise RuntimeError(
            f"Could not obtain token: {result.get('error_description', result)}"
        )
    return result["access_token"]


def get_site_id(token: str, sharepoint_host: str, site_name: str) -> str:
    """Resolve the SharePoint site ID via Microsoft Graph."""
    url = f"https://graph.microsoft.com/v1.0/sites/{sharepoint_host}:/sites/{site_name}"
    response = requests.get(url, headers={"Authorization": f"Bearer {token}"})
    response.raise_for_status()
    return response.json()["id"]


def download_excel(token: str, site_id: str, file_path: str) -> bytes:
    """Download the raw bytes of a file from SharePoint via Microsoft Graph."""
    # URL-encode the colon in the path prefix required by Graph
    url = (
        f"https://graph.microsoft.com/v1.0/sites/{site_id}"
        f"/drive/root:{file_path}:/content"
    )
    response = requests.get(url, headers={"Authorization": f"Bearer {token}"})
    response.raise_for_status()
    return response.content


def read_excel(file_bytes: bytes, sheet_name: str = 0) -> pd.DataFrame:
    """Parse Excel bytes into a pandas DataFrame."""
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, engine="openpyxl")


def main():
    print("Authenticating with Microsoft Graph...")
    token = get_access_token(TENANT_ID, CLIENT_ID, CLIENT_SECRET)

    print(f"Resolving site ID for '{SITE_NAME}'...")
    site_id = get_site_id(token, SHAREPOINT_HOST, SITE_NAME)

    print(f"Downloading '{FILE_PATH}'...")
    file_bytes = download_excel(token, site_id, FILE_PATH)

    print("Parsing Excel data...")
    df = read_excel(file_bytes, sheet_name=0)  # change sheet_name as needed

    print(f"\nLoaded {len(df)} rows x {len(df.columns)} columns\n")
    print(df.head(10))

    # Optional: save to CSV
    # df.to_csv("output.csv", index=False)

    return df


if __name__ == "__main__":
    main()
