import os
import json
import requests
from msal import ConfidentialClientApplication
from dotenv import load_dotenv

# --------------------------------------------------
# Load environment variables
# --------------------------------------------------
load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CERT_THUMBPRINT = os.getenv("CERT_THUMBPRINT")
SITE_URL = os.getenv("SITE_URL")
SCOPE = os.getenv("SCOPE")
PRIVATE_KEY_PATH = os.getenv("PRIVATE_KEY_PATH")

# --------------------------------------------------
# Validate config
# --------------------------------------------------
if not all([
    TENANT_ID,
    CLIENT_ID,
    CERT_THUMBPRINT,
    SITE_URL,
    SCOPE,
    PRIVATE_KEY_PATH
]):
    raise EnvironmentError("❌ Missing required environment variables")

# --------------------------------------------------
# Read private key
# --------------------------------------------------
with open(PRIVATE_KEY_PATH, "r") as file:
    private_key = file.read()

# --------------------------------------------------
# MSAL setup
# --------------------------------------------------
authority = f"https://login.microsoftonline.com/{TENANT_ID}"

app = ConfidentialClientApplication(
    client_id=CLIENT_ID,
    authority=authority,
    client_credential={
        "private_key": private_key,
        "thumbprint": CERT_THUMBPRINT,
    },
)

# --------------------------------------------------
# Acquire token
# --------------------------------------------------
token_response = app.acquire_token_for_client(scopes=[SCOPE])

if "access_token" not in token_response:
    raise Exception(f"❌ Token acquisition failed: {token_response}")

access_token = token_response["access_token"]

# --------------------------------------------------
# Call SharePoint REST API
# --------------------------------------------------
def download_sharepoint_file(access_token, site_url, server_relative_url, local_path):
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Accept": "application/octet-stream"
    }
    download_url = (
        f"{site_url}/_api/web/GetFileByServerRelativeUrl"
        f"('{server_relative_url}')/$value"
    )

    with requests.get(download_url, headers=headers, stream=True) as response:
        response.raise_for_status()
        os.makedirs(os.path.dirname(local_path), exist_ok=True)

        with open(local_path, "wb") as f:
            for chunk in response.iter_content(chunk_size=8192):
                f.write(chunk)

    print(f"Downloaded: {local_path}")

# Example usage
server_relative_url = "/sites/Retail/Shared Documents/Cost and Pricing Analysis - Western Region.xlsx"
local_path = "C:\\Users\\Senura_128022\\OneDrive - Dialog Axiata PLC\\Desktop\\Python AI\\Cost and Pricing Analysis - Western Region.xlsx"

download_sharepoint_file(access_token, SITE_URL, server_relative_url, local_path)
