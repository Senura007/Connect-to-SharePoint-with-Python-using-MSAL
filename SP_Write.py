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
headers = {
    "Authorization": f"Bearer {access_token}",
    "Accept": "application/json;odata=nometadata",
    "Content-Type": "application/json"
}


request_url = (
    f"{SITE_URL}/_api/web/lists/GetByTitle('Retail Accounts')/items"
)
payload = {
    "Title": "Retail Account - Raleigh",
    "Store_x0020_Name": "Coho Raleigh"}
request_url = (
    f"{SITE_URL}/_api/web/lists/GetByTitle('Retail Accounts')/items"
)

response = requests.post(
    request_url,
    headers=headers,
    json=payload
)

print(response.status_code)
print(json.dumps(response.json(), indent=4))
