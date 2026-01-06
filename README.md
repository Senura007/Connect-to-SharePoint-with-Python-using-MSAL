# SharePoint Integration with Python using MSAL (Certificate-Based Authentication)

This repository demonstrates a **complete, beginner-friendly integration** between **Python** and **SharePoint Online** using **Microsoft Entra ID (Azure AD)**, **certificate-based authentication**, and **MSAL**.

If you follow this guide step by step, **you do NOT need an Azure subscription**, and even a complete beginner can successfully connect to SharePoint.

---

## 📌 What This Repository Covers

* App Registration (Microsoft Entra ID)
* Certificate-based authentication (OpenSSL)
* Granting SharePoint permissions
* Python virtual environment setup
* Secure configuration using `.env`
* MSAL authentication
* Reading SharePoint list items
* Writing SharePoint list items
* Downloading files from a document library
* Token reuse & best practices

---

## 🧩 Architecture Overview

```
Python Application
      │
      │  Certificate-based Auth (MSAL)
      ▼
Microsoft Entra ID (Azure AD)
      │
      │  OAuth 2.0 Access Token
      ▼
SharePoint Online REST API
```

---

## ✅ Prerequisites (Start Here)

### 🐍 Python

* Python **3.9 or later** (recommended **3.10**)

Verify installation:

```powershell
python --version
```

---

### 🧰 Python Packages

Install inside a virtual environment:

```powershell
pip install msal requests python-dotenv
```

| Package       | Purpose                           |
| ------------- | --------------------------------- |
| msal          | Microsoft Entra ID authentication |
| requests      | SharePoint REST API calls         |
| python-dotenv | Load `.env` variables             |

---

### 🔐 OpenSSL

Required for certificate generation.

Verify:

```powershell
openssl version
```

Ensure OpenSSL is installed and available in your system `PATH`.

---

## 🟦 Step 1: Create an App Registration (Entra ID)

1. Open **Microsoft Entra Admin Center**
2. Navigate to:

```
Applications → App registrations → New registration
```

3. App name: `SP-Integration`
4. Supported account type:

```
Accounts in this organizational directory only
```

5. Click **Register**

📌 Save these values:

* **Tenant ID**
* **Client ID**

---

## 🟦 Step 2: Generate Certificate Using OpenSSL

Run the following command on OpenSSL Command Prompt:

```bash
openssl req -new -newkey rsa:2048 -nodes -x509 -days 3650 -keyout privatekey.pem -out cert.pem
```

### Output Files

| File             | Purpose                      |
| ---------------- | ---------------------------- |
| `privatekey.pem` | Used by Python (KEEP SECRET) |
| `cert.pem`       | Uploaded to Entra ID         |

Your private key **must contain**:

```
-----BEGIN PRIVATE KEY-----
...
-----END PRIVATE KEY-----
```

---

## 🟦 Step 3: Upload Certificate to App Registration

1. Go to **App Registration → Certificates & secrets**
2. Upload **cert.pem**
3. Copy the generated **Thumbprint**

---

## 🟦 Step 4: Grant SharePoint Permissions

Navigate to:

```
API Permissions → Microsoft APIs → SharePoint → Application permissions
```

Add:

* `Sites.Read.All`
* `Sites.ReadWrite.All`
* `Sites.FullControl.All`

### Admin Consent (Mandatory)

Click:

```
Grant admin consent
```

---

## 🟦 Step 5: Create Python Virtual Environment

```powershell
python -m venv venv
venv\Scripts\activate
```

Install dependencies:

```powershell
pip install msal requests python-dotenv 
```

---

## 🟦 Step 6: Environment Configuration (.env)

Create a `.env` file in the project root:

```env
TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CERT_THUMBPRINT=XXXXXXXXXXXXXXXXXXXXXXXXXXXX
SITE_URL=https://contoso.sharepoint.com/sites/Retail
SCOPE=https://contoso.sharepoint.com/.default
PRIVATE_KEY_PATH=privatekey.pem
```

---

## 🟦 Step 7: Authenticate with MSAL (Certificate-Based)

```python
from msal import ConfidentialClientApplication
from dotenv import load_dotenv
import os

load_dotenv()

with open(os.getenv("PRIVATE_KEY_PATH"), "r") as f:
    private_key = f.read()

app = ConfidentialClientApplication(
    client_id=os.getenv("CLIENT_ID"),
    authority=f"https://login.microsoftonline.com/{os.getenv('TENANT_ID')}",
    client_credential={
        "private_key": private_key,
        "thumbprint": os.getenv("CERT_THUMBPRINT"),
    }
)

result = app.acquire_token_for_client([
    os.getenv("SCOPE")
])

access_token = result["access_token"]
```

---

## 🟦 Step 8: Read SharePoint List Items

```python
import requests
import os

headers = {
    "Authorization": f"Bearer {access_token}",
    "Accept": "application/json;odata=nometadata"
}

url = f"{os.getenv('SITE_URL')}/_api/web/lists/GetByTitle('Retail Accounts')/items"

response = requests.get(url, headers=headers)
print(response.json())
```

---

## 🟦 Step 9: Write to a SharePoint List

```python
payload = {
    "__metadata": {"type": "SP.Data.Retail_x0020_AccountsListItem"},
    "Store_x0020_Name": "Demo Store",
    "City": "Colombo",
    "CountryOrRegion": "LK",
    "Sales_x0020_Target": 25000
}

headers["Content-Type"] = "application/json;odata=verbose"

requests.post(url, headers=headers, json=payload)
```

---

## 🟦 Step 10: Download File from Document Library

```python
file_url = (
    f"{os.getenv('SITE_URL')}/_api/web/GetFileByServerRelativeUrl"
    "('/sites/Retail/Shared Documents/sample.xlsx')/$value"
)

with requests.get(file_url, headers=headers, stream=True) as r:
    with open("sample.xlsx", "wb") as f:
        f.write(r.content)
```

---

## 🟦 Token Reuse (Best Practice)

* Access tokens are valid for **~1 hour**
* MSAL automatically caches tokens in memory
* New tokens are generated only when expired

No manual refresh logic is required for most use cases.

---

## 🎉 You Are Done!

You now have a **fully working SharePoint integration with Python using MSAL and certificates**.

Happy coding 🚀

---
## 🟦 References

* [How to integrate with the SharePoint API via Python](https://www.merge.dev/blog/sharepoint-api-python)
* [How to connect to SharePoint Online with certificate credentials](https://github.com/vgrem/Office365-REST-Python-Client/wiki/How-to-connect-to-SharePoint-Online-with-certificate-credentials)
* [Authenticating with SharePoint Online using Python MSAL library](https://www.youtube.com/watch?v=KWKiwpK-L5o)


