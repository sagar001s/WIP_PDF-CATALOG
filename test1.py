import requests
import os
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Get Azure credentials from environment variables
TENANT_ID = os.getenv("AZURE_TENANT_ID")
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")
SCOPE = "https://graph.microsoft.com/.default"

TOKEN_URL = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"

# Request payload
data = {
    "grant_type": "client_credentials",
    "client_id": CLIENT_ID,
    "client_secret": CLIENT_SECRET,
    "scope": SCOPE
}

# Step 1: Get Access Token
response = requests.post(TOKEN_URL, data=data)
token_data = response.json()

# Extract the access token
ACCESS_TOKEN = token_data.get("access_token")

if ACCESS_TOKEN:
    print("Access Token obtained successfully!")
else:
    print("Failed to obtain token:", token_data)
    exit()

HEADERS = {"Authorization": f"Bearer {ACCESS_TOKEN}"}

# Step 2: Fetch SharePoint Site ID
SITE_SEARCH_URL = "https://graph.microsoft.com/v1.0/sites?search=ynotind"

response = requests.get(SITE_SEARCH_URL, headers=HEADERS)
site_data = response.json()

if "value" in site_data and len(site_data["value"]) > 0:
    SITE_ID = site_data["value"][0]["id"]
    print(f"SharePoint Site ID: {SITE_ID}")
else:
    print("Failed to fetch Site ID:", site_data)
    exit()

# Step 3: Fetch SharePoint Site Details
SITE_URL = f"https://graph.microsoft.com/v1.0/sites/{SITE_ID}"

response = requests.get(SITE_URL, headers=HEADERS)
print("SharePoint Site Details:")
print(response.json())
