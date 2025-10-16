import pandas as pd
from pathlib import Path
import pyodbc
import re
from io import StringIO
import os
from datetime import datetime, timedelta
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
pd.set_option('display.max_columns', None)
from io import BytesIO
from email.message import EmailMessage
from datetime import datetime, timedelta
from office365.sharepoint.client_context import ClientContext
from office365.sharepoint.files.file import File
from office365.runtime.auth.user_credential import UserCredential
import io

from msal import ConfidentialClientApplication

# ==== Azure AD App details ====
tenant_id = "693dea2a-8416-4f04-90f0-2a7637ada123"       # Directory (tenant) ID
client_id = "1bcdf60e-55dd-4a6c-8ada-761de7a14e07"       # Application (client) ID
client_secret = "HzV8Q~v_rIvCBhEJHLQXWNA2EdPMC1e.P4AE4cs4"  # Client secret value you copied

# Authority URL
authority = f"https://login.microsoftonline.com/{tenant_id}"

# Create MSAL app
app = ConfidentialClientApplication(
    client_id=client_id,
    authority=authority,
    client_credential=client_secret
)

# Acquire token
token_result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])

if "access_token" in token_result:
    access_token = token_result["access_token"]
    print("✅ Got access token!")
else:
    print("❌ Failed to get token:", token_result)


import requests

headers = {"Authorization": f"Bearer {access_token}"}
url = "https://graph.microsoft.com/v1.0/sites/lkceleste.sharepoint.com:/sites/BIBRAINS"
response = requests.get(url, headers=headers)
site_data = response.json()

print(site_data)
site_id = site_data["id"]
print("✅ Site ID:", site_id)


# 3️⃣ Get drive ID for 'Documents'
drives_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
drives_data = requests.get(drives_url, headers=headers).json()

drive_id = None
for d in drives_data["value"]:
    if d["name"] == "Documents":  # use 'Documents' instead of 'Shared Documents'
        drive_id = d["id"]
        print("✅ Drive ID:", drive_id)
        break

if drive_id is None:
    raise Exception("Documents drive not found")

# 4️⃣ Download CSV into Pandas
from io import BytesIO
import pandas as pd

file_path = "SPAR%20PRICE%20MISS%20MATCH/SPAR.xlsx"  # folder + filename in the Documents library
csv_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root:/{file_path}:/content"

resp = requests.get(csv_url, headers=headers)
df = pd.read_excel(BytesIO(resp.content))

print("✅ CSV Loaded")

# Set the 3rd row (index 2) as the new header
df.columns = df.iloc[1]

# Drop the first three rows (old header + first two rows)
df = df.iloc[2:].reset_index(drop=True)

columns_to_drop = [
    'MY Pos code ',
    'BARCODE',
    6,
    'Department Description',
    'Sub-Department Description',
    'Weighted items Yes/ NO',
    'Item Status',
    'Vat Status',
    'GP %',
    'Brand Nme'
]

# Drop columns that match — safely ignore if they don't exist
df = df.drop(columns=[col for col in columns_to_drop if col in df.columns], errors='ignore')

# Optional: clean column names by stripping extra spaces
df.columns = df.columns.astype(str).str.strip()

# Remove duplicate rows
df = df.drop_duplicates()

# Remove duplicate columns
df = df.loc[:, ~df.columns.duplicated()]

# Reset index (optional)
df = df.reset_index(drop=True)

df = df.rename(columns={'DC Code': 'code'})

# 3️⃣ Get drive ID for 'Documents'
drives_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
drives_data = requests.get(drives_url, headers=headers).json()

drive_id = None
for d in drives_data["value"]:
    if d["name"] == "Documents":  # use 'Documents' instead of 'Shared Documents'
        drive_id = d["id"]
        print("✅ Drive ID:", drive_id)
        break

if drive_id is None:
    raise Exception("Documents drive not found")

# 4️⃣ Download CSV into Pandas
from io import BytesIO
import pandas as pd

file_path = "Availability Discrepancies/Celeste Uber PickMe item data - Galle SPAR/pickme_items.xlsx"  # folder + filename in the Documents library
csv_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root:/{file_path}:/content"

resp = requests.get(csv_url, headers=headers)
galle_pickme = pd.read_excel(BytesIO(resp.content))

print("✅ CSV Loaded")


df['code'] = df['code'].astype(str)
galle_pickme['SKU_id'] = galle_pickme['SKU_id'].astype(str)

# Rename df price to omak_price
df = df.rename(columns={'price': 'spar_price'})


df['code'] = df['code'].astype(str)
galle_pickme['SKU_id'] = galle_pickme['SKU_id'].astype(str)


# Rename df price to omak_price
df = df.rename(columns={'price': 'spar_price'})

# Rename pickme price and merge
df_galle_pickme = df.merge(
    galle_pickme[['SKU_id', 'price']].rename(columns={'price': 'uber_price'}),
    left_on='code',
    right_on='SKU_id',
    how='inner'
)
df_galle_pickme


# Create a new column to compare uber_price and spar_price
df_galle_pickme['price_comparison'] = df_galle_pickme.apply(
    lambda row: 'uber > spar' if row['uber_price'] > row['spar_price']
    else ('spar > uber' if row['spar_price'] > row['uber_price']
          else 'equal'),
    axis=1
)

# Display the updated DataFrame
df_galle_pickme
df_galle_pickme.to_csv("df_galle_pickme.csv", index=False)