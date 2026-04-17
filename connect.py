import os
from dotenv import load_dotenv
import gspread
from google.oauth2.service_account import Credentials
from hubspot import HubSpot
from hubspot.crm.deals import ApiException

# 1. Load environment variables
load_dotenv()

HUBSPOT_TOKEN = os.environ["HUBSPOT_TOKEN"]
INVOICE_SHEET_ID = os.environ["GOOGLE_SHEET_INVOICE_ID"]
DASHBOARD_SHEET_ID = os.environ["GOOGLE_SHEET_DASHBOARD_ID"]
SERVICE_ACCOUNT_PATH = os.environ["GOOGLE_APPLICATION_CREDENTIALS"]

print("=" * 55)
print("GOOGLE SHEETS")
print("=" * 55)

# 2. Authenticate with Google Sheets
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]
creds = Credentials.from_service_account_file(SERVICE_ACCOUNT_PATH, scopes=SCOPES)
gc = gspread.authorize(creds)

# 3. Open and inspect the invoice sheet
invoice_sheet = gc.open_by_key(INVOICE_SHEET_ID)
print(f"\nInvoice Sheet title : {invoice_sheet.title}")
print(f"Worksheet tabs      : {[ws.title for ws in invoice_sheet.worksheets()]}")

# 4. Open and inspect the dashboard sheet
dashboard_sheet = gc.open_by_key(DASHBOARD_SHEET_ID)
print(f"\nDashboard Sheet title : {dashboard_sheet.title}")
print(f"Worksheet tabs        : {[ws.title for ws in dashboard_sheet.worksheets()]}")

print()
print("=" * 55)
print("HUBSPOT")
print("=" * 55)

# 5. Authenticate with HubSpot and fetch one deal
client = HubSpot(access_token=HUBSPOT_TOKEN)

try:
    response = client.crm.deals.basic_api.get_page(
        limit=1,
        properties=["dealname", "dealstage", "amount", "closedate", "hubspot_owner_id"],
    )
    deals = response.results
    if not deals:
        print("\nNo deals found in HubSpot.")
    else:
        deal = deals[0]
        p = deal.properties
        print(f"\nDeal ID          : {deal.id}")
        print(f"Deal Name        : {p.get('dealname')}")
        print(f"Deal Stage       : {p.get('dealstage')}")
        print(f"Amount           : {p.get('amount')}")
        print(f"Close Date       : {p.get('closedate')}")
        print(f"Owner ID         : {p.get('hubspot_owner_id')}")
except ApiException as e:
    print(f"\nHubSpot API error: {e}")

print()
print("=" * 55)
print("All connections successful.")
print("=" * 55)
