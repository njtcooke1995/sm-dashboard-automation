import os
import warnings
warnings.filterwarnings("ignore")

from datetime import datetime
from dotenv import load_dotenv
import gspread
from gspread_formatting import format_cell_range, CellFormat, NumberFormat
from google.oauth2.service_account import Credentials
from hubspot import HubSpot
from hubspot.crm.deals import ApiException

# ── 1. Load env ────────────────────────────────────────────────────────────────
load_dotenv()

HUBSPOT_TOKEN       = os.environ["HUBSPOT_TOKEN"]
INVOICE_SHEET_ID    = os.environ["GOOGLE_SHEET_INVOICE_ID"]
DASHBOARD_SHEET_ID  = os.environ["GOOGLE_SHEET_DASHBOARD_ID"]
SERVICE_ACCOUNT     = os.environ["GOOGLE_APPLICATION_CREDENTIALS"]

# If the credentials file doesn't exist, fall back to writing
# GOOGLE_APPLICATION_CREDENTIALS_JSON (used in CI) to a local file.
if not os.path.exists(SERVICE_ACCOUNT):
    json_content = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS_JSON", "")
    if not json_content:
        raise FileNotFoundError(
            f"Credentials file not found at '{SERVICE_ACCOUNT}' and "
            "GOOGLE_APPLICATION_CREDENTIALS_JSON is not set."
        )
    SERVICE_ACCOUNT = "service_account.json"
    with open(SERVICE_ACCOUNT, "w") as f:
        f.write(json_content)

# ── 2. Google Sheets auth ──────────────────────────────────────────────────────
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",
]
creds = Credentials.from_service_account_file(SERVICE_ACCOUNT, scopes=SCOPES)
gc = gspread.authorize(creds)

# ── 3. HubSpot auth ────────────────────────────────────────────────────────────
hs = HubSpot(access_token=HUBSPOT_TOKEN)

# ── 4. Read from Invoice Mirror sheet ─────────────────────────────────────────
invoice_sheet = gc.open_by_key(INVOICE_SHEET_ID)

def read_cell(spreadsheet, tab_name, row, col):
    """Read a single cell value; return raw string."""
    ws = spreadsheet.worksheet(tab_name)
    return ws.cell(row, col).value or ""

paid_invoiced_raw      = read_cell(invoice_sheet, "Paid",      90, 8)
strategy_invoiced_raw  = read_cell(invoice_sheet, "Strategy",  46, 8)
campaigns_invoiced_raw = read_cell(invoice_sheet, "Campaigns", 46, 8)

def parse_currency(val):
    """Strip £, commas, whitespace and convert to float. Return 0 if blank."""
    if not val:
        return 0.0
    return float(str(val).replace("£", "").replace(",", "").replace(" ", "").strip())

paid_invoiced      = parse_currency(paid_invoiced_raw)
strategy_invoiced  = parse_currency(strategy_invoiced_raw)
campaigns_invoiced = parse_currency(campaigns_invoiced_raw)

# ── 5. Read from HubSpot ───────────────────────────────────────────────────────
now = datetime.now()
# First and last millisecond of current calendar month
month_start = datetime(now.year, now.month, 1)
if now.month == 12:
    month_end = datetime(now.year + 1, 1, 1)
else:
    month_end = datetime(now.year, now.month + 1, 1)

start_ms = int(month_start.timestamp() * 1000)
end_ms   = int(month_end.timestamp() * 1000)

STRATEGY_FIELDS = [
    "strategy_workshop_amount",
    "strategy_consultancy_amount",
    "strategy_audit__review__audit_amount",
    "strategic_growth_partnership_amount",
]
PAID_FIELDS = [
    "paid_media_custom_retainer_amount",
    "paid_media_standard_retainer_amount",
]
CAMPAIGNS_FIELDS = [
    "campaigns_ad_creative_amount",
    "campaigns_email_funnels_amount",
    "campaigns_ad_creative__mci_amount",
    "campaigns_creators_amount",
]
ALL_PROPERTIES = ["dealname", "closedate"] + STRATEGY_FIELDS + PAID_FIELDS + CAMPAIGNS_FIELDS

def fetch_closed_won_deals_this_month():
    """Return all closed-won deals whose closedate falls in the current month."""
    from hubspot.crm.deals.models import Filter, FilterGroup, PublicObjectSearchRequest

    filters = [
        Filter(property_name="dealstage",  operator="EQ", value="closedwon"),
        Filter(property_name="closedate",  operator="GTE", value=str(start_ms)),
        Filter(property_name="closedate",  operator="LT",  value=str(end_ms)),
    ]
    search_request = PublicObjectSearchRequest(
        filter_groups=[FilterGroup(filters=filters)],
        properties=ALL_PROPERTIES,
        limit=100,
        after=0,
    )

    all_deals = []
    after = 0
    while True:
        search_request.after = after
        resp = hs.crm.deals.search_api.do_search(public_object_search_request=search_request)
        all_deals.extend(resp.results)
        if resp.paging and resp.paging.next:
            after = resp.paging.next.after
        else:
            break
    return all_deals

deals = fetch_closed_won_deals_this_month()

def sum_fields(deal_list, fields):
    total = 0.0
    for deal in deal_list:
        for f in fields:
            raw = deal.properties.get(f)
            if raw:
                try:
                    total += float(raw)
                except ValueError:
                    pass
    return total

strategy_sales  = sum_fields(deals, STRATEGY_FIELDS)
paid_sales      = sum_fields(deals, PAID_FIELDS)
campaigns_sales = sum_fields(deals, CAMPAIGNS_FIELDS)

# ── 6. Write to Dashboard sheet ────────────────────────────────────────────────
month_tab = now.strftime("%b %Y").upper()          # e.g. "APR 2026"
# Handle "JUL" vs "JULY" — check actual tab names first
dashboard_sheet = gc.open_by_key(DASHBOARD_SHEET_ID)
tab_names = [ws.title for ws in dashboard_sheet.worksheets()]

# Find a matching tab (handles JULY vs JUL)
matched_tab = None
for t in tab_names:
    if t.endswith(str(now.year)) and t.startswith(now.strftime("%b").upper()[:3]):
        matched_tab = t
        break

if not matched_tab:
    raise ValueError(f"Could not find a dashboard tab matching '{month_tab}'. Available: {tab_names}")

dash_ws = dashboard_sheet.worksheet(matched_tab)

# column C = index 3; rows 6-8 invoiced, rows 11-13 sales
dash_ws.update("C6",  [[float(strategy_invoiced)]],  value_input_option="USER_ENTERED")
dash_ws.update("C7",  [[float(paid_invoiced)]],       value_input_option="USER_ENTERED")
dash_ws.update("C8",  [[float(campaigns_invoiced)]], value_input_option="USER_ENTERED")
dash_ws.update("C11", [[float(strategy_sales)]],     value_input_option="USER_ENTERED")
dash_ws.update("C12", [[float(paid_sales)]],          value_input_option="USER_ENTERED")
dash_ws.update("C13", [[float(campaigns_sales)]],    value_input_option="USER_ENTERED")

# ── 6b. Format cells as GBP currency ──────────────────────────────────────────
gbp_format = CellFormat(numberFormat=NumberFormat(type="CURRENCY", pattern="£#,##0.00"))
for cell_range in ("C6", "C7", "C8", "C11", "C12", "C13"):
    format_cell_range(dash_ws, cell_range, gbp_format)

# ── 7. Summary ─────────────────────────────────────────────────────────────────
print("=" * 60)
print("UPDATE DASHBOARD — SUMMARY")
print("=" * 60)

print(f"\nPeriod            : {month_start.strftime('%1 %B %Y')} → {now.strftime('%d %B %Y')}")
print(f"Dashboard tab     : {matched_tab}")
print(f"Closed-won deals  : {len(deals)}")

print("\n--- INVOICED (from Invoice Mirror sheet) ---")
print(f"  Strategy   [Strategy!H46]   : £{strategy_invoiced:,.2f}  → Dashboard C6")
print(f"  Paid Media [Paid!H90]       : £{paid_invoiced:,.2f}  → Dashboard C7")
print(f"  Campaigns  [Campaigns!H46]  : £{campaigns_invoiced:,.2f}  → Dashboard C8")

print("\n--- NEW SALES (from HubSpot closed-won this month) ---")
print(f"  Strategy   : £{strategy_sales:,.2f}  → Dashboard C11")
print(f"  Paid Media : £{paid_sales:,.2f}  → Dashboard C12")
print(f"  Campaigns  : £{campaigns_sales:,.2f}  → Dashboard C13")

if deals:
    print(f"\n--- DEALS INCLUDED ---")
    for d in deals:
        print(f"  [{d.id}] {d.properties.get('dealname', 'N/A')}  |  close: {d.properties.get('closedate', '')[:10]}")

print("\n✓ Dashboard updated successfully.")
print("=" * 60)
