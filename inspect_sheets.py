import os
from dotenv import load_dotenv
import gspread
from google.oauth2.service_account import Credentials
import warnings
warnings.filterwarnings("ignore")

load_dotenv()

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]
creds = Credentials.from_service_account_file(
    os.environ["GOOGLE_APPLICATION_CREDENTIALS"], scopes=SCOPES
)
gc = gspread.authorize(creds)

SHEETS = {
    "INVOICE SHEET": os.environ["GOOGLE_SHEET_INVOICE_ID"],
    "DASHBOARD SHEET": os.environ["GOOGLE_SHEET_DASHBOARD_ID"],
}

for sheet_label, sheet_id in SHEETS.items():
    spreadsheet = gc.open_by_key(sheet_id)
    print("=" * 70)
    print(f"{sheet_label}: {spreadsheet.title}")
    print("=" * 70)

    for ws in spreadsheet.worksheets():
        print(f"\n  Tab: {ws.title}")
        print(f"  {'-' * 50}")
        rows = ws.get_all_values()
        for i, row in enumerate(rows[:3]):
            print(f"  Row {i + 1}: {row}")
        if not rows:
            print("  (empty)")

    print()
