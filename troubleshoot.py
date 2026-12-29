import gspread
from google.oauth2.service_account import Credentials

SERVICE_ACCOUNT_FILE = "service-account.json"

# Use the same input spreadsheet ID configured in the main script
INPUT_SPREADSHEET_ID = "YOUR_INPUT_SPREADSHEET_ID"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly"
]

credentials = Credentials.from_service_account_file(
    SERVICE_ACCOUNT_FILE,
    scopes=SCOPES
)

print("Service account:", credentials.service_account_email)

client = gspread.authorize(credentials)

try:
    print("\n1. Opening spreadsheet...")
    spreadsheet = client.open_by_key(INPUT_SPREADSHEET_ID)
    print("SUCCESS:", spreadsheet.title)

    print("\n2. Opening Registered tab...")
    worksheet = spreadsheet.worksheet("Registered")
    print("SUCCESS:", worksheet.title)

    print("\n3. Reading first five rows...")
    values = worksheet.get("A1:Z5")
    print("SUCCESS")
    for row in values:
        print(row)

except Exception as e:
    print("\nFAILED")
    print(type(e).__name__, str(e)[:1500])