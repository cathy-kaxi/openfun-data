import json, os, base64
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]
raw = os.environ["GOOGLE_CREDENTIALS"]
try:
    info = json.loads(raw)
except Exception:
    info = json.loads(base64.b64decode(raw).decode())
creds = Credentials.from_service_account_info(info, scopes=["https://www.googleapis.com/auth/spreadsheets"])
svc = build("sheets", "v4", credentials=creds, cache_discovery=False)
meta = svc.spreadsheets().get(spreadsheetId=SPREADSHEET_ID).execute()
name = next(s["properties"]["title"] for s in meta["sheets"] if s["properties"]["sheetId"] == 0)
for sh in meta["sheets"]:
    p = sh["properties"]
    print("SHEET", p["sheetId"], p["title"], p.get("gridProperties", {}).get("rowCount"))
import sys
sys.stdout.flush()
vals = svc.spreadsheets().values().get(spreadsheetId=SPREADSHEET_ID, range=f"'{name}'!A1:E120").execute().get("values", [])
print("ROWS", len(vals))
for i, r in enumerate(vals):
    r = r + [""] * (5 - len(r))
    print(f"{i+1}\t{r[0]}\t{r[1]}\t{r[2]}\t{r[3]}\t{r[4]}")
