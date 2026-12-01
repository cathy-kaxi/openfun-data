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
R = 40
upd = [
    {"range": f"'{name}'!K{R}", "values": [[8.92]]},
    {"range": f"'{name}'!M{R}", "values": [[0.28]]},
    {"range": f"'{name}'!N{R}", "values": [[0.0318]]},
    {"range": f"'{name}'!Q{R}", "values": [[f"=IFERROR(O{R}/L{R},0)"]]},
]
svc.spreadsheets().values().batchUpdate(spreadsheetId=SPREADSHEET_ID,
    body={"valueInputOption": "USER_ENTERED", "data": upd}).execute()
print("fixed", len(upd))
dv = svc.spreadsheets().values().get(spreadsheetId=SPREADSHEET_ID, range=f"'{name}'!A39:AB41").execute()
for i, r in enumerate(dv.get("values", [])):
    print(f"R{i+39}\t" + json.dumps(r, ensure_ascii=False))
