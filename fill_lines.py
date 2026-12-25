import json, os, base64, re
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]

# 依据历史文档/报表文件与 data.json 线路记录推导：行号 -> 线路名
PLAN = {
    3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 11, 13: 11, 14: 11,
    26: 11, 27: 11, 28: 11,
    29: 8, 30: 8, 31: 8,
    34: "1-3/1-4", 35: "1-3/1-4", 36: "1-3",
    37: "1-1", 38: "1-1", 39: "1-1", 40: "1-1", 41: "1-1",
}

raw = os.environ["GOOGLE_CREDENTIALS"]
try:
    info = json.loads(raw)
except Exception:
    info = json.loads(base64.b64decode(raw).decode())
creds = Credentials.from_service_account_info(info, scopes=["https://www.googleapis.com/auth/spreadsheets"])
svc = build("sheets", "v4", credentials=creds, cache_discovery=False)

meta = svc.spreadsheets().get(spreadsheetId=SPREADSHEET_ID).execute()
name = next(s["properties"]["title"] for s in meta["sheets"] if s["properties"]["sheetId"] == 0)

vals = svc.spreadsheets().values().get(
    spreadsheetId=SPREADSHEET_ID, range=f"'{name}'!A1:F60").execute().get("values", [])

def cell(row, idx):
    if row - 1 < len(vals):
        r = vals[row - 1]
        if idx < len(r):
            return str(r[idx]).strip()
    return ""

num_data, txt_data = [], []
for row, line in sorted(PLAN.items()):
    cur = cell(row, 4)
    date = cell(row, 0)
    if cur:
        print(f"SKIP r{row} ({date}) already='{cur}'")
        continue
    rng = f"'{name}'!E{row}"
    if isinstance(line, int):
        num_data.append({"range": rng, "values": [[line]]})
    else:
        txt_data.append({"range": rng, "values": [[line]]})
    print(f"WRITE r{row} ({date}) = {line}")

if num_data:
    svc.spreadsheets().values().batchUpdate(spreadsheetId=SPREADSHEET_ID,
        body={"valueInputOption": "USER_ENTERED", "data": num_data}).execute()
if txt_data:
    svc.spreadsheets().values().batchUpdate(spreadsheetId=SPREADSHEET_ID,
        body={"valueInputOption": "RAW", "data": txt_data}).execute()
print("written", len(num_data) + len(txt_data))

dv = svc.spreadsheets().values().get(
    spreadsheetId=SPREADSHEET_ID, range=f"'{name}'!A1:F45").execute().get("values", [])
for i, r in enumerate(dv):
    r = r + [""] * (6 - len(r))
    print(f"{i+1}\t{r[0]}\t{r[2]}\t{r[4]}")
