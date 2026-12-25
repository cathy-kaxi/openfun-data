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

vals = svc.spreadsheets().values().get(
    spreadsheetId=SPREADSHEET_ID, range=f"'{name}'!A1:AB120",
    valueRenderOption="UNFORMATTED_VALUE").execute().get("values", [])

def num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("$", "").replace(",", "").strip()
    try:
        return float(s)
    except Exception:
        return None

groups = {}
detail = []
for i, r in enumerate(vals):
    if i < 2:
        continue
    r = list(r) + [""] * (28 - len(r))
    date, line, spend = r[0], str(r[4]).strip(), num(r[7])
    if not str(date).strip():
        continue
    if line not in ("11", "8", "11.0", "8.0"):
        pass
    key = line
    groups.setdefault(key, {"n": 0, "sum": 0.0, "empty": 0})
    groups[key]["n"] += 1
    if spend is None:
        groups[key]["empty"] += 1
    else:
        groups[key]["sum"] += spend
    if line in ("11", "11.0"):
        detail.append((i + 1, date, spend))

print("=== 各线路 Spends 合计 ===")
for k, v in sorted(groups.items()):
    print(f"line='{k}'\trows={v['n']}\tsum={round(v['sum'], 2)}\tempty={v['empty']}")
print("=== 线路11 明细行 ===")
for row, d, s in detail:
    print(f"r{row}\t{d}\t{s}")
print("LINE11_TOTAL", round(sum(x[2] for x in detail if x[2] is not None), 2))
