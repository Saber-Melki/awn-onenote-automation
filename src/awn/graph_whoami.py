import os, requests, msal
from dotenv import load_dotenv

load_dotenv()
TENANT_ID = os.getenv("TENANT_ID","common")
CLIENT_ID = os.getenv("CLIENT_ID")
SCOPES = (os.getenv("SCOPES") or "Notes.Read Files.Read").split()
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
GRAPH = "https://graph.microsoft.com/v1.0"

def token():
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)
    flow = app.initiate_device_flow(scopes=SCOPES)
    print(flow["message"])
    res = app.acquire_token_by_device_flow(flow)
    if "access_token" not in res: raise SystemExit(res)
    return res["access_token"]

t = token()
hdr = {"Authorization": f"Bearer {t}"}
me = requests.get(f"{GRAPH}/me?$select=id,displayName,userPrincipalName,mail", headers=hdr).json()
drv = requests.get(f"{GRAPH}/me/drive?$select=id,driveType,owner", headers=hdr).json()
print("ME  :", me)
print("DRIVE:", drv)
