import os, json, requests
from dotenv import load_dotenv
import msal

load_dotenv()
TENANT_ID = os.getenv("TENANT_ID", "common")
CLIENT_ID = os.getenv("CLIENT_ID")
SCOPES = (os.getenv("SCOPES") or "Notes.Read Files.Read offline_access").split()
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
GRAPH = "https://graph.microsoft.com/v1.0"

def token():
    import json
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)
    accounts = app.get_accounts()
    res = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
    if not res or "access_token" not in res:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError("Failed to create device flow: %s" % json.dumps(flow, indent=2))
        print(flow["message"])  # open the URL and enter the code it shows
        res = app.acquire_token_by_device_flow(flow)  # waits until you complete sign-in
    if "access_token" not in res:
        raise RuntimeError("Auth failed: %s" % json.dumps(res, indent=2))
    return res["access_token"]



def gget(url, tok):
    out = []
    while url:
        r = requests.get(url, headers={"Authorization": f"Bearer {tok}"})
        r.raise_for_status()
        data = r.json()
        if "value" in data:
            out += data["value"]
            url = data.get("@odata.nextLink")
        else:
            return data
    return out

if __name__ == "__main__":
    t = token()
    notebooks = gget(f"{GRAPH}/me/onenote/notebooks?$select=id,displayName&$top=50", t)
    print("✅ Notebooks I can access:", [n["displayName"] for n in notebooks][:10])
    pages = gget(f"{GRAPH}/me/onenote/pages?$select=id,title,lastModifiedDateTime&$top=10", t)
    print("✅ Sample pages:", json.dumps(pages[:5], ensure_ascii=False, indent=2))
