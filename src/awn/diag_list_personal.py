import os, json, requests, msal
from dotenv import load_dotenv
load_dotenv()

TENANT_ID=os.getenv("TENANT_ID","consumers")
CLIENT_ID=os.getenv("CLIENT_ID")
SCOPES=(os.getenv("SCOPES") or "Notes.Read Files.Read User.Read").split()
AUTH=f"https://login.microsoftonline.com/{TENANT_ID}"
G="https://graph.microsoft.com/v1.0"

def token():
    app=msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    for a in app.get_accounts(): app.remove_account(a)
    f=app.initiate_device_flow(scopes=SCOPES); print(f["message"])
    r=app.acquire_token_by_device_flow(f)
    if "access_token" not in r: raise SystemExit(r)
    return r["access_token"]

def gget(u,t):
    out=[]; 
    while u:
        r=requests.get(u, headers={"Authorization":f"Bearer {t}"})
        r.raise_for_status()
        d=r.json()
        if "value" in d: out+=d["value"]; u=d.get("@odata.nextLink")
        else: return d
    return out

if __name__=="__main__":
    t=token()
    # 1) All notebooks Graph sees for this account
    nbs=gget(f"{G}/me/onenote/notebooks?$select=id,displayName&$top=200", t)
    print("\nNOTEBOOKS:")
    for n in nbs:
        print(" -", n.get("displayName"))

    # 2) All sections with their parent notebook name
    secs=gget(f"{G}/me/onenote/sections?$select=id,displayName,parentNotebook&$expand=parentNotebook&$top=200", t)
    print("\nSECTIONS (Notebook → Section):")
    for s in secs:
        nb=(s.get("parentNotebook") or {}).get("displayName")
        print(f" - {nb} → {s.get('displayName')}")

    # 3) Sample of global pages (to confirm visibility)
    pages=gget(f"{G}/me/onenote/pages?$select=id,title,parentNotebook&$expand=parentNotebook&$top=10", t)
    print("\nPAGES (first 10):")
    for p in pages[:10]:
        nb=(p.get("parentNotebook") or {}).get("displayName")
        print(f" - {nb} → {p.get('title')}")
