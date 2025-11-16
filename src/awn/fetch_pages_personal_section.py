# src/awn/fetch_pages_personal_section.py
#Week2 done!
import os, json, time, random, datetime, requests, msal
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID", "consumers")  # personal MSA
CLIENT_ID = os.getenv("CLIENT_ID")
SCOPES = (os.getenv("SCOPES") or "Notes.Read Files.Read User.Read").split()
AUTH = f"https://login.microsoftonline.com/{TENANT_ID}"
G = "https://graph.microsoft.com/v1.0"

TARGET_NOTEBOOK_NAME = "Außendienst (Bubel)"     # notebook (from your diag output)
TARGET_SECTION_NAME  = "Projekte Altenried"      # section to fetch

def token():
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    for a in app.get_accounts(): app.remove_account(a)  # ensure you can choose the right account
    flow = app.initiate_device_flow(scopes=SCOPES); print(flow["message"])
    res = app.acquire_token_by_device_flow(flow)
    if "access_token" not in res: raise SystemExit(res)
    return res["access_token"]

def gget(url, tok, top=25, max_retries=6, timeout=60):
    if "$top=" not in url:
        url += ("&" if "?" in url else "?") + f"$top={top}"
    out = []
    while url:
        for attempt in range(max_retries):
            r = requests.get(url, headers={"Authorization": f"Bearer {tok}"}, timeout=timeout)
            if r.status_code in (200, 201):
                data = r.json()
                if "value" in data:
                    out.extend(data["value"])
                    url = data.get("@odata.nextLink")
                else:
                    return data
                break
            elif r.status_code in (429, 503, 504):
                ra = r.headers.get("Retry-After")
                sleep_s = int(ra) if (ra and ra.isdigit()) else (2 ** attempt) + random.uniform(0, 0.75)
                time.sleep(sleep_s); continue
            else:
                raise RuntimeError(f"GET {url} -> {r.status_code} {r.text}")
        else:
            raise RuntimeError(f"GET {url} -> failed after {max_retries} retries")
    return out

def find_section_id(tok):
    # list sections with their parent notebook names
    secs = gget(
        f"{G}/me/onenote/sections?"
        f"$select=id,displayName,parentNotebook&$expand=parentNotebook",
        tok, top=50
    )
    for s in secs:
        nb = (s.get("parentNotebook") or {}).get("displayName") or ""
        sec = s.get("displayName") or ""
        if TARGET_NOTEBOOK_NAME.lower() == nb.lower() and TARGET_SECTION_NAME.lower() == sec.lower():
            return s["id"]
    # Try relaxed matching (substring) if exact didn’t hit
    for s in secs:
        nb = (s.get("parentNotebook") or {}).get("displayName") or ""
        sec = s.get("displayName") or ""
        if TARGET_NOTEBOOK_NAME.lower() in nb.lower() and TARGET_SECTION_NAME.lower() in sec.lower():
            return s["id"]
    return None

def fetch_section_pages(tok, sid):
    # try progressively smaller batches; then global fallback
    for top in (25, 10, 5):
        try:
            return gget(
                f"{G}/me/onenote/sections/{sid}/pages?"
                f"$select=id,title,createdDateTime,lastModifiedDateTime,parentSection",
                tok, top=top
            )
        except RuntimeError as e:
            if any(code in str(e) for code in (" 504 ", " 503 ", " 429 ")):
                continue
            raise
    # fallback: enumerate globally and filter by section id
    allp = gget(
        f"{G}/me/onenote/pages?"
        f"$select=id,title,createdDateTime,lastModifiedDateTime,parentSection,parentNotebook"
        f"&$expand=parentSection,parentNotebook",
        tok, top=25
    )
    return [p for p in allp if (p.get("parentSection") or {}).get("id") == sid]

def main():
    tok = token()
    sid = find_section_id(tok)
    if not sid:
        raise SystemExit(
            f"Could not locate section '{TARGET_SECTION_NAME}' in notebook '{TARGET_NOTEBOOK_NAME}'.\n"
            "Open OneNote Web as this account, ensure the notebook is added and the section has at least one page."
        )

    pages = fetch_section_pages(tok, sid)
    pages_out = [{
        "id": p["id"],
        "title": p.get("title"),
        "created": p.get("createdDateTime"),
        "lastModified": p.get("lastModifiedDateTime"),
        "section": (p.get("parentSection") or {}).get("displayName"),
        "notebook": TARGET_NOTEBOOK_NAME,
    } for p in pages]

    base = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
    outdir = os.path.join(base, "data", "raw"); os.makedirs(outdir, exist_ok=True)
    outpath = os.path.join(outdir, f"pages_list_{datetime.date.today().isoformat()}_Projekte_Altenried.json")
    with open(outpath, "w", encoding="utf-8") as f:
        json.dump({
            "notebook": {"name": TARGET_NOTEBOOK_NAME, "root": "me"},
            "section": {"id": sid, "displayName": TARGET_SECTION_NAME},
            "pages": pages_out,
        }, f, ensure_ascii=False, indent=2)

    print(f"Using: {TARGET_NOTEBOOK_NAME} → {TARGET_SECTION_NAME}")
    print(f"✅ Pages: {len(pages_out)}")
    print(f"💾 Saved: {outpath}")

if __name__ == "__main__":
    main()
