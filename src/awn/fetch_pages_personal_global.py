# src/awn/fetch_pages_personal_global.py
import os
import json
import time
import random
import datetime
import requests
import msal
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID", "consumers")  # personal MSA
CLIENT_ID = os.getenv("CLIENT_ID")
SCOPES = (os.getenv("SCOPES") or "Notes.Read Files.Read User.Read").split()
AUTH = f"https://login.microsoftonline.com/{TENANT_ID}"
G = "https://graph.microsoft.com/v1.0"

# Set your notebook name here (exact or substring)
#TARGET_NOTEBOOK_NAME = os.getenv("TARGET_NOTEBOOK_NAME", "Außendienst (Bubel)")
TARGET_NOTEBOOK_NAME = "Außendienst (Bubel)"
# ---------- Auth (Device Code flow) ----------
def token():
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    # Clear cached accounts so you can pick the correct identity each run
    for a in app.get_accounts():
        app.remove_account(a)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise RuntimeError(f"Failed to create device flow: {json.dumps(flow, indent=2)}")
    print(flow["message"])  # open link, enter code, sign in as your MSA
    res = app.acquire_token_by_device_flow(flow)  # blocks until you finish
    if "access_token" not in res:
        raise RuntimeError(f"Auth failed: {json.dumps(res, indent=2)}")
    return res["access_token"]

# ---------- Robust GET with pagination + retries ----------
def gget(url, tok, top=25, max_retries=6, timeout=60):
    """
    GET with pagination + retries on 429/503/504. Returns merged list for collections.
    Use smaller top to reduce timeouts on consumer OneNote.
    """
    if "$top=" not in url:
        url += ("&" if "?" in url else "?") + f"$top={top}"

    out = []
    while url:
        for attempt in range(max_retries):
            r = requests.get(
                url,
                headers={"Authorization": f"Bearer {tok}", "Accept": "application/json"},
                timeout=timeout,
            )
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
                time.sleep(sleep_s)
                continue
            else:
                raise RuntimeError(f"GET {url} -> {r.status_code} {r.text}")
        else:
            raise RuntimeError(f"GET {url} -> failed after {max_retries} retries")
    return out

def main():
    tok = token()

    # 1) Pull ALL pages the account can see (small batches), with section & notebook expanded.
    pages_url = (
        f"{G}/me/onenote/pages"
        f"?$select=id,title,createdDateTime,lastModifiedDateTime,parentSection,parentNotebook"
        f"&$expand=parentSection,parentNotebook"
        # tip: you can also add &$orderby=lastModifiedDateTime desc to see recent first
    )
    print("Fetching pages globally (this may take a moment)...")
    all_pages = gget(pages_url, tok, top=25)

    # 2) Filter only pages from the target notebook
    def nb_name(p):
        pn = p.get("parentNotebook") or {}
        return (pn.get("displayName") or "").strip()

    pages = [p for p in all_pages if TARGET_NOTEBOOK_NAME.lower() in nb_name(p).lower()]
    if not pages:
        raise SystemExit(
            f"No pages found for notebook '{TARGET_NOTEBOOK_NAME}'. "
            "Open the notebook in OneNote Web with this account and click 'Add to my notebooks', then rerun."
        )

    # 3) Build section list from the pages we kept
    sections_map = {}
    for p in pages:
        ps = p.get("parentSection") or {}
        sid = ps.get("id")
        sname = ps.get("displayName")
        if sid:
            sections_map[sid] = sname
    sections = [{"id": sid, "displayName": sections_map[sid]} for sid in sorted(sections_map.keys())]

    # 4) Normalize page entries
    pages_out = []
    for p in pages:
        pages_out.append({
            "id": p["id"],
            "title": p.get("title"),
            "created": p.get("createdDateTime"),
            "lastModified": p.get("lastModifiedDateTime"),
            "section": (p.get("parentSection") or {}).get("displayName"),
            "notebook": nb_name(p),
        })

    # 5) Save Week-2 deliverable JSON
    base = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
    outdir = os.path.join(base, "data", "raw")
    os.makedirs(outdir, exist_ok=True)
    outpath = os.path.join(outdir, f"pages_list_{datetime.date.today().isoformat()}.json")
    with open(outpath, "w", encoding="utf-8") as f:
        json.dump({
            "notebook": {"name": TARGET_NOTEBOOK_NAME, "root": "me"},
            "sections": sections,
            "pages": pages_out,
        }, f, ensure_ascii=False, indent=2)

    print(f"\nUsing notebook: {TARGET_NOTEBOOK_NAME} via root 'me'")
    print(f"✅ Sections: {len(sections)}, Pages: {len(pages_out)}")
    print(f"💾 Saved: {outpath}")

if __name__ == "__main__":
    main()
