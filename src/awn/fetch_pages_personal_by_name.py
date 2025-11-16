# src/awn/fetch_pages_personal_by_name.py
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
# Keep scopes to resource scopes only
SCOPES = (os.getenv("SCOPES") or "Notes.Read Files.Read User.Read").split()
AUTH = f"https://login.microsoftonline.com/{TENANT_ID}"
G = "https://graph.microsoft.com/v1.0"

# Change if your notebook has a different display name
TARGET_NOTEBOOK_NAME = os.getenv("Projekte Altenried", "Außendienst (Bubel)")

# -------- Auth (Device Code flow) --------
def token():
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    # Ensure you can pick the right account each time
    for a in app.get_accounts():
        app.remove_account(a)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise RuntimeError(f"Failed to create device flow: {json.dumps(flow, indent=2)}")
    print(flow["message"])  # Open the URL and enter the code; sign in as your MSA
    res = app.acquire_token_by_device_flow(flow)  # waits for completion
    if "access_token" not in res:
        raise RuntimeError(f"Auth failed: {json.dumps(res, indent=2)}")
    return res["access_token"]

# -------- Robust GET with pagination + retries --------
def gget(url, tok, top=50, max_retries=5, timeout=60):
    """
    GET with pagination + retries on 429/503/504.
    Merges all pages (follows @odata.nextLink) and returns a list when applicable.
    """
    if "$top=" not in url:
        sep = "&" if "?" in url else "?"
        url = f"{url}{sep}$top={top}"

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
                    # non-collection response (single object)
                    return data
                break
            elif r.status_code in (429, 503, 504):
                ra = r.headers.get("Retry-After")
                sleep_s = int(ra) if (ra and ra.isdigit()) else (2 ** attempt) + random.uniform(0, 0.5)
                time.sleep(sleep_s)
                continue
            else:
                raise RuntimeError(f"GET {url} -> {r.status_code} {r.text}")
        else:
            raise RuntimeError(f"GET {url} -> failed after {max_retries} retries")
    return out

# -------- Fallback: enumerate all pages across notebooks --------
def fetch_pages_global(tok, top=50):
    """
    Enumerate all pages the user can see (personal endpoint).
    Returns a merged list of pages (with parentSection & parentNotebook expanded).
    """
    url = (
        f"{G}/me/onenote/pages"
        f"?$select=id,title,createdDateTime,lastModifiedDateTime,parentSection,parentNotebook"
        f"&$expand=parentSection,parentNotebook"
    )
    return gget(url, tok, top=top)

def fetch_pages_for_section(tok, section_id, top=50):
    """
    Try to fetch pages of a single section. If a 504/503 happens repeatedly,
    fall back to global enumeration and filter by section.
    """
    try:
        url = (
            f"{G}/me/onenote/sections/{section_id}/pages"
            f"?$select=id,title,createdDateTime,lastModifiedDateTime,parentSection"
        )
        return gget(url, tok, top=top)
    except RuntimeError as e:
        msg = str(e)
        if any(code in msg for code in (" 504 ", " 503 ")):
            # Fallback path
            all_pages = fetch_pages_global(tok, top=top)
            return [p for p in all_pages if (p.get("parentSection") or {}).get("id") == section_id]
        raise

def main():
    tok = token()

    # 1) Get ALL sections across all notebooks (expand parentNotebook to know which notebook each section belongs to)
    sections_url = (
        f"{G}/me/onenote/sections"
        f"?$select=id,displayName,parentNotebook&$expand=parentNotebook"
    )
    secs = gget(sections_url, tok, top=50)

    # 2) Keep only sections that belong to the target notebook
    def nbname(s):
        pn = s.get("parentNotebook") or {}
        return (pn.get("displayName") or "").strip()

    my_secs = [s for s in secs if TARGET_NOTEBOOK_NAME.lower() in nbname(s).lower()]

    if not my_secs:
        raise SystemExit(
            f"No sections found for notebook '{TARGET_NOTEBOOK_NAME}'. "
            "Open the notebook in OneNote Web as this account and click 'Add to my notebooks', then retry."
        )

    # 3) Fetch pages per section (robust, with fallback)
    pages = []
    for idx, s in enumerate(my_secs, 1):
        sid = s["id"]
        sname = s.get("displayName")
        print(f"[{idx}/{len(my_secs)}] Fetching pages for section: {sname} ({sid}) ...")
        ps = fetch_pages_for_section(tok, sid, top=5)
        for p in ps:
            pages.append({
                "id": p["id"],
                "title": p.get("title"),
                "created": p.get("createdDateTime"),
                "lastModified": p.get("lastModifiedDateTime"),
                "section": (p.get("parentSection") or {}).get("displayName"),
                "notebook": nbname(s),
            })

    # 4) Save Week-2 deliverable JSON
    base = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
    outdir = os.path.join(base, "data", "raw")
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, f"pages_list_{datetime.date.today().isoformat()}.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump({
            "notebook": {"name": TARGET_NOTEBOOK_NAME, "root": "me"},
            "sections": [{"id": s["id"], "displayName": s.get("displayName")} for s in my_secs],
            "pages": pages,
        }, f, ensure_ascii=False, indent=2)

    print(f"\nUsing notebook: {TARGET_NOTEBOOK_NAME} via root 'me'")
    print(f"✅ Sections: {len(my_secs)}, Pages: {len(pages)}")
    print(f"💾 Saved: {out}")

if __name__ == "__main__":
    main()
