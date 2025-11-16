# -*- coding: utf-8 -*-
#success fetch 202 pages
"""
Fetch ALL OneNote pages from a specific section (no limits), save HTML, text, and resources.
- Device code login (uses your env: TENANT_ID, CLIENT_ID, SCOPES)
- Full pagination via @odata.nextLink
- Robust HTML fetch (redirects, retries, fallback to contentUrl)
- Fault tolerant: never stops on a single failing page

Usage:
  setx TENANT_ID "<your-tenant-id-or 'consumers'/'organizations'>"
  setx CLIENT_ID "<your-app-client-id>"
  setx SCOPES "Notes.Read Files.Read User.Read"
  python onenote_com_list_section.py
"""

from __future__ import annotations

import os
import sys
import re
import json
import time
import datetime as dt
from pathlib import Path
from typing import Dict, Any, List, Tuple, Optional

import requests
import msal
from bs4 import BeautifulSoup
import html2text
from dotenv import load_dotenv

# ---------------------- ENV & CONFIG ----------------------
load_dotenv()

TENANT_ID = os.getenv("TENANT_ID", "consumers")  # 'consumers' for MSA, or your tenant id / 'organizations'
CLIENT_ID = os.getenv("CLIENT_ID")               # REQUIRED: your Azure AD app registration id
SCOPES = (os.getenv("SCOPES") or "Notes.Read").split()

if not CLIENT_ID:
    raise RuntimeError("CLIENT_ID is not set. Please set the environment variable CLIENT_ID to your App Registration ID.")

AUTH = f"https://login.microsoftonline.com/{TENANT_ID}"
G = "https://graph.microsoft.com/v1.0"

# ---- Target notebook/section (adjust these) ----
TARGET_NOTEBOOK_NAME = "Außendienst (Bubel)"
#TARGET_SECTION_NAME  = "Testpage"
TARGET_SECTION_NAME  = "copypage-3"


# Output folders
ROOT = Path(__file__).resolve().parent.parent.parent  # adapt if you prefer a different root
DATA_DIR = ROOT / "data"
RAW_DIR = DATA_DIR / "raw"
EXTRACT_DIR = DATA_DIR / "extracted"
RAW_DIR.mkdir(parents=True, exist_ok=True)
EXTRACT_DIR.mkdir(parents=True, exist_ok=True)

# Flags
DOWNLOAD_RESOURCES = True
PRINT_DEBUG_REQUESTS = False

# ---------------------- AUTH (kept your style) ----------------------
def token() -> str:
    """Acquire an access token via device code flow using your env config."""
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise RuntimeError(f"Failed to create device flow: {flow}")
    # MSAL returns a localized message. Print it directly.
    print(flow["message"])
    res = app.acquire_token_by_device_flow(flow)  # blocks
    if "access_token" not in res:
        raise SystemExit(res)
    return res["access_token"]

# ---------------------- HTTP helpers ----------------------
def _backoff_sleep(attempt: int, base: float = 1.5, cap: float = 15.0) -> None:
    time.sleep(min(base * (2 ** attempt), cap))

def gget(url: str, tok: str, headers: Optional[Dict[str, str]] = None,
         allow_redirects: bool = True, timeout: int = 60) -> requests.Response:
    h = {"Authorization": f"Bearer {tok}"}
    if headers:
        h.update(headers)
    if PRINT_DEBUG_REQUESTS:
        print(f"[GET] {url}")
    return requests.get(url, headers=h, timeout=timeout, allow_redirects=allow_redirects)

def get_all_pages(url: str, tok: str) -> List[Dict[str, Any]]:
    """Follow all known next-page hints to gather every item (no limit)."""
    items: List[Dict[str, Any]] = []
    next_url = url

    while next_url:
        r = gget(next_url, tok, headers={
            "Accept": "application/json",
            # ask the server for big pages (server may still cap, that's fine)
            "Prefer": "odata.maxpagesize=500"
        })
        if r.status_code == 429 or 500 <= r.status_code < 600:
            ok = False
            for a in range(6):
                _backoff_sleep(a)
                r = gget(next_url, tok, headers={
                    "Accept": "application/json",
                    "Prefer": "odata.maxpagesize=500"
                })
                if r.ok:
                    ok = True
                    break
            if not ok:
                raise RuntimeError(f"GET {next_url} -> {r.status_code} {r.text[:200]}")
        elif not r.ok:
            raise RuntimeError(f"GET {next_url} -> {r.status_code} {r.text[:200]}")

        data = r.json()
        items.extend(data.get("value") or [])

        # Try all the ways Graph/OneNote might advertise the next page
        next_url = (
            data.get("@odata.nextLink")
            or data.get("odata.nextLink")
            or (((data.get("links") or {}).get("nextPage") or {}).get("href"))
            or (r.links.get("next", {}) or {}).get("url")  # from HTTP Link header
        )

    return items


# ---------------------- OneNote helpers ----------------------
def find_section_id(tok: str, notebook_name: str, section_name: str) -> Tuple[str, Dict[str, Any]]:
    """
    Find section id by names. Loads all sections with their parent notebook and matches case-insensitively.
    """
    url = f"{G}/me/onenote/sections?$select=id,displayName,parentNotebook&$expand=parentNotebook&$top=100"
    sections = get_all_pages(url, tok)

    def norm(s: str) -> str:
        return (s or "").strip().casefold()

    n_target = norm(notebook_name)
    s_target = norm(section_name)

    for s in sections:
        nb = (s.get("parentNotebook") or {})
        if norm(nb.get("displayName")) == n_target and norm(s.get("displayName")) == s_target:
            return s["id"], s

    # If not found, print some hints
    available = [( (s.get("parentNotebook") or {}).get("displayName"), s.get("displayName")) for s in sections]
    raise RuntimeError(
        f"Section not found: notebook='{notebook_name}', section='{section_name}'. "
        f"Available examples: {available[:10]} ..."
    )

def list_pages_in_section(tok: str, section_id: str) -> List[Dict[str, Any]]:
    """List ALL pages in section (truly no limit)."""
    base = (
        f"{G}/me/onenote/sections/{section_id}/pages"
        "?$select=id,title,createdDateTime,lastModifiedDateTime,contentUrl"
        # no $top hard-limit here; paging will pull everything
        # you can optionally add &: $orderby=createdDateTime asc  (not required)
    )
    return get_all_pages(base, tok)

# ---------------------- Fetch content (robust) ----------------------
def get_page_html(tok: str, page_id: str, content_url: Optional[str] = None,
                  timeout: int = 120, max_retries: int = 9) -> Optional[str]:
    """
    Fetch OneNote page HTML robustly:
      1) Try /pages/{id}/content?includeIDs=true (no redirects)
      2) If 30x, follow Location once without auth (CDN signed URL)
      3) Retry on 429/5xx with backoff
      4) Fallback to contentUrl if provided
    Return None on persistent failure (so caller can skip).
    """
    def _try_get(url: str, use_auth: bool) -> Tuple[Optional[str], Optional[str]]:
        try:
            headers = {"Accept": "text/html"}
            if use_auth:
                headers["Authorization"] = f"Bearer {tok}"
            r = requests.get(url, headers=headers, timeout=timeout, allow_redirects=False)
        except requests.RequestException as e:
            return None, f"request error: {e}"

        if r.status_code == 200:
            return r.text, None

        if r.status_code in (301, 302, 303, 307, 308):
            loc = r.headers.get("Location")
            if loc:
                try:
                    r2 = requests.get(loc, headers={"Accept": "text/html"}, timeout=timeout)
                    if r2.status_code == 200:
                        return r2.text, None
                    return None, f"redirect {r.status_code} -> {r2.status_code}"
                except requests.RequestException as e:
                    return None, f"redirect error: {e}"

        if r.status_code in (429, 500, 502, 503, 504):
            return None, f"retryable {r.status_code}: {r.text[:200]}"

        return None, f"{r.status_code}: {r.text[:200]}"

    primary = f"{G}/me/onenote/pages/{page_id}/content?includeIDs=true"
    last_err = None

    # Try primary with retries
    for a in range(max_retries):
        html_str, err = _try_get(primary, use_auth=True)
        if html_str:
            return html_str
        last_err = err
        _backoff_sleep(a)

    # Fallback to contentUrl
    if content_url:
        for a in range(4):
            html_str, err = _try_get(content_url, use_auth=True)
            if html_str:
                return html_str
            last_err = err
            _backoff_sleep(a, base=1.2, cap=10)

    if PRINT_DEBUG_REQUESTS:
        print(f"[WARN] page {page_id} content fetch failed: {last_err}")
    return None

# ---------------------- Save helpers ----------------------
SAFE_CHARS = re.compile(r"[^A-Za-z0-9\-\._]+", re.UNICODE)

def safe_name(s: str) -> str:
    s = (s or "").strip()
    s = s.replace("/", "_").replace("\\", "_")
    s = SAFE_CHARS.sub("_", s)
    return s[:150] if len(s) > 150 else s

def html_to_text(html_str: str) -> str:
    h2t = html2text.HTML2Text()
    h2t.ignore_links = False
    h2t.body_width = 0
    return h2t.handle(html_str)

def save_page_files(base_dir: Path, html_str: str) -> None:
    base_dir.mkdir(parents=True, exist_ok=True)
    (base_dir / "content.html").write_text(html_str, encoding="utf-8")
    (base_dir / "content.txt").write_text(html_to_text(html_str), encoding="utf-8")

def extract_and_save_resources(base_dir: Path, html_str: str) -> int:
    """Simple resource pull: <img src|data-src|data-fullres-src>, <object data>"""
    if not DOWNLOAD_RESOURCES:
        return 0

    soup = BeautifulSoup(html_str, "html.parser")
    res_dir = base_dir / "resources"
    count = 0

    def candidates():
        for img in soup.find_all("img"):
            for attr in ("data-fullres-src", "data-src", "src"):
                u = img.get(attr)
                if u:
                    yield u
        for obj in soup.find_all("object"):
            u = obj.get("data")
            if u:
                yield u

    for i, url in enumerate(candidates(), start=1):
        try:
            r = requests.get(url, timeout=60)
            if r.ok and r.content:
                res_dir.mkdir(parents=True, exist_ok=True)
                ct = r.headers.get("Content-Type", "") or ""
                ext = ""
                if "png" in ct:
                    ext = ".png"
                elif "jpeg" in ct or "jpg" in ct:
                    ext = ".jpg"
                elif "gif" in ct:
                    ext = ".gif"
                elif "svg" in ct:
                    ext = ".svg"
                elif "pdf" in ct:
                    ext = ".pdf"
                elif "html" in ct:
                    ext = ".html"
                else:
                    m = re.search(r"\.([A-Za-z0-9]{1,5})(?:\?|$)", url)
                    ext = f".{m.group(1)}" if m else ""

                outp = res_dir / f"res_{i}{ext}"
                outp.write_bytes(r.content)
                if count == 0:
                    print(f"   ↳ resource saved: {outp}")
                count += 1
        except requests.RequestException:
            # ignore individual resource failures
            pass
    return count

# ---------------------- MAIN ----------------------
def main():
    tok = token()

    # Resolve section
    section_id, section_obj = find_section_id(tok, TARGET_NOTEBOOK_NAME, TARGET_SECTION_NAME)
    nb_name = (section_obj.get("parentNotebook") or {}).get("displayName") or TARGET_NOTEBOOK_NAME
    sec_name = section_obj.get("displayName") or TARGET_SECTION_NAME
    print(f"Using: {nb_name} → {sec_name}")

    # List ALL pages (no limit)
    pages = list_pages_in_section(tok, section_id)
    total = len(pages)
    print(f"✅ Pages fetched for this section (ALL): {total}")

    # Save raw list
    stamp = dt.datetime.now().strftime("%Y-%m-%d")
    raw_path = RAW_DIR / f"pages_list_{stamp}_{safe_name(nb_name)}.json"
    raw_path.write_text(json.dumps(pages, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"💾 Saved list: {raw_path}")

    # Extract each page
    sec_out_dir = EXTRACT_DIR / safe_name(sec_name)
    saved, failed = 0, []

    for p in pages:
        pid = p["id"]
        title = p.get("title") or "untitled"
        folder = sec_out_dir / safe_name(title)
        print(f"→ Fetching content for: {title}")

        html_str = get_page_html(tok, pid, content_url=p.get("contentUrl"))
        if not html_str:
            print("   ⚠️ content fetch failed; skipping this page")
            failed.append({"id": pid, "title": title})
            continue

        try:
            save_page_files(folder, html_str)
            _ = extract_and_save_resources(folder, html_str)
            print(f"   ✔ saved: {folder / 'content.html'} | {folder / 'content.txt'}")
            saved += 1
        except Exception as e:
            print(f"   ⚠️ save error: {e}")
            failed.append({"id": pid, "title": title})

    print("\n— Summary —")
    print(f"Total pages listed: {total}")
    print(f"Saved OK: {saved}")
    if failed:
        print(f"Failed/skipped: {len(failed)}")
        for f in failed[:15]:
            print(f"   - {f['title']} ({f['id']})")
        (RAW_DIR / f"failed_pages_{stamp}.json").write_text(
            json.dumps(failed, ensure_ascii=False, indent=2), encoding="utf-8"
        )

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nAborted.")
        sys.exit(130)
