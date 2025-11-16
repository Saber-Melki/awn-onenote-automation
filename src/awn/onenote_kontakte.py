# -*- coding: utf-8 -*-
"""
Fetch ALL OneNote pages from ALL sections named "copypage*"
in the notebook "Außendienst (Bubel)".
Each section is handled separately, which avoids Graph 504 limits
seen on the huge single section "copypage".

Usage:
  1. In OneNote, split the big "copypage" section into several:
       copypage-1, copypage-2, ...
  2. setx TENANT_ID "<tenant-id or 'consumers'/'organizations'>"
     setx CLIENT_ID "<your-app-client-id>"
     setx SCOPES "Notes.Read Files.Read User.Read"
  3. python onenote_copypage_multi.py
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

TENANT_ID = os.getenv("TENANT_ID", "consumers")
CLIENT_ID = os.getenv("CLIENT_ID")
SCOPES = (os.getenv("SCOPES") or "Notes.Read").split()

if not CLIENT_ID:
    raise RuntimeError("CLIENT_ID is not set. Please set env var CLIENT_ID to your App Registration ID.")

AUTH = f"https://login.microsoftonline.com/{TENANT_ID}"
G = "https://graph.microsoft.com/v1.0"

TARGET_NOTEBOOK_NAME = "Außendienst (Bubel)"
SECTION_NAME_PREFIX = "copypage"   # will match copypage, copypage-1, copypage-2, ...

ROOT = Path(__file__).resolve().parent.parent.parent
DATA_DIR = ROOT / "data"
RAW_DIR = DATA_DIR / "raw"
EXTRACT_DIR = DATA_DIR / "extracted"
RAW_DIR.mkdir(parents=True, exist_ok=True)
EXTRACT_DIR.mkdir(parents=True, exist_ok=True)

DOWNLOAD_RESOURCES = True
PRINT_DEBUG_REQUESTS = False

# ---------------------- AUTH ----------------------
def token() -> str:
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise RuntimeError(f"Failed to create device flow: {flow}")
    print(flow["message"])
    res = app.acquire_token_by_device_flow(flow)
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

def get_all_pages(url: str, tok: str, prefer_page_size: int = 50) -> List[Dict[str, Any]]:
    """Standard Graph paging via @odata.nextLink. Smaller page size to avoid 504."""
    items: List[Dict[str, Any]] = []
    next_url = url

    while next_url:
        r = gget(next_url, tok, headers={
            "Accept": "application/json",
            "Prefer": f"odata.maxpagesize={prefer_page_size}",
        })
        if r.status_code == 429 or 500 <= r.status_code < 600:
            ok = False
            for a in range(6):
                _backoff_sleep(a)
                r = gget(next_url, tok, headers={
                    "Accept": "application/json",
                    "Prefer": f"odata.maxpagesize={prefer_page_size}",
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

        next_url = (
            data.get("@odata.nextLink")
            or data.get("odata.nextLink")
            or (((data.get("links") or {}).get("nextPage") or {}).get("href"))
            or (r.links.get("next", {}) or {}).get("url")
        )

    return items

# ---------------------- OneNote helpers ----------------------
def safe_name(s: str) -> str:
    SAFE_CHARS = re.compile(r"[^A-Za-z0-9\-\._]+", re.UNICODE)
    s = (s or "").strip()
    s = s.replace("/", "_").replace("\\", "_")
    s = SAFE_CHARS.sub("_", s)
    return s[:150] if len(s) > 150 else s

def find_sections_with_prefix(tok: str, notebook_name: str, prefix: str) -> List[Dict[str, Any]]:
    """
    Return all sections in the given notebook whose displayName starts with prefix (case-insensitive).
    """
    url = f"{G}/me/onenote/sections?$select=id,displayName,parentNotebook&$expand=parentNotebook&$top=100"
    sections = get_all_pages(url, tok, prefer_page_size=100)

    def norm(s: str) -> str:
        return (s or "").strip().casefold()

    n_target = norm(notebook_name)
    pfx = norm(prefix)

    matched = []
    for s in sections:
        nb = s.get("parentNotebook") or {}
        if norm(nb.get("displayName")) == n_target and norm(s.get("displayName")).startswith(pfx):
            matched.append(s)

    if not matched:
        available = [((s.get("parentNotebook") or {}).get("displayName"), s.get("displayName")) for s in sections]
        raise RuntimeError(
            f"No sections starting with '{prefix}' found in notebook '{notebook_name}'. "
            f"Sample: {available[:10]} ..."
        )

    return matched

def list_pages_in_section(tok: str, section_id: str) -> List[Dict[str, Any]]:
    """
    Simple paging for a section that is not insanely huge.
    This is the same logic that worked for your 'Testpage' section.
    """
    base = (
        f"{G}/me/onenote/sections/{section_id}/pages"
        "?$select=id,title,createdDateTime,lastModifiedDateTime,contentUrl"
    )
    return get_all_pages(base, tok, prefer_page_size=50)

# ---------------------- Fetch content (robust) ----------------------
def html_to_text(html_str: str) -> str:
    h2t = html2text.HTML2Text()
    h2t.ignore_links = False
    h2t.body_width = 0
    return h2t.handle(html_str)

def save_page_files(base_dir: Path, html_str: str) -> None:
    base_dir.mkdir(parents=True, exist_ok=True)
    (base_dir / "content.html").write_text(html_str, encoding="utf-8")
    (base_dir / "content.txt").write_text(html_to_text(html_str), encoding="utf-8")

def get_page_html(tok: str, page_id: str, content_url: Optional[str] = None,
                  timeout: int = 120, max_retries: int = 9) -> Optional[str]:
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

    for a in range(max_retries):
        html_str, err = _try_get(primary, use_auth=True)
        if html_str:
            return html_str
        last_err = err
        _backoff_sleep(a)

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

def extract_and_save_resources(base_dir: Path, html_str: str) -> int:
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
            pass
    return count

# ---------------------- MAIN ----------------------
def main():
    tok = token()

    # Find all copypage* sections
    sections = find_sections_with_prefix(tok, TARGET_NOTEBOOK_NAME, SECTION_NAME_PREFIX)
    print("Found sections:")
    for s in sections:
        print(f"  - {s['displayName']} ({s['id']})")

    stamp = dt.datetime.now().strftime("%Y-%m-%d")

    for sec in sections:
        sec_id = sec["id"]
        sec_name = sec["displayName"]
        print(f"\n===== Processing section: {sec_name} =====")

        pages = list_pages_in_section(tok, sec_id)
        total = len(pages)
        print(f"✅ Pages fetched for section '{sec_name}': {total}")

        # Save raw list per section
        raw_path = RAW_DIR / f"pages_list_{stamp}_{safe_name(sec_name)}.json"
        raw_path.write_text(json.dumps(pages, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"💾 Saved list: {raw_path}")

        sec_out_dir = EXTRACT_DIR / safe_name(sec_name)
        saved, failed = 0, []

        for p in pages:
            pid = p["id"]
            title = p.get("title") or "untitled"
            folder = sec_out_dir / safe_name(title)
            print(f"→ [{sec_name}] Fetching content for: {title}")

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

        print(f"\n— Section '{sec_name}' summary —")
        print(f"  Total pages listed: {total}")
        print(f"  Saved OK: {saved}")
        if failed:
            print(f"  Failed/skipped: {len(failed)}")
            for f in failed[:10]:
                print(f"     - {f['title']} ({f['id']})")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nAborted.")
        sys.exit(130)
