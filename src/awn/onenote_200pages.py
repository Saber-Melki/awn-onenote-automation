# src/awn/fetch_pages_personal_section.py
# Week2 done! → now extended to fetch page contents per title (with proper pagination up to a limit)

import os, json, time, random, datetime, re, html, requests, msal
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID", "consumers")  # personal MSA
CLIENT_ID = os.getenv("CLIENT_ID")
SCOPES = (os.getenv("SCOPES") or "Notes.Read Files.Read User.Read").split()
AUTH = f"https://login.microsoftonline.com/{TENANT_ID}"
G = "https://graph.microsoft.com/v1.0"

TARGET_NOTEBOOK_NAME = "Außendienst (Bubel)"
# TARGET_SECTION_NAME  = "Projekte Altenried"
TARGET_SECTION_NAME  = "Testpage"

DOWNLOAD_RESOURCES = True  # set False if you don’t need images/attachments

def token():
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTH)
    for a in app.get_accounts():
        app.remove_account(a)  # ensure fresh account selection if cached
    flow = app.initiate_device_flow(scopes=SCOPES)
    print(flow["message"])
    res = app.acquire_token_by_device_flow(flow)
    if "access_token" not in res:
        raise SystemExit(res)
    return res["access_token"]

def gget(url, tok, top=50, max_retries=6, timeout=60):
    """
    Generic Graph GET with auto pagination. Caps $top at 100 to respect Graph limits.
    """
    # Cap $top at 100
    if "$top=" not in url:
        top = min(int(top), 100)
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
                time.sleep(sleep_s)
                continue
            else:
                raise RuntimeError(f"GET {url} -> {r.status_code} {r.text}")
        else:
            raise RuntimeError(f"GET {url} -> failed after {max_retries} retries")
    return out

def find_section_id(tok):
    secs = gget(
        f"{G}/me/onenote/sections?$select=id,displayName,parentNotebook&$expand=parentNotebook",
        tok, top=50
    )
    for s in secs:
        nb = (s.get("parentNotebook") or {}).get("displayName") or ""
        sec = s.get("displayName") or ""
        if TARGET_NOTEBOOK_NAME.lower() == nb.lower() and TARGET_SECTION_NAME.lower() == sec.lower():
            return s["id"]
    # relaxed fallback
    for s in secs:
        nb = (s.get("parentNotebook") or {}).get("displayName") or ""
        sec = s.get("displayName") or ""
        if TARGET_NOTEBOOK_NAME.lower() in nb.lower() and TARGET_SECTION_NAME.lower() in sec.lower():
            return s["id"]
    return None

def fetch_section_pages(tok, sid, limit=200, timeout=60, max_retries=6):
    """
    Fetch up to `limit` pages from a section, honoring Graph's $top<=100 restriction.
    Pages are ordered by lastModifiedDateTime desc (newest first).
    If limit is None, will fetch all pages.
    """
    base_url = (
        f"{G}/me/onenote/sections/{sid}/pages?"
        f"$select=id,title,createdDateTime,lastModifiedDateTime,parentSection,links,contentUrl"
        f"&$orderby=lastModifiedDateTime desc&$top=100"
    )
    url = base_url
    pages = []
    while url and (limit is None or len(pages) < limit):
        for attempt in range(max_retries):
            r = requests.get(url, headers={"Authorization": f"Bearer {tok}"}, timeout=timeout)
            if r.status_code in (200, 201):
                data = r.json()
                batch = data.get("value", [])
                pages.extend(batch)
                if limit is not None and len(pages) >= limit:
                    return pages[:limit]
                url = data.get("@odata.nextLink")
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
    return pages

def slugify(s, keep=64):
    """Safe-ish folder/file name from title."""
    s = (s or "").strip()
    s = re.sub(r"[^\w\s\-.,()€&+]", "", s, flags=re.UNICODE)  # drop odd chars
    s = re.sub(r"\s+", "_", s)
    return s[:keep] or "untitled"

def get_page_html(tok, page_id, timeout=90, max_retries=5):
    url = f"{G}/me/onenote/pages/{page_id}/content?includeIDs=true"
    for attempt in range(max_retries):
        r = requests.get(url, headers={"Authorization": f"Bearer {tok}"}, timeout=timeout)
        if r.status_code == 200:
            return r.text  # HTML string
        if r.status_code in (429, 503, 504):
            ra = r.headers.get("Retry-After")
            sleep_s = int(ra) if (ra and ra.isdigit()) else (2 ** attempt) + random.uniform(0, 0.75)
            time.sleep(sleep_s)
            continue
        raise RuntimeError(f"GET page content {page_id} -> {r.status_code} {r.text}")
    raise RuntimeError(f"GET page content {page_id} -> failed after retries")

def extract_text_from_onenote_html(html_str):
    """
    Lightweight text extractor that respects basic blocks & tables.
    If BeautifulSoup is installed, we use it; otherwise, fallback.
    """
    try:
        from bs4 import BeautifulSoup  # pip install beautifulsoup4
        soup = BeautifulSoup(html_str, "html.parser")

        # Convert tables to simple TSV lines first
        lines = []
        for table in soup.find_all("table"):
            for tr in table.find_all("tr"):
                cells = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
                if cells:
                    lines.append("\t".join(cells))
            table.decompose()  # remove to avoid duplicate text later

        # Remaining block elements
        block_tags = ["h1", "h2", "h3", "h4", "h5", "h6", "p", "li", "div", "pre"]
        for tag in soup.find_all(block_tags):
            text = tag.get_text(" ", strip=True)
            if text:
                lines.append(text)

        # Fallback for anything else
        body_text = soup.get_text(" ", strip=True)
        if body_text:
            lines.append(body_text)

        # Deduplicate consecutive duplicates
        deduped = []
        last = None
        for ln in lines:
            if ln and ln != last:
                deduped.append(ln)
            last = ln

        return "\n".join(deduped).strip()

    except Exception:
        # very naive fallback: strip tags
        txt = re.sub(r"<(br|/p|/div|/li)[^>]*>", "\n", html_str, flags=re.I)
        txt = re.sub(r"<[^>]+>", "", txt)
        return html.unescape(txt).strip()

def discover_resource_links(html_str):
    """
    Find OneNote resource links (images/attachments) to optionally download.
    They usually live in <img src> or data-fullres-src, and <a href>.
    """
    links = set()
    # data-fullres-src preferred
    links.update(re.findall(r'data-fullres-src="([^"]+)"', html_str))
    # standard src/href
    links.update(re.findall(r'\s(?:src|href)="([^"]+)"', html_str))
    # Keep only graph onenote resource links (heuristic)
    return [u for u in links if "onenote" in u or "graph.microsoft.com" in u]

def download_resource(tok, url, out_path, timeout=120):
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    r = requests.get(url, headers={"Authorization": f"Bearer {tok}"}, timeout=timeout, stream=True)
    if r.status_code == 200:
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(chunk_size=8192):
                if chunk:
                    f.write(chunk)
        return True
    return False

def save_page_bundle(base_dir, section_name, page_obj, html_str, text_str):
    section_slug = slugify(section_name)
    title = page_obj.get("title") or "untitled"
    title_slug = slugify(title)
    page_dir = os.path.join(base_dir, section_slug, title_slug)
    os.makedirs(page_dir, exist_ok=True)

    # raw HTML
    html_path = os.path.join(page_dir, "content.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_str)

    # cleaned text (quick for search/LLM embedding later)
    txt_path = os.path.join(page_dir, "content.txt")
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(text_str)

    # metadata
    meta = {
        "id": page_obj["id"],
        "title": title,
        "section": section_name,
        "notebook": TARGET_NOTEBOOK_NAME,
        "created": page_obj.get("createdDateTime"),
        "lastModified": page_obj.get("lastModifiedDateTime"),
        "links": page_obj.get("links"),
        "contentUrl": page_obj.get("contentUrl"),
        "savedAt": datetime.datetime.utcnow().isoformat() + "Z",
        "files": {
            "html": html_path,
            "text": txt_path
        }
    }
    meta_path = os.path.join(page_dir, "meta.json")
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    return page_dir, html_path, txt_path, meta_path

def main():
    tok = token()

    # 1) Locate the target section
    sid = find_section_id(tok)
    if not sid:
        raise SystemExit(
            f"Could not locate section '{TARGET_SECTION_NAME}' in notebook '{TARGET_NOTEBOOK_NAME}'.\n"
            "Open OneNote Web as this account, ensure the notebook is added and the section has at least one page."
        )

    # 2) List up to 200 pages in that section (newest first)
    pages = fetch_section_pages(tok, sid, limit=200)

    # 3) Save the list
    base = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
    raw_outdir = os.path.join(base, "data", "raw"); os.makedirs(raw_outdir, exist_ok=True)
    raw_outpath = os.path.join(
        raw_outdir,
        f"pages_list_{datetime.date.today().isoformat()}_Projekte_Altenried.json"
    )
    pages_out = [{
        "id": p["id"],
        "title": p.get("title"),
        "created": p.get("createdDateTime"),
        "lastModified": p.get("lastModifiedDateTime"),
        "section": (p.get("parentSection") or {}).get("displayName") or TARGET_SECTION_NAME,
        "notebook": TARGET_NOTEBOOK_NAME,
    } for p in pages]
    with open(raw_outpath, "w", encoding="utf-8") as f:
        json.dump({
            "notebook": {"name": TARGET_NOTEBOOK_NAME, "root": "me"},
            "section": {"id": sid, "displayName": TARGET_SECTION_NAME},
            "pages": pages_out,
        }, f, ensure_ascii=False, indent=2)

    print(f"Using: {TARGET_NOTEBOOK_NAME} → {TARGET_SECTION_NAME}")
    print(f"✅ Pages fetched (max 200): {len(pages_out)}")
    print(f"💾 Saved list: {raw_outpath}")

    # 4) For each page → fetch content HTML → extract text → save bundle
    extracted_dir = os.path.join(base, "data", "extracted")
    os.makedirs(extracted_dir, exist_ok=True)

    for p in pages:
        pid = p["id"]
        title = p.get("title") or "untitled"
        print(f"→ Fetching content for: {title}")

        html_str = get_page_html(tok, pid)
        text_str = extract_text_from_onenote_html(html_str)

        page_dir, html_path, txt_path, meta_path = save_page_bundle(
            extracted_dir, TARGET_SECTION_NAME, p, html_str, text_str
        )

        if DOWNLOAD_RESOURCES:
            # discover and download resources (images/attachments)
            res_links = discover_resource_links(html_str)
            if res_links:
                res_dir = os.path.join(page_dir, "resources")
                os.makedirs(res_dir, exist_ok=True)
                for i, u in enumerate(res_links, start=1):
                    # choose a simple filename (you can improve by parsing mime/headers)
                    out_file = os.path.join(res_dir, f"res_{i}")
                    ok = download_resource(tok, u, out_file)
                    if ok:
                        print(f"   ↳ resource saved: {out_file}")
                    else:
                        print(f"   ↳ resource failed: {u}")

        print(f"   ✔ saved: {html_path} | {txt_path}")

if __name__ == "__main__":
    main()
