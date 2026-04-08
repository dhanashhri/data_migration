"""
Google Drive PDF Downloader — Fixed Marathi / Unicode Filename Edition
=======================================================================
ROOT CAUSE OF GARBLED NAMES (à¤¸à¥à¤µ instead of स्व):
  Python's http.client reads ALL header bytes as Latin-1 (ISO-8859-1).
  Google sends Marathi filenames as raw UTF-8 bytes inside the header.
  Each UTF-8 byte becomes one wrong Latin-1 character → garbled text.

  THE FIX (one line):
      raw_value.encode("latin-1").decode("utf-8")
  This undoes the mis-decoding and gives back the real Devanagari text.

Requirements:
    pip install requests pandas openpyxl

Usage:
    1. Put this file in the SAME folder as home-assignemr.xlsx
    2. python download_pdfs.py

Output : ./downloaded_pdfs/
Log    : ./download_log.csv  (run again anytime to resume)
"""

import sys, os, re, time, csv, urllib.parse
import pandas as pd
import requests
from pathlib import Path

# ── Windows: make the console print Marathi without crashing ──────────────────
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# ─── CONFIG ───────────────────────────────────────────────────────────────────
EXCEL_FILE    = "ebook-humalities-lot2.xlsx"
OUTPUT_DIR    = "humalities_pdfs"
LOG_FILE      = "new_download5_log.csv"
DELAY_BETWEEN = 1.0    # seconds between requests  (keep Google happy)
TIMEOUT       = 60     # seconds per request
# ──────────────────────────────────────────────────────────────────────────────


# ══════════════════════════════════════════════════════════════════════
#  FIX: undo Latin-1 mis-decode of UTF-8 header bytes
# ══════════════════════════════════════════════════════════════════════

def fix_encoding(text: str) -> str:
    """
    Recover Marathi / Unicode text that was wrongly decoded as Latin-1.

    Python's http.client reads every header byte as Latin-1 (ISO-8859-1).
    When Google puts UTF-8 Devanagari bytes in a header, each byte is
    treated as a Latin-1 char.  We reverse that by:
        1. encode the Latin-1 string back to raw bytes  (encode latin-1)
        2. decode those raw bytes as UTF-8              (decode utf-8)

    If the text is already valid Unicode this returns it unchanged.
    """
    try:
        return text.encode("latin-1").decode("utf-8")
    except (UnicodeDecodeError, UnicodeEncodeError):
        return text   # already correct Unicode — leave it alone


# ══════════════════════════════════════════════════════════════════════
#  FILENAME EXTRACTION
# ══════════════════════════════════════════════════════════════════════

def get_filename_from_headers(response: requests.Response, file_id: str) -> str:
    """
    Read the real filename from Content-Disposition, fix encoding, sanitize.
    Falls back to <file_id>.pdf if nothing usable is found.
    """
    cd = response.headers.get("Content-Disposition", "")

    # ── Priority 1: filename*=UTF-8''<percent-encoded>  (RFC 5987) ───
    m = re.search(r"filename\*\s*=\s*UTF-8''([^;\r\n\s]+)", cd, re.IGNORECASE)
    if m:
        try:
            name = urllib.parse.unquote(m.group(1), encoding="utf-8")
            return sanitize(name)
        except Exception:
            pass

    # ── Priority 2: filename="..."  or  filename=...  ─────────────────
    m = re.search(r'filename\s*=\s*"([^"]*)"', cd)
    if not m:
        m = re.search(r"filename\s*=\s*'([^']*)'", cd)
    if not m:
        m = re.search(r'filename\s*=\s*([^;\r\n"\']+)', cd)

    if m:
        raw = m.group(1).strip()

        # Try percent-decode first (some servers percent-encode filenames)
        try:
            decoded = urllib.parse.unquote(raw, encoding="utf-8", errors="strict")
            if decoded != raw:
                return sanitize(decoded)
        except Exception:
            pass

        # *** THE KEY FIX: undo the Latin-1 mis-decoding ***
        return sanitize(fix_encoding(raw))

    return f"{file_id}.pdf"   # last resort


def sanitize(name: str) -> str:
    """
    Strip characters illegal in filenames on Windows / Linux / macOS.
    Devanagari (Marathi) and all other Unicode letters are kept intact.
    """
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name)
    name = re.sub(r'_+', '_', name).strip(". ")
    return name or "unnamed.pdf"


# ══════════════════════════════════════════════════════════════════════
#  GOOGLE DRIVE HELPERS
# ══════════════════════════════════════════════════════════════════════

def get_file_id(url: str) -> str | None:
    m = re.search(r'/file/d/([a-zA-Z0-9_\-]+)', url)
    if m: return m.group(1)
    m = re.search(r'[?&]id=([a-zA-Z0-9_\-]+)', url)
    if m: return m.group(1)
    return None


def download_one(session: requests.Session, file_id: str, out_dir: Path) -> tuple[bool, str, str]:
    """Download a single Drive file. Returns (success, saved_name, message)."""

    direct = f"https://drive.google.com/uc?export=download&id={file_id}"
    uc     = f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"

    def fetch(url):
        r = session.get(url, stream=True, timeout=TIMEOUT, allow_redirects=True)
        r.raise_for_status()
        return r

    try:
        resp  = fetch(direct)
        ctype = resp.headers.get("Content-Type", "")

        # Google shows an HTML page for large files / virus scan
        if "text/html" in ctype:
            html = b""
            for chunk in resp.iter_content(32_768):
                html += chunk
                if len(html) >= 512_000:
                    break
            page = html.decode("utf-8", errors="ignore")

            # Modern Google Drive: uuid token in a hidden <input>
            m = re.search(r'name=["\']uuid["\']\s+value=["\']([^"\']+)["\']', page)
            if m:
                resp = fetch(f"{uc}&uuid={m.group(1)}")
            else:
                # Older confirm token style
                m = re.search(r'[?&]confirm=([A-Za-z0-9_\-]+)', page)
                resp = fetch(f"{direct}&confirm={m.group(1)}") if m else fetch(uc)

        # ── Get real filename with Marathi fix applied ─────────────────
        filename = get_filename_from_headers(resp, file_id)
        if not filename.lower().endswith(".pdf"):
            filename += ".pdf"

        # ── Resolve duplicate filenames ────────────────────────────────
        save = out_dir / filename
        stem, n = Path(filename).stem, 1
        while save.exists():
            save = out_dir / f"{stem}_{n}.pdf"
            n += 1

        # ── Write file ─────────────────────────────────────────────────
        with open(save, "wb") as fh:
            for chunk in resp.iter_content(65_536):
                if chunk:
                    fh.write(chunk)

        kb = save.stat().st_size // 1024
        return True, save.name, f"OK — {kb} KB"

    except requests.HTTPError as e:
        code = e.response.status_code if e.response is not None else "?"
        return False, "", f"HTTP {code}"
    except requests.ConnectionError:
        return False, "", "Connection error"
    except requests.Timeout:
        return False, "", f"Timeout ({TIMEOUT}s)"
    except KeyboardInterrupt:
        raise
    except Exception as e:
        return False, "", f"{type(e).__name__}: {e}"


# ══════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════

def main():
    print(f"\n📂  Reading {EXCEL_FILE} ...")
    df = pd.read_excel(EXCEL_FILE)

    url_col = None
    for col in df.columns:
        if df[col].dropna().astype(str).str.contains("drive.google.com", na=False).any():
            url_col = col
            break

    if not url_col:
        print("❌  No Google Drive URLs found in the Excel file.")
        return

    urls  = df[url_col].dropna().astype(str).str.strip().tolist()
    total = len(urls)
    print(f"✅  Found {total} Drive links in column '{url_col}'")

    out = Path(OUTPUT_DIR)
    out.mkdir(exist_ok=True)
    print(f"📁  Output : {out.resolve()}")
    print(f"📋  Log    : {Path(LOG_FILE).resolve()}\n")

    session = requests.Session()
    session.headers.update({
        "User-Agent":      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    })

    # Resume: skip URLs already successfully downloaded
    log_path  = Path(LOG_FILE)
    done_urls: set[str] = set()
    if log_path.exists():
        with open(log_path, "r", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                if row.get("Success", "").strip().lower() == "true":
                    done_urls.add(row.get("Drive URL", "").strip())
        if done_urls:
            print(f"ℹ️   Resume mode — skipping {len(done_urls)} already done.\n")

    new_rows       = []
    ok = fail = skipped = 0

    try:
        for idx, url in enumerate(urls, 1):
            if url in done_urls:
                skipped += 1
                continue

            fid = get_file_id(url)
            if not fid:
                print(f"[{idx:4d}/{total}] ⚠️  Bad URL: {url[:80]}")
                new_rows.append([idx, url, "", "False", "Cannot parse file ID"])
                fail += 1
                continue

            print(f"[{idx:4d}/{total}] ⬇  {fid}", end="  …  ", flush=True)

            success, fname, msg = download_one(session, fid, out)

            if success:
                print(f"✅  {fname}  ({msg})")
                new_rows.append([idx, url, fname, "True", msg])
                ok += 1
            else:
                print(f"❌  {msg}")
                new_rows.append([idx, url, "", "False", msg])
                fail += 1

            time.sleep(DELAY_BETWEEN)

    except KeyboardInterrupt:
        print("\n\n⚠️  Stopped. Progress saved — run again to resume.\n")

    # Append results to log
    write_header = not log_path.exists()
    with open(log_path, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if write_header:
            w.writerow(["#", "Drive URL", "Saved Filename", "Success", "Message"])
        w.writerows(new_rows)

    print("\n" + "═" * 58)
    print(f"  ✅  Downloaded : {ok}")
    print(f"  ⏭️   Skipped    : {skipped}")
    print(f"  ❌  Failed     : {fail}")
    print(f"  📁  PDFs in   : {out.resolve()}")
    print(f"  📋  Log       : {log_path.resolve()}")
    print("═" * 58)
    if fail:
        print(f"\n  Run again to retry the {fail} failed file(s).")
    print()


if __name__ == "__main__":
    main()