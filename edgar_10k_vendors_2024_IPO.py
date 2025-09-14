# edgar_10k_vendors_2024_IPO.py
# ------------------------------------------------------------
# Reads IPO_Tickers.txt, detects filing vendors for S-1/F-1 (or proxies),
# and for each year since 2019 detects vendor for the 10-K (or 20-F/40-F).
#
# OUTPUTS: vendor_scan_results.xlsx and vendor_scan_results.csv
#
# REQS: pip install requests pandas openpyxl
# IMPORTANT: set USER_AGENT to your real name + email (SEC requirement).
# ------------------------------------------------------------

import os
import re
import time
import json
import csv
import sys
import logging
from datetime import datetime, timezone
CURRENT_YEAR = datetime.now(timezone.utc).year

from typing import Dict, List, Tuple, Optional

import requests
import pandas as pd

# ----------------------- CONFIG -----------------------------

USER_AGENT = "Dominick D'Angelo (dominick@okeefestevens.com) - O'Keefe Stevens Advisory vendor research"
REQUEST_TIMEOUT = 30
SEC_BASE = "https://data.sec.gov"
ARCHIVES_BASE = "https://www.sec.gov/Archives"
RATE_LIMIT_SECONDS = 0.22   # be nice to SEC; keep below their limits

INPUT_TICKERS_PATH = "IPO_Tickers.txt"
OUTPUT_XLSX = "vendor_scan_results.xlsx"
OUTPUT_CSV = "vendor_scan_results.csv"

START_YEAR = 2019
# FIX: removed duplicate/deprecated CURRENT_YEAR = datetime.utcnow().year

# Vendor regex fingerprints (case-insensitive)
VENDOR_PATTERNS = {
    "Workiva": re.compile(r"(workiva|wdesk|document\s+created\s+with\s+the\s+workiva\s+platform)", re.I),
    "Toppan Merrill": re.compile(r"(toppan|merrill|created\s+with\s+toppan\s+merrill\s+bridge|merrill\s+bridge)", re.I),
    "Broadridge (PROfile)": re.compile(r"(broadridge|profile\s?\d|document\s+created\s+using\s+broadridge\s+profile)", re.I),
    "Donnelley Financial (DFIN)": re.compile(r"(activedisclosure|dfinsolutions\.com|dfsco\.com|rr\s*donnelley|dfin)", re.I),
}

# Filename pattern heuristic (esp. for Toppan Merrill)
TOPPAN_NAME_PATTERN = re.compile(r"tm\d{6,}.*\.htm", re.I)

# Map agent submitter CIK (prefix in accession number) -> vendor
AGENT_CIK_VENDOR = {
    "0001193125": "Donnelley Financial (DFIN)",         # common DFIN submitter
    "0000950123": "RR Donnelley (legacy DFIN)",
    "0001047469": "Toppan Merrill",                     # Merrill/Bridge historical
    "0001140361": "Broadridge (PROfile)",
    "0001628280": "Workiva",
    "0001628279": "Workiva",
}

# Filing form priority for IPO vendor detection
IPO_FORM_TIERS = [
    ["S-1", "S-1/A", "F-1", "F-1/A"],     # Tier 1: registration statements
    ["424B3", "424B4"],                   # Tier 2: final prospectus
    ["FWP"],                              # Tier 3: FWPs (roadshows)
    ["8-A12B", "8-K", "S-1MEF", "F-1MEF"] # Tier 4: listing/pricing artifacts
]

# Annual forms (order of preference per year)
ANNUAL_FORMS = ["10-K", "20-F", "40-F"]  # prefer 10-K; fall back to 20-F/40-F

# "Public/listed" signal (DO NOT include S-1/F-1; use listing/price signals)
PUBLIC_SIGNAL_FORMS = set(["424B3", "424B4", "8-A12B", "S-1MEF", "F-1MEF", "EFFECT"] + ANNUAL_FORMS)

# ----------------------- LOGGING ----------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)]
)

# ----------------------- HTTP CLIENT ------------------------

class SECClient:
    def __init__(self, user_agent: str):
        self.sess = requests.Session()
        self.sess.headers.update({
            "User-Agent": user_agent,
            "Accept-Encoding": "gzip, deflate",
            "Accept": "*/*",
            "Connection": "keep-alive",
            "Referer": "https://www.sec.gov/"
        })

    def _get(self, url: str):
        time.sleep(RATE_LIMIT_SECONDS)
        r = self.sess.get(url, timeout=REQUEST_TIMEOUT)
        if r.status_code == 403:
            raise RuntimeError("SEC returned 403 (likely bad/missing User-Agent). "
                               "Edit USER_AGENT at top of script to include your real name & email.")
        r.raise_for_status()
        return r

    def get_json(self, url: str):
        return self._get(url).json()

    def get_text(self, url: str) -> str:
        return self._get(url).content.decode("utf-8", errors="ignore")

    def get_bytes(self, url: str) -> bytes:
        return self._get(url).content

client = SECClient(USER_AGENT)

def check_sec_connectivity():
    """Helpful sanity check before we do real work."""
    try:
        _ = client.get_json("https://www.sec.gov/files/company_tickers.json")
        logging.info("SEC connectivity OK.")
    except Exception as e:
        logging.error(f"SEC connectivity check failed: {e}")
        sys.exit(1)

# ----------------------- UTILITIES --------------------------

def pad_cik(cik: int) -> str:
    return f"{int(cik):010d}"

def safe_year(d: str) -> Optional[int]:
    try:
        return int(d.split("-")[0])
    except Exception:
        return None

def accession_prefix(accession: str) -> Optional[str]:
    return accession.split("-")[0] if accession else None

def build_archive_urls(cik_str: str, accession: str) -> Dict[str, str]:
    adash = accession.replace("-", "")
    base = f"{ARCHIVES_BASE}/edgar/data/{int(cik_str)}/{adash}"
    return {
        "index_json": f"{base}/index.json",
        "complete_txt": f"{base}/{accession}.txt",
        "index_html": f"{base}-index.html",
        "dir_base": base
    }

def read_tickers(path: str) -> List[str]:
    if not os.path.exists(path):
        logging.error(f"Input file not found: {path}")
        sys.exit(1)
    with open(path, "r", encoding="utf-8") as f:
        rows = [ln.strip().upper() for ln in f if ln.strip()]
    return rows

# ----------------------- TICKER → CIK -----------------------

def fetch_ticker_map() -> Dict[str, str]:
    """Return {TICKER: padded CIK}. Uses multiple fallbacks."""
    urls = [
        "https://www.sec.gov/files/company_tickers.json",
        f"{ARCHIVES_BASE}/edgar/daily-index/bulkdata/company_tickers.json",
        # exchange-expanded file sometimes available:
        "https://www.sec.gov/files/company_tickers_exchange.json",
    ]
    data = None
    for u in urls:
        try:
            data = client.get_json(u)
            break
        except Exception:
            continue
    if data is None:
        logging.error("Could not fetch ticker→CIK map from SEC.")
        sys.exit(1)

    mapping = {}
    # try both common shapes
    # shape A: {"0": {"ticker": "AAPL", "cik_str": 320193, "title": "Apple Inc."}, ...}
    # shape B (list): [{"ticker": "AAPL", "cik_str": 320193, "title": "Apple Inc."}, ...]
    if isinstance(data, dict) and all(k.isdigit() for k in data.keys()):
        it = data.values()
    elif isinstance(data, list):
        it = data
    else:
        it = []

    for row in it:
        t = str(row.get("ticker", "")).upper()
        cik = row.get("cik_str")
        if t and cik is not None:
            mapping[t] = pad_cik(cik)
    return mapping

# ----------------------- SUBMISSIONS & FILINGS --------------

def extract_recent_filings(blob: dict) -> List[Dict]:
    """Normalize the 'recent' filings block into a list of dicts."""
    filings = []
    recent = blob.get("filings", {}).get("recent", {})
    n = len(recent.get("accessionNumber", []))
    for i in range(n):
        filings.append({
            "form": recent["form"][i],
            "filingDate": recent["filingDate"][i],
            "accessionNumber": recent["accessionNumber"][i],
            "primaryDocument": recent["primaryDocument"][i],
        })
    return filings

def get_all_filings_for_cik(cik_str: str) -> List[Dict]:
    """
    Pull the main submissions JSON + each historical *-submissions-YYYY.json
    listed in 'filings.files'. Only parse the 'recent' block from each.
    """
    url = f"{SEC_BASE}/submissions/CIK{cik_str}.json"
    try:
        data = client.get_json(url)
    except Exception as e:
        logging.warning(f"Failed to fetch submissions for CIK {cik_str}: {e}")
        return []

    filings = extract_recent_filings(data)

    # Historical chunks are listed under filings.files (names like CIKxxx-submissions-2021.json)
    for f in data.get("filings", {}).get("files", []):
        name = f.get("name")
        if not name:
            continue
        hist_url = f"{SEC_BASE}/submissions/{name}"
        try:
            hist = client.get_json(hist_url)
            filings.extend(extract_recent_filings(hist))
        except Exception as e:
            logging.warning(f"Failed hist fetch {hist_url}: {e}")

    # De-dup & sort by date ascending
    uniq = {(f["accessionNumber"], f["form"]): f for f in filings if f.get("accessionNumber") and f.get("form")}
    filings = list(uniq.values())
    filings.sort(key=lambda x: x.get("filingDate") or "1900-01-01")
    return filings

def filter_by_forms(filings: List[Dict], forms: List[str]) -> List[Dict]:
    return [f for f in filings if f.get("form") in set(forms)]

def get_first_public_year(filings: List[Dict]) -> Optional[int]:
    """Earliest calendar year with a 'public signal' filing (listing/pricing/annual)."""
    candidates = [f for f in filings if f.get("form") in PUBLIC_SIGNAL_FORMS and f.get("filingDate")]
    if not candidates:
        return None
    years = [safe_year(f["filingDate"]) for f in candidates if safe_year(f["filingDate"])]
    return min(years) if years else None

# ----------------------- FILE FETCHING ----------------------

def list_submission_files(cik_str: str, accession: str) -> List[Dict]:
    """List all files for a submission via index.json."""
    urls = build_archive_urls(cik_str, accession)
    try:
        idx = client.get_json(urls["index_json"])
    except Exception:
        return []
    items = idx.get("directory", {}).get("item", []) or []
    return [{"name": it.get("name"), "url": f"{urls['dir_base']}/{it.get('name')}"} for it in items if it.get("name") and not it.get("name").endswith("/")]

# ----------------------- VENDOR DETECTION -------------------

def extract_pdf_metadata(raw: bytes) -> Dict[str, str]:
    """Scan for /Producer and /Creator keys (quick & dependency-free)."""
    text = raw.decode("latin-1", errors="ignore")
    meta = {}
    for key in ["Producer", "Creator"]:
        m = re.search(rf"/{key}\s*\((.*?)\)", text, re.S)
        if m:
            meta[key] = m.group(1)
    return meta

def detect_vendor_in_bytes(raw: bytes) -> Optional[Tuple[str, str]]:
    """Detect vendor from raw file content. Return (vendor, snippet) or None."""
    txt = raw.decode("utf-8", errors="ignore")
    for vendor, pat in VENDOR_PATTERNS.items():
        m = pat.search(txt)
        if m:
            snippet = txt[max(0, m.start()-60): m.end()+60]
            snippet = re.sub(r"\s+", " ", snippet).strip()[:300]
            return vendor, snippet
    return None

def detect_vendor_in_filename(name: str) -> Optional[Tuple[str, str]]:
    if TOPPAN_NAME_PATTERN.search(name or ""):
        return "Toppan Merrill", f"Filename pattern matched: {name}"
    return None

def detect_vendor_from_submission(cik_str: str, accession: str) -> Tuple[Optional[str], str, str]:
    """
    Try, in order:
      1) Complete submission .txt
      2) Referenced files (HTML/XBRL/PDF) → content & filename patterns
      3) Fallback to agent submitter CIK (accession prefix)
    Returns (vendor, evidence, evidence_type)
    """
    urls = build_archive_urls(cik_str, accession)

    # 1) Complete submission text
    try:
        raw = client.get_bytes(urls["complete_txt"])
        hit = detect_vendor_in_bytes(raw)
        if hit:
            return hit[0], f"{hit[1]} | source={urls['complete_txt']}", "CompleteSubmission"
    except Exception:
        pass

    # 2) Files via index.json
    files = list_submission_files(cik_str, accession)

    # 2a) filename pattern first (fast)
    for f in files:
        name_hit = detect_vendor_in_filename(f["name"])
        if name_hit:
            return name_hit[0], f"{name_hit[1]} | source={f['url']}", "NamePattern"

    # 2b) HTML/XBRL/text content
    text_exts = (".htm", ".html", ".xsd", ".xml", ".cal", ".def", ".lab", ".pre")
    for f in files:
        fn = f["name"].lower()
        try:
            if any(fn.endswith(ext) for ext in text_exts):
                raw = client.get_bytes(f["url"])
                hit = detect_vendor_in_bytes(raw)
                if hit:
                    return hit[0], f"{hit[1]} | source={f['url']}", "TextContent"
        except Exception:
            continue

    # 2c) PDFs (metadata)
    for f in files:
        if f["name"].lower().endswith(".pdf"):
            try:
                raw = client.get_bytes(f["url"])
                meta = extract_pdf_metadata(raw)
                for field, val in meta.items():
                    for vendor, pat in VENDOR_PATTERNS.items():
                        if pat.search(val):
                            snippet = f"/{field} ({val})"
                            return vendor, f"{snippet} | source={f['url']}", "PDFMetadata"
            except Exception:
                continue

    # 3) Fallback: agent CIK from accession prefix
    pref = accession_prefix(accession)
    vendor = AGENT_CIK_VENDOR.get(pref)
    if vendor:
        return vendor, f"Agent submitter CIK prefix {pref}", "AgentCIK"

    return None, "", ""

# ----------------------- IPO VENDOR SEARCH ------------------

def detect_ipo_vendor(cik_str: str, filings: List[Dict]) -> Tuple[Optional[str], str, str, Optional[str]]:
    """Search IPO-related forms tiered; return first vendor hit."""
    for tier in IPO_FORM_TIERS:
        cands = filter_by_forms(filings, tier)
        cands.sort(key=lambda x: x.get("filingDate") or "1900-01-01")
        for f in cands:
            acc = f.get("accessionNumber")
            if not acc:
                continue
            v, ev, et = detect_vendor_from_submission(cik_str, acc)
            if v:
                return v, ev, et, acc
    return None, "", "", None

# ----------------------- ANNUAL VENDOR SEARCH ---------------

def choose_annual_for_year(filings: List[Dict], year: int) -> Optional[Dict]:
    """Prefer 10-K, else 20-F, else 40-F, within the given calendar year."""
    forms = set(ANNUAL_FORMS + [x + "/A" for x in ANNUAL_FORMS])
    year_filings = [f for f in filings if (safe_year(f.get("filingDate") or "") == year) and (f.get("form") in forms)]
    if not year_filings:
        return None
    def score(f):
        form = f["form"]
        base = form.replace("/A", "")
        pref = {"10-K": 0, "20-F": 1, "40-F": 2}.get(base, 9)
        amend = 1 if form.endswith("/A") else 0
        return (pref, amend, f.get("filingDate") or "")
    year_filings.sort(key=score)
    return year_filings[0]

def detect_annual_vendor_for_year(cik_str: str, filings: List[Dict], year: int) -> Tuple[str, str]:
    """
    Return (label, evidence) for the year's annual filing vendor.
    Labels: vendor names, 'Unknown', 'Not Public', or 'No Filing'.
    If it’s a 20-F/40-F, append that to the label for clarity.
    """
    pub_year = get_first_public_year(filings)
    if pub_year and year < pub_year:
        return "Not Public", ""

    cand = choose_annual_for_year(filings, year)
    if not cand:
        # They were public, but no annual in that calendar year (e.g., very late IPO)
        return "No Filing", ""

    form = cand["form"]
    acc = cand.get("accessionNumber")
    vendor, evidence, _ = detect_vendor_from_submission(cik_str, acc)
    label = vendor or "Unknown"
    base_form = form.replace("/A", "")
    if base_form in ("20-F", "40-F"):
        label = f"{label} ({base_form})" if label != "Unknown" else f"Unknown ({base_form})"
    return label, evidence

# ----------------------- MAIN PIPELINE ----------------------

def main():
    if "@" not in USER_AGENT or "Dominick" not in USER_AGENT and "@" not in USER_AGENT:
        logging.warning("Make sure USER_AGENT includes your real name + email (per SEC guidance).")

    check_sec_connectivity()

    tickers = read_tickers(INPUT_TICKERS_PATH)
    logging.info(f"Loaded {len(tickers)} tickers from {INPUT_TICKERS_PATH}")

    ticker_map = fetch_ticker_map()
    missing = [t for t in tickers if t not in ticker_map]
    if missing:
        logging.warning(f"Tickers not found in SEC mapping (will be skipped): {missing}")

    rows = []
    year_cols = [str(y) for y in range(START_YEAR, CURRENT_YEAR + 1)]

    for t in tickers:
        cik = ticker_map.get(t)
        if not cik:
            row = {"Ticker": t, "S1/F1 filer used": "Unknown (CIK not found)"}
            for y in year_cols: row[y] = "Unknown"
            rows.append(row)
            logging.warning(f"Skipping {t}: CIK not found.")
            continue

        logging.info(f"Processing {t} (CIK {cik}) ...")
        filings = get_all_filings_for_cik(cik)
        if not filings:
            row = {"Ticker": t, "S1/F1 filer used": "Unknown (no filings)"}
            for y in year_cols: row[y] = "Unknown"
            rows.append(row)
            logging.warning(f"No filings found for {t} ({cik})")
            continue

        # IPO vendor
        ipo_vendor, _, _, _ = detect_ipo_vendor(cik, filings)
        row = {"Ticker": t, "S1/F1 filer used": (ipo_vendor or "Unknown")}

        # Annual vendors since 2019
        for y in range(START_YEAR, CURRENT_YEAR + 1):
            label, _ = detect_annual_vendor_for_year(cik, filings, y)
            row[str(y)] = label

        rows.append(row)

    df = pd.DataFrame(rows, columns=["Ticker", "S1/F1 filer used"] + year_cols)
    df.to_excel(OUTPUT_XLSX, index=False)
    df.to_csv(OUTPUT_CSV, index=False, quoting=csv.QUOTE_MINIMAL)

    logging.info(f"Done. Wrote {OUTPUT_XLSX} and {OUTPUT_CSV}")

if __name__ == "__main__":
    main()
