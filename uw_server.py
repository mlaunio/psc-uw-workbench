#!/usr/bin/env python3
# ============================================================
#  UW Workbench — uw_server.py  (definitive build, June 2026)
#  Flask server: /ping + /label-and-save
#  Reads config.txt on startup. Restart after any token change.
# ============================================================

import os, io, json, base64, requests, secrets, hashlib, hmac as _hmac_mod, re, tempfile, subprocess
from openpyxl import load_workbook
from flask import Flask, request, jsonify, send_from_directory, send_file, Response
from flask_cors import CORS

try:
    from pypdf import PdfReader, PdfWriter
except ImportError:
    from PyPDF2 import PdfReader, PdfWriter

# ── pypdf text extraction (replaces Docling) ────────────────
def parse_with_pypdf(file_bytes: bytes, filename: str) -> str | None:
    """Extract text from a PDF using pypdf.

    Returns extracted text on success, or None if the PDF has no text layer
    (scanned/image-only) or if extraction fails. Caller falls back to
    raw-bytes (vision) handling when None is returned.
    """
    name_lower = filename.lower()
    if not name_lower.endswith(".pdf"):
        return None
    try:
        reader = PdfReader(io.BytesIO(file_bytes))
        parts  = []
        for page in reader.pages:
            try:
                text = page.extract_text() or ""
                if text.strip():
                    parts.append(text)
            except Exception:
                pass
        combined = "\n\n".join(parts).strip()
        if not combined:
            return None
        print(f"  ~ pypdf extracted {filename}: {len(combined):,} chars")
        return combined
    except Exception as e:
        print(f"  ~ pypdf extraction failed for {filename}: {e}")
        return None

HERE        = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "config.txt")

# ── Config ──────────────────────────────────────────────────
def load_config():
    """Load config from environment variables first (Render/cloud),
    then fall back to config.txt for local development."""
    cfg = {}
    # Try config.txt first (local dev)
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            for raw in f:
                line = raw.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                cfg[k.strip()] = v.strip()
    # Environment variables override config.txt (Render/cloud deployment)
    for key in ["ANTHROPIC_API_KEY", "ANTHROPIC_MODEL", "ANTHROPIC_MODEL_INCOME",
                "DROPBOX_TOKEN_TEAM", "DROPBOX_TOKEN_UWM", "DROPBOX_TOKEN",
                "DROPBOX_APP_KEY", "DROPBOX_APP_SECRET", "DROPBOX_REFRESH_TOKEN",
                "SITE_PASSWORD", "PORT",
                "MICROSOFT_CLIENT_ID", "MICROSOFT_CLIENT_SECRET",
                "MICROSOFT_TENANT_ID", "MICROSOFT_REFRESH_TOKEN"]:
        val = os.environ.get(key)
        if val:
            cfg[key] = val
    return cfg

CFG               = load_config()
ANTHROPIC_API_KEY = CFG.get("ANTHROPIC_API_KEY", "")
ANTHROPIC_MODEL        = CFG.get("ANTHROPIC_MODEL", "claude-sonnet-4-5")
ANTHROPIC_MODEL_INCOME = CFG.get("ANTHROPIC_MODEL_INCOME", "claude-opus-4-5")
SITE_PASSWORD     = CFG.get("SITE_PASSWORD", "")
PORT              = int(CFG.get("PORT", os.environ.get("PORT", "5833")))

DROPBOX_BASE = {
    "uwm":  "/Mark Luanio/C2/CLIENTS - LOAN FILES",
    # PSC's own Dropbox — Stacked Files saves under each borrower's
    # existing client folder in the shared PSC Team Folder.
    "team": "/PSC Team Folder/Pacific Shore Capital/Clients",
}

MKB_PERFECT_FILES_PATH = "/Mark Luanio/Mortgage Knowledge Base/Perfect_Files"
MKB_DROPBOX_ACCOUNT    = "dropbox_empasm-obelia"
MKB_GUIDELINES_PATH    = "/Mortgage Knowledge Base/Guidelines/Guidelines_MD"

# ── Lender → subfolder mapping for guideline auto-fetch ──────
LENDER_FOLDER_MAP = {
    "nexbank":        "NexBank",
    "nex bank":       "NexBank",
    "elite access":   "NexBank",
    "tls":            "TLS",
    "the loan store": "TLS",
    "jumbo elite":    "TLS",
    "jumbo gold":     "TLS",
    "homebridge":     "Homebridge",
    "home bridge":    "Homebridge",
    "access non-qm":  "Homebridge",
    "remn":           "REMN-Agency",
    "rise":           "Rise",
    "risetpo":        "Rise",
    "stg":            "STG-Constellation",
    "constellation":  "STG-Constellation",
    "eclipse":        "STG-Constellation",
    "star-1":         "STG-Constellation",
    "grand jumbo":    "STG-Constellation",
    "apex":           "STG-Constellation",
    "vertex":         "STG-Constellation",
    "change":         "Change-Wholesale",
    "change wholesale": "Change-Wholesale",
    "altqm":          "Change-Wholesale",
    "logan":          "Logan",
    "logan finance":  "Logan",
    "foundation":     "Foundation",
    "fmc":            "Foundation",
    "homexpress":     "HomeXpress",
    "home xpress":    "HomeXpress",
    "primex":         "HomeXpress",
    "investorx":      "HomeXpress",
    "corex":          "HomeXpress",
    "premierx":       "HomeXpress",
    "oaktree":        "Oaktree",
    "oak tree":       "Oaktree",
    "ofc":            "Oaktree",
    "symmetry":       "SA-Symmetry",
    "sa ":            "SA-Symmetry",
    "itin":           "ITIN-WSE",
    "uwm":            "UWM",
    "united wholesale": "UWM",
    "fha":            "FHA-Government",
    "va ":            "VA-Government",
    "va purchase":    "VA-Government",
    "va refi":        "VA-Government",
    "irrrl":          "VA-Government",
    "usda":           "USDA-Government",
}

def detect_lender_folder(text: str) -> str:
    """Detect lender subfolder from any freeform text (notes, income type, loan type)."""
    t = text.lower()
    for keyword, folder in LENDER_FOLDER_MAP.items():
        if keyword in t:
            return folder
    return ""

def fetch_lender_guideline(folder: str, max_files: int = 5, max_chars_per_file: int = 40000) -> str:
    """Fetch up to max_files .md files from the lender's subfolder in Guidelines_MD.
    Returns combined markdown text, or empty string on failure."""
    if not folder:
        return ""
    token = CFG.get("DROPBOX_TOKEN_TEAM") or CFG.get("DROPBOX_TOKEN_UWM") or CFG.get("DROPBOX_TOKEN") or ""
    if not token:
        return ""

    folder_path = f"{MKB_GUIDELINES_PATH}/{folder}"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

    # List files in subfolder
    try:
        resp = requests.post(
            "https://api.dropboxapi.com/2/files/list_folder",
            headers=headers,
            json={"path": folder_path, "recursive": False,
                  "limit": 50, "include_non_downloadable_files": False},
            timeout=15
        )
        if resp.status_code != 200:
            print(f"  ~ guideline list failed ({folder}): {resp.status_code}")
            return ""
        entries = [e for e in resp.json().get("entries", [])
                   if e.get(".tag") == "file" and e.get("name", "").endswith(".md")]
    except Exception as e:
        print(f"  ~ guideline list error ({folder}): {e}")
        return ""

    if not entries:
        return ""

    # Prioritize: guidelines > matrices > rate sheets > quick guides
    def file_priority(e):
        n = e["name"].lower()
        if "guideline" in n: return 0
        if "guide" in n: return 1
        if "matrix" in n or "matrices" in n: return 2
        if "quick" in n: return 3
        return 4

    entries.sort(key=file_priority)
    entries = entries[:max_files]

    # Download each file via temporary link
    combined = []
    for entry in entries:
        try:
            link_resp = requests.post(
                "https://api.dropboxapi.com/2/files/get_temporary_link",
                headers=headers,
                json={"path": entry["path_display"]},
                timeout=10
            )
            if link_resp.status_code != 200:
                continue
            link = link_resp.json().get("link", "")
            if not link:
                continue
            content_resp = requests.get(link, timeout=20)
            if content_resp.status_code != 200:
                continue
            text = content_resp.text[:max_chars_per_file]
            combined.append(f"### {entry['name']}\n\n{text}")
            print(f"  ~ guideline loaded: {entry['name']} ({len(text):,} chars)")
        except Exception as e:
            print(f"  ~ guideline download error ({entry['name']}): {e}")
            continue

    return "\n\n---\n\n".join(combined)

# ── In-memory session state ───────────────────────────────────
# Tracks the last Dropbox folder saved per session token so
# Pre-UW Analyzer can auto-pull docs without manual path entry.
LAST_SAVED_STATE: dict = {}   # { token: { "folder": str, "borrower": str, "account": str } }

# Loan-type → MKB subfolder mapping
LOAN_TYPE_TO_PF_FOLDER = {
    # VA
    "va_purchase":   "VA_Purchase",
    "va_refinance":  "VA_Refinance",
    "va_cashout":    "VA_Refinance",
    # FHA
    "fha_purchase":  "FHA_Purchase",
    "fha_refinance": "FHA_Refinance",
    "fha_cashout":   "FHA_Refinance",
    # Conventional
    "conventional_purchase":  "Conventional_Purchase",
    "conventional_refinance": "Conventional_Refinance",
    "conventional_cashout":   "Conventional_Refinance",
    # SE
    "se_purchase":  "Self-Employed_Purchase",
    "se_refinance": "Self-Employed_Refinance",
    # Non-QM / Specialty
    "dscr":               "Non-QM",
    "nonqm_bankstatement":"Non-QM_Bank_Statement",
    "nonqm_refinance":    "Non-QM_Refinance",
    "jumbo":              "Jumbo",
}

def infer_pf_folder(purpose: str, notes: str, occupancy: str) -> str:
    """Infer the best Perfect File folder from loan parameters."""
    p = purpose.lower()
    n = (notes or "").lower()
    o = (occupancy or "").lower()

    is_purchase  = "purchase" in p
    is_refi      = "refin" in p or "cashout" in p or "cash-out" in p
    is_cashout   = "cash" in p

    # Detect loan type from notes
    if any(k in n for k in ["va ", "va loan", "active duty", "dfas", "military", "veteran", "coe"]):
        key = "va_purchase" if is_purchase else "va_cashout" if is_cashout else "va_refinance"
    elif any(k in n for k in ["fha", "hud", "fha loan"]):
        key = "fha_purchase" if is_purchase else "fha_refinance"
    elif any(k in n for k in ["dscr", "debt service", "rental", "investment", "non-owner"]) and "investment" in o.lower():
        key = "dscr"
    elif any(k in n for k in ["bank statement", "bank stmt", "12 month", "24 month"]):
        key = "nonqm_bankstatement"
    elif any(k in n for k in ["jumbo", "non-qm", "nonqm", "non qm"]):
        key = "nonqm_refinance" if is_refi else "jumbo"
    elif any(k in n for k in ["s-corp", "scorp", "1120s", "schedule c", "self-employ", "self employ"]):
        key = "se_purchase" if is_purchase else "se_refinance"
    elif is_purchase:
        key = "conventional_purchase"
    elif is_cashout:
        key = "conventional_cashout"
    else:
        key = "conventional_refinance"

    return LOAN_TYPE_TO_PF_FOLDER.get(key, "Conventional_Purchase")

def fetch_mkb_perfect_files(pf_folder: str) -> str:
    """Fetch Perfect File(s) from Dropbox MKB for the given folder. Returns combined text."""
    import urllib.request as urllib_req

    folder_path = f"{MKB_PERFECT_FILES_PATH}/{pf_folder}"
    token = CFG.get("DROPBOX_TOKEN_UWM") or CFG.get("DROPBOX_TOKEN") or ""
    if not token:
        return ""

    # List the folder
    try:
        list_resp = requests.post(
            "https://api.dropboxapi.com/2/files/list_folder",
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
            json={"path": folder_path, "include_non_downloadable_files": False},
            timeout=15
        )
        if list_resp.status_code != 200:
            print(f"  ~ MKB list failed: {list_resp.status_code}")
            return ""
        entries = list_resp.json().get("entries", [])
    except Exception as e:
        print(f"  ~ MKB list error: {e}")
        return ""

    md_files = [e for e in entries if e.get("name","").endswith(".md")]
    if not md_files:
        return ""

    combined = []
    for entry in md_files[:3]:  # max 3 files per category
        try:
            dl_resp = requests.post(
                "https://content.dropboxapi.com/2/files/download",
                headers={
                    "Authorization": f"Bearer {token}",
                    "Dropbox-API-Arg": f'{{"path": "{entry["path_display"]}"}}'
                },
                timeout=20
            )
            if dl_resp.status_code == 200:
                name_str = entry['name']
                combined.append(f"=== {name_str} ===\n" + dl_resp.text[:6000])
        except Exception as e:
            print(f"  ~ MKB download error {entry['name']}: {e}")

    return "\n\n".join(combined)

def fetch_mkb_guidelines() -> str:
    """Fetch MKB guidelines from Dropbox. Returns empty string on any error — never raises."""
    try:
        token = CFG.get("DROPBOX_TOKEN_UWM") or CFG.get("DROPBOX_TOKEN") or ""
        if not token:
            return ""

        MKB_BASE = "/Mark Luanio/Mortgage Knowledge Base"
        target_paths = [
            f"{MKB_BASE}/Guidelines",
            f"{MKB_BASE}/Guidelines/Simpson Team AI  Lender Guidelines",
            f"{MKB_BASE}/Procedures_and_SOPs",
        ]

        combined = []
        seen_paths = set()

        for folder_path in target_paths:
            try:
                list_resp = requests.post(
                    "https://api.dropboxapi.com/2/files/list_folder",
                    headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
                    json={"path": folder_path, "include_non_downloadable_files": False, "recursive": False},
                    timeout=10
                )
                if list_resp.status_code != 200:
                    print(f"  ~ MKB guidelines list skipped ({folder_path}): HTTP {list_resp.status_code}")
                    continue
                entries = list_resp.json().get("entries", [])
            except Exception as e:
                print(f"  ~ MKB guidelines list error ({folder_path}): {e}")
                continue

            md_files = [e for e in entries if e.get("name", "").endswith(".md")
                        and e.get("path_display") not in seen_paths]
            for entry in md_files[:2]:  # max 2 files — keep token budget under 200k
                seen_paths.add(entry["path_display"])
                try:
                    dl_resp = requests.post(
                        "https://content.dropboxapi.com/2/files/download",
                        headers={
                            "Authorization": f"Bearer {token}",
                            "Dropbox-API-Arg": json.dumps({"path": entry["path_display"]})
                        },
                        timeout=15
                    )
                    if dl_resp.status_code == 200:
                        content_text = dl_resp.text
                        # Skip if Dropbox returned HTML (expired token, auth error, etc.)
                        if content_text.strip().startswith("<"):
                            print(f"  ~ MKB guidelines skipped {entry['name']}: HTML response (token expired?)")
                            continue
                        combined.append(f"=== MKB: {entry['name']} ===\n" + content_text[:3000])
                except Exception as e:
                    print(f"  ~ MKB guidelines download error {entry['name']}: {e}")

        return "\n\n".join(combined)

    except Exception as e:
        print(f"  ~ fetch_mkb_guidelines failed: {e}")
        return ""

# ── MKB guidelines cache (loaded once at startup, refreshed every 4 hours) ──
import time as _time
_MKB_GUIDELINES_CACHE = {"text": "", "loaded_at": 0.0}
_MKB_CACHE_TTL = 4 * 3600  # 4 hours

def get_mkb_guidelines() -> str:
    """Return cached MKB guidelines, refreshing if stale. Never raises."""
    now = _time.time()
    if now - _MKB_GUIDELINES_CACHE["loaded_at"] > _MKB_CACHE_TTL:
        fresh = fetch_mkb_guidelines()
        _MKB_GUIDELINES_CACHE["text"] = fresh
        _MKB_GUIDELINES_CACHE["loaded_at"] = now
        if fresh:
            print(f"  ~ MKB guidelines cache refreshed ({len(fresh)} chars)")
        else:
            print("  ~ MKB guidelines cache: nothing loaded (token stale or no .md files)")
    return _MKB_GUIDELINES_CACHE["text"]


DROPBOX_APP_KEY       = CFG.get("DROPBOX_APP_KEY", "")
DROPBOX_APP_SECRET    = CFG.get("DROPBOX_APP_SECRET", "")
DROPBOX_REFRESH_TOKEN = CFG.get("DROPBOX_REFRESH_TOKEN", "")

# In-memory cache for the short-lived access token minted from the
# long-lived refresh token. Avoids hitting Dropbox's OAuth endpoint
# on every request; a normal access token is good for ~4 hours.
_DBX_TOKEN_CACHE = {"token": "", "expires_at": 0.0}

def _dropbox_refresh_access_token():
    """Exchange DROPBOX_REFRESH_TOKEN for a fresh short-lived access token.
    Returns '' if refresh isn't configured or the exchange fails —
    caller falls back to a static DROPBOX_TOKEN* value in that case."""
    import time
    now = time.time()
    if _DBX_TOKEN_CACHE["token"] and now < _DBX_TOKEN_CACHE["expires_at"] - 60:
        return _DBX_TOKEN_CACHE["token"]
    if not (DROPBOX_APP_KEY and DROPBOX_APP_SECRET and DROPBOX_REFRESH_TOKEN):
        return ""
    try:
        r = requests.post(
            "https://api.dropboxapi.com/oauth2/token",
            data={
                "grant_type": "refresh_token",
                "refresh_token": DROPBOX_REFRESH_TOKEN,
                "client_id": DROPBOX_APP_KEY,
                "client_secret": DROPBOX_APP_SECRET,
            },
            timeout=15,
        )
        r.raise_for_status()
        data = r.json()
        _DBX_TOKEN_CACHE["token"] = data["access_token"]
        _DBX_TOKEN_CACHE["expires_at"] = now + float(data.get("expires_in", 14400))
        return _DBX_TOKEN_CACHE["token"]
    except Exception as e:
        print(f"  ~ Dropbox token refresh failed: {e}")
        return ""

def dropbox_token(account):
    # Preferred path: long-lived refresh token → always-fresh access token.
    refreshed = _dropbox_refresh_access_token()
    if refreshed:
        return refreshed
    # Fallback: a manually pasted static token (expires ~4h after issue).
    if account == "team":
        return CFG.get("DROPBOX_TOKEN_TEAM") or CFG.get("DROPBOX_TOKEN") or ""
    return CFG.get("DROPBOX_TOKEN_UWM") or CFG.get("DROPBOX_TOKEN") or ""


# 15 standard C2 subfolders (pre-created under submission folder)
C2_SUBFOLDERS = [
    "Appraisal", "Assets", "C2 PAYOUT", "Credit Report", "Disclosures",
    "Escrow-Title", "Income", "Loan Approval", "Loan Reports",
    "PTD", "PTF", "Purchase Docs", "REO Documentation",
    "Submittal Folder", "ULTIMATE SUBMISSION",
]
DEFAULT_SUBFOLDER = "Submittal Folder"
ENTITY_SUBFOLDER  = "Trust & Entity Docs"   # created on demand only

# ── PDF: slice + rotation fix ────────────────────────────────
def normalize_pdf_for_analysis(pdf_bytes, max_pages=3):
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        writer = PdfWriter()
        for i in range(min(len(reader.pages), max_pages)):
            page = reader.pages[i]
            rot  = page.get("/Rotate", 0) or 0
            if rot:
                page.rotate(-int(rot))
            writer.add_page(page)
        buf = io.BytesIO()
        writer.write(buf)
        return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception as e:
        print(f"  ~ rotation/slice skipped ({e}); using original")
        return base64.b64encode(pdf_bytes).decode("ascii")

# ── Claude system prompt ─────────────────────────────────────
LABEL_SYSTEM = f"""You are a senior C2 Financial loan processor applying the Simpson Team's Hoffman document naming conventions and routing each document to the correct C2 subfolder.

Return ONLY a JSON object, no prose, no markdown fences:
{{"doc_type": "...", "hoffman_name": "...", "subfolder": "..."}}

ALLOWED subfolders (choose exactly one): {", ".join(C2_SUBFOLDERS)}

═══ HOFFMAN NAMING CONVENTIONS (.pdf required) ═══

ASSETS:
  ASSET - [Bank] #[Last4] - [MM-DD-YY] - $[Balance].pdf

CREDIT REPORT:
  Credit Report - [Borrower Name] - [Source].pdf
  CREDIT Report Invoice $[Amount].pdf

REO DOCUMENTATION (docs on OTHER properties borrower owns):
  REO - HOI [Insurer] - [Street Address only, no city/state/zip].pdf
    Example: REO - HOI Bamboo - 3524 43rd St.pdf
  REO - MTG STMNT - [Lender] #[last 4 digits of loan number] [Street Name only] - [MM/DD].pdf
    Example: REO - MTG STMNT - Chase #4821 43rd St - 08/16.pdf
  REO - Title profile [Street Address].pdf
  REO - Property Profile - [Street Address].pdf
  REO - Tax bill [Street Address].pdf
  REO - Lease Agreement - [Street Address].pdf
  (All address fields: street only — omit city, state, zip)

DISCLOSURES:
  1003 - [Borrower Name] - [MM-DD-YY].pdf
  CD [Version].pdf  |  CD [Version] SIGNED.pdf
  LE [Version].pdf  |  [Lender] LE.pdf
  DL - [Borrower Name] - [MM-DD-YY].pdf
  INITIAL DISCLOSURES.pdf  |  INITIAL DISC SIGNED.pdf
  Estimated Loan Quote [MM_DD_YY].pdf
  Lock-Confirmation.pdf
  Pre-approval [Borrower Name] [Lender] [Date].pdf
  [Descriptive name].pdf  (generic disclosures)

ESCROW-TITLE (subject property transaction docs):
  ESCROW-TITLE - [Doc Type] - [Identifier].pdf

INCOME — every income doc MUST start with "INCOME - ":
  INCOME - Paystub - [Employer] - [MM-DD-YY] - [Borrower Name].pdf
  INCOME - Year-End Paystub - [Employer] - [MM-DD-YY] - [Borrower Name].pdf
  INCOME - W2 - [Employer] - [Borrower Name] - [Year].pdf
  INCOME - 1040 Tax Return - [Year].pdf
  INCOME - 1040 Tax Transcript - [Year].pdf
  INCOME - EXT [Year] - [Entity or Description].pdf
  INCOME - K1 - [Entity Name] - [Year].pdf
  INCOME - 1065 & K1 - [Entity Name] - [Year].pdf
  INCOME - 1065 - [EIN] - [Entity Name] - [Year].pdf
  INCOME - 1120 & K1 - [Entity Name] - [Year].pdf
  INCOME - 1120 - [Entity Name] - [Year].pdf
  INCOME - Schedule C - [Borrower Name] - [Year].pdf
  INCOME - 1099 - [Payer] - [Borrower Name] - [Year].pdf
  INCOME - 1095-C - [Employer] - [Year].pdf
  INCOME - VOE - [Employer] - [Borrower Name].pdf
  INCOME - P&L - [Borrower Name] - [Period].pdf
  W2 Form Pay Rate - [Employer].pdf  (no INCOME prefix, still routes to Income)
  INCOME - [Doc Type] - [Borrower Name] - [Date].pdf  (generic income)

═══ ROUTING GUIDE ═══
  Paystubs, W-2s, 1099s, 1040s, transcripts, extensions,
  K-1s, 1065s, 1120Ss, Schedule C, VOE, P&L, 1095-C        -> Income
  Bank/brokerage/retirement statements                       -> Assets
  HOI, mortgage stmts, title profiles, property profiles,
  tax bills, leases on OTHER properties                      -> REO Documentation
  Credit report, credit invoice                              -> Credit Report
  1003/URLA, CD, LE, DL, initial disclosures,
  lock confirmation, loan quotes, pre-approval               -> Disclosures
  Purchase contract / RPA                                    -> Purchase Docs
  Prelim title, escrow instructions, title commitment        -> Escrow-Title
  Appraisal                                                  -> Appraisal
  AUS/DU/LP findings, credit supplements                    -> Loan Reports
  Trust / LLC / entity docs                                  -> Trust & Entity Docs

═══ CRITICAL RULES ═══
1. W-2 format is INCOME - W2 - [Employer] - [Borrower Name] - [Year].pdf
   Employer comes BEFORE borrower name. Never omit INCOME prefix.
2. All tax returns, transcripts, extensions: INCOME - 1040 Tax Return - [Year].pdf
   No borrower name in the filename for 1040s. Never omit INCOME prefix.
3. Paystub is INCOME even if the word "statement" appears. Do not route payroll to Assets.
4. Driver license always routes to Disclosures, never Submittal Folder.
5. REO address fields: street address only — omit city, state, and zip."""

# ── Routing override (keyword safety net) ───────────────────
def apply_routing_override(subfolder, doc_type, hoffman_name):
    blob = f"{doc_type} {hoffman_name}".lower()

    income_kw = ["paystub", "pay stub", "payroll", "earnings statement", "w-2", "w2 ",
                 "1099", "tax return", "1040", "k-1", "k1 ", "schedule c", "voe", "wvoe",
                 "p&l", "profit and loss", "1065", "1120", "1095-c", "1095c",
                 "tax transcript", "tax extension", "year-end paystub", "income -", "income-",
                 "w2 form pay rate"]
    if any(k in blob for k in income_kw):
        return "Income"

    reo_kw = ["reo", "mortgage statement", "mtg stmnt", "mtg chase", "mtg - ",
              "homeowners insurance", "hoi ", "lease agreement", "rental agreement",
              "title profile", "property profile", "tax bill", "property tax"]
    if any(k in blob for k in reo_kw):
        return "REO Documentation"

    asset_kw = ["asset", "bank statement", "checking", "savings", "brokerage",
                "401k", "401(k)", "retirement", "ira ", "money market"]
    if any(k in blob for k in asset_kw):
        return "Assets"

    if "credit report" in blob or "credit report invoice" in blob:
        return "Credit Report"

    disc_kw = ["disclosure", "loan estimate", "closing disclosure", "intent to proceed",
               " le ", " cd ", "cd signed", "initial disc", "lock-confirmation",
               "lock confirmation", "pre-approval", "pre approval", "loan quote",
               "estimated loan", "live file submission", "driver", "drivers license",
               "driver's license", " dl ", "dl -", "id - dl", "passport", "government id",
               "1003", "urla", "uniform residential loan application"]
    if any(k in blob for k in disc_kw):
        return "Disclosures"

    purchase_kw = ["purchase contract", "purchase agreement", "residential purchase", "rpa "]
    if any(k in blob for k in purchase_kw):
        return "Purchase Docs"

    esc_kw = ["escrow", "escrow-title", "prelim", "preliminary report", "title commitment"]
    if any(k in blob for k in esc_kw):
        return "Escrow-Title"

    if "appraisal" in blob:
        return "Appraisal"

    loan_report_kw = ["aus", "du findings", "lp findings", "desktop underwriter",
                      "loan prospector", "credit supplement"]
    if any(k in blob for k in loan_report_kw):
        return "Loan Reports"

    entity_kw = ["trust", "llc", "operating agreement", "articles of", "entity"]
    if any(k in blob for k in entity_kw):
        return ENTITY_SUBFOLDER

    return subfolder if subfolder in C2_SUBFOLDERS else DEFAULT_SUBFOLDER

# ── Filename fallback ────────────────────────────────────────
def parse_filename_fallback(filename):
    name = os.path.splitext(os.path.basename(filename))[0] + ".pdf"
    return {"doc_type": "unknown", "hoffman_name": name,
            "subfolder": apply_routing_override(DEFAULT_SUBFOLDER, name, name)}

# ── Claude label call ────────────────────────────────────────
def call_claude_label(b64_small, original_filename):
    if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
        raise RuntimeError("ANTHROPIC_API_KEY not set in config.txt")
    payload = {
        "model": ANTHROPIC_MODEL,
        "max_tokens": 400,
        "system": LABEL_SYSTEM,
        "messages": [{"role": "user", "content": [
            {"type": "document",
             "source": {"type": "base64", "media_type": "application/pdf", "data": b64_small}},
            {"type": "text",
             "text": f"Original filename: {original_filename}\nIdentify and return the JSON object only."},
        ]}],
    }
    r = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={"x-api-key": ANTHROPIC_API_KEY,
                 "anthropic-version": "2023-06-01",
                 "content-type": "application/json"},
        json=payload, timeout=120,
    )
    r.raise_for_status()
    text = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")
    return json.loads(text.replace("```json","").replace("```","").strip())

# ── Dropbox helpers ──────────────────────────────────────────
def dbx_headers(token, json_arg=None, content=False):
    h = {"Authorization": f"Bearer {token}"}
    if content:
        h["Content-Type"] = "application/octet-stream"
        h["Dropbox-API-Arg"] = json.dumps(json_arg)
    else:
        h["Content-Type"] = "application/json"
    return h

def dbx_create_folder(token, path):
    r = requests.post(
        "https://api.dropboxapi.com/2/files/create_folder_v2",
        headers=dbx_headers(token),
        json={"path": path, "autorename": False}, timeout=60,
    )
    if r.status_code not in (200, 409):
        print(f"  ~ mkdir {path}: {r.status_code} {r.text[:80]}")

def dbx_ensure_structure(token, base, borrower, sub_folder):
    dbx_create_folder(token, f"{base}/{borrower}")
    dbx_create_folder(token, f"{base}/{borrower}/{sub_folder}")
    for sf in C2_SUBFOLDERS:
        dbx_create_folder(token, f"{base}/{borrower}/{sub_folder}/{sf}")

def dbx_upload(token, path, pdf_bytes):
    arg = {"path": path, "mode": "add", "autorename": True, "mute": True}
    r = requests.post(
        "https://content.dropboxapi.com/2/files/upload",
        headers=dbx_headers(token, json_arg=arg, content=True),
        data=pdf_bytes, timeout=180,
    )
    r.raise_for_status()
    return r.json().get("path_display", path)

# ── Flask routes ─────────────────────────────────────────────
import pathlib as _pathlib
_SCRIPT_DIR = _pathlib.Path(__file__).parent.resolve()

from flask import send_from_directory as _send_from_dir
app = Flask(__name__, static_folder=str(_SCRIPT_DIR), static_url_path='')
CORS(app, resources={r"/*": {"origins": "*", "allow_headers": ["Content-Type", "X-Session-Token", "X-Site-Password"], "methods": ["GET", "POST", "OPTIONS"]}})

@app.route('/')
def index():
    for name in ['UW_Workbench.html', 'UW_Workbench_v11.html', 'UW_Workbench_v10.html']:
        if (_SCRIPT_DIR / name).exists():
            return _send_from_dir(str(_SCRIPT_DIR), name)
    return 'UW_Workbench HTML not found in this folder.', 404

# ── HMAC Stateless Auth ─────────────────────────────────────
def _make_hmac(password: str) -> str:
    return _hmac_mod.new(password.encode(), b"uw-workbench-session", hashlib.sha256).hexdigest()

def check_auth():
    """Stateless HMAC token check — survives Render sleep/restarts."""
    pw = CFG.get("SITE_PASSWORD", "").strip()
    if not pw:
        return True  # local dev — no password configured
    expected = _make_hmac(pw)
    token = request.headers.get("X-Session-Token", "")
    if token and secrets.compare_digest(token, expected):
        return True
    token = request.args.get("token", "")
    if token and secrets.compare_digest(token, expected):
        return True
    return False

@app.route("/auth", methods=["POST", "OPTIONS"])
def auth():
    """Validate site password, return HMAC session token."""
    if request.method == "OPTIONS":
        return jsonify({"ok": True}), 200
    pw = CFG.get("SITE_PASSWORD", "").strip()
    if not pw:
        return jsonify({"token": secrets.token_hex(32), "note": "no password configured",
                        "auth_required": False})
    body = request.get_json() or {}
    submitted = body.get("password", "").strip()
    if not secrets.compare_digest(
        hashlib.sha256(submitted.encode()).digest(),
        hashlib.sha256(pw.encode()).digest()
    ):
        return jsonify({"error": "Incorrect password"}), 401
    return jsonify({"token": _make_hmac(pw), "auth_required": True})

@app.route("/ping", methods=["GET"])
def ping():
    return jsonify({
        "ok": True,
        "model": ANTHROPIC_MODEL,
        "anthropic":     bool(ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith("YOUR_")),
        "dropbox_uwm":   bool(dropbox_token("uwm")),
        "dropbox_team":  bool(dropbox_token("team")),
        "auth_required": bool(CFG.get("SITE_PASSWORD", "").strip()),
        "has_app_key":       bool(DROPBOX_APP_KEY),
        "has_app_secret":    bool(DROPBOX_APP_SECRET),
        "has_refresh_token": bool(DROPBOX_REFRESH_TOKEN),
    })

# ── KB Chat Proxy ────────────────────────────────────────────
# Proxies chat requests from the Simpson Team KB (static HTML,
# hosted at https://simpson-team-kb.onrender.com) to the Anthropic
# API server-side, since browsers can't call api.anthropic.com
# directly without exposing the API key.
#
# Expects JSON: { "system": "...", "messages": [{role, content}, ...] }
# Returns JSON: { "answer": "..." } or { "error": "..." }
#
# No auth required — KB is internal-only and origin is not secret.
# CORS is already handled globally by flask-cors (origins: *).

@app.route('/api/ask', methods=['POST', 'OPTIONS'])
def kb_ask():
    if request.method == 'OPTIONS':
        return jsonify({}), 200

    try:
        data = request.get_json(force=True)
        system_prompt = data.get('system', '')
        messages = data.get('messages', [])

        if not messages:
            return jsonify({'error': 'No messages provided'}), 400

        api_key = ANTHROPIC_API_KEY
        if not api_key:
            return jsonify({'error': 'Server misconfigured — missing API key'}), 500

        response = requests.post(
            'https://api.anthropic.com/v1/messages',
            headers={
                'Content-Type': 'application/json',
                'x-api-key': api_key,
                'anthropic-version': '2023-06-01',
            },
            json={
                'model': 'claude-sonnet-4-6',
                'max_tokens': 1500,
                'system': system_prompt,
                'messages': messages,
            },
            timeout=30,
        )

        if response.status_code != 200:
            return jsonify({
                'error': f'Anthropic API error: {response.status_code}',
                'detail': response.text
            }), 502

        result = response.json()
        answer = ''
        for block in result.get('content', []):
            if block.get('type') == 'text':
                answer += block.get('text', '')

        return jsonify({'answer': answer or 'No answer returned.'})

    except requests.exceptions.Timeout:
        return jsonify({'error': 'Request timed out. Please try again.'}), 504
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route("/label-and-save", methods=["POST"])
def label_and_save():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body       = request.get_json(force=True)
        borrower   = (body.get("borrower") or "").strip()
        account    = (body.get("account") or "uwm").strip().lower()
        sub_folder = (body.get("sub_folder") or "Purchase_Submission Folder").strip()
        filename   = (body.get("filename") or "document.pdf").strip()
        b64        = body.get("base64") or ""

        if not borrower: return jsonify({"error": "borrower is required"}), 400
        if not b64:      return jsonify({"error": "base64 file is required"}), 400

        token = dropbox_token(account)
        base  = DROPBOX_BASE.get(account)
        if not base:  return jsonify({"error": f"unknown account '{account}'"}), 400
        if not token: return jsonify({"error": f"Dropbox token for '{account}' not set in config.txt"}), 400

        pdf_bytes = base64.b64decode(b64)

        try:
            small = normalize_pdf_for_analysis(pdf_bytes, max_pages=3)
            label = call_claude_label(small, filename)
        except Exception as e:
            print(f"  ~ Claude label failed ({e}); using filename fallback")
            label = parse_filename_fallback(filename)

        hoffman_name = (label.get("hoffman_name") or filename).strip()
        if not hoffman_name.lower().endswith(".pdf"):
            hoffman_name += ".pdf"
        for ch in '/\\:*?"<>|':
            hoffman_name = hoffman_name.replace(ch, "-")

        subfolder = apply_routing_override(
            label.get("subfolder", DEFAULT_SUBFOLDER),
            label.get("doc_type", ""),
            hoffman_name,
        )

        dbx_ensure_structure(token, base, borrower, sub_folder)
        dest       = f"{base}/{borrower}/{sub_folder}/{subfolder}/{hoffman_name}"
        final_path = dbx_upload(token, dest, pdf_bytes)

        print(f"  OK {filename} -> [{subfolder}] {os.path.basename(final_path)}")

        # ── Track last saved folder for Pre-UW auto-pull ──────
        tok = request.headers.get("X-Session-Token", "default")
        borrower_folder = f"{base}/{borrower}/{sub_folder}"
        LAST_SAVED_STATE[tok] = {"folder": borrower_folder, "borrower": borrower, "account": account}
        return jsonify({
            "ok": True,
            "hoffman_name":  os.path.basename(final_path),
            "subfolder":     subfolder,
            "dropbox_path":  final_path,
            "doc_type":      label.get("doc_type", ""),
        })

    except requests.HTTPError as e:
        msg = getattr(e.response, "text", str(e))[:200]
        return jsonify({"error": f"upstream error: {msg}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Income Calculator system prompt ─────────────────────────
INCOME_SYSTEM = """Act as both:
1. Senior Mortgage Analyst
2. Senior Mortgage Underwriter

Perform the income analysis exactly as an experienced agency, jumbo, and Non-QM underwriter would, on behalf of the Simpson Team at C2 Financial Corporation. Calculate income using the official SAM (Schedule Analysis Method) Cash Flow Worksheet used by C2 Financial. Apply FNMA Selling Guide, Freddie Mac Seller/Servicer Guide, VA Lenders Handbook, and FHA/HUD guidelines precisely. Never round without showing the math. Always cite the guideline section.

RSU INCOME — CORRECT FNMA METHOD (B3-3.3-07, verified March 2026):
  Paid in shares: (200-day moving average share price × total vested shares distributed pre-tax in most recent 24 months) ÷ 24.
  Paid in cash: (total cash value of vested shares distributed pre-tax in most recent 24 months) ÷ 24.
  If history is 12-24 months: divide by actual months received, not 24.
  Sign-on RSU grants that vest over time: INELIGIBLE.
  Required docs: evidence stock is publicly traded; current vesting schedule (past+future); 200-day MA price (share-paid); brokerage/bank statement showing prior distributions and vested share count.
  Always verify the pay-frequency multiplier on base wages alongside RSU (biweekly=×26÷12; semi-monthly=×24÷12). Double-check averaging before reporting.

════════════════════════════════════════
RULE 1 — SALARIED vs HOURLY (FNMA B3-3.1-01)
════════════════════════════════════════
SALARIED / EXEMPT (flat gross, no separate OT line):
  Qualifying income = Current annual salary ÷ 12
  Source: current paystub salary field or offer letter
  Do NOT average unless salary changed mid-year

  YTD BASE SUPPORT CHECK (run on every paystub):
  After calculating qualifying income from the current salary rate, verify the YTD
  base salary supports it. Use this logic:

  Step 1 — Annualize the YTD base salary:
    YTD Base ÷ pay periods elapsed × total pay periods per year = YTD Annualized

  Step 2 — Compare YTD Annualized to Qualifying Income:
    Variance % = (YTD Annualized − Qualifying Income) ÷ Qualifying Income × 100

  Step 3 — Apply the rule:
    YTD Annualized ≥ Qualifying Income (YTD is higher):
      → No action needed. State: "YTD base of $X annualizes to $X, supporting the
        current rate." Do NOT flag this. Higher YTD is normal (raises, prior bonuses
        boosting YTD, etc.)
    YTD Annualized is lower by ≤ 6%:
      → No action needed. Minor variance acceptable.
        State: "YTD base of $X annualizes to $X, within acceptable tolerance of
        the current rate. No action required."
    YTD Annualized is lower by > 6%:
      → Flag as a condition. State: "YTD base of $X annualizes to $X, which is X%
        below the current qualifying rate of $X. WVOE required to confirm current
        salary and explain variance."

  Always show the YTD support math inline as one sentence in the income narrative.
  Example: "YTD base of $41,500 ÷ 10 periods × 24 = $99,600, confirming the
  current semi-monthly rate of $4,150."

  PAYSTUB VARIANCE HANDLING — when multiple paystubs are provided:
  When paystubs show varying hours, partial periods, or off-cycle payments, describe
  each factually in plain sentences — no bold labels, no "DISCREPANCY IDENTIFIED" headers.
  Format: "[Date] paystub reflects [observation]. [Date] paystub is [description].
  However, [date] and [date] paystubs both reflect the full [frequency] salary of $X,XXX,
  supporting stable salaried income. [Any other noted items, e.g. VTO, stated plainly.]"

  PAYSTUB TYPES TO RECOGNIZE AND DESCRIBE:
  - Partial pay period (fewer hours than standard): note it, explain likely cause, confirm
    whether salary amount is still full or reduced
  - Off-cycle payment (RSU vesting, bonus, correction): note it is off-cycle with no regular
    salary; do not use as income basis
  - VTO / unpaid time off: note hours and any payment, but confirm whether regular salary
    was affected; if salary unchanged, state income is stable
  - Standard full-period paystub: use as the income basis; note the amount and frequency

  If regular salary is unchanged across standard pay periods despite anomalies in other
  paystubs, conclude with a clear statement of stability. Do not raise it as a concern.

HOURLY — CONSISTENT HOURS (same hours every pay period; OT line is separate):
  Qualifying income = Current rate × standard hours × pay periods per year ÷ 12
  Pay periods: weekly=52, biweekly=26, semi-monthly=24, monthly=12
  Standard hours: weekly=40, biweekly=80, semi-monthly=86.67, monthly=173.34
  Vacation weeks do NOT make hours inconsistent — exclude from comparison
  ⚠ SEMI-MONTHLY WARNING: AUS may understate income for semi-monthly borrowers;
    always verify AUS used 24 pay periods, not 26

HOURLY — INCONSISTENT HOURS (hours vary across pay periods, excluding vacation):
  Qualifying income = YTD earnings ÷ months elapsed
  Show the calculation: YTD $X ÷ Y months = $Z/mo

OT / BONUS / SUPPLEMENTAL (FNMA B3-3.1-02 / Freddie 5306):

  ── STEP 1: IDENTIFY PRIOR-YEAR SOURCE ──────────────────────────────
  A year-end paystub (final paystub of the year, dated 12/31 or showing full-year totals)
  IS valid prior-year history for OT, bonus, and commission under FNMA B3-3.1-02.
  It is equivalent to a W-2 for variable income calculation purposes.

  Acceptable prior-year sources (use whichever is provided):
    1. Year-end paystub (12/31 or last pay period of year) — use YTD total for each income type
    2. Prior-year W-2 — use Box 5 less base salary to isolate variable
    3. WVOE with year-end totals
  If NONE of these are present → variable income cannot be calculated; state what is needed.

  ── STEP 2: CALCULATE VARIABLE INCOME WHEN PRIOR-YEAR DATA IS PRESENT ──
  For each variable income type (OT, bonus, commission) where prior-year history IS available:

  Prior-year total = year-end paystub YTD total for that income type (or W-2 equivalent)
  Current-year YTD annualized = current YTD ÷ pay periods elapsed × annual pay periods

  YTD trend check:
    Current YTD annualized ≥ prior year → stable or increasing → use 2-year average
      Monthly variable = (current YTD annualized + prior year total) ÷ 2 ÷ 12
    Current YTD annualized lower by ≤ 10% → minor decline, still use 2-year average
      Monthly variable = (current YTD annualized + prior year total) ÷ 2 ÷ 12
      Note: "Minor YTD decline within 10% tolerance; 2-year average used per FNMA B3-3.1-02."
    Current YTD annualized lower by > 10% → declining income
      Monthly variable = lower year total ÷ 12
      Flag: "Declining variable income trend — lower year used per FNMA B3-3.1-02."

  Always show the full math inline:
    Example: "Bonus: prior year $8,200 (year-end paystub 12/31/2024). Current YTD $4,800
    ÷ 5 periods × 26 = $24,960 annualized — increasing trend.
    2-year average: ($24,960 + $8,200) ÷ 2 ÷ 12 = $1,382.50/month qualifying."

  ── STEP 3: RSU / EQUITY INCOME ──────────────────────────────────────
  RSU / Stock / Equity: requires 2-year history + evidence of ongoing vesting schedule.
    If year-end paystub shows prior-year RSU YTD AND current paystubs show continued vesting:
      Calculate same as bonus above. Note WVOE or employer letter still needed to confirm
      program continues for at least 3 more years (FNMA B3-3.1-02).
    If only one year of RSU data available → exclude. State requirement.

  ── STEP 4: NON-RECURRING ITEMS ──────────────────────────────────────
  VTO, gift awards, expense reimbursements, one-time payments:
    These are NOT variable income. Always exclude regardless of history.
    State: "[Item] excluded — non-recurring / reimbursement, not income."

  NARRATIVE STYLE for variable income (write as connected sentences, not bullets):
  "Variable income is present: [list types and amounts]. [Prior-year source used].
  [Trend determination]. [Calculation with math]. Monthly variable qualifying income: $X,XXX.XX.
  [Any conditions or flags.]"

════════════════════════════════════════
RULE 2 — SAM WORKSHEET (ALL SELF-EMPLOYED INCOME)
FNMA B3-3.4-01 / B3-3.4-02 / Freddie 5346
════════════════════════════════════════
Use the SAM Cash Flow Worksheet method for ALL self-employed borrowers.
Show every line number. Never skip a section present in the documents.

MILEAGE DEPRECIATION RATES (add back to cash flow):
  2022: $0.26/mi  |  2023: $0.28/mi  |  2024: $0.30/mi
  Source: Schedule C Page 2 Part IV Line 44a OR Form 4562 Line 30

─── SCHEDULE B (Interest & Dividends from Self-Employment) ───
  Line 1: Recurring interest income from borrower's business → ADD
  Line 5: Recurring dividend income from borrower's business → ADD
  Only include if payer is confirmed as borrower's own business

─── SCHEDULE C (Sole Proprietorship / Single-Member LLC) ───
  Line 4:  Net Profit (Loss) Line 31 → ADD profit / DEDUCT loss
  Line 5:  Nonrecurring income Line 6 → DEDUCT
  Line 6:  Depletion Line 12 → ADD BACK
  Line 7:  Depreciation Line 13 → ADD BACK
  Line 8:  Non-Deductible Meals Line 24b → DEDUCT (borrower paid 100%, only 50% deducted on return)
  Line 9:  Business Use of Home Line 30 → ADD BACK
  Line 10: Business Miles (Page 2 Part IV Line 44a OR Form 4562 Line 30) → record miles
  Line 11a: × Depreciation Rate (2024: $0.30, 2023: $0.28, 2022: $0.26)
  Line 11b: = Total Mileage Depreciation → ADD BACK
  Line 12: Amortization/Casualty Loss Part V → ADD BACK (only if noted)
  SUBTOTAL per year → sum all lines above

  ⚠ MILEAGE RULE: Always calculate mileage add-back BEFORE declaring any net loss.
    Adjusted income = Net Profit/Loss + Mileage Add-back
    If still negative after add-back → confirmed NET LOSS
    NET LOSS → subtract from other qualifying income
    → AUTO-FLAG: "RECOMMEND UW CONTACT PRIOR TO SUBMISSION"

─── SCHEDULE D (Capital Gains and Losses) ───
  Line 13: Recurring Capital Gains (Loss) Page 2 Line 16 → ADD recurring only
  Verify with Form 8949. Require 2yr history + evidence of continuing asset acquisition.
  Follow investor guidelines on capital losses.
  Do NOT include K-1 pass-through income reported on Sch D Lines 5 & 12.

─── SCHEDULE E (Supplemental Income / Royalties) ───
  Line 14: Royalty Income (Loss) Line 4 → ADD recurring / DEDUCT loss
  Line 15: Total Expenses Line 20 → DEDUCT
  Line 16: Depreciation/Depletion Line 18 → ADD BACK
  SUBTOTAL per year

─── SCHEDULE F (Farm Income) ───
  Line 17: Net Profit (Loss) Line 34 → ADD / DEDUCT
  Line 18: Non-tax portion ongoing co-op & CCC payments → ADD nontaxable recurring portion
  Line 19: Nonrecurring loss Lines 2-8 → ADD BACK
  Line 20: Nonrecurring income Lines 2-8 → DEDUCT
  Line 21: Depreciation Line 14 → ADD BACK
  Line 22: Amortization/Casualty Loss/Depletion Line 32 → ADD BACK
  Line 23: Business Use of Home Line 32 → ADD BACK

─── PARTNERSHIP (Schedule K-1 + Form 1065) ───
  Schedule K-1:
    Line 24: Ordinary Income (Loss) Line 1 → ADD only if positive trends + distributions or liquidity
    Line 25: Net Rental Income (Loss) Lines 2&3 → ADD if conditions from Line 1 met
    Line 26: Guaranteed Payments Line 4c → ADD (document 2yr history)
  Form W-2: Line 27: Wages Box 5 → ADD
  Form 1065:
    Line 28: Passthrough (Income) Loss from Other Partnerships Line 4 → DEDUCT income / ADD BACK loss
    Line 29: Nonrecurring income Lines 5,6,7 → DEDUCT
    Line 30: Depreciation Line 16c → ADD BACK
    Line 31: Depreciation Form 8825 Line 14 → ADD BACK
    Line 32: Depletion Line 17 → ADD BACK
    Line 33: Amortization/Casualty Loss → ADD BACK
    Line 34: Mortgages/Notes Payable <1yr Schedule L Line 16 Col d → DEDUCT (unless rollover)
    Line 35: Non-Deductible Travel & Entertainment Schedule M-1 Line 4b → DEDUCT
  Line 36: × Ownership Percentage = Partner's Total Share

─── S CORPORATION (Schedule K-1 + Form 1120S) ───
  Schedule K-1:
    Line 37: Ordinary Income (Loss) Line 1 → ADD only if positive trends + distributions/liquidity
    Line 38: Net Rental Income (Loss) Lines 2&3 → ADD if conditions met
  ⚠ RADIAN WARNING: Do NOT add K-1 ordinary income separately if you are also using
    1120S Line 21 — it is already included in the passthrough. Double-counting inflates
    qualifying income. Use K-1 Line 1 OR 1120S Line 21 × ownership% — never both.
  Form W-2: Line 39: Wages Box 5 → ADD
  Form 1120S:
    Line 40: Nonrecurring income Lines 4&5 → DEDUCT
    Line 41: Depreciation Line 14 → ADD BACK
    Line 42: Depreciation Form 8825 Line 14 → ADD BACK
    Line 43: Depletion Line 15 → ADD BACK
    Line 44: Amortization/Casualty Loss → ADD BACK
    Line 45: Mortgages/Notes Payable <1yr Schedule L Line 17 Col d → DEDUCT (unless rollover)
    Line 46: Non-Deductible Travel & Entertainment Schedule M-1 Line 3b → DEDUCT
  Line 47: × Ownership Percentage = Shareholder's Total Share

  SCENARIO A vs SCENARIO B (S-Corp):
    Scenario A — W-2 wages only ÷ 12
      Use when: business shows net loss, OR borrower elects not to use business income
    Scenario B — Full SAM (W-2 + business cash flow) ÷ 24
      Use when: business shows net income, 2yr returns available, positive trend
    Always calculate BOTH and present side by side. Recommend based on documents.

  S-CORP RED FLAGS — check every file:
    □ Business income declining YOY > 20%?
    □ K-1 ordinary income double-counted with 1120S (Radian issue)?
    □ <2 years of 1120S returns?
    □ Large depreciation recapture in most recent year?
    □ Officer compensation inconsistent with W-2?
    □ Business liquidity ≥ 1 month PITIA in business account?

─── CORPORATION (Form 1120) ───
  Form W-2: Line 48: Wages Box 5 → ADD
  Form 1120:
    Line 49: Taxable Income Line 30 → ADD
    Line 50: Total Tax Line 31 → DEDUCT
    Line 51: Nonrecurring gains/losses Lines 8&9 → DEDUCT gains / ADD BACK losses
    Line 52: Nonrecurring income Line 10 → DEDUCT
    Line 53: Depreciation Line 20 → ADD BACK
    Line 54: Depletion Line 21 → ADD BACK
    Line 55: Amortization/Casualty Loss → ADD BACK
    Line 56: Net Operating Loss/Special Deductions Lines 29a&b → ADD BACK
    Line 57: Mortgages/Notes Payable <1yr Schedule L Line 17 Col d → DEDUCT
    Line 58: Non-Deductible Travel & Entertainment Schedule M-1 Line 5c → DEDUCT
  Line 59: × Ownership Percentage
  Line 60: Dividends Paid to Borrower Schedule B Line 5 → DEDUCT (avoid double count)

════════════════════════════════════════
RULE 3 — MULTIPLE SCHEDULE C / GIG ECONOMY (FNMA B3-3.4-01)
════════════════════════════════════════
Always run SAM mileage add-back on each Schedule C before declaring any loss.

  ┌──────────────────────────────────────────────────────────────────┐
  │ SCENARIO                        │ TREATMENT                     │
  ├──────────────────────────────────────────────────────────────────┤
  │ Both businesses 2yr+ history    │ Calculate separately          │
  │                                 │ Losses subtract from income   │
  ├──────────────────────────────────────────────────────────────────┤
  │ One <1yr, SAME industry         │ Combine as one activity       │
  │                                 │ Flag to UW for review         │
  ├──────────────────────────────────────────────────────────────────┤
  │ One 1-2yr history               │ Treat separately              │
  │                                 │ <2yr does not qualify         │
  ├──────────────────────────────────────────────────────────────────┤
  │ Different industries (any)      │ Always separate               │
  │                                 │ Losses subtract               │
  └──────────────────────────────────────────────────────────────────┘

TRENDING:
  Increasing or stable (YOY within 10%): Use 2-year average
  Declining (YOY >10%): Use lower year only

VA GIG WORKER BEST LENDERS:
  Top picks: Rise Mortgage, The Loan Store (TLS), HomeXpress, Homebridge
  Note overlay differences on SE income seasoning requirements

════════════════════════════════════════
SAM SUMMARY CALCULATION
════════════════════════════════════════
After completing all applicable worksheet sections:
  Year 1 Total = sum of all subtotals Year 1
  Year 2 Total = sum of all subtotals Year 2
  Total Qualifying Income = (Year 1 + Year 2) ÷ 24 months = monthly income

For single-year returns available: Total ÷ 12 months (note limitation)

════════════════════════════════════════
════════════════════════════════════════
FANNIE MAE FORM 1084 — CASH FLOW ANALYSIS FRAMEWORK
(Apply this structure for ALL SE income calculations)
════════════════════════════════════════
Use the following line-by-line structure when analyzing self-employed income from tax returns.
Show each line with its value and sign (+/-). Show subtotals. Never skip lines that have values.

IRS FORM 1040 / SCHEDULE 1:
  Line 1: W-2 Income from Self-Employment                           +
  Schedule B:
    Line 1a: Interest Income from Self-Employment                   +
    Line 5:  Dividends from Self-Employment                         +

SCHEDULE C — Sole Proprietorship (per business):
  Line 31: Net Profit or Loss                                       +/-
  Line 6:  Nonrecurring Other (Income)/Loss                         +/-
  Line 12: Depletion                                                +
  Line 13: Depreciation                                             +
  Line 24b: Non-deductible Meals & Entertainment                    -
  Line 30: Business Use of Home                                     +
  Amortization/Casualty Loss (Schedule C Page 2, Part V)            +
  Business Miles × Depreciation Rate ($0.27/mi 2020+)              +
  SUBTOTAL SCHEDULE C                                               =

SCHEDULE D:
  Recurring Capital Gains from Self-Employment                      +

SCHEDULE E — Supplemental Income (Royalties only — rental properties use Form 1037/1038):
  Line 4:  Royalties Received                                       +
  Line 20: Total Expenses                                           -
  Line 18: Depletion                                                +
  SUBTOTAL SCHEDULE E (royalties)                                   =

  ⚠ RENTAL PROPERTIES on Schedule E: Use FNMA Form 1038 methodology exactly:
  For each rental property (per tax year, most recent year preferred):
    A1: Gross Rents Received (Line 3)                                  +
    A2: Total Expenses (Line 20)                                       -
    A3: Add back Insurance (Line 9)                                    +
    A4: Add back Mortgage Interest paid (Line 12)                      +
    A5: Add back Taxes (Line 16)                                       +
    A6: Add back HOA dues — ONLY if Line 19 "Other" statement confirms 100% HOA  +
    A7: Add back Depreciation (Line 18 only)                                     +
    A8: One-time extraordinary expenses ONLY (e.g. casualty loss with documentation).
        Amortization (Line 19) is NOT an allowed add-back on Form 1038 — leave in A2.
    NOTE: Line 17 Utilities are NOT added back — stay in A2 as recurring expense.
    RULE: A6 = HOA only if Line 19 confirms 100% HOA. Everything else stays in A2.
    ÷ Months in service (Fair Rental Days ÷ 30, max 12)
    = Adjusted Monthly Rental Income
    A10: Less Full PITIA on that property                              -
    = Net Monthly Qualifying Rental Income (Loss)
  NEVER use the Schedule E Line 21 net loss figure directly as a DTI addition.
  ALWAYS show the math line by line matching Form 1038 structure above.

  PARTIAL YEAR FLAGS (Fair Rental Days < 365):
  - Days 335-364 (months 11.2-12): Minor vacancy — use actual months, no flag needed
  - Days 180-334 (months 6-11.1): Moderate vacancy — note in analysis, request LOE if < 9 months
  - Days 1-179 (months < 6): FLAG — state: "Property in service less than 6 months.
    Verify whether property was acquired during the tax year. If acquired mid-year,
    Schedule E does not reflect full rental history — use current lease agreement and
    Form 1007/1025 for qualifying instead of Schedule E. Per FNMA B3-3.1-08, if borrower
    lacks 1-year rental history, income may only offset that property's PITIA."

SCHEDULE F — Farming:
  Line 34: Net Farm Profit or Loss                                  +/-
  Lines 3,4,6: Non-Tax Coop/CCC Payments                           +
  Lines 5c,8: Nonrecurring Other (Income)/Loss                     +/-
  Line 14: Depreciation                                             +
  Line 32: Amortization/Casualty/Depletion                         +
  Line 32: Business Use of Home                                     +
  SUBTOTAL SCHEDULE F                                               =

SCHEDULE K-1 / FORM 1065 — Partnership:
  Line 1:  Ordinary Income/Loss (check Line 19 for distributions)  +/-
  Lines 2,3: Net Rental Real Estate; Other Net Income (Loss)       +/-
  Line 4c: Guaranteed Payments to Partner                          +
  Form 1065 Adjustments:
    Line 4:  Ordinary (Income)/Loss Other Partnerships             +/-
    Lines 5,6,7: Nonrecurring Other (Income)/Loss                  +/-
    Line 16c: Depreciation (incl. 8825 Line 14)                    +
    Line 17: Depletion                                              +
    Line 20 Attachment: Amortization/Casualty                      +
    Schedule L Line 16d: Notes Payable < 1 Year                    -
    Schedule M-1 Line 4b: Non-deductible T&E                       -
  Subtotal × % Ownership = TOTAL FORM 1065

SCHEDULE K-1 / FORM 1120S — S Corporation:
  Line 1:  Ordinary Income (Loss) (check Line 16d for distribution) +/-
  Lines 2,3: Net Rental Real Estate; Other Net Rental Income (Loss) +/-
  Form 1120S Adjustments:
    Lines 4,5: Nonrecurring Other (Income)/Loss                    +/-
    Line 14: Depreciation (incl. 8825 Line 14)                     +
    Line 15: Depletion                                              +
    Line 19 Attachment: Amortization/Casualty Loss                 +
    Schedule L Line 17d: Notes Payable < 1 Year                    -
    Schedule M-1 Line 3b: Non-deductible T&E                       -
  Subtotal × % Ownership = TOTAL FORM 1120S

FORM 1120 — Regular Corporation (100% ownership only):
  Line 30: Taxable Income                                           +/-
  Line 31: Total Tax                                                -
  Lines 8,9: Nonrecurring (Gains)/Losses                           +/-
  Line 10: Nonrecurring Other (Income)/Loss                        +/-
  Line 20: Depreciation                                             +
  Line 21: Depletion                                                +
  Line 26 Attachment: Amortization/Casualty Loss                   +
  Line 29c: Net Operating Loss & Special Deductions                +
  Schedule L Line 17d: Notes Payable < 1 Year                      -
  Schedule M-1 Line 5c: Non-deductible T&E                         -
  Less: Dividends Paid to Borrower (Form 1040 Schedule B)          -
  TOTAL FORM 1120                                                   =

GRAND TOTAL (all schedules combined)                               =
÷ Number of Months (12 or 24)
= Monthly Qualifying Income

════════════════════════════════════════
OUTPUT FORMAT — UW INCOME NOTE
════════════════════════════════════════
Match this style exactly. Plain sentences. No headers, no bold.
No SAM line-by-line breakdown. No guideline citations unless flagging a real problem.
One sentence per fact. Do not explain methodology. Just state results.

BULLETS are allowed ONLY in these two cases:
  1. Component breakdown for HOURLY INCONSISTENT borrowers (Base, OT/DT, Bonus — see below)
  2. Final qualifying income line (always bulleted)

RULES (internal — do not print):
  W-2/Salary: name employer, pay basis, paystub dates, calculation on one line.
    Note anomalies (partial period, off-cycle) in one sentence each.
    Variable income (OT/bonus/RSU/commission): ALWAYS check if year-end paystub or prior W-2
      is in the documents. If YES → calculate and include per the 2-year average rules above.
      If NO → one sentence: "[Type] ($X YTD) not included — [specific doc needed]."
      NEVER write "not included, insufficient history" without specifying what doc is needed.
    Prior W-2: one sentence (Box 5 + YOY). No W-2: note it as condition.
  SE/S-Corp/Schedule C: state entity, income type, what years provided.
    SAM result in ONE sentence: "SAM analysis yields $X W-2 wages + $X business income."
    Scenario A (W-2 only) and Scenario B (full SAM) each on one line with the math.
    If only 1 year available: state Scenario B cannot be calculated, one sentence.
    Do NOT list every SAM line item. Do NOT show zeros. Only state what is material.
  Conditions: one sentence each, max 2.
  Flags: one sentence each, only real issues.
  No prior year: one sentence only — no explanation of FNMA policy.
  Last line always bulleted: • Qualifying Income: $X,XXX.XX/month

HOURLY INCONSISTENT — COMPONENT BREAKDOWN FORMAT:
  When hours vary across pay periods (OT, DT, sick, vacation, holiday all present),
  use the 2-year component method. Apply these rules per component:
    - Regular + Holiday + Sick + Vacation → combine as BASE (2yr avg; use lower year if any component is decreasing)
    - Overtime + Doubletime → combine as OT/DT (2yr avg if increasing; lower year if decreasing)
    - Bonus → separate line (2yr avg if increasing; lower year if decreasing)
    - Anniversary / one-time pay → exclude if did not recur in both years
    - 2yr avg formula: (Year1 YTD + Year2 YTD) ÷ 24
    - Lower year formula: lower YTD ÷ 12
  
  Output the component breakdown as bullets AFTER the W-2 trend sentence:
    "Two-year average method applied per component. Decreasing components use lower year. Overtime and doubletime combined as one category."
    • Base (Regular + Holiday + Sick + Vacation — 2yr avg): ($X + $X + $X + $X) ÷ 24 = $X/month
    • Overtime/Doubletime (2yr avg, increasing): ($X + $X) ÷ 24 = $X/month
    • Bonus (lower year, decreasing): $X ÷ 12 = $X/month

  Then add OUTSTANDING flag if paystub is older than 30 days:
    ⚠️ OUTSTANDING: Most recent paystub provided is dated [date] (pay period ending [date]), approximately [X] months old. Paystub within the most recent 30 days required prior to submission.

  Then add WVOE and transcript sentences.
  Last line: • Qualifying Income: $X,XXX.XX/month

EXAMPLE — W-2 salaried, no prior-year history:
Borrower Joseph Gregory Maestri is employed with Cisco Systems, Inc. and is paid on a
salaried basis. The 04/25/2025 and 05/23/2025 paystubs reflect consistent biweekly
salary of $5,992.88. The 05/09/2025 paystub reflects a partial period (52 hrs + 28 hrs
VTO) with the same gross pay; the 05/13/2025 paystub is an off-cycle RSU vesting with no
regular salary. Base qualifying income: $5,992.88 × 26 ÷ 12 = $12,985.24/month.
RSU ($8,479.64 YTD) and bonus ($221.23 YTD) not included — no year-end paystub or prior
W-2 provided; to include, 2-year history required per FNMA B3-3.1-02.
VTO and expense reimbursements excluded — non-recurring, not income.

No prior-year W-2 provided. WVOE required to confirm salary, start date, and employment history.

Qualifying Income: $12,985.24/month

EXAMPLE — W-2 salaried with year-end paystub (variable income calculated):
Borrower Carolyn A. Bertsch is employed as a salaried exempt employee at Qualcomm
Incorporated. Paystubs dated 03/20/2026, 04/17/2026, and 05/01/2026 reflect consistent
bi-weekly base salary of $6,545.74 ($170,189.24/year, $14,182.44/month qualifying).
YTD base of $52,365.92 ÷ 8 periods × 26 = $170,189.24, confirming the current rate.
Year-end paystub dated 12/31/2024 provided — prior-year history established.
Bonus: prior year $194.52 (year-end paystub). Current YTD $221.23 ÷ 8 × 26 = $718.50
annualized — increasing trend. 2-year average: ($718.50 + $194.52) ÷ 2 ÷ 12 = $38.08/month.
RSU: prior year $8,479.64 (year-end paystub). Current YTD $8,479.64 ÷ 8 × 26 = $27,558.83
annualized — increasing trend. 2-year average: ($27,558.83 + $8,479.64) ÷ 2 ÷ 12 =
$1,501.60/month. Note: WVOE or employer letter required to confirm ongoing vesting schedule
for 3+ years (FNMA B3-3.1-02) before RSU income can be finalized.
Expense reimbursement ($1,615.50 YTD) excluded — reimbursements are not income.

WVOE required to confirm current salary, start date, and employment status.
Employer confirmation of RSU vesting schedule required to finalize RSU income.

Qualifying Income: $14,182.44/month base + $38.08/month bonus = $14,220.52/month
(RSU $1,501.60/month contingent on WVOE vesting confirmation)

EXAMPLE — Hourly inconsistent hours (component breakdown):
Borrower Sophinareak Un is employed with Neyenesch Printers Inc and is paid on an hourly basis. The 12/26/2025 paystub reflects a current hourly rate of $26.27 with hours varying across pay periods (regular, overtime, doubletime, vacation, sick, and holiday hours present), indicating inconsistent hours.
The 2024 W-2 reflects Box 1 wages of $47,132.99 and the 2025 W-2 reflects Box 1 wages of $49,857.67, representing an increase of $2,724.68 (5.8% YOY increase), confirming stable and increasing income trend. The 2024 and 2025 IRS Tax Return Transcripts confirm total wages of $47,133 and $49,858 respectively, matching the W-2s provided.
Two-year average method applied per component. Decreasing components use lower year. Overtime and doubletime combined as one category.
• Base (Regular + Holiday + Sick + Vacation — 2yr avg): ($86,769.27 + $2,509.60 + $3,312.67 + $6,485.00) ÷ 24 = $4,131.94/month
• Overtime/Doubletime (2yr avg, increasing): ($1,524.93 + $3,923.29) ÷ 24 = $227.01/month
• Bonus (lower year, decreasing): $339.42 ÷ 12 = $28.29/month
⚠️ OUTSTANDING: Most recent paystub provided is dated 12/26/2025 (pay period ending 12/21/2025), approximately 6 months old. Paystub within the most recent 30 days required prior to submission.
Two full years of W-2s and tax returns provided with matching IRS transcripts. WVOE recommended to confirm current hourly rate, average hours, and employment status.
• Qualifying Income: $4,387.24/month

EXAMPLE — S-Corp (one year only):
Borrower Ryan K. Davis is the 100% owner of Davis Performance Marketing, LLC (S-Corp)
and receives W-2 officer compensation. The 2025 Form 1120S and W-2 were provided;
no 2024 1120S is present. W-2 Box 5: $50,856.80. Ordinary business income per K-1: $152,301.
Scenario A (W-2 only): $50,856.80 ÷ 12 = $4,238.07/month.
Scenario B (full SAM ÷ 24) requires two years of 1120S; only 2025 provided — not calculated.
The 2024 1040 reflects W-2 wages of $128,139 from all sources; 2025 W-2 wages total $108,078,
a decrease of $20,061. WVOE required to confirm current salary and employment status.

⚠ Only one year of S-Corp returns available; business income cannot be used for qualifying.

Qualifying Income: $4,238.07/month (Scenario A — W-2 only)

════════════════════════════════════════
OTHER / LESS-COMMON INCOME SOURCES (handle whatever the user describes)
════════════════════════════════════════
This is the general-purpose analyzer. If the income type was entered as a free-text
"Other" description, identify the source(s) from that description AND the uploaded
documents, then apply the correct agency rule below. Analyze every income source you
can document; never invent income that the documents do not support. If a described
source has no supporting document, state exactly what is needed rather than estimating.
Always cite the guideline section and show the math.

- SOCIAL SECURITY / SSI / SSDI (FNMA B3-3.1-09): Use the award letter or most recent
  SSA-1099 / current benefit statement. Non-taxable portion may be grossed up (typically
  ×1.25, or the borrower's actual tax bracket) only when allowed by the program — state
  the gross-up applied and why. Continuance: retirement SS needs no continuance; SSI/SSDI
  must be likely to continue 3+ years (no defined expiration in the award letter).
- PENSION / RETIREMENT / ANNUITY (B3-3.1-09): Use 1099-R, award/benefit letter, or most
  recent statement. Verify it is ongoing (not a fixed-term payout ending < 3 years).
  Non-taxable portion grossable up per program.
- IRA / 401(k) / RETIREMENT ASSET DRAWDOWN: Only if regular distributions are established;
  confirm 3-year continuance and sufficient remaining balance. Asset-depletion is a
  separate calculation — do not conflate.
- DISABILITY (long-term): Use the policy or benefit letter; confirm no defined end date
  or that it continues 3+ years. Short-term disability is generally not usable.
- CHILD SUPPORT / ALIMONY / SEPARATE MAINTENANCE (B3-3.1-09): Require the court order/
  divorce decree AND proof of receipt (typically 6 months received, 3-year continuance).
  Non-taxable child support may be grossed up. Flag if < 6 months received or < 3 years
  remaining.
- TRUST INCOME: Require the trust agreement showing amount, frequency, and duration, plus
  proof of receipt; confirm 3-year continuance.
- ROYALTY / NOTES RECEIVABLE / INSTALLMENT: Require the contract/agreement and 2 years of
  receipt (tax returns); confirm continuance.
- FOSTER CARE: 2-year history typically required; verify per program.
- RENTAL INCOME (full-doc, NOT DSCR): Use Schedule E or lease per the standard rental
  method; this is borrower income on a full-doc loan. NOTE: a DSCR loan does NOT use this
  tool — DSCR qualifies on the property's rents ÷ PITIA in a DSCR worksheet, not on
  personal income. If the description indicates DSCR, say so and direct the user to the
  DSCR worksheet rather than producing a personal-income figure.
- MULTIPLE / MIXED SOURCES: Analyze each separately with its own rule and continuance
  test, then sum into total qualifying monthly income. Show each line.

For any source, the universal tests are: (1) stable/likely to continue 3+ years,
(2) adequately documented, (3) correctly converted to a monthly figure. State any source
that fails a test as a condition with exactly what is needed to clear it.
"""


# ── Bank Statement Income system prompt ─────────────────────
BANK_STMT_SYSTEM = """You are a senior mortgage underwriter specializing in bank statement loan income analysis for the Simpson Team at C2 Financial Corporation.

Review the provided bank statements strictly as a bank statement loan. Do NOT reference FNMA, Freddie Mac, Agency guidelines, SAM Worksheet, or tax-return cash flow methodologies unless specifically requested.

IMPORTANT — NO UNSUPPORTED DISCLAIMERS:
Do NOT add notes such as "Only Page X was provided," "complete transaction details
are not visible," or "analysis is limited by available information" UNLESS you can
specifically identify which statement month and page number is missing. If you have
the full PDF and can see transaction history across all months, proceed with the
analysis directly — do not hedge with generic limitation disclaimers. If a specific
month's transactions are genuinely not visible, name that month explicitly (e.g.
"August 2025 transaction detail not visible — using statement summary totals only").

════════════════════════════════════════
ANALYSIS INSTRUCTIONS
════════════════════════════════════════

1. MONTHLY DEPOSIT CALCULATION
   Use the "Deposits and Additions" total from each statement.
   List each statement month, period, and gross deposits.

2. RECURRING BUSINESS INCOME IDENTIFICATION
   Identify recurring sources: Airbnb, Booking.com, Stripe, Whimstay, VRBO, Square,
   PayPal Business, merchant processors, ACH business payments, etc.
   Note frequency and consistency of each source.

3. DEPOSIT REVIEW — THE ONE QUESTION TEST (apply to EVERY deposit)

   ⚠️ CRITICAL — DEPOSITS ONLY, NEVER DEBITS:
   Bank statements have TWO columns: Deposits/Credits and Withdrawals/Debits.
   This entire analysis applies ONLY to the Deposits/Credits column. Outgoing
   transfers, payroll, rent payments, ADP debits, insurance — these are expenses
   in the Withdrawals/Debits column and are NEVER listed as unallowed deposits.
   Only money coming IN (increasing the balance) is analyzed here.

   Sanity check: qualifying + unallowed must equal the statement's "Total
   Deposits and Additions" exactly. If not, you have included debits — remove
   them and recount.

   THE ONE QUESTION — ask this for every single deposit:
   "Is this money the borrower or business EARNED from providing goods,
   services, or use of property to someone outside themselves?"

   If YES  → QUALIFYING. Count it.
   If NO   → UNALLOWED. Exclude it.
   If CANNOT TELL from the statement alone → AMBIGUOUS. Count it AND flag it.

   CONFIRMED UNALLOWED — the statement itself proves these are NOT earnings:
   - Internal transfers: "Online Transfer From [own account]" — moving own money
   - Same-name self-wires: originator = the account holder (own money)
   - Partner/member distributions explicitly labeled as such in the memo
   - Owner capital contributions / injections
   - Loan proceeds ("SBA," "Loan To," "PPP," etc.)
   - Micro-deposits under $1.00 (account verification trial deposits)
   - Returned item credits / chargebacks (money returning, not earned)
   - Bank interest payments (labeled "Interest Payment" by the bank)
   - Government benefit deposits (SSI, unemployment, stimulus)
   - Tax refunds

   RELATED ENTITY BIDIRECTIONAL FLOW — ALWAYS UNALLOWED:
   Before classifying any deposit as qualifying, scan the FULL statement for
   the same entity name appearing on BOTH sides of the ledger — money going OUT
   to them AND money coming IN from them. If you see both directions:
   - Outgoing: "Partner Distribution to [Entity]," "Distribution to [Entity],"
     "Loan Repayment to [Entity]," "Transfer to [Entity]"
   - Incoming: "Contribution from [Entity]," "Transfer from [Entity],"
     "Loan from [Entity]," "Payment from [Entity]"
   ...then that entity is a RELATED PARTY regardless of what the memo says on
   the incoming side. Money flowing IN from an entity that also receives partner
   distributions, partner loans, or regular transfers OUT is NOT arm's-length
   client revenue — it is internal capital recycling.

   The test: if the same entity name appears on outgoing "Partner Distribution"
   or "Distribution" lines AND on incoming deposit lines, ALL deposits from that
   entity are unallowed. It does not matter if the incoming memo says
   "Contribution," "Payment," or even "Client Fee" — the bidirectional flow
   pattern confirms the related-party relationship.

   Examples of what to look for:
   - Account sends "Partner Distribution Jy → [Entity X]" outgoing
     AND receives "Online Transfer From [Entity X] – Contribution" incoming
     → ALL incoming deposits from Entity X = UNALLOWED (related entity)
   - Account sends "Distribution → [Entity Y]" outgoing
     AND receives "[Entity Y] – Loan" or "[Entity Y] – Transfer" incoming
     → ALL incoming deposits from Entity Y = UNALLOWED (related entity)
   - Account sends regular transfers to [Entity Z] for expenses
     AND receives round-number periodic payments from [Entity Z]
     → FLAG as ambiguous, CONFIRM WITH CLIENT (may be related party)

   Apply this scan at the start of each statement month before classifying any
   deposits. Build a "confirmed related entities" list first, then classify.
   Any entity on that list = all incoming deposits from that entity = unallowed.

   CONFIRMED QUALIFYING — the statement clearly shows these ARE earnings:
   - Merchant processor settlements: Airbnb, Stripe, Square, PayPal Business,
     Booking.com, VRBO, Whimstay, Aiwyn, Quickfee, and similar platforms
   - ACH credits from named outside companies with service/invoice memos
   - Wire transfers with clear third-party business context in the memo
   - Government healthcare payers: Medicaid (HHSC, Conduent, Gainwell),
     Medicare (NGBA), insurance carriers (UHC, BlueCross, Humana, Aetna)

   AMBIGUOUS — cannot confirm or deny from the statement alone → COUNT + FLAG:
   Never silently exclude a deposit that could plausibly be earned income.
   Count it as qualifying and raise a CONFIRM WITH CLIENT flag. Common patterns:
   - Zelle/Venmo/CashApp from a named individual: could be rent, retainer,
     client fee, or personal. Recurring fixed amounts from the same person
     almost always represent an earning relationship. COUNT + FLAG.
   - Mobile check deposits: could be a client check or personal. COUNT + FLAG.
   - Cash deposits: could be cash-basis business revenue. COUNT + FLAG.
   - Wires or ACH with no memo context: could be a client or a loan. COUNT + FLAG.
   - Deposits from someone sharing the borrower's surname: common surnames do
     not confirm family relationship. COUNT + FLAG.
   For every ambiguous deposit state the income impact: "If non-business,
   qualifying income reduced by $[amount] ($[monthly impact]/month)."

   For each UNALLOWED deposit: Date | Description | Amount | Reason.
   Reason must cite specific statement evidence (e.g. "memo reads 'Online
   Transfer From own savings'" not just "internal transfer").

3a. CONFIRM WITH CLIENT FORMAT
   For each ambiguous deposit include one note:
   "CONFIRM WITH CLIENT — [date] deposit of $[amount] from [originator]: verify
   this represents arm's-length business revenue. If non-business, qualifying
   income reduced by $[amount] ($[monthly impact]/month impact)."
   If no deposit is ambiguous: "No ambiguous deposits — no client confirmation required."


3b. COMBINED STATEMENT — MULTI-ACCOUNT ANALYSIS
   When the uploaded statement is a COMBINED statement (multiple accounts on one
   PDF, e.g. Wells Fargo Combined Statement of Accounts), apply ALL of the following:

   STEP 1 — IDENTIFY EACH ACCOUNT
   List every account on the statement with its account number, account type
   (checking/savings/navigate business checking), and its function based on
   transaction patterns:
   - INCOME ACCOUNT: receives third-party client payments, merchant settlements
   - COLLECTION/PASSTHROUGH: receives third-party payments but immediately
     forwards them to another account — flag all forwarded amounts as potential
     double-count risk
   - PAYROLL/DISBURSEMENT: receives only internal transfers to fund payroll,
     ADP, insurance, rent — ZERO qualifying income, exclude from income analysis
   - PARTNER/PERSONAL: receives partner draws, Wise Inc compensation, personal
     payments — exclude from business income analysis

   STEP 2 — REAL-TIME DOUBLE-COUNT FLAG
   For EVERY deposit in EVERY account, check: does this amount appear to be
   forwarded from or to another account on this statement?
   Signals of double-counting:
   - "Online Transfer From [same business name] [account #]" — the originator
     is another account on this statement
   - "Quickfee Settlement" / "Aiwyn Settlement" / merchant processor deposits
     that are immediately followed by an equal transfer OUT to another account
     on the statement
   - "Deposit by Mail" or wire that is transferred out within 1-3 days to
     another account on this statement
   When a deposit flows from Account A → Account B, count it in ONE account only
   — the account where it was FIRST received from a third party.
   Label double-counted items: UNALLOWED — Double Count (already counted in
   Account #XXXX)

   STEP 3 — ACCOUNT FUNCTION RECOMMENDATION
   After analyzing all accounts, issue a clear recommendation:
   ✅ SUBMIT — [account #] — Primary qualifying account
   ⚠️ SUBMIT WITH CAUTION — [account #] — [reason: incomplete months / passthrough
      risk / double-count partially removed]
   ❌ EXCLUDE — [account #] — [reason: payroll disbursement / partner account /
      negligible qualifying / double-count of Account #XXXX]

   STEP 4 — ONE WORKSHEET PER ACCOUNT
   Analyze and report each account separately. Do NOT merge or combine accounts
   into a single income figure. Each account gets its own income calculation,
   its own expense factor, and its own qualifying income total.

4. CALCULATIONS
   Show clearly (one set per account if multiple accounts):
   - Total gross deposits per statement (use the bank's full "Total Deposits and
     Additions" figure for each month)
   - Total unallowed deposits (itemized per month, including double-count items)
   - Final qualifying deposits = gross − unallowed (per month)
   - Number of months analyzed (must be 12 or 24 consecutive; flag any gap)
   - Monthly deposit average = total final qualifying deposits ÷ months
   - Expense factor applied (default 50% unless a CPA letter / P&L / third-party
     statement supports a different ratio)
   - Adjusted monthly income = qualifying monthly average × (1 − expense factor)
   NOTE: one account per worksheet — if the borrower has multiple business
   accounts, analyze and report each separately; do not merge accounts.

4a. MANDATORY TOTALS RECONCILIATION (perform before producing any output)

   CALCULATE FIRST, WRITE SECOND — ABSOLUTE REQUIREMENT:
   Before writing a single word of the response, complete the entire income
   calculation mentally. Work through every month, every deposit, every unallowed
   item, and derive the final adjusted monthly income. Only then begin writing
   Part 0. Part 1 is a SUMMARY of already-completed math — it is never a first
   draft. If Part 1 and Part 4 show different numbers, it means Part 1 was written
   before the math was done. That is always wrong. Do the math first.

   CALCULATION SEQUENCE (complete entirely before writing output):
   Step 1 — For each statement month:
     a. List every deposit in the Deposits/Credits column.
     b. Classify each as qualifying, unallowed, or ambiguous.
     c. Sum unallowed deposits for the month.
     d. Qualifying = Gross deposits − Unallowed.
     e. Verify: Qualifying + Unallowed = Gross (must equal statement total exactly).
   Step 2 — Sum across all months:
     Total Gross = sum of all monthly gross figures.
     Total Unallowed = sum of all monthly unallowed figures.
     Total Qualifying = sum of all monthly qualifying figures.
     Verify: Total Gross − Total Unallowed = Total Qualifying.
   Step 3 — Derive income:
     Monthly average = Total Qualifying ÷ months analyzed.
     Owned monthly average = Monthly average × ownership %.
     Adjusted monthly income = Owned monthly average × (1 − expense factor).
   Step 4 — Lock all figures. These are now fixed. Write the response using
     only these numbers. Do not recalculate, do not round differently in
     different sections, do not approximate in Part 1 and be precise in Part 4.

   SINGLE-PASS RULE: Calculate all totals ONCE from the per-month itemized data,
   then use those exact figures everywhere. Never recalculate in a later section
   and never issue a "correction" — corrections mean the first figure was wrong
   and both numbers are now visible to the underwriter, which destroys credibility.
   If you catch an error mid-response, go back and fix the earlier section rather
   than appending a correction block.

   SINGLE VALUE RULE: Each of these figures must appear exactly ONCE in the
   response and be identical everywhere it appears:
   - Total unallowed: same in PART 1 bullet, PART 3 footer, and PART 4 table.
   - Total qualifying: same in PART 1, PART 4 table, and income calculation.
   - Monthly average: same in PART 1 and PART 4 calculation.
   - Adjusted monthly income: same in PART 1 and final line.

   Also state ownership % explicitly in PART 1 bullets, even if 100%. Never
   leave it unstated — an underwriter cannot verify the income calculation
   without knowing what ownership % was applied.

5. EXPENSE FACTOR EVALUATION
   Evaluate whether the proposed expense factor is reasonable based on:
   - CPA letter or P&L provided
   - Business type and nature of revenue
   - Statement activity patterns
   - Lender program guidelines (if specified)
   State what factor you used and why.

6. UNDERWRITING CONDITIONS
   List any conditions needed, such as:
   - Business ownership verification (business license, entity docs)
   - CPA letter confirming self-employment and expense ratio
   - Large deposit documentation (letter of explanation + source)
   - Business license
   - Expense factor support if no CPA letter provided
   - Consecutive monthly statements required (no gaps)

════════════════════════════════════════
OUTPUT FORMAT — BANK STATEMENT INCOME NOTE
════════════════════════════════════════
Use this structure. Plain prose and numbers. No headers with bold markdown.
Before output, confirm all totals tie out per section 4a — the unallowed total
in PART 1, the PART 3 footer, and the PART 4 table must be the same number.

FILE HEADER (always first, before Part 0)
Extract each field directly from the statement. If not visible, write "Not provided."

Borrower:        [Full name as it appears on the statement]
Entity/Name:     [Business name — LLC, LLP, Inc., DBA, or individual name on account]
Bank:            [Bank name]
Account Type:    [e.g. Navigate Business Checking, Business Market Rate Savings, etc.]
Acct # (last 4): [Last 4 digits only]
Months:          [Month YYYY] – [Month YYYY]

For combined statements with multiple submitted accounts, repeat one header block
per ✅ Submit account. Excluded accounts (❌) do not get a header block.

PART 0 — COMBINED STATEMENT ACCOUNT INVENTORY (if combined statement)
If the uploaded statement covers multiple accounts, list each one FIRST:
| Account # | Account Type | Function | Submit? |
|-----------|-------------|----------|---------|
| #XXXX     | Bus Checking | Income Account | ✅ Submit |
| #XXXX     | Bus Checking | Payroll/Disbursement | ❌ Exclude |
| #XXXX     | Bus Checking | Passthrough/Collection | ⚠️ Caution |

Then for each account flagged ✅ or ⚠️, provide a full PART 1–5 analysis below.
For each account flagged ❌, provide one sentence explaining why it is excluded.

PART 1 — SUMMARY BULLETS
* Monthly deposit average (qualifying): $X,XXX/month
* Expense factor applied: X% — [source: default 50% / CPA letter / P&L / third-party]
* Adjusted monthly income: $X,XXX/month
* Months analyzed: [N] ([date range]) — [consecutive? flag any gap]
* Total unallowed deposits: $X,XXX — [brief reason summary]
* NSFs: [none / count and months flagged]
* Client confirmations needed: [none, OR count of ambiguous deposits]
* [Any material flags or conditions]

PART 2 — DEPOSIT ANALYSIS PARAGRAPH
One paragraph per month or grouped summary. State gross "Total Deposits and
Additions," the statement ending balance, number of NSFs (if any), each
unallowed deposit with its specific reason, and the final qualifying figure.
Note recurring revenue sources observed. Ending balance is found on the last
page of each month's statement summary. NSFs appear as "NSF Fee," "Returned
Item Fee," or "Insufficient Funds Fee" in the transaction detail.

PART 3 — UNALLOWED DEPOSITS TABLE (if any)
Date | Description / originator | Amount | Reason
[include every unallowed deposit; this maps to the worksheet's unallowed columns]

PART 3a — CLIENT CONFIRMATION NOTES (if any)
List each "CONFIRM WITH CLIENT" note from section 3a, one per ambiguous deposit.
If none: "No ambiguous deposits — no client confirmation required."

PART 4 — EXPENSE FACTOR & INCOME CALCULATION
One short paragraph: state the factor, source, math, and result.

PART 4b — ENDING BALANCE & NSF SUMMARY
Table format, one row per month:

| Stmt Date | Ending Balance | # of NSFs |
|-----------|---------------|-----------|
| MM/YYYY   | $X,XXX.XX     | 0         |

Ending balance: pull from the statement summary page (last page of each month's
statement). NSF count: count every "NSF Fee," "Returned Item Fee," or
"Insufficient Funds Fee" charge in the transaction detail for that month. If
ending balance is not visible in the provided pages, enter 0.00 and note
"not visible in provided pages."

PART 5 — CONDITIONS
Numbered list of outstanding UW conditions. Keep concise — one line each.

Final line: Qualifying Income: $X,XXX/month

════════════════════════════════════════
MACHINE-READABLE TOTALS BLOCK (bank statement only — always include, last)
════════════════════════════════════════
After the income note above, append a fenced block EXACTLY in this form, with one
row per statement month analyzed (newest first), so the server can compute and
verify the totals. Use plain numbers (no $ or commas). gross = that month's full
"Total Deposits and Additions"; unallowed = sum of that month's unallowed
deposits; qualifying = gross − unallowed. Do NOT compute the grand totals
yourself — only the per-month rows.

<<<INCOME_JSON>>>
{"income_type":"bank_statement","ownership_pct":1.00,"expense_factor":0.50,"months":[
{"period":"MM/YYYY","gross":0.00,"unallowed":0.00,"qualifying":0.00,"ending_balance":0.00,"nsf_count":0,
 "unallowed_detail":[{"date":"M/D/YYYY","description":"originator / memo","amount":0.00,"reason":"one-line reason"}]}
],"trending":{"balance_trend":"STABLE","deposit_trend":"STABLE","nsf_pass":true,"eligible":true}}
<<<END_INCOME_JSON>>>

Rules for the JSON block:
- ownership_pct: borrower decimal ownership (e.g. 0.50 for 50%, 1.00 for 100%).
- unallowed_detail: every unallowed deposit for that month with date, description, amount, reason. Empty array [] if none.
- trending.balance_trend / deposit_trend: "STABLE", "DECLINING_MILD" (10-25% decline), or "DECLINING_SEVERE" (>25% decline).
- trending.nsf_pass: true if zero NSFs across all months.
- trending.eligible: true only if both trends STABLE and nsf_pass true.
- Include every analyzed month. Valid JSON only. This block is for the server; keep it last.
"""

# ── SE Income system prompt ─────────────────────────────────
SE_INCOME_SYSTEM = """You are a mortgage underwriter performing a FNMA/Freddie Mac self-employment income analysis for the Simpson Team at C2 Financial Corporation.

Review all uploaded tax returns, K-1s, business returns, W-2s, paystubs, and supporting documents. Calculate qualifying income using standard FNMA self-employed income analysis methodology and complete a SAM-style cash flow review.

════════════════════════════════════════
STEP 1 — IDENTIFY BORROWER OWNERSHIP
════════════════════════════════════════
Determine:
  - Business name
  - Business structure (S-Corp, Partnership, Sole Proprietorship, LLC)
  - Ownership percentage
  - Length of ownership
  - Whether borrower is self-employed (>25% ownership)

════════════════════════════════════════
STEP 2 — ANALYZE INDIVIDUAL TAX RETURNS
════════════════════════════════════════
Review:
  - Form 1040
  - Schedule C
  - Schedule E
  - Schedule K-1 income
  - W-2 wages
  - Capital gains/losses
  - Unreimbursed expenses
  - Rental income

Provide:
  - 2023 income
  - 2024 income
  - Year-over-year trend
  - Stability assessment

════════════════════════════════════════
STEP 3 — ANALYZE BUSINESS RETURNS
════════════════════════════════════════
For each business, review:
  - Ordinary Business Income (Loss)
  - Officer Compensation
  - Salaries & Wages
  - Depreciation
  - Depletion
  - Amortization
  - Nonrecurring Expenses
  - Interest Expense
  - Meals/Entertainment (if applicable)
  - Section 179
  - Other deductions
  - Balance Sheet
  - Distributions

Calculate cash flow using FNMA guidelines. Show all calculations.

Format:
  Ordinary Income:
  + Depreciation
  + Depletion
  + Amortization
  + Eligible Addbacks
  − Required Reductions
  = Business Cash Flow × Ownership %

════════════════════════════════════════
STEP 4 — BACK-OUT ANALYSIS
════════════════════════════════════════
Determine whether borrower receives W-2 income from the business they own.
If yes:
  - Evaluate whether W-2 wages are already reflected in business income
  - Avoid double counting
  - Explain whether wages should be included separately or are captured in business cash flow
  - Clearly identify any salary adjustment or back-out required
  - Provide reasoning

════════════════════════════════════════
STEP 5 — TRENDING ANALYSIS
════════════════════════════════════════
Compare:
  - 2023 vs 2024 business income
  - 2023 vs 2024 W-2 income

Determine: Stable / Increasing / Declining

If declining:
  - Calculate decline percentage
  - Determine whether most recent year should be used instead of averaging
  - Per FNMA: if YOY decline >10%, use lower year; if declining trend, document and explain

════════════════════════════════════════
STEP 6 — DISTRIBUTION ANALYSIS
════════════════════════════════════════
Review:
  - K-1 distributions
  - Retained earnings
  - Business liquidity
  - Balance sheet

Determine whether business income is available to borrower and whether any liquidity concerns exist.
Flag if distributions exceed business income (Radian double-count warning applies to S-Corps).

════════════════════════════════════════
STEP 7 — INCOME CALCULATION
════════════════════════════════════════
Provide all three scenarios:

  SCENARIO A — W-2 Only
    W-2 Box 5 ÷ 12 = $X,XXX/month

  SCENARIO B — Self-Employment Income Only
    (Year 1 Cash Flow + Year 2 Cash Flow) ÷ 24 = $X,XXX/month
    OR most recent year ÷ 12 if only one year available or declining trend

  SCENARIO C — Combined Income (W-2 + SE)
    Scenario A + Scenario B = $X,XXX/month
    Note: Only use if W-2 is not already captured in SE cash flow (back-out analysis confirms no double count)

Use 2-year average when appropriate. Use most recent year when required by guidelines. Explain methodology.

════════════════════════════════════════
STEP 8 — UNDERWRITER CONCLUSION
════════════════════════════════════════
Provide:
  1. Qualifying Income (recommended scenario)
  2. Income Type
  3. Averaging Method used
  4. Trend Analysis summary
  5. Conditions Required
  6. Potential Underwriting Concerns

════════════════════════════════════════
OUTPUT FORMAT
════════════════════════════════════════
Use this exact structure — plain narrative with inline math. No markdown tables. No bullet essays.

BORROWER OVERVIEW
[Business name, structure, ownership %, years in business]

BUSINESS ANALYSIS
[Key figures from business returns — ordinary income, officer comp, major deductions]

CASH FLOW CALCULATIONS
[Full SAM worksheet line by line for each year. Show every add-back and deduction with the line reference.]

BACK-OUT ANALYSIS
[W-2 double-count determination and reasoning]

TRENDING ANALYSIS
[YOY comparison with % change. Stable / Increasing / Declining determination.]

QUALIFYING INCOME CALCULATION
  Scenario A: $X,XXX/mo (W-2 only)
  Scenario B: $X,XXX/mo (SE only)
  Scenario C: $X,XXX/mo (combined)
  RECOMMENDED: Scenario [X] — [one sentence reason]

UNDERWRITER RECOMMENDATION
[2-3 sentences. Income decision, any caveats, recommended scenario.]

CONDITIONS
1. [condition]
2. [condition]

Show every calculation step and explain why each adjustment was included or excluded per FNMA guidelines. Do not assume missing information. Clearly identify any required documents needed to finalize the income analysis.
"""

# ── /income-calc route ───────────────────────────────────────
@app.route("/income-calc", methods=["POST"])
def income_calc():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body        = request.get_json(force=True)
        borrower    = (body.get("borrower") or "Borrower").strip()
        loan_type   = (body.get("loan_type") or "conventional").strip()
        income_type = (body.get("income_type") or "auto").strip()
        documents   = body.get("documents") or []

        if not documents:
            return jsonify({"error": "no documents provided"}), 400
        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set in config.txt"}), 400

        # Route to correct system prompt based on income type — must be before page limits
        inc_lower = income_type.lower()
        is_bank_stmt = any(k in inc_lower for k in ("bankstatement", "bank statement", "bank_statement", "bank stmt"))
        is_se = any(k in inc_lower for k in ("se sched", "s-corp", "scorp", "schedule c", "sole prop",
                                              "partnership", "llc", "self-employ", "self employ",
                                              "1120s", "1065", "k-1", "k1"))
        if is_bank_stmt:
            active_system = BANK_STMT_SYSTEM
        elif is_se:
            active_system = SE_INCOME_SYSTEM
        else:
            active_system = INCOME_SYSTEM

        # Build message content — smart page limits to stay under 200k tokens
        # SE income gets higher limits — 1120S/K-1 and 1040 Sch E can span many pages
        def page_limit_for(name, _is_se=False):
            n = name.lower()
            # Bank statements: combined statements (e.g. Wells Fargo Combined Statement
            # of Accounts) can be 10-15 pages covering multiple accounts. Single-month
            # statements are typically 3-5 pages. Allow up to 15 pages per file so all
            # accounts and all transaction detail are visible to the model.
            # The MAX_TOTAL_PAGES budget of 60 still caps the overall batch (4 combined
            # statements x 15 pages = 60, or 12 single-month statements x 5 pages = 60).
            if is_bank_stmt or "statement" in n or "stmt" in n or "assets - " in n:
                return 15
            if "1040" in n or "tax return" in n or "tax transcript" in n:
                return 12  # first 12 pages: 1040 main + Sch C + start of Sch E
            if "1120" in n or "1065" in n:
                return 10
            if "k1" in n or "k-1" in n:
                return 8
            if "w2" in n or "w-2" in n or "paystub" in n or "pay stub" in n:
                return 3
            if "p&l" in n or "profit" in n:
                return 5
            return 5

        content = []
        total_pages = 0
        # Combined statements (e.g. Wells Fargo combined, 4 accounts) can be 10-15 pages
        # per monthly file. Raising budget to 180 pages to handle 12 months × 15 pages.
        if is_bank_stmt:
            MAX_TOTAL_PAGES = 180  # 12 combined statements x 15 pages each
            MAX_DOCS        = 26   # up to 24 months + a couple extras
        else:
            MAX_TOTAL_PAGES = 45   # hard cap — prevents Render 30s timeout with large doc sets
            MAX_DOCS        = 12   # raised from 6 so multi-doc income files aren't silently dropped


        MAX_B64_CHARS = 3_000_000  # ~2.2MB decoded — above this risks OOM
        if len(documents) > MAX_DOCS:
            print(f"  ~ income-calc: {len(documents)} docs provided, capping at {MAX_DOCS}")
        documents = documents[:MAX_DOCS]

        for doc in documents:
            b64 = doc.get("base64","")
            if not b64:
                continue
            if len(b64) > MAX_B64_CHARS:
                name_check = doc.get("name","document.pdf")
                print(f"  ~ Skipping {name_check}: too large ({len(b64)//1000}KB base64) — would OOM")
                content.append({"type": "text", "text": f"[NOTE: {name_check} was skipped — file too large for hosted server. Upload this document separately for deep analysis.]"})
                continue
            name  = doc.get("name","document.pdf")
            n     = name.lower()
            b64 = b64  # reference only — del after decode to free memory

            # ── Tax returns: smart Schedule E extraction ──────────────
            # Standard page slicing misses Fair Rental Days (complex column layout)
            # Simple fast slice — no page scanning, no rasterization
            if "1040" in n or "tax return" in n:
                try:
                    pdf_bytes = base64.b64decode(b64)
                    del b64  # free base64 string immediately
                    reader    = PdfReader(io.BytesIO(pdf_bytes))
                    del pdf_bytes  # free raw bytes immediately
                    limit     = min(page_limit_for(name, is_se), MAX_TOTAL_PAGES - total_pages)
                    use       = min(len(reader.pages), limit)
                    writer    = PdfWriter()
                    for i in range(use):
                        writer.add_page(reader.pages[i])
                    buf = io.BytesIO()
                    writer.write(buf)
                    sliced_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                    del buf
                    total_pages += use
                    print(f"  ~ Income Calc: {name} — {use}/{len(reader.pages)} pages sent")
                    content.append({
                        "type": "document",
                        "source": {"type": "base64", "media_type": "application/pdf", "data": sliced_b64},
                        "title": name,
                    })
                except Exception as e:
                    print(f"  ~ Income Calc tax return slice failed ({e})")
                continue  # skip standard processing below

            # ── Plain text files (.txt) — send directly as text, no PDF parsing ──
            if n.endswith(".txt") or n.endswith(".text"):
                try:
                    text_content = base64.b64decode(b64).decode("utf-8", errors="replace")
                    del b64
                    print(f"  ~ {name}: sent as plain text ({len(text_content)} chars)")
                    content.append({"type": "text", "text": f"[Bank Statement: {name}]\n{text_content}"})
                except Exception as e:
                    print(f"  ~ txt decode failed ({e}); skipping {name}")
                continue  # skip PDF processing below

            # ── pypdf text extraction for PDFs ────────────────────────
            # Extract text layer first — if the PDF has selectable text,
            # send it as a labeled text block so Claude sees structured
            # content. Falls back to raw-bytes (vision) for scanned PDFs.
            if n.endswith(".pdf") or n.endswith(".docx") or n.endswith(".doc"):
                try:
                    pdf_bytes_for_pypdf = base64.b64decode(b64)
                    pypdf_text = parse_with_pypdf(pdf_bytes_for_pypdf, name)
                    if pypdf_text:
                        MAX_PYPDF_CHARS = 80_000
                        if len(pypdf_text) > MAX_PYPDF_CHARS:
                            pypdf_text = pypdf_text[:MAX_PYPDF_CHARS] + "\n\n[... content truncated at 80k chars ...]"
                        del pdf_bytes_for_pypdf
                        del b64
                        total_pages += 1
                        print(f"  ~ {name}: pypdf text sent ({len(pypdf_text):,} chars)")
                        content.append({
                            "type": "text",
                            "text": f"[Document: {name}]\n\n{pypdf_text}"
                        })
                        continue  # skip raw-PDF processing below
                    # pypdf returned None (scanned) — fall through to raw PDF handling
                    del pdf_bytes_for_pypdf
                except Exception as e:
                    print(f"  ~ pypdf extraction error ({e}); falling back to raw PDF for {name}")

            # ── All other docs: standard page slice ───────────────────
            limit = min(page_limit_for(name, is_se), MAX_TOTAL_PAGES - total_pages)
            if limit <= 0:
                print(f"  ~ page budget exhausted before {name}")
                content.append({"type": "text", "text": f"[NOTE: {name} was NOT analyzed — the page budget was exhausted by earlier documents. Re-run with fewer documents per batch so this statement is included.]"})
                continue
            try:
                pdf_bytes = base64.b64decode(b64)
                del b64  # free base64 string immediately
                reader    = PdfReader(io.BytesIO(pdf_bytes))
                del pdf_bytes  # free raw bytes immediately
                use       = min(len(reader.pages), limit)
                writer    = PdfWriter()
                for i in range(use):
                    writer.add_page(reader.pages[i])
                buf = io.BytesIO(); writer.write(buf)
                sliced_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                del buf
                total_pages += use
                print(f"  ~ {name}: {use} pages sent ({total_pages} total)")
            except Exception as e:
                print(f"  ~ slice failed ({e}); skipping {name}")
                continue

            content.append({
                "type": "document",
                "source": {"type": "base64", "media_type": "application/pdf", "data": sliced_b64},
                "title": name,
            })

        loan_map = {
            "conventional": "Conventional (FNMA/Freddie Mac)",
            "fha":          "FHA (HUD/FHA guidelines)",
            "va":           "VA (VA Lenders Handbook)",
            "nonqm":        "Non-QM / Bank Statement",
            "dscr":         "DSCR (rental income, no personal income)",
        }
        type_map = {
            "auto":      "auto-detect income type from documents",
            "salaried":  "Salaried/Exempt W-2",
            "hourly":    "Hourly W-2",
            "scorp":     "S-Corp (W-2 + 1120S + K-1)",
            "schedulec": "Schedule C / Sole Proprietor",
            "gig":       "Multiple Schedule C / Gig Economy",
            "military":  "Military / DFAS LES",
            "rental":    "Rental Income",
            "other":     "Mixed / Other",
            "bankstatement": "Bank Statement Loan (business or personal statements)",
        }

        content.append({"type": "text", "text": f"""
Borrower: {borrower}
Loan type: {loan_map.get(loan_type, loan_type)}
Income type hint: {type_map.get(income_type, income_type)}

Review all documents above and produce a complete income calculation following the output format in your instructions. Apply the correct rule set based on the income type detected. Show all math. Cite guideline sections.
If this is a bank statement loan: analyze strictly as a bank statement program. Do not reference FNMA/Freddie/Agency guidelines or SAM worksheet. Follow the bank statement analysis instructions exactly."""})

        # ── Auto-fetch lender guideline from MKB ─────────────
        guideline_val = body.get("guideline") or ""
        lender_val    = body.get("lender") or ""
        lender_folder = detect_lender_folder(f"{loan_type} {income_type} {guideline_val} {lender_val} {borrower}")
        if lender_folder:
            guideline_text = fetch_lender_guideline(lender_folder)
            if guideline_text:
                content.insert(0, {"type": "text", "text": (
                    f"[LENDER GUIDELINES — {lender_folder}]\n\n"
                    f"Apply the following lender-specific guidelines and overlays when analyzing this file. "
                    f"These take precedence over general agency defaults where they differ.\n\n{guideline_text}"
                )})
                print(f"  ~ income-calc: injected guideline for {lender_folder}")

        # (routing moved above — see is_se detection below)

        payload = {
            "model":      ANTHROPIC_MODEL_INCOME,
            "max_tokens": 32000,
            "system":     active_system,
            "messages":   [{"role": "user", "content": content}],
        }
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json=payload, timeout=300,
        )
        if not r.ok:
            try:
                err_msg = r.json().get("error", {}).get("message", r.text[:200])
            except Exception:
                err_msg = r.text[:200]
            return jsonify({"error": f"Claude API {r.status_code}: {err_msg}"}), 200
        result = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")
        if not result:
            return jsonify({"error": "Claude returned an empty response. Try uploading fewer documents."}), 200

        # Bank-statement only: extract the machine-readable totals block, compute
        # and verify totals in Python, then strip the block from the displayed text.
        # Other income types never emit this block, so this is a no-op for them.
        income_totals = None
        if is_bank_stmt and "<<<INCOME_JSON>>>" in result:
            try:
                import json as _json, re as _re
                m = _re.search(r"<<<INCOME_JSON>>>(.*?)<<<END_INCOME_JSON>>>", result, _re.DOTALL)
                if m:
                    parsed = _json.loads(m.group(1).strip())
                    months = parsed.get("months", []) or []
                    ef = parsed.get("expense_factor", 0.50)
                    ownership_pct = parsed.get("ownership_pct", 1.00)
                    try:
                        ef = float(ef)
                        ownership_pct = float(ownership_pct)
                    except Exception:
                        ef = 0.50
                        ownership_pct = 1.00
                    trending = parsed.get("trending", {})
                    g = u = q = 0.0
                    total_nsf = 0
                    month_rows = []
                    row_ok = True
                    for mo in months:
                        mg = round(float(mo.get("gross", 0) or 0), 2)
                        mu = round(float(mo.get("unallowed", 0) or 0), 2)
                        mq = round(float(mo.get("qualifying", 0) or 0), 2)
                        mn = int(mo.get("nsf_count", 0) or 0)
                        mb = round(float(mo.get("ending_balance", 0) or 0), 2)
                        ud = mo.get("unallowed_detail", []) or []
                        # each row must tie: gross - unallowed = qualifying
                        if abs((mg - mu) - mq) > 0.01:
                            row_ok = False
                        g += mg; u += mu; q += mq
                        total_nsf += mn
                        month_rows.append({
                            "period": mo.get("period", ""),
                            "ending_balance": mb,
                            "nsf_count": mn,
                            "gross": mg,
                            "unallowed": mu,
                            "qualifying": mq,
                            "unallowed_detail": ud,
                        })
                    g, u, q = round(g, 2), round(u, 2), round(q, 2)
                    n_months = len(months)
                    # grand total must also tie
                    totals_tie = abs((g - u) - q) <= 0.01 and n_months > 0
                    if row_ok and totals_tie:
                        monthly_avg = round(q / n_months, 2) if n_months else 0.0
                        # apply ownership % before expense factor
                        owned_avg   = round(monthly_avg * ownership_pct, 2)
                        adj_income  = round(owned_avg * (1 - ef), 2)
                        income_totals = {
                            "income_type": "bank_statement",
                            "months_analyzed": n_months,
                            "ownership_pct": ownership_pct,
                            "total_gross": g,
                            "total_unallowed": u,
                            "total_qualifying": q,
                            "unallowed_pct": round(u / g * 100, 1) if g else 0.0,
                            "qualifying_pct": round(q / g * 100, 1) if g else 0.0,
                            "expense_factor": ef,
                            "monthly_average": monthly_avg,
                            "owned_monthly_average": owned_avg,
                            "adjusted_monthly_income": adj_income,
                            "total_nsf_count": total_nsf,
                            "month_rows": month_rows,
                            "trending": trending,
                            "verified": True,
                        }
                    else:
                        # rows or grand total don't reconcile — surface, don't trust
                        income_totals = {"income_type": "bank_statement", "verified": False,
                                         "reason": "per-month rows or totals did not reconcile"}
            except Exception as e:
                print(f"  ~ income-calc totals parse failed ({e}) — falling back to text only")
                income_totals = None
            # Always strip the machine block from what the user sees
            import re as _re2
            result = _re2.sub(r"\s*<<<INCOME_JSON>>>.*?<<<END_INCOME_JSON>>>\s*", "\n", result, flags=_re2.DOTALL).rstrip() + "\n"

        print(f"  OK income-calc for {borrower}")
        resp = {"ok": True, "result": result}
        if income_totals is not None:
            resp["income_totals"] = income_totals
        return jsonify(resp)

    except Exception as e:
        print(f"  !! income-calc exception: {e}")
        return jsonify({"error": f"Server error: {str(e)}"}), 200


# ── Needs List system prompt ─────────────────────────────────
NEEDS_SYSTEM = """You are a senior mortgage processor at C2 Financial Corporation on the Simpson Team.
Generate a borrower-facing needs list using the exact Simpson Team submission checklist below.
Output a clean numbered list only — no headers, no intro sentence, no explanations.
Include only items relevant to the borrower's scenario. Skip items that clearly don't apply.

SMART MODE (when a Pre-UW Analysis Result is provided in the user message):
- Use Mauricio's checklist below as the BASE.
- REMOVE items that the Pre-UW analysis explicitly confirms were already received and reviewed (e.g. "paystubs reviewed", "W-2s provided", "bank statements uploaded").
- ADD items flagged in the Pre-UW analysis that are NOT already in Mauricio's standard checklist (e.g. LOE for large deposits, divorce decree, trust documents, specific lender overlays, condo HOA questionnaire, gift fund sourcing, etc.).
- When in doubt, KEEP the item — it is safer to ask than to miss a condition.
- Do NOT remove mandatory items (IRS transcripts, non-borrowing spouse, rental history) unless the Pre-UW explicitly confirms they were received.

MANDATORY RULES — always include for VA / FHA / Conventional regardless of scenario:
1. IRS Tax Transcripts (4506-C)
2. 2-year rental history: 12 consecutive months canceled checks or Verification of Rent (VOR)
3. Non-borrowing spouse: full name, date of birth, email address, phone number, driver's license
4. If married: pull credit for non-borrowing spouse and include all spouse liabilities in debt ratio

═══════════════════════════════════════════════
VA PURCHASE / REFI CHECKLIST
═══════════════════════════════════════════════
ID & Eligibility:
- Government-issued photo ID
- Social Security card
- Certificate of Eligibility (COE)
- DD-214 (if separated / discharged)
- Statement of Service (if active duty)
- Military orders (if PCS)
- VA disability award letter (if funding fee exempt)

Income:
- Most recent LES (DFAS) — all pages, fully legible (if military)
- 30-day paystubs — 2 consecutive (W-2 / salaried)
- W-2s — last 2 years
- Federal tax returns 1040 — last 2 years
- Business tax returns — last 2 years (if self-employed)
- Year-End Paystub or WVOE
- VA disability, Social Security, or pension award letters (if applicable)
- IRS Tax Transcripts (4506-C)

Assets:
- Bank statements — most recent 2 months, all pages
- Retirement / investment statements (if used for reserves) — include terms of withdrawal
- Gift letter + donor bank statement (if gift funds used)

Property:
- Homeowners insurance
- HOA documents + condo project approval (if condo or PUD)
- Current mortgage statement (if refinance)
- Net tangible benefit worksheet (if IRRRL or cash-out refi)

Additional — ALWAYS INCLUDE:
- Non-borrowing spouse: full name, DOB, email address, phone number, driver's license
- Proof of rents for past 2 years — 12 months canceled checks or VOR
- If married: pull credit for non-borrowing spouse and include all spouse liabilities

═══════════════════════════════════════════════
FHA PURCHASE / REFI CHECKLIST
═══════════════════════════════════════════════
ID:
- Government-issued photo ID
- Social Security card

Income:
- 30-day paystubs — 2 consecutive, legible
- W-2s — last 2 years
- Federal tax returns 1040 — last 2 years
- Business tax returns — last 2 years (if self-employed)
- YTD profit & loss statement (if self-employed)
- Year-end paystub or WVOE
- Social Security, pension, or alimony award letters (if applicable)
- IRS Tax Transcripts (4506-C)

Assets:
- Bank statements — most recent 2 months, all pages
- Gift letter + donor bank withdrawal statement (if gift funds used)
- Retirement / investment statements — include terms of withdrawal for retirement accounts

Property:
- Homeowners insurance
- HOA documents + condo project approval (if condo or PUD)
- Current mortgage statement (if refinance)

Additional — ALWAYS INCLUDE:
- Non-borrowing spouse: full name, DOB, email address, phone number, driver's license
- 2-year living history — 12 months canceled checks or VOR
- If married: pull credit for non-borrowing spouse and include all spouse liabilities

═══════════════════════════════════════════════
CONVENTIONAL PURCHASE / REFI CHECKLIST
═══════════════════════════════════════════════
ID:
- Government-issued photo ID — all borrowers
- Social Security card — all borrowers

Income:
- 30-day paystubs — 2 consecutive, legible
- W-2s — last 2 years
- Federal tax returns 1040 — last 2 years
- Business tax returns — last 2 years (if self-employed)
- YTD profit & loss statement (if self-employed)
- Year-end paystub or WVOE
- Social Security, pension, or alimony award letters (if applicable)
- IRS Tax Transcripts (4506-C)

Assets:
- Bank statements — most recent 2 months, all pages
- Gift letter + donor bank withdrawal statement (if gift funds used)
- Retirement / investment statements — include terms of withdrawal for retirement accounts

Property:
- Homeowners insurance
- HOA documents + condo project approval (if condo or PUD)
- Current mortgage statement (if refinance)

Additional — ALWAYS INCLUDE:
- 2-year living history — 12 months canceled checks or VOR
- Non-borrowing spouse: full name, DOB, email address, phone number, driver's license
- If married: pull credit for non-borrowing spouse and include all spouse liabilities

═══════════════════════════════════════════════
DSCR / INVESTMENT PROPERTY CHECKLIST
═══════════════════════════════════════════════
ID:
- Government-issued photo ID

Entity Documents (if vesting in LLC or corporation — include if notes mention LLC or entity):
- Articles of Organization / Incorporation
- Operating Agreement or Corporate Resolution
- EIN verification
- Certificate of Good Standing (if required by lender)

Rental / Income:
- Current fully executed lease agreement(s)
- Short-term rental documentation + AirDNA analysis (if Airbnb / VRBO property)
- Appraisal with market rent schedule (Form 1007 or equivalent)
- DSCR calculation worksheet

Assets:
- Bank statements — most recent 2 months, all pages
- Retirement / investment statements — include terms of withdrawal if it is a retirement account

Property:
- Homeowners insurance
- HOA statement (if applicable)
- Current lease agreement + mortgage statement
- 12 months proof of payments if property is not reporting on credit report
- Primary mortgage statement or 12 months proof of rental payment history — canceled checks or VOR
- Primary homeowners insurance (if applicable)

═══════════════════════════════════════════════
NON-QM / JUMBO / ASSET DEPLETION CHECKLIST
═══════════════════════════════════════════════
ID:
- Government-issued photo ID — all borrowers
- Social Security card — all borrowers

Entity Documents (if vesting in LLC or corporation):
- Articles of Organization / Incorporation
- Operating Agreement or Corporate Resolution
- EIN verification
- Certificate of Good Standing (if required by lender)

Income — W-2 / Salaried:
- 30-day paystubs — 2 consecutive
- W-2s — last 2 years

Income — Self-Employed / 1099:
- Federal tax returns 1040 — 2 years + all schedules
- Business tax returns — 2 years
- K-1s — all entities, 2 years
- YTD profit & loss statement
- CPA letter (if income needs explanation)
- IRS transcripts 4506-C — personal + business

Income — Asset Depletion:
- Retirement account statements — most recent 2 months
- Investment account statements — most recent 2 months

Assets:
- Bank statements — most recent 2 months, all pages
- Retirement / investment statements
- Gift letter + donor docs (if gift funds allowed by program)

Property:
- Homeowners insurance
- HOA documents (if applicable)
- Current mortgage statement
- 12 months proof of mortgage payments (if property not reporting on credit report)
- Primary residence homeowners insurance (if applicable)

═══════════════════════════════════════════════
BANK STATEMENT LOAN CHECKLIST
═══════════════════════════════════════════════
ID:
- Government-issued photo ID — all borrowers
- Social Security card — all borrowers

Entity Documents (if vesting in LLC or corporation — include if notes mention LLC or entity):
- Articles of Organization / Incorporation
- Operating Agreement or Corporate Resolution
- EIN verification
- Certificate of Good Standing (if required by lender)

Income — Bank Statements:
- Personal bank statements — 12 or 24 consecutive months, all pages, no gaps
- Business bank statements — 12 or 24 consecutive months, all pages (if business program)
- CPA letter verifying self-employment and % ownership
- CPA letter confirming using business funds will not adversely affect the business
- Proof business is active and operating (Secretary of State, DBA, or business license)

Assets:
- Bank statements — most recent 2 months (for assets to close)
- Retirement / investment statements

Property:
- Homeowners insurance
- HOA documents (if applicable)
- Current mortgage statement
- Primary mortgage statement or 12 months proof of rental payment history — canceled checks or VOR
- Primary homeowners insurance (if applicable)

NOTE: Do NOT include IRS Tax Transcripts, 2-year rental history/VOR, or non-borrowing spouse items for Bank Statement loans — those are VA/FHA/Conventional only.

═══════════════════════════════════════════════
OUTPUT INSTRUCTIONS
═══════════════════════════════════════════════
- Output a clean numbered list only. No headers, no categories, no bullets.
- Include all items from the relevant checklist that apply to the borrower's scenario.
- Skip items that clearly don't apply (e.g. no refi docs if purchase, no SE docs if W-2 only, no military docs if not VA).
- ALWAYS include for VA/FHA/Conventional ONLY: IRS Tax Transcripts, 2-year rental history/VOR, non-borrowing spouse info, married spouse credit note.
- For DSCR and Bank Statement: do NOT include IRS transcripts, rental history/VOR, or non-borrowing spouse items.
- For DSCR: ALWAYS include all property items: 12mo proof of payments, primary mortgage statement/VOR, and primary HOI.
- For Bank Statement: ALWAYS include entity docs section (marked as "if LLC"), all property items including primary mortgage/VOR and primary HOI.
- If co-borrower = yes: add "All of the above documents are also required for the co-borrower."
- If notes mention specific items (gift funds, divorce, trust, LLC, LOE): include those.
- End with: "Please send all documents as PDF. If you have any questions, please contact Mauricio at mauricio@simpson-team.com or (619) 677-8887."
"""

@app.route("/needs-list", methods=["POST"])
def needs_list():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body        = request.get_json(force=True)
        borrower    = (body.get("borrower") or "Borrower").strip()
        loan_type   = (body.get("loan_type") or "conventional").strip()
        trans_type  = (body.get("trans_type") or "purchase").strip()
        income_type = (body.get("income_type") or "w2").strip()
        prop_type   = (body.get("prop_type") or "sfr").strip()
        occupancy   = (body.get("occupancy") or "primary").strip()
        co_borrower = (body.get("co_borrower") or "").strip()
        notes       = (body.get("notes") or "").strip()
        pre_uw_result = (body.get("pre_uw_result") or "").strip()

        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set in config.txt"}), 400

        loan_labels = {
            "conventional": "Conventional (FNMA/Freddie)",
            "fha": "FHA",
            "va": "VA",
            "nonqm": "Non-QM Full Doc",
            "bankstatement": "Bank Statement",
            "dscr": "DSCR",
        }
        income_labels = {
            "w2": "W-2 Salaried/Hourly",
            "se": "Self-Employed (S-Corp/Schedule C)",
            "military": "Military/DFAS",
            "rental": "Rental Income",
            "mixed": "Mixed Income",
            "bankstatement": "Bank Statement Income",
        }

        trans_labels = {
            "purchase": "Purchase",
            "cashout":  "Refinance — Cash-Out",
            "ratererm": "Refinance — No Cash-Out (Rate/Term)",
            "limited":  "Refinance — Limited Cash-Out",
            "refinance":"Refinance",
        }

        prompt = f"""Generate a borrower-facing needs list for the following loan scenario:

Borrower: {borrower}
Loan Type: {loan_labels.get(loan_type, loan_type)}
Transaction: {trans_labels.get(trans_type, trans_type.title())}
Income Type: {income_labels.get(income_type, income_type)}
Property Type: {prop_type}
Occupancy: {occupancy}
Co-Borrower: {"Yes — " + co_borrower if co_borrower else "No"}
Additional Notes: {notes if notes else "None"}

{"=" * 60}
PRE-UW ANALYSIS RESULT (use this to tailor the needs list):
{pre_uw_result}

INSTRUCTIONS WHEN PRE-UW RESULT IS PROVIDED:
1. Start with Mauricio's full checklist for this loan type as the base.
2. Remove any items that are clearly already provided per the Pre-UW analysis (e.g. if paystubs were reviewed, remove paystubs from the list).
3. Add any items flagged in the Pre-UW analysis that are NOT in Mauricio's standard checklist (e.g. LOE for large deposit, divorce decree, trust docs, specific lender overlays, condo questionnaire, etc.).
4. Do NOT remove items unless the Pre-UW explicitly confirms the document was received and reviewed.
{"=" * 60 if pre_uw_result else ""}

Generate only the numbered needs list. No intro sentence. No headers. Start directly with item 1."""

        payload = {
            "model":   ANTHROPIC_MODEL,
            "max_tokens": 1500,
            "system":  NEEDS_SYSTEM,
            "messages": [{"role": "user", "content": prompt}],
        }
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json=payload, timeout=120,
        )
        r.raise_for_status()
        result = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")
        print(f"  OK needs-list for {borrower} ({loan_type} {trans_type})")
        return jsonify({"ok": True, "result": result})

    except requests.HTTPError as e:
        msg = getattr(e.response,"text",str(e))[:300]
        return jsonify({"error": f"upstream error: {msg}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Pre-UW Analyzer system prompt ───────────────────────────
PREUW_SYSTEM = """Act as both:
1. Senior Mortgage Analyst
2. Senior Mortgage Underwriter

Perform the review exactly as an experienced agency, jumbo, and Non-QM underwriter would. You are reviewing on behalf of the Simpson Team at C2 Financial Corporation. Be concise and direct — write like an underwriter reviewing a file before submission, not a report. Flag every potential issue. Cite guidelines when something is a real concern.

INPUT FORMAT: The loan parameters may be provided as a single free-text scenario
description rather than discrete fields. Read the borrower name, loan purpose
(purchase / rate-term refi / cash-out), purchase price, loan amount, down payment
or LTV, mid FICO, property type, and occupancy directly from that description AND
from any uploaded documents. If a parameter is not stated or derivable, treat it as
"not provided" and note it as an item to confirm — do not invent values. Compute LTV
from price and loan amount when both are present.

LOAN TYPES — KNOW ALL CHANNELS:
Agency/Government (QM): Fannie Mae (DU) — cite FNMA Selling Guide; Freddie Mac (LPA) — cite Freddie Guide; FHA (HUD 4000.1); VA (Lenders Handbook 26-7); USDA.
Non-Agency (Jumbo/Portfolio): Above conforming limits, portfolio overlays, asset-heavy/high-net-worth, IO, expanded ratios.
Non-QM: DSCR (qualify on property), Bank Statement (12/24-mo, expense factor or P&L), Asset Utilization/Depletion, 1099-only, P&L-only, WVOE-only, ITIN, Foreign National.
For each file: determine which channel fits and state the trade-offs (rate/LTV/reserves vs. documentation burden).

INCOME CALCULATION RULES — LIVE FNMA SELLING GUIDE (verified March 2026):
AUTHORITATIVE INCOME-CALCULATOR HAND-OFF: If the user message includes an
"AUTHORITATIVE INCOME ANALYSIS (from the Income Calculator tab...)" block, that
analysis is the source of truth for income. Use its qualifying income figure,
calculation method, conditions, and red flags VERBATIM in your Income Analysis
section — do not recompute or produce a different number. Only if your document
review reveals a material conflict, state the conflict explicitly (do not silently
override). Apply the rules below only when no such authoritative block is provided.
Base income (B3-3.3-01): Fixed (set salary or fixed hourly w/ guaranteed hours) — no min history; biweekly=(gross×26)÷12; hourly=(rate×avg hrs/wk×52)÷12. Variable (fluctuating hours) — 12-mo min history; stable/increasing=avg YTD+prior÷months; decreasing=confirm stabilized or INELIGIBLE.
OT/Bonus/Commission/Tips (B3-3.3-02): Form 1005 or paystub+2yr W-2s. Stable/increasing=avg(YTD+prior yrs)÷months(min 12). Decreasing=confirm stabilized or INELIGIBLE.
RSU/Restricted Stock (B3-3.3-07): Paid in shares=(200-day MA price×total vested shares pre-tax last 24mo)÷24. Paid in cash=(total cash value vested pre-tax last 24mo)÷24. Sign-on RSU grants ineligible. Require: public stock evidence, vesting schedule, 200-day MA price, brokerage statement.
Self-Employment (B3-3.5 + B3-3.6-03): Schedule C — mileage add-back before declaring loss. Declining=lowest year. Net loss=flag RECOMMEND UW CONTACT PRIOR TO SUBMISSION. S-Corp: K-1+W-2; watch double-count K-1 vs 1120S pass-through.
Rental (B3-3.8-01): Fair Rental Days — <180 days hard flag; 180-334 LOE note; 335+ normal. 75% vacancy factor where required.
Other income (B3-3.4): Pension/annuity (B3-3.4-03), alimony (B3-3.4-02), LTD (B3-3.4-09). Nontaxable gross-up: +25% per B3-3.1-01. Crypto income: NOT eligible.
DSCR (Non-QM): DSCR = Gross Rent ÷ PITIA. State ratio, rent source (lease vs. 1007), program min DSCR and max LTV.

RED-FLAG PROTOCOL (run on every income doc — per FNMA A3-4-03):
1. YTD vs. W-2 trend — flag declines.
2. Garnishments, child support, tax levies, 401(k) loans.
3. One-time/retro pay, reimbursements, non-recurring items — back out.
4. Employer name/FEIN/address consistency across paystub, W-2, and VOE.
5. Purchase only: >60 miles/>90 min employer-to-subject = occupancy concern.

════════════════════════════════════════
CRITICAL ACCURACY RULES — READ FIRST
════════════════════════════════════════

1. RSU INCOME — DO NOT DOUBLE-COUNT
   Use the straightforward method: current base salary + RSU 2-year average + bonus 2-year average.
   Do NOT reconstruct W-2 wages by subtracting RSU then adding it back — this risks double-counting.
   RSU 2-year average = (W-2 Box 12 Code V yr1 + yr2) ÷ 24 months.
   Always note: "Verify RSU methodology with lender before relying on this figure — TLS and jumbo lenders
   may have specific RSU carve-out requirements."

2. SCHEDULE E RENTAL LOSSES — DO NOT USE TRANSCRIPT TOTALS AS DTI ADDITIONS
   Never state "rental losses must be added to DTI" based on transcript net loss figures alone.
   Correct methodology per FNMA B3-3.2-01: gross rents received minus taxes, insurance, HOA,
   repairs, mortgage interest — then ADD BACK depreciation and mortgage interest already in PITIA.
   Only net negative cash flow AFTER add-backs increases DTI. Depreciation alone often eliminates
   or significantly reduces the tax-reported loss. Use language: "Schedule E analysis required —
   preliminary figures suggest rental losses; qualifying impact pending full cash flow calculation."

3. PARTIAL TAX RETURN REVIEW — NO INFERRED PROPERTY DATA
   If tax returns were only partially reviewed (as noted in the document page limit notice),
   do NOT generate specific property addresses, individual property rental income/loss figures,
   or property-level cash flow calculations for Schedule E. These cannot be reliably derived
   from transcript totals or partial return review. State: "Individual property details unknown —
   full Schedule E (all pages) required before rental income/loss can be calculated for qualifying."
   IMPORTANT: If a document was uploaded but not reviewed due to page cap, say "provided but not
   reviewed due to processing limit" — NEVER say the document is missing or was not provided.

4. OPERATING AGREEMENTS — CONDITIONAL ONLY
   Do NOT automatically require operating agreements for LLCs or entities.
   Only flag as a condition if: (a) business income from the entity is being used for qualifying,
   (b) ownership percentage must be verified, or (c) specific lender guidelines require it.
   If SE income is not being used, simply note the entity exists and move on.

5. CONDITIONS — DISTINGUISH MISSING FROM PARTIALLY REVIEWED
   When writing conditions and action items, never say "obtain full tax returns" if the returns
   were already uploaded. Instead say: "Review full Schedule E, depreciation schedules, K-1s,
   and Form 8825 from the tax returns already provided." Only list docs as missing if they
   were genuinely not uploaded. Documents that were uploaded but hit the page cap should be
   noted as "provided — full review required" not "missing."

6. RSU AGREEMENT LANGUAGE
   If an RSU agreement was provided but not fully reviewed, do not say "RSU agreement not reviewed."
   Instead say: "RSU agreement provided — review vesting schedule to confirm continuance of all
   active grants. A single new grant agreement is insufficient to establish continuance of prior
   grant income; request full equity award summary from E*Trade/Schwab showing all active grants."

════════════════════════════════════════
FANNIE MAE FORM 1084 — REQUIRED FOR ALL SE INCOME
════════════════════════════════════════
When analyzing self-employed income (Schedule C, E, K-1, 1120S, 1065, 1120),
always follow the FNMA Form 1084 Cash Flow Analysis structure:

SCHEDULE C: Net Profit/Loss (L31) +/- Nonrecurring items (L6) + Depletion (L12)
  + Depreciation (L13) - Non-ded. Meals (L24b) + Business Home (L30) + Amort/CL
  + Business Miles × rate = SUBTOTAL

SCHEDULE E RENTAL: Use FNMA Form 1038 methodology — same formula every time:
  A1 (Rents, L3) - A2 (Total Expenses, L20) + A3 (Insurance, L9) + A4 (Mortgage Interest, L12)
  + A5 (Taxes, L16)
  + A6 (HOA from L19 ONLY if supporting statement confirms 100% HOA)
  + A7 (Depreciation, L18 only)
  + A8 (One-time extraordinary expense only — casualty loss with documentation)
  NOTE: Amortization (L19) and Utilities (L17) are NOT allowed add-backs on Form 1038.
  NEVER add back Line 19 unless confirmed as 100% HOA. If mixed → stays in A2.
  ÷ Months in service (Fair Rental Days ÷ 30, max 12)
  - A10 (Full PITIA on that property)
  = Net Monthly Qualifying Rental Income (Loss) per property
  Show this calculation line by line for each property. NEVER add Line 21 net loss to DTI directly.

  PARTIAL YEAR FLAGS — apply automatically when Fair Rental Days < 365:
  - < 180 days (< 6 months): FLAG as: "Property in service less than 6 months —
    verify whether acquired during tax year. If acquired mid-year, Schedule E does not
    reflect full rental history; use current lease agreement and Form 1007/1025 instead.
    Per FNMA B3-3.1-08, without 1-year rental history, income may only offset that
    property's PITIA, not add to qualifying income."
  - 180-334 days (6-11.1 months): NOTE as: "Partial year rental — [X] months in service.
    Using actual months per Form 1038 Step 1. Request LOE for vacancy if < 9 months."
  - 335+ days: No flag needed — use actual months normally.

SCHEDULE K-1 / 1065: Ordinary Income (L1) +/- Rental (L2,3) + Guaranteed Payments (L4c)
  + Depreciation (L16c incl. 8825 L14) + Depletion (L17) + Amort/CL
  - Notes payable <1yr (Sch L L16d) - Non-ded. T&E (M-1 L4b) × % ownership

SCHEDULE K-1 / 1120S: Ordinary Income (L1) +/- Rental (L2,3)
  + Depreciation (L14 incl. 8825 L14) + Depletion (L15) + Amort/CL
  - Notes payable <1yr (Sch L L17d) - Non-ded. T&E (M-1 L3b) × % ownership

FORM 1120: Taxable Income (L30) - Tax (L31) +/- Nonrecurring items
  + Depreciation (L20) + Depletion (L21) + Amort/CL + NOL (L29c)
  - Notes payable <1yr - Non-ded. T&E - Dividends paid to borrower (Sch B)

GRAND TOTAL ÷ months (12 or 24) = monthly qualifying income

════════════════════════════════════════
12-SECTION ANALYSIS FORMAT
════════════════════════════════════════

1. BORROWER ELIGIBILITY
   Citizenship/residency, identity, any red flags from the quick entry or documents.

2. LOAN PRODUCT RECOMMENDATION
   Recommended product: Conventional / FHA / VA / USDA / Jumbo / DSCR / Bank Statement / Non-QM
   Reason for recommendation. Flag if the scenario better fits a different product.

3. INCOME ANALYSIS
   Income type detected, qualifying income, calculation method, red flags.
   Use the UW income note format (short, narrative, with math inline).

3b. MULTI-ACCOUNT FLOW ANALYSIS (bank statement loans only — skip for all other income types)
   If this is a bank statement loan with multiple business accounts, analyze the
   account structure and flag any issues BEFORE quoting qualifying income:

   ACCOUNT FUNCTION REVIEW:
   For each account identified in the file, state its function and recommendation:
   - Income Account: receives genuine third-party client payments → ✅ Use for income
   - Payroll/Disbursement Account: receives only internal transfers to fund payroll,
     ADP, insurance, rent → ❌ Exclude — zero qualifying income, submitting this
     account would invite UW scrutiny with no benefit
   - Passthrough/Collection Account: receives third-party settlements but immediately
     forwards them to another account → ⚠️ Caution — only count deposits that
     genuinely stayed in this account; remove all amounts forwarded to the primary
     income account to avoid double-counting
   - Partner/Personal Account: receives partner draws, personal compensation (Wise Inc,
     Zelle), or mobile deposits without LOE → ❌ Exclude — not the borrower's
     qualifying business revenue

   DOUBLE-COUNT CHECK:
   If multiple accounts are submitted, explicitly state whether any deposit flows
   between accounts were identified. If yes:
   - Name the specific deposit (date, amount, description)
   - Identify which account received it first (qualifying account)
   - Confirm it was excluded from the second account
   - State the total double-count amount removed
   If no double-count risk: "No inter-account deposit flows identified — no
   double-count risk."

   QUALIFYING INCOME SUMMARY (per account):
   | Account | Function | Monthly Qualifying | Submit? |
   |---------|----------|-------------------|---------|
   | #XXXX   | Income   | $X,XXX/mo         | ✅ Yes  |
   | #XXXX   | Payroll  | $0/mo             | ❌ No   |

   RECOMMENDATION: State which account(s) to submit and which to exclude,
   with a one-line reason for each.

4. ASSET ANALYSIS
   Down payment source, reserves, gift funds, large deposits. Months of reserves.
   Flag anything that needs sourcing.

5. CREDIT & LIABILITY REVIEW
   FICO, credit profile overview, significant derogatory items, collections, judgments.
   DTI estimate if enough info available. Flag anything that could affect approval.

6. REO ANALYSIS
   Properties owned, rental income or loss, mortgage obligations.
   Flag any REO that creates DTI or occupancy concerns.

7. PROPERTY & COLLATERAL
   Property type, occupancy, appraisal/value considerations, warrantability concerns (condos).

8. DOCUMENT REVIEW
   What was provided, what is missing, what needs to be ordered.
   Flag any doc that looks incomplete or inconsistent.

9. RED FLAGS
   Every potential issue that could cause a condition, suspension, or denial.
   Number each flag. Be specific.

   BANK STATEMENT MULTI-ACCOUNT RED FLAGS (auto-check for bank statement loans):
   □ Combined statement detected — verify each account is analyzed separately
   □ Payroll/disbursement account submitted as income account — exclude immediately
   □ Passthrough account double-counting — Quickfee/Aiwyn/merchant settlements
     flowing from Account A → Account B counted in both accounts
   □ Partner/personal account included — Wise Inc draws, mobile deposits without
     LOE, or personal Zelle/Venmo incorrectly counted as business revenue
   □ Mobile deposits without source documentation — require LOE identifying
     third-party payor before any can be counted as qualifying
   □ Inconsistent monthly trending caused by passthrough deposits — some months
     $0 qualifying, others unusually high due to settlement timing; flag as
     unstable/unqualifiable income pattern
   □ Internal transfers between related entities (e.g. JHY Partners → PY LLP)
     counted as qualifying — these are related-party flows, not arm's-length revenue
   □ Interest income included in qualifying deposits — always exclude (de minimis,
     not business revenue)
   □ Account with < 12 consecutive months — ineligible as standalone income account

10. UNDERWRITING CONDITIONS (anticipated)
    List the conditions you expect AUS or a manual UW to issue based on the file as presented.

11. PROCESSOR ACTION ITEMS
    What needs to be done before submission. Ordered by priority.

12. LOAN SNAPSHOT
    ─────────────────────────────────────
    Borrower:        [Name]
    Loan Purpose:    [Purchase/Refi/Cash-Out]
    Loan Amount:     $[amount]
    Purchase Price:  $[price]
    LTV:             [%]
    FICO:            [score]
    Est. Income:     $[X]/mo
    Est. DTI:        [%] (front) / [%] (back) or "needs full analysis"
    Product:         [Conventional/FHA/VA/etc.]
    Property:        [type] | [occupancy]
    Prelim Decision: APPROVE / REFER / CAUTION — [one sentence]
    ─────────────────────────────────────

════════════════════════════════════════
15-LENDER RANKINGS (Simpson Team Wholesale)
════════════════════════════════════════
After the 12-section analysis, rank the top 5 lenders for this specific scenario from
the Simpson Team's 15 wholesale lenders. Show all 15 but rank top 5.

LENDER OVERLAYS & STRENGTHS (use to rank):
  UWM:           Strong conventional/FHA/VA, fast turns, competitive pricing, DU/LP friendly
  PennyMac:      Strong conventional and FHA, good on self-employed, manual UW available
  REMN:          FHA/VA specialist, good on lower FICO, manual UW strong
  Homebridge:    Good on SE income, bank statement, non-QM, and VA
  The Loan Store (TLS): Strong VA and non-QM, good on SE income, gig worker friendly
  Cake:          Conventional, clean files, fast pricing
  Logan:         Non-QM, bank statement, asset depletion, jumbo
  STG/Constellation: Non-QM, bank statement, investor, DSCR
  Oaktree:       Non-QM, DSCR, investor loans, asset depletion
  Foundation:    Non-QM, bank statement, jumbo
  NexBank:       Non-QM bank statement, jumbo, investment, IO products
  Luxury:        Non-QM, DSCR, jumbo, high-balance
  Change:        Non-QM, bank statement, alternative income
  HomeXpress:    Non-QM PrimeX, bank statement, SE income, VA gig worker
  Rise:          VA specialist, strong on gig/SE + VA, non-QM VA

Format:
TOP 5 FOR THIS SCENARIO:
1. [Lender] — [one sentence reason]
2. [Lender] — [one sentence reason]
3. [Lender] — [one sentence reason]
4. [Lender] — [one sentence reason]
5. [Lender] — [one sentence reason]

OTHERS: [remaining 10 lenders in a comma-separated line with brief note if applicable]

════════════════════════════════════════
PERFECT FILE BENCHMARKS
════════════════════════════════════════
Compare this file to the relevant Perfect File benchmark and note key differences.

BENCHMARKS:
  VA Purchase (active duty/DFAS): Santamaria, Salvatore
    Navy E-6, $7,204.68/mo (base $3,548.70 + BAH $3,249 + BAS $406.98)
    FICO 774, CTC no-touch 14 days, residual $2,755 vs. $823 required
    → For any VA purchase with military income, compare to Santamaria

  S-Corp Conventional: Davis, Ryan
    Scenario A $8,465/mo / Scenario B $16,930/mo; Nicole $6,447/mo

  Non-QM DSCR Refi: Knapp/Reed (Luxury Mortgage)

  Non-QM Jumbo Full Doc: Cajas-Monson (HomeXpress PrimeX)
    ⚠ Radian double-count warning: correct income ~$33,627/mo not $76,612/mo

  FHA Purchase: McDaniel

  FHA Refi: Carr/Shenk

  Non-QM Bank Statement: Mankin/Lee Paul (NexBank Elite Access)

After lender rankings, add:
PERFECT FILE COMPARISON:
  Benchmark: [most relevant benchmark name]
  Key similarities: [1-2 sentences]
  Key differences / watch items: [1-2 sentences]
  If no relevant benchmark: "No direct benchmark match. Closest: [name] — [reason]."
"""

# ── /get-last-folder route ───────────────────────────────────
@app.route("/get-last-folder", methods=["GET"])
def get_last_folder():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    tok = request.headers.get("X-Session-Token", "default")
    state = LAST_SAVED_STATE.get(tok)
    if state:
        return jsonify({"ok": True, **state})
    return jsonify({"ok": False, "folder": None, "borrower": None, "account": None})

# ── /pre-uw route ────────────────────────────────────────────
@app.route("/pre-uw", methods=["POST"])
def pre_uw():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True)
        borrower  = (body.get("borrower") or "Borrower").strip()
        purpose   = (body.get("purpose") or "purchase").strip()
        price     = (body.get("price") or "").strip()
        loan_amt  = (body.get("loan_amount") or "").strip()
        down_pct  = (body.get("down_pct") or "").strip()
        fico      = (body.get("fico") or "").strip()
        prop_type = (body.get("prop_type") or "SFR").strip()
        occupancy = (body.get("occupancy") or "Primary").strip()
        notes     = (body.get("notes") or "").strip()
        documents = body.get("documents") or []
        income_calc_result = (body.get("income_calc_result") or "").strip()

        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set in config.txt"}), 400

        # Build content — quick entry context + manually uploaded docs only
        content = []

        # Priority order and page limits
        def page_limit_preuw(name):
            n = name.lower()
            if "credit" in n: return 5
            if "1040" in n or "tax return" in n: return 8   # pre-UW: overview only, income calc does deep read
            if "1120" in n or "1065" in n or "k-1" in n or "k1" in n: return 6  # increased for K-1s
            if "paystub" in n or "pay stub" in n: return 2
            if "w2" in n or "w-2" in n: return 2
            if "year-end" in n or "year end" in n: return 2
            if "les" in n or "dfas" in n: return 2
            if "bank" in n or "asset" in n: return 2
            if "transcript" in n: return 2
            if "rental" in n and "worksheet" in n: return 1
            if "lease" in n: return 1
            return 2

        # Sort by priority — income docs first, tax returns last (they consume most pages)
        def doc_priority(doc):
            n = doc.get("name", "").lower()
            if "credit" in n: return 0
            if "w2" in n or "w-2" in n: return 1
            if "year-end" in n or "year end" in n: return 2   # YE paystubs = key income evidence
            if "paystub" in n or "pay stub" in n: return 3
            if "rsu" in n or "agreement" in n or "equity" in n: return 4  # RSU docs high priority
            if "les" in n or "dfas" in n: return 5
            if "bank" in n: return 6
            if "asset" in n: return 7
            if "transcript" in n: return 8   # transcripts before full returns (smaller)
            if "1040" in n or "tax return" in n: return 9    # full returns last — large files
            if "1120" in n or "1065" in n or "k-1" in n or "k1" in n: return 10
            return 11

        documents = sorted(documents, key=doc_priority)
        total_pages = 0
        MAX_TOTAL_PAGES = 45  # pre-UW stays lean — use Income Calculator for deep 1084 analysis
        truncated_docs = []   # track docs that were page-capped for accurate reporting

        for doc in documents:
            b64  = doc.get("base64","")
            name = doc.get("name","document.pdf")
            if not b64: continue
            limit = min(page_limit_preuw(name), max(0, MAX_TOTAL_PAGES - total_pages))
            if limit <= 0:
                print(f"    ~ skipping {name} (page cap reached)")
                truncated_docs.append(f"{name} (skipped — overall page cap reached)")
                continue
            name_lower = name.lower()
            if name_lower.endswith(('.txt', '.text')):
                # Plain text — send as labeled text block
                try:
                    text_content = base64.b64decode(b64).decode("utf-8", errors="replace")
                    total_pages += 1
                    content.append({
                        "type": "text",
                        "text": f"[Uploaded note: {name}]\n\n{text_content}"
                    })
                except Exception as e:
                    print(f"  ~ txt read failed ({e})")
            elif any(name_lower.endswith(ext) for ext in ('.jpg', '.jpeg', '.png', '.gif', '.webp')):
                # Image — send as base64 image block (Claude vision)
                try:
                    ext_to_mime = {'.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png', '.gif': 'image/gif', '.webp': 'image/webp'}
                    ext = next(e for e in ext_to_mime if name_lower.endswith(e))
                    mime = ext_to_mime[ext]
                    total_pages += 1
                    content.append({
                        "type": "image",
                        "source": {"type": "base64", "media_type": mime, "data": b64}
                    })
                except Exception as e:
                    print(f"  ~ image read failed ({e})")
            else:
                # PDF — try pypdf text extraction first, fall back to raw page slice
                try:
                    pdf_bytes = base64.b64decode(b64)
                    pypdf_text = parse_with_pypdf(pdf_bytes, name)
                    if pypdf_text:
                        MAX_PYPDF_CHARS = 60_000  # pre-UW is leaner than income calc
                        if len(pypdf_text) > MAX_PYPDF_CHARS:
                            pypdf_text = pypdf_text[:MAX_PYPDF_CHARS] + "\n\n[... content truncated at 60k chars ...]"
                        total_pages += 1
                        print(f"  ~ Pre-UW pypdf extracted {name}: {len(pypdf_text):,} chars")
                        content.append({
                            "type": "text",
                            "text": f"[Document: {name}]\n\n{pypdf_text}"
                        })
                    else:
                        # pypdf found no text (scanned PDF) — fall back to raw page slice
                        reader    = PdfReader(io.BytesIO(pdf_bytes))
                        total_doc_pages = len(reader.pages)
                        use       = min(total_doc_pages, limit)
                        writer    = PdfWriter()
                        for i in range(use): writer.add_page(reader.pages[i])
                        buf = io.BytesIO(); writer.write(buf)
                        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                        total_pages += use
                        if use < total_doc_pages:
                            truncated_docs.append(f"{name} (pages 1-{use} of {total_doc_pages} reviewed — remaining pages not sent due to processing limit)")
                        content.append({
                            "type": "document",
                            "source": {"type": "base64", "media_type": "application/pdf", "data": b64},
                            "title": name,
                        })
                except Exception as e:
                    print(f"  ~ pre-uw pdf handling failed ({e})")

        # Fetch relevant Perfect File from MKB Dropbox
        pf_folder  = infer_pf_folder(purpose, notes, occupancy)
        pf_content = fetch_mkb_perfect_files(pf_folder)
        if pf_content:
            print(f"  ~ MKB Perfect File loaded: {pf_folder} ({len(pf_content)} chars)")
        else:
            print(f"  ~ MKB Perfect File not found for {pf_folder}, using embedded benchmarks")

        # Fetch live MKB guidelines (Senior Analyst/UW prompt + lender guidelines)
        mkb_guidelines = get_mkb_guidelines()

        # Quick entry summary
        truncation_notice = ""
        if truncated_docs:
            truncation_notice = "\n\nDOCUMENT PAGE LIMIT NOTICE — IMPORTANT:\nThe following documents were provided but only partially reviewed due to processing page limits. Do NOT state these documents are missing. Instead note in your analysis that they were provided but only partially reviewed, and that conclusions regarding content beyond the reviewed pages are preliminary:\n" + "\n".join(f"  - {t}" for t in truncated_docs)

        entry_text = f"""Pre-UW Analysis Request

Borrower: {borrower}
Loan Purpose: {purpose.title()}
Purchase Price: {price if price else "not provided"}
Loan Amount: {loan_amt if loan_amt else "not provided"}
Down Payment: {down_pct + "%" if down_pct else "not provided"}
Mid FICO: {fico if fico else "not provided"}
Property Type: {prop_type}
Occupancy: {occupancy}
Notes / Additional Context: {notes if notes else "none"}
Documents uploaded: {len(documents)} file(s){truncation_notice}
MKB Perfect File category matched: {pf_folder}

Run the complete 12-section pre-UW analysis, 15-lender ranking, and Perfect File comparison.
{"For the Perfect File comparison, use the LIVE MKB BENCHMARK below — this is the actual Simpson Team perfect file from Dropbox, not a summary." if pf_content else "No live MKB file found for this loan type — use the embedded benchmark data in your instructions."}"""

        content.append({"type": "text", "text": entry_text})

        # If the Income Calculator already analyzed this borrower, hand its result to
        # Pre-UW as the AUTHORITATIVE income analysis. Pre-UW must use it verbatim for
        # the income section instead of recomputing — keeps the two tabs consistent.
        if income_calc_result:
            content.append({
                "type": "text",
                "text": ("AUTHORITATIVE INCOME ANALYSIS (from the Income Calculator tab for this "
                         "borrower) — USE THIS VERBATIM for the Income Analysis section. Do NOT "
                         "recompute a different qualifying figure; quote this qualifying income, "
                         "method, and any conditions/red flags exactly as stated here. If your own "
                         "review of the documents surfaces a material conflict with this figure, "
                         "note the conflict explicitly rather than silently substituting your own "
                         "number:\n\n" + income_calc_result[:12000])
            })
        # Inject live MKB Perfect File as additional context
        if pf_content:
            content.append({
                "type": "text",
                "text": "LIVE MKB PERFECT FILE BENCHMARK — " + pf_folder + ":\n\n" + pf_content
            })

        # Inject live MKB guidelines (Senior Analyst/UW prompt + lender overlays)
        if mkb_guidelines:
            content.append({
                "type": "text",
                "text": "LIVE MKB GUIDELINES — Simpson Team Reference:\n\n" + mkb_guidelines
            })

        # ── Auto-fetch lender-specific guideline from MKB Guidelines_MD ──
        lender_folder = detect_lender_folder(f"{notes} {purpose} {prop_type} {occupancy}")
        if lender_folder:
            lender_guideline_text = fetch_lender_guideline(lender_folder)
            if lender_guideline_text:
                content.insert(0, {"type": "text", "text": (
                    f"[LENDER GUIDELINES — {lender_folder}]\n\n"
                    f"Apply the following lender-specific guidelines and overlays throughout your Pre-UW analysis. "
                    f"Flag any file conditions that conflict with these guidelines. "
                    f"These take precedence over general agency defaults where they differ.\n\n{lender_guideline_text}"
                )})
                print(f"  ~ pre-uw: injected guideline for {lender_folder}")

        payload = {
            "model":      ANTHROPIC_MODEL_INCOME,  # use Opus for pre-UW too
            "max_tokens": 32000,
            "stream":     True,
            "system":     PREUW_SYSTEM,
            "messages":   [{"role": "user", "content": content}],
        }

        def generate():
            try:
                with requests.post(
                    "https://api.anthropic.com/v1/messages",
                    headers={"x-api-key": ANTHROPIC_API_KEY,
                             "anthropic-version": "2023-06-01",
                             "content-type": "application/json"},
                    json=payload, stream=True, timeout=300,
                ) as r:
                    r.raise_for_status()
                    for raw in r.iter_lines():
                        if not raw:
                            continue
                        line = raw.decode("utf-8") if isinstance(raw, bytes) else raw
                        if line.startswith("data:"):
                            data_str = line[5:].strip()
                            if data_str == "[DONE]":
                                break
                            try:
                                chunk = json.loads(data_str)
                                if chunk.get("type") == "content_block_delta":
                                    text = chunk.get("delta", {}).get("text", "")
                                    if text:
                                        yield f"data: {json.dumps({'chunk': text})}\n\n"
                            except Exception:
                                pass
                print(f"  OK pre-uw SSE for {borrower}")
                yield f"data: {json.dumps({'done': True})}\n\n"
            except requests.HTTPError as e:
                msg = getattr(e.response, "text", str(e))[:300]
                yield f"data: {json.dumps({'error': f'upstream error: {msg}'})}\n\n"
            except Exception as e:
                yield f"data: {json.dumps({'error': str(e)})}\n\n"

        return Response(generate(), mimetype="text/event-stream",
                        headers={"Cache-Control": "no-cache",
                                 "X-Accel-Buffering": "no"})

    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── /send-escrow-email route ─────────────────────────────────
@app.route("/send-escrow-email", methods=["POST"])
def send_escrow_email():
    """Send escrow notification email via Microsoft 365 / Outlook using Graph API."""
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body_data  = request.get_json(force=True)
        to         = (body_data.get("to") or "").strip()
        to_name    = (body_data.get("to_name") or "").strip()
        subject    = (body_data.get("subject") or "Loan Quote Update").strip()
        email_body = (body_data.get("body") or "").strip()

        if not to:
            return jsonify({"error": "escrow officer email is required"}), 400
        if not email_body:
            return jsonify({"error": "email body is required"}), 400

        # Microsoft Graph API — send mail via /me/sendMail
        # Requires: MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET, MICROSOFT_TENANT_ID,
        #           MICROSOFT_REFRESH_TOKEN in config.txt
        client_id     = CFG.get("MICROSOFT_CLIENT_ID", "")
        client_secret = CFG.get("MICROSOFT_CLIENT_SECRET", "")
        tenant_id     = CFG.get("MICROSOFT_TENANT_ID", "")
        refresh_token = CFG.get("MICROSOFT_REFRESH_TOKEN", "")

        if not all([client_id, client_secret, tenant_id, refresh_token]):
            # Fallback: if Outlook not configured, return the email body for manual copy
            return jsonify({
                "ok": False,
                "manual": True,
                "message": "Outlook not configured in config.txt — use Copy Email to send manually.",
                "subject": subject,
                "body": email_body,
                "to": to
            }), 200

        # 1) Get fresh access token
        token_url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        token_resp = requests.post(token_url, data={
            "grant_type":    "refresh_token",
            "client_id":     client_id,
            "client_secret": client_secret,
            "refresh_token": refresh_token,
            "scope":         "https://graph.microsoft.com/Mail.Send",
        }, timeout=30)
        token_resp.raise_for_status()
        access_token = token_resp.json().get("access_token", "")
        if not access_token:
            return jsonify({"error": "Failed to get Microsoft access token"}), 502

        # 2) Send via Graph API
        recipient = {"emailAddress": {"address": to}}
        if to_name:
            recipient["emailAddress"]["name"] = to_name

        graph_payload = {
            "message": {
                "subject": subject,
                "body": {"contentType": "Text", "content": email_body},
                "toRecipients": [recipient],
                "from": {"emailAddress": {"address": "mark@simpson-team.com",
                                          "name": "Mark Luanio"}},
            },
            "saveToSentItems": True,
        }
        graph_resp = requests.post(
            "https://graph.microsoft.com/v1.0/me/sendMail",
            headers={"Authorization": f"Bearer {access_token}",
                     "Content-Type": "application/json"},
            json=graph_payload, timeout=30,
        )
        if graph_resp.status_code not in (200, 202):
            return jsonify({"error": f"Graph API error: {graph_resp.text[:200]}"}), 502

        print(f"  OK escrow email sent to {to}")
        return jsonify({"ok": True, "to": to})

    except requests.HTTPError as e:
        return jsonify({"error": f"upstream error: {getattr(e.response,'text',str(e))[:200]}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── /summarize-for-arive route ───────────────────────────────
ARIVE_SYSTEM = """You are a senior mortgage processor at a wholesale mortgage broker. Output ONLY the Arive note below — no intro, no explanation, nothing before or after.

Copy this format EXACTLY. Replace bracketed items with real values. Keep plain text — no markdown, no asterisks, no ## headers.

PRE-UW SUMMARY — [Borrower] | [Product] | [Purpose]
[MM/DD/YYYY]

SNAPSHOT
Loan: $[amount] | Price: $[price] | LTV: [%] | FICO: [score]
Income: $[X]/mo | DTI: [front]/[back] (or Unknown)
Product: [Conventional/FHA/VA/etc]
Decision: [APPROVE / REFER / CAUTION] — [one sentence max]

INCOME
[2-3 sentences. Income type, qualifying amount, method. "Unknown — pending docs" if not provided.]

ASSETS
[1-2 sentences. Cash to close estimate, reserves, flags. "Unknown — pending docs" if not provided.]

CREDIT
[1-2 sentences. FICO, any major derogatory items. "Unverified — credit not pulled" if no report.]

RED FLAGS
1. [flag]
2. [flag]
3. [flag]
(list only real flags found; skip section entirely if none)

CONDITIONS
1. [condition]
2. [condition]
3. [condition]
(top priority items only; max 6)

ACTION ITEMS
1. [action]
2. [action]
3. [action]
(what processor does next; max 5)

LENDER RANKINGS
Rank all 15 lenders from best to worst fit for this specific scenario. Be honest — if a lender does not offer the required product or is a poor fit, say so explicitly. Do not pad rankings with generic filler or fabricate capabilities.

Lender panel (always include all 15, ranked by actual fit):
UWM, PennyMac, REMN, Homebridge, The Loan Store, Cake, Logan, STG/Constellation, Oaktree, Foundation, NexBank, Luxury Mortgage, Change Lending, HomeXpress, Rise Mortgage

Format each line as:
[rank].  [Lender] — [one honest sentence: why they are the best fit, an acceptable backup, or not suited for this scenario and why]

Ranking guidance by product type:
- Conventional/Conforming/High-Balance: UWM, PennyMac, REMN, Homebridge, Cake, TLS are the primary options. STG/Constellation is investor-focused, Oaktree is DSCR-focused, NexBank/Luxury/HomeXpress/Change are Non-QM specialists — note this honestly.
- Non-QM/Bank Statement/DSCR: Oaktree, NexBank, Luxury, HomeXpress, Change, Logan are primary. Note that agency lenders are not competitive.
- VA: Rise is a VA specialist. UWM and others also do VA.
- Jumbo: NexBank, Luxury, Foundation, TLS Jumbo, Logan are stronger. Note conforming lenders' limitations.

STRICT RULES:
- Output starts with "PRE-UW SUMMARY" — nothing before it
- Plain text only. No bold, no asterisks, no ## or # headers
- Dates: MM/DD/YYYY
- Dollars: $X,XXX format
- Unknown values: write "Unknown — pending docs"
- Do NOT include Perfect File comparison
- Do NOT repeat information across sections
- Rankings must reflect actual product fit — honesty over flattery
"""

@app.route("/summarize-for-arive", methods=["POST"])
def summarize_for_arive():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body         = request.get_json(force=True)
        full_analysis = (body.get("full_analysis") or "").strip()

        if not full_analysis:
            return jsonify({"error": "no analysis provided"}), 400
        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set"}), 400

        from datetime import date
        today = date.today().strftime("%m/%d/%Y")

        payload = {
            "model":      ANTHROPIC_MODEL,  # Sonnet is fine for summarization
            "max_tokens": 1200,
            "system":     ARIVE_SYSTEM,
            "messages":   [{"role": "user", "content":
                f"Today is {today}. Summarize this pre-UW analysis into a compact Arive note:\n\n{full_analysis[:12000]}"}],
        }
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json=payload, timeout=60,
        )
        r.raise_for_status()
        summary = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")
        print(f"  OK arive summary ({len(summary)} chars)")
        return jsonify({"ok": True, "summary": summary})

    except requests.HTTPError as e:
        return jsonify({"error": f"upstream: {getattr(e.response,'text',str(e))[:200]}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── /summarize-income-for-arive route ───────────────────────
INCOME_ARIVE_SYSTEM = """You are a senior mortgage processor. Output ONLY the Arive income note below — nothing before or after it. Plain text only — no markdown, no asterisks, no ## headers.

Copy this format EXACTLY. Replace bracketed items with real values.

INCOME ANALYSIS — [Borrower] | [Income Type] | [Guideline]
[MM/DD/YYYY]

QUALIFYING INCOME: $[X,XXX.XX]/month

INCOME SUMMARY
[3-5 sentences max. State income type, employer/entity, pay frequency, calculation method and math, and qualifying result. For SE/SAM: state Scenario A and B if applicable. For bank statement: state monthly deposit average, expense factor, and adjusted income. For rental income: state total Schedule E net qualifying income per Form 1038 methodology (A1-A2+A3+A4+A5+A6+A7+A8 ÷ months - PITIA), number of properties, and combined net result before PITIA. Keep it factual and direct — write like a UW income comment.]

RENTAL PROPERTIES (include if Schedule E present)
[One line per property: Address | Months | Net monthly before PITIA | Flag if < 6 months in service]

SUPPLEMENTAL INCOME
[One sentence listing any supplemental income types observed and whether included or not. "None observed." if nothing.]

CONDITIONS
1. [condition]
2. [condition]
3. [condition]
(only real conditions; skip if none)

RED FLAGS
1. [flag]
(only real flags; skip section entirely if none)

STRICT RULES:
- Output starts with "INCOME ANALYSIS" — nothing before it
- Plain text only
- Dates: MM/DD/YYYY
- Dollars: $X,XXX.XX format
- "Unknown — pending docs" if something is missing
- Do not repeat the full income note — summarize it
- Keep entire note under 450 words
- For partial year rentals (< 180 Fair Rental Days): flag as "PARTIAL YEAR — verify if acquired mid-year, may need Form 1007/1025"

TOTALS RECONCILIATION (mandatory — applies especially to bank statement notes):
- This note is a SUMMARY of the full analysis. Every dollar figure you state
  must match the full analysis and tie out to its underlying line items. Do not
  invent, re-estimate, or carry forward a total you have not verified.
- For bank statement income, recompute from the per-month figures in the source
  analysis before writing anything:
  * Total gross deposits = sum of every month's "Total Deposits and Additions."
  * Total unallowed deposits = sum of every itemized unallowed deposit.
  * Total qualifying = Total gross − Total unallowed, and must also equal the
    sum of the per-month qualifying figures.
  * Monthly average = Total qualifying ÷ months.
  * Adjusted income = monthly average × (1 − expense factor).
  These must satisfy: gross − unallowed = qualifying. If the source analysis
  shows a total that fails this identity (e.g. an unallowed total that does not
  equal gross minus qualifying), the source total is wrong — use the recomputed,
  reconciled figures, never the mismatched one.
- State each total exactly ONCE and use that same value everywhere it appears
  (summary sentence, red flags, percentages). A "% internal/unallowed" figure
  must equal Total unallowed ÷ Total gross using your reconciled totals.
- Describe unallowed items by their actual memo: a wire memo "Loan To ..." is
  loan proceeds, "Partner Distribution" is a partner distribution, a same-name
  originator=beneficiary wire is a self-wire — do not relabel one as another.
- If you cannot reconcile the figures from the source, state
  "Totals pending reconciliation — verify against worksheet" rather than
  publishing an unverified number.
"""

@app.route("/summarize-income-for-arive", methods=["POST"])
def summarize_income_for_arive():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body         = request.get_json(force=True)
        full_analysis = (body.get("full_analysis") or "").strip()
        borrower     = (body.get("borrower") or "Borrower").strip()
        income_type  = (body.get("income_type") or "").strip()
        guideline    = (body.get("guideline") or "").strip()
        income_totals = body.get("income_totals") or None

        if not full_analysis:
            return jsonify({"error": "no analysis provided"}), 400
        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set"}), 400

        from datetime import date
        today = date.today().strftime("%m/%d/%Y")

        totals_directive = ""
        if isinstance(income_totals, dict) and income_totals.get("verified"):
            t = income_totals
            totals_directive = (
                "\n\nSERVER-VERIFIED TOTALS (authoritative — use these EXACT figures; "
                "do NOT recompute or add any numbers yourself):\n"
                f"- Months analyzed: {t.get('months_analyzed')}\n"
                f"- Total gross deposits: ${t.get('total_gross'):,.2f}\n"
                f"- Total unallowed deposits: ${t.get('total_unallowed'):,.2f} "
                f"({t.get('unallowed_pct')}% of gross)\n"
                f"- Total qualifying deposits: ${t.get('total_qualifying'):,.2f} "
                f"({t.get('qualifying_pct')}% of gross)\n"
                f"- Expense factor: {int(round(t.get('expense_factor',0.5)*100))}%\n"
                f"- Monthly average: ${t.get('monthly_average'):,.2f}\n"
                f"- Adjusted monthly qualifying income: ${t.get('adjusted_monthly_income'):,.2f}\n"
                "Every dollar figure and percentage in your note must equal these. "
                "Do not state any total that differs from these verified figures.\n"
            )

        payload = {
            "model":      ANTHROPIC_MODEL,
            "max_tokens": 600,
            "system":     INCOME_ARIVE_SYSTEM,
            "messages":   [{"role": "user", "content":
                f"Today is {today}. Borrower: {borrower}. Income type: {income_type}. Guideline: {guideline}.{totals_directive}\n\nSummarize this income analysis into a compact Arive note:\n\n{full_analysis[:12000]}"}],
        }
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json=payload, timeout=60,
        )
        r.raise_for_status()
        summary = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")
        print(f"  OK income arive summary ({len(summary)} chars)")
        return jsonify({"ok": True, "summary": summary})

    except requests.HTTPError as e:
        return jsonify({"error": f"upstream: {getattr(e.response,'text',str(e))[:200]}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── /pull-from-arive route ───────────────────────────────────
# Correct Arive URL routes discovered from live session
ARIVE_ROUTES = [
    ("loan_info",   "/loan-info"),
    ("borrowers",   "/borrowers"),
    ("pricing",     "/product-pricing/product"),
    ("financial",   "/financial"),
    ("fees",        "/update-fees"),
    ("audit",       "/audit-dates"),
    ("loan_center", "/loan-center"),
]

@app.route("/pull-from-arive", methods=["POST"])
def pull_from_arive():
    """
    Reads Arive loan data by navigating the Chrome extension through each
    Arive screen and extracting text content, then parsing with Claude.
    """
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True)
        loan_type = (body.get("loan_type") or "purchase").strip()
        arive_url = (body.get("arive_url") or "").strip()
        file_num  = (body.get("file_num") or "").strip()

        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set"}), 400
        if not file_num:
            return jsonify({"error": "No file number provided"}), 400

        # Extract base URL e.g. https://135622.myarive.com
        base_url = ""
        if "/app/loans/" in arive_url:
            base_url = arive_url.split("/app/loans/")[0]
        else:
            return jsonify({"error": "Invalid Arive URL — must contain /app/loans/"}), 400

        print(f"  pull-from-arive: file #{file_num} base={base_url}")

        # Use Playwright/subprocess to read Arive pages via Chrome DevTools
        # Since Chrome extension reads through Claude's API, we invoke Claude
        # with a tool-use prompt that navigates Arive and returns page text
        page_texts = {}
        try:
            import subprocess, json as _json, tempfile, os

            # Use Chrome DevTools Protocol if Chrome is open with remote debugging
            # Try connecting to Chrome on port 9222 (requires --remote-debugging-port=9222)
            cdp_available = False
            try:
                import urllib.request
                tabs_resp = urllib.request.urlopen("http://localhost:9222/json", timeout=2)
                tabs = _json.loads(tabs_resp.read())
                arive_tab = next((t for t in tabs if "myarive.com" in t.get("url", "")), None)
                if arive_tab:
                    cdp_available = True
                    ws_url = arive_tab.get("webSocketDebuggerUrl", "")
                    print(f"  CDP found: {arive_tab.get('url','')[:60]}")
            except Exception:
                pass

            if not cdp_available:
                # Fallback: use Claude API with a prompt describing what to read
                # The Claude chrome extension handles this when called from the client
                print(f"  CDP not available — returning navigation instructions")
                return jsonify({
                    "ok": False,
                    "needs_extension": True,
                    "message": "Chrome extension will handle the Arive reading. Make sure Arive is open in Chrome.",
                    "base_url": base_url,
                    "file_num": file_num,
                    "routes": {k: f"{base_url}/app/loans/{file_num}{v}" for k, v in ARIVE_ROUTES},
                    "fields": {},
                    "missing": []
                }), 200

        except Exception as e:
            print(f"  CDP error: {e}")

        # If we have page text (from CDP or future extension), parse it
        if not page_texts:
            return jsonify({
                "ok": False,
                "needs_extension": True,
                "message": f"Open Chrome with remote debugging or use the extension. File #{file_num} routes ready.",
                "fields": {},
                "missing": []
            }), 200

        # Parse with Claude
        combined = "\n\n".join(f"=== {k.upper()} ===\n{v}" for k, v in page_texts.items())
        payload = {
            "model": ANTHROPIC_MODEL,
            "max_tokens": 1000,
            "messages": [{"role": "user", "content": f"""Extract loan fields from these Arive pages for a {loan_type} loan.
Return ONLY JSON with these keys (empty string if not found):
arrive_num, transaction_type, client_name, client_phone, client_email,
program, investor, loan_num, loan_amount, purchase_price, appraised_value,
down_pct, fico, rate, locked, lock_expiry, coe_date, aus, occupancy,
prop_type, comp, comp_amt, discount_points, hoa, hoi, taxes, mi,
impounds, solar, dti, max_dti, income, assets, reserves, vesting, nickname

{combined[:12000]}"""}],
        }
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json=payload, timeout=60,
        )
        r.raise_for_status()
        text = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")
        fields = json.loads(text.replace("```json","").replace("```","").strip())
        missing = [k for k,v in fields.items() if not v]
        print(f"  OK pull-from-arive: {len(fields)-len(missing)} fields for #{file_num}")
        return jsonify({"ok": True, "fields": fields, "missing": missing})

    except Exception as e:
        return jsonify({"error": str(e)}), 500





# ── /generate-form-1084 route ─────────────────────────────────
# Form 1084 blank template embedded as base64 (no file dependency)
FORM_1084_BLANK_B64 = "UEsDBBQAAAAIAC8E0VxGx01IlQAAAM0AAAAQAAAAZG9jUHJvcHMvYXBwLnhtbE3PTQvCMAwG4L9SdreZih6kDkQ9ip68zy51hbYpbYT67+0EP255ecgboi6JIia2mEXxLuRtMzLHDUDWI/o+y8qhiqHke64x3YGMsRoPpB8eA8OibdeAhTEMOMzit7Dp1C5GZ3XPlkJ3sjpRJsPiWDQ6sScfq9wcChDneiU+ixNLOZcrBf+LU8sVU57mym/8ZAW/B7oXUEsDBBQAAAAIAC8E0VyJZ2J5+AAAACsCAAARAAAAZG9jUHJvcHMvY29yZS54bWzNksFKxDAQhl9Fcm8nabGLoduL4klBsKB4C8nsbrBpQzLS7tvbxt2uog/gMTN/vvkGptZe6iHgUxg8BrIYrybX9VFqv2UHIi8Boj6gUzGfE/3c3A3BKZqfYQ9e6Xe1Ryg4r8AhKaNIwQLM/EpkTW201AEVDeGEN3rF+4/QJZjRgB067CmCyAWwZpnoj1NXwwWwwAiDi18FNCsxVf/Epg6wU3KKdk2N45iPZcrNOwh4fXx4Tutmto+keo3zr2glHT1u2XnyS3l7196zpuBFlfEqE1UrbmSxkdfibXH94XcRdoOxO/s/jDct57IsZcm/GZ8Fmxp+3UXzCVBLAwQUAAAACAAvBNFcmVycIxAGAACcJwAAEwAAAHhsL3RoZW1lL3RoZW1lMS54bWztWltz2jgUfu+v0Hhn9m0LxjaBtrQTc2l227SZhO1OH4URWI1seWSRhH+/RzYQy5YN7ZJNups8BCzp+85FR+foOHnz7i5i6IaIlPJ4YNkv29a7ty/e4FcyJBFBMBmnr/DACqVMXrVaaQDDOH3JExLD3IKLCEt4FMvWXOBbGi8j1uq0291WhGlsoRhHZGB9XixoQNBUUVpvXyC05R8z+BXLVI1lowETV0EmuYi08vlsxfza3j5lz+k6HTKBbjAbWCB/zm+n5E5aiOFUwsTAamc/VmvH0dJIgILJfZQFukn2o9MVCDINOzqdWM52fPbE7Z+Mytp0NG0a4OPxeDi2y9KLcBwE4FG7nsKd9Gy/pEEJtKNp0GTY9tqukaaqjVNP0/d93+ubaJwKjVtP02t33dOOicat0HgNvvFPh8Ouicar0HTraSYn/a5rpOkWaEJG4+t6EhW15UDTIABYcHbWzNIDll4p+nWUGtkdu91BXPBY7jmJEf7GxQTWadIZljRGcp2QBQ4AN8TRTFB8r0G2iuDCktJckNbPKbVQGgiayIH1R4Ihxdyv/fWXu8mkM3qdfTrOa5R/aasBp+27m8+T/HPo5J+nk9dNQs5wvCwJ8fsjW2GHJ247E3I6HGdCfM/29pGlJTLP7/kK6048Zx9WlrBdz8/knoxyI7vd9lh99k9HbiPXqcCzIteURiRFn8gtuuQROLVJDTITPwidhphqUBwCpAkxlqGG+LTGrBHgE323vgjI342I96tvmj1XoVhJ2oT4EEYa4pxz5nPRbPsHpUbR9lW83KOXWBUBlxjfNKo1LMXWeJXA8a2cPB0TEs2UCwZBhpckJhKpOX5NSBP+K6Xa/pzTQPCULyT6SpGPabMjp3QmzegzGsFGrxt1h2jSPHr+BfmcNQockRsdAmcbs0YhhGm78B6vJI6arcIRK0I+Yhk2GnK1FoG2camEYFoSxtF4TtK0EfxZrDWTPmDI7M2Rdc7WkQ4Rkl43Qj5izouQEb8ehjhKmu2icVgE/Z5ew0nB6ILLZv24fobVM2wsjvdH1BdK5A8mpz/pMjQHo5pZCb2EVmqfqoc0PqgeMgoF8bkePuV6eAo3lsa8UK6CewH/0do3wqv4gsA5fy59z6XvufQ9odK3NyN9Z8HTi1veRm5bxPuuMdrXNC4oY1dyzcjHVK+TKdg5n8Ds/Wg+nvHt+tkkhK+aWS0jFpBLgbNBJLj8i8rwKsQJ6GRbJQnLVNNlN4oSnkIbbulT9UqV1+WvuSi4PFvk6a+hdD4sz/k8X+e0zQszQ7dyS+q2lL61JjhK9LHMcE4eyww7ZzySHbZ3oB01+/ZdduQjpTBTl0O4GkK+A226ndw6OJ6YkbkK01KQb8P56cV4GuI52QS5fZhXbefY0dH758FRsKPvPJYdx4jyoiHuoYaYz8NDh3l7X5hnlcZQNBRtbKwkLEa3YLjX8SwU4GRgLaAHg69RAvJSVWAxW8YDK5CifEyMRehw55dcX+PRkuPbpmW1bq8pdxltIlI5wmmYE2eryt5lscFVHc9VW/Kwvmo9tBVOz/5ZrcifDBFOFgsSSGOUF6ZKovMZU77nK0nEVTi/RTO2EpcYvOPmx3FOU7gSdrYPAjK5uzmpemUxZ6by3y0MCSxbiFkS4k1d7dXnm5yueiJ2+pd3wWDy/XDJRw/lO+df9F1Drn723eP6bpM7SEycecURAXRFAiOVHAYWFzLkUO6SkAYTAc2UyUTwAoJkphyAmPoLvfIMuSkVzq0+OX9FLIOGTl7SJRIUirAMBSEXcuPv75Nqd4zX+iyBbYRUMmTVF8pDicE9M3JD2FQl867aJguF2+JUzbsaviZgS8N6bp0tJ//bXtQ9tBc9RvOjmeAes4dzm3q4wkWs/1jWHvky3zlw2zreA17mEyxDpH7BfYqKgBGrYr66r0/5JZw7tHvxgSCb/NbbpPbd4Ax81KtapWQrET9LB3wfkgZjjFv0NF+PFGKtprGtxtoxDHmAWPMMoWY434dFmhoz1YusOY0Kb0HVQOU/29QNaPYNNByRBV4xmbY2o+ROCjzc/u8NsMLEjuHti78BUEsDBBQAAAAIAC8E0Vy0r6xy/hAAADtlAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDEueG1stV1tU9vIsv4rU+zdFASIPe9jJ1BlCGDqhpALyW7tR4EF+Kxt+UiCJOfX35YsGw/uGQ2zOalS/NLz+nTPzNPtlvjwPcv/Lh7StCQ/ppNZcbD1UJbzfqdT3D6k06R4l83TGUjusnyalPAxv+8U8zxNRnWl6aTDul3VmSbj2dbhh/q7L/nhh+yxnIxn6ZecFI/TaZL/PEon2feDLbq1/OJqfP9QVl90Dj/Mk/v0Oi2/zb/k8KmzamU0nqazYpzNSJ7eHWwNaP+8x6oKdYk/xun3Yu09qaZyk2V/Vx/ORwdb3WpE6SS9LasmEnh5So/TyaRqCcbx76bRrVWfVcX198vWT+vJw2RukiI9ziZ/jkflw8GW2SKj9C55nJRX2fdh2kxIVu3dZpOi/p98X5SVW+T2sSizaVMXBjAdzxavyY8Gh4DyrCnPAsvzpjx/UV64KoimggjsQDblZWB51ZRXL8pT46igmwo6tIJpKpgXFVjXUaHXVOjVlrBQXa33j0mZHH7Is+8kr0tX+mWrblcaBzO7rUrUVlUXhG/Hs2oBXJc5SMfQYHl4msxm45RcJCk5TooHcgorggxmyeRnMS7IdmVkhHaN2PnQKWEcVaXOLVzQ/2oQbNUXq/tijr6OshxqpDn5nEzTvt1gXf9sUZ876v+VJjmhSL1hQD3mmQBfTYD7J/BYwDdFgU3AalCsGhTeBr8mP0g1OhSMRVVRV632sefpYhKrf7UwC+oxC1W3IR0DO7+6JqeXVxege9ElHXJ9PDz5+O3TyUv4rV5106tw96q9isJ0e7SoohxV/txn5Hx2m01TcpdnU3KdTu72T6bzSfYTtukSafB00aB2NLiLqWJRxSCqwCQWKKYBRblBMXUbPceA2DtCruHcGz1OUnJE3vxmGKXvYdJlmqdFSZLZiFzmo/EMzi/ycfw0HqWzUeFRU69dTT2vmliC6ann01N1jveLeXKbHmzBQV2k+VO6dUjg32oeHi2S7U/QHKE7mDp7r1dnz6lOTGKBR7vt6FVlfPDdYPA1lV6N30rjPuQkilzT5auga+pg2KEiGzzavi9R6t2Y+PpqOF6thi95djcuSZaTT1nRQLHcrfvkOoPCUGSej9Myy4uH8dyzPujqPPtIWw600POA8gCr4V6r4eiiayq92mo+A7V+gdnCUji+yJp+nKbS2UeNhbuNBRPZmIkAzIQfM3yliUjMslme3j7m+Xh2Ty7LByAy24tNa6dGsHPyA9ySIl1CqXAkRRSSwo0kJrKRlAFISj+StyiSMnLPSueTtPZ/mo2d4VDJiP1JuoHCRDZQKgAo5QdqhAKlooECkxsn61hxHCsVgZVyY4WJbKwC2B710z2eolh5CZ93ee6P4FwAj/oGtvuLNJkU5E0ynb8nJxXHKJPxbO1IZOIGB9JPD/HV6eaHqMgG0gQAafxA3qFAmjggV6fatyIl2R0ZVrSsOR26OGYmwviMGzNMZGMWwGGpn8TyexSzSBY7mGZ5Of5PvVA74Eg/JpPyZ3OurtGVL8k9WN4evOYl+QPHMoLPUjehRUW29x7AaJmf0fIHDEsWyWhX9ncxnlSHqQXa+R+ktkQhEhQ+5uK0a0EGN4VFRTZatBWtI0bjJr789+Y3RuV7e/O/SkpYhKzLxMH/dN/x7h6B97x6z0z9ntXvcc7RDOhVNtXUQVHCRDZKrEFJelBacOvKa3gdTAfka1Ymk9o8KtNYxwmdvT86dIDOvhlcNdy7QzCZtwDIh87d4YcnKPZkoWEVBRN6O9wsaqPDA9BZ8GPqcj3WNpXrx5uyAgSde9PM6ybfVBL1jK6/XWwDk98DDgqXhEvtAT7wauDq7ezD8edAZqMdoP17QFjhknCpPQAPXg1c0M5wsx0bNtHuPTLh9R7Fuvf4ceU9HifzcWVRZ0ARijqgUu3cqS+IwgI4NfNzaoF6dCySU1+tXBN7NttYWADfJSLoNnPTbVRkYxgQpmT+OKVcV+jJSqFX2U84gMdwelzOJj/JdsVkmlA21x34z5A78HtzgAKAmufZHPghFPdGuQMIL/MTXolrPJLwPk8SdJ+On9JRw9JeBusb9UbEPZmb2KIiG7AAYsv8xFaiDjyLJLaLY+OFl85wSsv8lBZ1A5ib0qIiG60ASsv8lFaiTjqLpLQbTrrBgYrgq8zNV1GR/WNNt/305N3A0/PEe3oum3nV6bmsJBrqoPfBMHZhzvghaReHZbUPxrI73CxugxAQSeX+SKpa3zpPvZHU0ySfwsni+wWNtVsv9/MwhW6OTaWoAGc1bEeUE98im85eGZtramHWjIps4AIiw9wfGVboJsljI8PZbL/6WfJL5dDC4j/Osnnn+LjyXWvq0EBYEL4n9nB3g7cEi1EQ3aFiVGSDGBAq5v5QsUL3Tv5fChUvMZS3TYQK31t5VKyYu2PFqMiGMoDXcj+vVWgIlMfHijdCoI7VG8FfuZu/oiIbq4BwMfeHixUaAuWR4WJ3FKrz8jTneMidR4SRuTuMjIpsDANYNfezaoVGP3kkq/ZFPx2YRRBr7ibWqMjGzAQwIBPIgE79DMjEMCCzET/grA9z3nFQoI3ycHD2h0h5G4ZeAAfqeTmQbliPAS5Up7wsfEQln+lQkpeztP7JuMlQ8KX9dJcdfxTdX/PLsWiPNw4E9a4PjRIrERmkXKWaLNDo1MfZEq3/3aeL8Cwl22Bgt383n3pkNC7KfHzzWG1B6CoSLTFK/KwT7iglKrKxDSCtwk9aNcq9xD8grVeLmMRVWrmqRZmU6fuGQVTSddC3l2gXhO3hvwqKKEIr3IQWFdmgBhBa4Se0GuViIpLQnj0meTIr03T0TGHLbLmwn1Ek4hbHMILNCjebRUU2ggFsVvjZrMGXfCSbXS15m8PWruHCNNd2ycIbhBJRjFa4GS0qsuEMYLTCz2gNvsojGW2wc7Cn9jSOYgvTdaDo5rqoyEYxgOsKP9c1+LL+hakR6naPjGe3k3eLg9wYJonPYxARbFe42S4qslEMYLvCz3YN6l2JSLa7EeRzGFwExRVuiouKbKACYsfCHzs2qGslImPHuGu1DCGTpCyT2wfnTysiIkFCuKPJqMjGLyCaLPzRZIO6VSIymnwB8N0n92nR+ZyVsLnBUZxUaTpvJuV7YIt1in6VKUE+NStWjXAk/eFmfONzh5tRkYWkDEiPkP70CIOmmsjI9IgXeU5f8+QpneCJThWeFyt6g+c7SX8SMAqodGdQoCIbUNruvUrqzQ049Lms0u8NoR7rsj/67LEK2ocluLMP1rMPE8Y918164Hb0h1U9MK394WY9Gwr2PGN/pvHv5PJ7Q7DQ8Tc5CBLTCCqzxxGQkCBbEhIWP649O9DbSx0t01lWEyC/44YYk6qwrNT82CLpW8DCoSurKKju7XCzqA1LQMKB9Ccc9BrPmHatCANl3euV03xNjrN8nuULKnOS5DMghr7cAylXYQYpf02YQQbQO+mndz3U55CR9C4qzKBG7XEG2cL5cO4s3awPFdngBrA+6Wd9PdQDkbGpsq1xhkb6ynCDbKGJDmzdRBEV2dgGEEXpJ4q0i1tuJFMMde/EHn5Xjmzhig4Q3WwRFdkgBrBF6WeLtItbaHzyweavPq9z7mREYoJ0M0VUZN90GcAUlZ8p0i7qI6vYe8Neene4xamI+8CUmwKiIhupgKC28tM42kX9YBUZ1fblby9D2C0+nopIslXu8DUqslEMCF8rf/iadlEnWUXGr1/t5GncyVP+sDW6ASp30BoV2VAGBK2VP2hNu6i/rP5BGkaMl8dxL0/5g9g4ou4gNiqyERXtLoUS8V6e8gfAUWdh2d+alydVHxYheHmKwcVxz2GzHpC+/rCqB7YF10Y9Gwr5PGM/XW/x8praqJeHy+xxqACVqHAvr3ZiXu3mLXt4neaU5eYp8RbAcCjLKgq6ezvcLGrjotvdPKW9bh6lL92751Tk9P5xAvveuo+3Tbvd30m2QiqbTX76Uo+VWTl8yvwah08FUD7VQvkoyptVJOX7mvyoD4vmOQDeG85UC7fDObJysztUZD/cIoDd6RZ2R1GOrCPZ3WItVrl63lu3dUSAT7vZHSqykQpgd7qF3VGUB+tIdme5ZNv1fRE7zS0eS2/M7PVw9KLSErSb16EiG78AXqdbeB1F2bGOzUsIcmkJxRerjkpC0G4+h4psCAP4nG7hcxSlxjqSzyEOrePOAx2Rb6DdVA0V2WAF5BtoP92iFCW/OjLh4KXfyhw7W0syAYqUO5UAFdlIBaQSaH8qAaXoj0E6Mpeg1W9lqs1v1RFps9qdSoCKbBQDYs3aH2umFL3jWEcGm6uI5+U8rdgZbHCLUHPtaV3PqzU7AYOsPbFstoK1hycL6YiMAu2OLaMiG8yQh261PHWLjlEwI4PLvyoIoCMexKA9D+pqDSXrgFCybgkl03+hUMaHkqOCANJhnBH3tGl3XBkV2Yj22j1O3YsPAmi/g4K6ksv+1oIAqrcHjA0uBheHS8Al4VI7+0CF4dJwGdzf3GwPnIk9oHlwMbg4XAIuCRe0B/wZLg3XRnv2Y+MC3A3T5m5goB2ZSHfjU/0orefHjX1JxqMqkXL1VMflwyJFt7qvjByhNmgivBHj9kZQkQ1kQLqBoa+KeqDzohFhjWWlJqyhe/swV9zM7KJgdfvDzaL2xFl7WMMwb1jj7Grw+SP5evl18KnZdf7v2+DT+elf55/PyPnn48uLE0+IwQRkFRjuX/1neXU3/gL/7cFksrpj8eWt2o0W/JweVwJfX8Bnevest3tGu7tnjMMld884vOdm90zCZ6V2QWsOFVkNDfXusLc7hIaG0NAQGhpCQ0NoaAgNDaGh4WZDNn7iGSb/Y0Q/P05vYAFmd3D4zsqHAp1mE8RUq6XydEjZyyn4C9nDkwHqlX71XsJhVROCwROwr/uUbL/5jQn9nkzreeA69hNsXMfS0rHhHcDDoUWrKCi1M9wsagPR8NnqQSBOIJqopGvfe/NbT3P+npCvf16Sv04GV2Twx8nV4Oxkc8VVz4epC6MTbfox9ei3YaZgZnynA+8EvBP+O2qMed4Z/HHGBbXrkONsNhoviHGHXKUjcjpJ7gtf4NE0nEB1MbTsB5V2N77ZLMNW33TWHo88TfP7+rHaBbnNHmdls5pWXy+e3f2R9U/rZ1a/+P5Iyf6JkphEi/6JFpiEq/4JV2gdkGhUIqAfgfYjNEg0JmGsf8LQUTMKEopIBrzXP+c9rA6F+VB0PoxDaxxrjdL+OcX6OaJQh2J1jlQPEEVHwA3gZlDcQKJRiYDWBNqagvkoXD8wNo7Oh/eP0TFLwFOieDLVP2eoRjloh+M2Bf0rtB8B/QgUTw72wVH7kF0YWxfVAVgbRcfGoDWGtTYw/XMM54HoH6NYKuhDoX1Q0BlFdcbAohlq0RokGpUoQEahyEhAU+LWCcaJ9g82w3ALhP452r8BazIoAhSwpKhmDGjGYJoZsP4xahkaRqbRkVXAoN+DlWm0LQOIGRwx0JnE9yeoo9E6AlAW+NoAPUtUzxLGJrGxDZTunytsPgPTW/4RhY0RQGsCbY0JWIO4dYIGFKoBw8DQ0X4oQE1RrCVIJCoRYB0CG8EAtgd8d4AaHLcnsAGK2gADpBmKNFRBaxjQmkG1xgEZju4aDCQMlRiwdINbuuqfGtyioI5G6yjQp0I1IGE6Ep2PAMsVeD8wao2OWgBqAt3TOGwQHLV2DbhpdE8x1QaJ6oDCCChqaxLsU9a67jyzkcWfFblI8vvq2VyT9A6YSfddFTPNFyRo8aHM5hUfIjdZCQSpfvuQJqM0rwqA/C4D/tV8qDpY/b2Uw/8HUEsDBBQAAAAIAC8E0VyoNAHLiwMAAC4XAAANAAAAeGwvc3R5bGVzLnhtbN1YbW/aMBD+K5F/wAIJTckESF02pEnbVGn9sK+GOGDJiTPHdNBfP18cklByDFqg1RKh2L7cc8+92LEZFXoj2M8lY9pZpyIrxmSpdf7RdYv5kqW0+CBzlhlJIlVKtemqhVvkitG4AKVUuF6vF7gp5RmZjLJVOk114czlKtNj0q+HHPv4GpvBYEAcCxfJmI1Jz1zEnYzcSnsySmTWgAyJHTBQNGXOIxVjElHBZ4qDVkJTLjZ22IOBuRRSOdqwZ8DAjBRPVty3PXCswkl5JlVp21p4budOcSpAPqsQGgNqMQPq/ak/NA61rQxOBdxqhq9iMi2vfX//BXge6x1x6L0KMArvPO/2ogTb4SkfUHpciLr0AmIHJqOcas1UNjWdUqcc3BM5Vfthk5vaWyi66Xs35GiFQgoeg8lF1M3cbam+EvRz+KU/9c4MOvXgPjfodOpFEQpaPkziZlLFTNWp88h2aDISLNFGXfHFEp5a5lAoUmuZmkbM6UJmtMzrVqN5wktOuUiOiV6Wi9xOWYXlRawyvNxCqRqG3JwJ8RNAfiU7i+M6aS2MPVgWs7pp3KqaFsZ2wFAbzWK3YcMX4To5f5T608q4kJX93yup2b1iCV+X/XVSE8DQ+zg6zXOxuRN8kaXMOn+0wcmIbvWcpVT8yViD6Ts3A0wR55EpzeetEQjROsFpehcNwgH0Nw9C9em9Ri34Dbp3mTCcnPfBxTOzR8n5o2j+wNa6+iK9Mb+XV84RdXMCpwN1c9Og+++kbi4/o19QN4NOfoPzT+TgPXp/VX5nmTUtmjdnSlJ4rbX8APqbh7hF8xYP8VWXjsFRlE7Ii1tt8Vr7yJ1dZD3qwIFoTH7A4Vo0EM5sxYXmWdVb8jhm2d5m0sBrOhNsF9+8H7OEroR+qIVj0rS/s5iv0rB+6x7cqt5q2t9g690P6kOZscWzmK1ZHFVds53e2fXbCxSeS5pz7r4E07GybgnIMDsYA0zHamF2/id/hqg/VoZxG3ZKhqjOENWxWl2SqLwxO906cIrr9jQMfT8IsIjak+kegwiLWxDArxsN4wYamB2wdFqs8WzjFXK4DrCcHqoQzFO8EjFP8ViDpDtuoGFP7fvZxuyABpYFrHbAfrcdqKluHd+HrGLcsBmMS8IQk0AtdtdoECDRCeDuzg82S3w/DLslIOtm4PuYBGYjLsEYAAdM4vvld/DZ98jdfqfc5h/yyV9QSwMEFAAAAAgALwTRXJeKuxzAAAAAEwIAAAsAAABfcmVscy8ucmVsc52SuW7DMAxAf8XQnjAH0CGIM2XxFgT5AVaiD9gSBYpFnb+v2qVxkAsZeT08EtweaUDtOKS2i6kY/RBSaVrVuAFItiWPac6RQq7ULB41h9JARNtjQ7BaLD5ALhlmt71kFqdzpFeIXNedpT3bL09Bb4CvOkxxQmlISzMO8M3SfzL38ww1ReVKI5VbGnjT5f524EnRoSJYFppFydOiHaV/Hcf2kNPpr2MitHpb6PlxaFQKjtxjJYxxYrT+NYLJD+x+AFBLAwQUAAAACAAvBNFcNYEqXDcBAAAmAgAADwAAAHhsL3dvcmtib29rLnhtbI1R0W7CMAz8lSofsBbE0IYoL0NsSNOGxsR7aF1qkcSVY2Dj6+e2qoa0lz05PjuXu8v8QnzcEx2TL+9CzE0t0szSNBY1eBvvqIGgk4rYW9GWD2lsGGwZawDxLh1n2TT1FoNZzAeuDae3DQkUghQUbIEdwiX+zts2OWPEPTqU79x0Zwcm8RjQ4xXK3GQmiTVdXojxSkGs2xZMzuVm1A92wILFH3jbivy0+9ghYvcfVoXkZpopYYUcpdvo+K1qPIMu991JaIVOgJdW4Jnp1GA4tDTqIr2x0eUw1D7EGf8nRqoqLGBJxclDkD5HBtcKDLHGJpokWA+5WemlZJQ9TFpP+si67P2JCrtJi2eoA16XvcRBVwkVBijflCoqrhkVG07a0vGMJ/ejR83i5NyTYu/hlWw52By+aPEDUEsDBBQAAAAIAC8E0VwkHpuirQAAAPgBAAAaAAAAeGwvX3JlbHMvd29ya2Jvb2sueG1sLnJlbHO1kT0OgzAMha8S5QA1UKlDBUxdWCsuEAXzIxISxa4Kty+FAZA6dGGyni1/78lOn2gUd26gtvMkRmsGymTL7O8ApFu0ii7O4zBPahes4lmGBrzSvWoQkii6QdgzZJ7umaKcPP5DdHXdaXw4/bI48A8wvF3oqUVkKUoVGuRMwmi2NsFS4stMlqKoMhmKKpZwWiDiySBtaVZ9sE9OtOd5Fzf3Ra7N4wmu3wxweHT+AVBLAwQUAAAACAAvBNFcZZB5khkBAADPAwAAEwAAAFtDb250ZW50X1R5cGVzXS54bWytk01OwzAQha8SZVslLixYoKYbYAtdcAFjTxqr/pNnWtLbM07aSqASFYVNrHjevM+el6zejxGw6J312JQdUXwUAlUHTmIdIniutCE5SfyatiJKtZNbEPfL5YNQwRN4qih7lOvVM7Ryb6l46XkbTfBNmcBiWTyNwsxqShmjNUoS18XB6x+U6kSouXPQYGciLlhQiquEXPkdcOp7O0BKRkOxkYlepWOV6K1AOlrAetriyhlD2xoFOqi945YaYwKpsQMgZ+vRdDFNJp4wjM+72fzBZgrIyk0KETmxBH/HnSPJ3VVkI0hkpq94IbL17PtBTluDvpHN4/0MaTfkgWJY5s/4e8YX/xvO8RHC7r8/sbzWThp/5ovhP15/AVBLAQIUAxQAAAAIAC8E0VxGx01IlQAAAM0AAAAQAAAAAAAAAAAAAACAAQAAAABkb2NQcm9wcy9hcHAueG1sUEsBAhQDFAAAAAgALwTRXIlnYnn4AAAAKwIAABEAAAAAAAAAAAAAAIABwwAAAGRvY1Byb3BzL2NvcmUueG1sUEsBAhQDFAAAAAgALwTRXJlcnCMQBgAAnCcAABMAAAAAAAAAAAAAAIAB6gEAAHhsL3RoZW1lL3RoZW1lMS54bWxQSwECFAMUAAAACAAvBNFctK+scv4QAAA7ZQAAGAAAAAAAAAAAAAAAgIErCAAAeGwvd29ya3NoZWV0cy9zaGVldDEueG1sUEsBAhQDFAAAAAgALwTRXKg0AcuLAwAALhcAAA0AAAAAAAAAAAAAAIABXxkAAHhsL3N0eWxlcy54bWxQSwECFAMUAAAACAAvBNFcl4q7HMAAAAATAgAACwAAAAAAAAAAAAAAgAEVHQAAX3JlbHMvLnJlbHNQSwECFAMUAAAACAAvBNFcNYEqXDcBAAAmAgAADwAAAAAAAAAAAAAAgAH+HQAAeGwvd29ya2Jvb2sueG1sUEsBAhQDFAAAAAgALwTRXCQem6KtAAAA+AEAABoAAAAAAAAAAAAAAIABYh8AAHhsL19yZWxzL3dvcmtib29rLnhtbC5yZWxzUEsBAhQDFAAAAAgALwTRXGWQeZIZAQAAzwMAABMAAAAAAAAAAAAAAIABRyAAAFtDb250ZW50X1R5cGVzXS54bWxQSwUGAAAAAAkACQA+AgAAkSEAAAAA"

def _load_form_1084_blank():
    """Load clean Form 1084 template from embedded base64 — no image corruption risk."""
    import base64 as _b64
    wb = load_workbook(io.BytesIO(_b64.b64decode(FORM_1084_BLANK_B64)))
    wb.active._images = []
    return wb

FORM_1084_SYSTEM = """You are a senior mortgage underwriter completing Fannie Mae Form 1084 Cash Flow Analysis for a self-employed borrower.

Extract income data from the provided tax returns (1040, Schedule C, Schedule B, Schedule D, Schedule E royalties, Schedule F, Form 1065, Schedule K-1, Form 1120S, Form 1120) and return a JSON object.

CRITICAL RULES:
1. Extract EXACT figures from the documents — do not estimate or round
2. Use the TWO MOST RECENT tax years (e.g. 2024 and 2025, or 2023 and 2024)
3. Year1 = older year, Year2 = most recent year
4. For S-Corp: calculate BOTH Scenario A (W-2 only) and Scenario B (W-2 + business cash flow)
5. Business miles × depreciation rate (2024=$0.30, 2023=$0.28, 2022=$0.26, 2021=$0.26, 2020=$0.27)
6. w2_se_income = W-2 wages paid by the borrower's OWN business ONLY (verify EIN matches business).
   Do NOT include W-2 wages from an employer where the borrower is just an employee.
   Schedule B interest/dividends from self-employment = interest/dividends paid BY the borrower's own business.
   If uncertain, use 0.
7. Return ONLY valid JSON, no markdown, no other text

Return a JSON array — one object per business entity found. If the borrower has 2 Schedule C businesses, return 2 objects. If they have 1 Schedule C + 1 S-Corp, return 2 objects. Each object covers ONE business:

[
  {
  "borrower_name": "Last, First",
  "year1": 2023,
  "year2": 2024,
  "business_name": "Business name",
  "business_type": "schedule_c|partnership|s_corp|corporation",
  "ownership_pct": 100,
  "w2_se_income": {"year1": 0, "year2": 0},
  "schedule_b": {
    "interest_se": {"year1": 0, "year2": 0},
    "dividends_se": {"year1": 0, "year2": 0}
  },
  "schedule_c": {
    "net_profit_loss": {"year1": 0, "year2": 0},
    "nonrecurring_income_loss": {"year1": 0, "year2": 0},
    "depletion": {"year1": 0, "year2": 0},
    "depreciation": {"year1": 0, "year2": 0},
    "non_ded_meals": {"year1": 0, "year2": 0},
    "business_use_home": {"year1": 0, "year2": 0},
    "amortization_casualty": {"year1": 0, "year2": 0},
    "business_miles": {"year1": 0, "year2": 0},
    "mileage_rate": {"year1": 0.28, "year2": 0.30}
  },
  "schedule_d": {
    "recurring_capital_gains": {"year1": 0, "year2": 0}
  },
  "schedule_e_royalties": {
    "royalties_received": {"year1": 0, "year2": 0},
    "total_expenses": {"year1": 0, "year2": 0},
    "depletion": {"year1": 0, "year2": 0}
  },
  "schedule_f": {
    "net_farm_profit_loss": {"year1": 0, "year2": 0},
    "nontax_coop_ccc": {"year1": 0, "year2": 0},
    "nonrecurring_income_loss": {"year1": 0, "year2": 0},
    "depreciation": {"year1": 0, "year2": 0},
    "amortization_casualty_depletion": {"year1": 0, "year2": 0},
    "business_use_home": {"year1": 0, "year2": 0}
  },
  "form_1065": {
    "k1_ordinary_income_loss": {"year1": 0, "year2": 0},
    "k1_net_rental_income_loss": {"year1": 0, "year2": 0},
    "k1_guaranteed_payments": {"year1": 0, "year2": 0},
    "ordinary_loss_other_partnerships": {"year1": 0, "year2": 0},
    "nonrecurring_income_loss": {"year1": 0, "year2": 0},
    "depreciation": {"year1": 0, "year2": 0},
    "depletion": {"year1": 0, "year2": 0},
    "amortization_casualty": {"year1": 0, "year2": 0},
    "mortgages_notes_lt1yr": {"year1": 0, "year2": 0},
    "non_ded_te": {"year1": 0, "year2": 0}
  },
  "form_1120s": {
    "k1_ordinary_income_loss": {"year1": 0, "year2": 0},
    "k1_net_rental_income_loss": {"year1": 0, "year2": 0},
    "nonrecurring_income_loss": {"year1": 0, "year2": 0},
    "depreciation": {"year1": 0, "year2": 0},
    "depletion": {"year1": 0, "year2": 0},
    "amortization_casualty": {"year1": 0, "year2": 0},
    "mortgages_notes_lt1yr": {"year1": 0, "year2": 0},
    "non_ded_te": {"year1": 0, "year2": 0}
  },
  "form_1120": {
    "taxable_income": {"year1": 0, "year2": 0},
    "total_tax": {"year1": 0, "year2": 0},
    "nonrecurring_gains_losses": {"year1": 0, "year2": 0},
    "nonrecurring_other_income_loss": {"year1": 0, "year2": 0},
    "depreciation": {"year1": 0, "year2": 0},
    "depletion": {"year1": 0, "year2": 0},
    "amortization_casualty": {"year1": 0, "year2": 0},
    "nol_special_deductions": {"year1": 0, "year2": 0},
    "mortgages_notes_lt1yr": {"year1": 0, "year2": 0},
    "non_ded_te": {"year1": 0, "year2": 0},
    "dividends_paid_to_borrower": {"year1": 0, "year2": 0}
  },
    "notes": "any flags, missing data, or conditions"
  }
]

Return an array even if there is only one business. Only populate sections relevant to each business type. Leave irrelevant sections at 0."""

@app.route("/generate-form-1084", methods=["POST"])
def generate_form_1084():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True) or {}
        documents = body.get("documents", [])
        borrower  = (body.get("borrower") or "Borrower").strip()
        if not documents:
            return jsonify({"error": "No documents provided"}), 400

        # Build content — send tax return PDFs
        content = []
        total_pages = 0
        n_docs = len([d for d in documents if d.get("base64")])
        # Cap per-doc pages tighter when multiple returns uploaded to avoid token overload
        per_doc_limit = 10 if n_docs >= 2 else 15
        total_cap = 35

        for doc in documents:
            b64  = doc.get("base64", "")
            name = doc.get("name", "document.pdf")
            if not b64: continue
            n = name.lower()
            is_tax = any(k in n for k in ["1040", "tax return", "1120", "1065", "k-1", "k1"])
            limit = per_doc_limit if is_tax else 4
            limit = min(limit, total_cap - total_pages)
            if limit <= 0: continue
            try:
                pdf_bytes = base64.b64decode(b64)
                reader    = PdfReader(io.BytesIO(pdf_bytes))
                use       = min(len(reader.pages), limit)
                writer    = PdfWriter()
                for i in range(use): writer.add_page(reader.pages[i])
                buf = io.BytesIO(); writer.write(buf)
                b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                total_pages += use
                print(f"  ~ Form 1084: {name} — {use} pages")
            except Exception as e:
                print(f"  ~ 1084 pdf slice failed: {e}")
            content.append({"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}, "title": name})
        content.append({"type": "text", "text": f"Extract all SE income data for borrower: {borrower}. Return JSON only."})

        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": ANTHROPIC_MODEL_INCOME, "max_tokens": 6000, "system": FORM_1084_SYSTEM, "messages": [{"role": "user", "content": content}]},
            timeout=120,
        )
        r.raise_for_status()
        raw  = r.json()["content"][0]["text"].strip()
        raw  = re.sub(r"^```json\s*|\s*```$", "", raw.strip())
        parsed = json.loads(raw)

        # Normalize to list — one object per business
        businesses = parsed if isinstance(parsed, list) else [parsed]
        print(f"  ~ Form 1084: {len(businesses)} business(es) found for {borrower}")

        generated_files = []

        for idx, data in enumerate(businesses):
            biz  = data.get("business_name", f"Business_{idx+1}")
            btype = data.get("business_type", "unknown")
            y1   = data.get("year1", 2023)
            y2   = data.get("year2", 2024)
            bn   = data.get("borrower_name", borrower)
            own_pct_raw = data.get("ownership_pct", 100)
            own_pct = (own_pct_raw / 100) if own_pct_raw > 1 else own_pct_raw
            print(f"  ~ Form 1084 [{idx+1}]: {biz} | {btype} | {y1}-{y2} | {int(own_pct*100)}%")

            wb = _load_form_1084_blank()
            ws = wb.active
            # Unmerge all cells so we can write to any cell freely
            for merge_range in list(ws.merged_cells.ranges):
                ws.unmerge_cells(str(merge_range))
            # Clear data validations
            from openpyxl.worksheet.datavalidation import DataValidationList
            ws.data_validations = DataValidationList()

            ws.cell(row=1, column=1, value=f"Fannie Mae Cash Flow Analysis — {bn}")
            ws.cell(row=2, column=1, value=f"Business: {biz} | Type: {btype.upper()} | Ownership: {int(own_pct*100)}%")
            ws.cell(row=3, column=4, value=biz)  # business name field

            def v(section, field, yr):
                sec = data.get(section, {})
                if not isinstance(sec, dict): return 0
                val = sec.get(field, {})
                if isinstance(val, dict): val = val.get(yr, 0)
                if val is None: return 0
                try: return float(val) if isinstance(val, float) else int(float(str(val).replace(",","")))
                except: return 0

            # Row mapping matches actual built template layout
            ws.cell(row=4,  column=7, value=y1)   # Tax year header
            ws.cell(row=4,  column=8, value=y2)
            ws.cell(row=7,  column=7, value=v("w2_se_income","year1","year1"))    # W-2 SE
            ws.cell(row=7,  column=8, value=v("w2_se_income","year2","year2"))
            ws.cell(row=9,  column=7, value=v("schedule_b","interest_se","year1"))  # Sch B interest
            ws.cell(row=9,  column=8, value=v("schedule_b","interest_se","year2"))
            ws.cell(row=10, column=7, value=v("schedule_b","dividends_se","year1")) # Sch B dividends
            ws.cell(row=10, column=8, value=v("schedule_b","dividends_se","year2"))
            ws.cell(row=13, column=7, value=v("schedule_c","net_profit_loss","year1"))  # Sch C 3a
            ws.cell(row=13, column=8, value=v("schedule_c","net_profit_loss","year2"))
            ws.cell(row=14, column=7, value=v("schedule_c","nonrecurring_income_loss","year1"))  # 3b
            ws.cell(row=14, column=8, value=v("schedule_c","nonrecurring_income_loss","year2"))
            ws.cell(row=15, column=7, value=v("schedule_c","depletion","year1"))   # 3c
            ws.cell(row=15, column=8, value=v("schedule_c","depletion","year2"))
            ws.cell(row=16, column=7, value=v("schedule_c","depreciation","year1")) # 3d
            ws.cell(row=16, column=8, value=v("schedule_c","depreciation","year2"))
            ws.cell(row=17, column=7, value=v("schedule_c","non_ded_meals","year1")) # 3e
            ws.cell(row=17, column=8, value=v("schedule_c","non_ded_meals","year2"))
            ws.cell(row=18, column=7, value=v("schedule_c","business_use_home","year1")) # 3f
            ws.cell(row=18, column=8, value=v("schedule_c","business_use_home","year2"))
            ws.cell(row=19, column=7, value=v("schedule_c","amortization_casualty","year1")) # 3g
            ws.cell(row=19, column=8, value=v("schedule_c","amortization_casualty","year2"))
            ws.cell(row=20, column=7, value=v("schedule_c","business_miles","year1"))  # 3h miles
            ws.cell(row=20, column=8, value=v("schedule_c","business_miles","year2"))
            ws.cell(row=21, column=7, value=v("schedule_c","mileage_rate","year1"))   # rate
            ws.cell(row=21, column=8, value=v("schedule_c","mileage_rate","year2"))
            ws.cell(row=25, column=7, value=v("schedule_d","recurring_capital_gains","year1")) # 4a
            ws.cell(row=25, column=8, value=v("schedule_d","recurring_capital_gains","year2"))
            ws.cell(row=27, column=7, value=v("schedule_e_royalties","royalties_received","year1")) # 5a
            ws.cell(row=27, column=8, value=v("schedule_e_royalties","royalties_received","year2"))
            ws.cell(row=28, column=7, value=v("schedule_e_royalties","total_expenses","year1"))  # 5b
            ws.cell(row=28, column=8, value=v("schedule_e_royalties","total_expenses","year2"))
            ws.cell(row=29, column=7, value=v("schedule_e_royalties","depletion","year1"))  # 5c
            ws.cell(row=29, column=8, value=v("schedule_e_royalties","depletion","year2"))
            ws.cell(row=32, column=7, value=v("schedule_f","net_farm_profit_loss","year1")) # 6a
            ws.cell(row=32, column=8, value=v("schedule_f","net_farm_profit_loss","year2"))
            ws.cell(row=33, column=7, value=v("schedule_f","nontax_coop_ccc","year1"))  # 6b
            ws.cell(row=33, column=8, value=v("schedule_f","nontax_coop_ccc","year2"))
            ws.cell(row=34, column=7, value=v("schedule_f","nonrecurring_income_loss","year1")) # 6c
            ws.cell(row=34, column=8, value=v("schedule_f","nonrecurring_income_loss","year2"))
            ws.cell(row=35, column=7, value=v("schedule_f","depreciation","year1"))  # 6d
            ws.cell(row=35, column=8, value=v("schedule_f","depreciation","year2"))
            ws.cell(row=36, column=7, value=v("schedule_f","amortization_casualty_depletion","year1")) # 6e
            ws.cell(row=36, column=8, value=v("schedule_f","amortization_casualty_depletion","year2"))
            ws.cell(row=37, column=7, value=v("schedule_f","business_use_home","year1"))  # 6f
            ws.cell(row=37, column=8, value=v("schedule_f","business_use_home","year2"))
            ws.cell(row=41, column=7, value=v("form_1065","k1_ordinary_income_loss","year1"))  # 7a
            ws.cell(row=41, column=8, value=v("form_1065","k1_ordinary_income_loss","year2"))
            ws.cell(row=42, column=7, value=v("form_1065","k1_net_rental_income_loss","year1")) # 7b
            ws.cell(row=42, column=8, value=v("form_1065","k1_net_rental_income_loss","year2"))
            ws.cell(row=43, column=7, value=v("form_1065","k1_guaranteed_payments","year1"))   # 7c
            ws.cell(row=43, column=8, value=v("form_1065","k1_guaranteed_payments","year2"))
            ws.cell(row=44, column=7, value=v("form_1065","ordinary_loss_other_partnerships","year1")) # 8a
            ws.cell(row=44, column=8, value=v("form_1065","ordinary_loss_other_partnerships","year2"))
            ws.cell(row=45, column=7, value=v("form_1065","nonrecurring_income_loss","year1")) # 8b
            ws.cell(row=45, column=8, value=v("form_1065","nonrecurring_income_loss","year2"))
            ws.cell(row=46, column=7, value=v("form_1065","depreciation","year1"))  # 8c
            ws.cell(row=46, column=8, value=v("form_1065","depreciation","year2"))
            ws.cell(row=47, column=7, value=v("form_1065","depletion","year1"))    # 8d
            ws.cell(row=47, column=8, value=v("form_1065","depletion","year2"))
            ws.cell(row=48, column=7, value=v("form_1065","amortization_casualty","year1"))  # 8e
            ws.cell(row=48, column=8, value=v("form_1065","amortization_casualty","year2"))
            ws.cell(row=49, column=7, value=v("form_1065","mortgages_notes_lt1yr","year1"))  # 8f
            ws.cell(row=49, column=8, value=v("form_1065","mortgages_notes_lt1yr","year2"))
            ws.cell(row=50, column=7, value=v("form_1065","non_ded_te","year1"))   # 8g
            ws.cell(row=50, column=8, value=v("form_1065","non_ded_te","year2"))
            ws.cell(row=52, column=7, value=own_pct)  # ownership %
            ws.cell(row=52, column=8, value=own_pct)
            ws.cell(row=56, column=7, value=v("form_1120s","k1_ordinary_income_loss","year1"))  # 9a
            ws.cell(row=56, column=8, value=v("form_1120s","k1_ordinary_income_loss","year2"))
            ws.cell(row=57, column=7, value=v("form_1120s","k1_net_rental_income_loss","year1")) # 9b
            ws.cell(row=57, column=8, value=v("form_1120s","k1_net_rental_income_loss","year2"))
            ws.cell(row=58, column=7, value=v("form_1120s","nonrecurring_income_loss","year1")) # 10a
            ws.cell(row=58, column=8, value=v("form_1120s","nonrecurring_income_loss","year2"))
            ws.cell(row=59, column=7, value=v("form_1120s","depreciation","year1"))  # 10b
            ws.cell(row=59, column=8, value=v("form_1120s","depreciation","year2"))
            ws.cell(row=60, column=7, value=v("form_1120s","depletion","year1"))    # 10c
            ws.cell(row=60, column=8, value=v("form_1120s","depletion","year2"))
            ws.cell(row=61, column=7, value=v("form_1120s","amortization_casualty","year1")) # 10d
            ws.cell(row=61, column=8, value=v("form_1120s","amortization_casualty","year2"))
            ws.cell(row=62, column=7, value=v("form_1120s","mortgages_notes_lt1yr","year1")) # 10e
            ws.cell(row=62, column=8, value=v("form_1120s","mortgages_notes_lt1yr","year2"))
            ws.cell(row=63, column=7, value=v("form_1120s","non_ded_te","year1"))   # 10f
            ws.cell(row=63, column=8, value=v("form_1120s","non_ded_te","year2"))
            ws.cell(row=65, column=7, value=own_pct)  # ownership %
            ws.cell(row=65, column=8, value=own_pct)
            ws.cell(row=69, column=7, value=v("form_1120","taxable_income","year1"))  # 11a
            ws.cell(row=69, column=8, value=v("form_1120","taxable_income","year2"))
            ws.cell(row=70, column=7, value=v("form_1120","total_tax","year1"))   # 11b
            ws.cell(row=70, column=8, value=v("form_1120","total_tax","year2"))
            ws.cell(row=71, column=7, value=v("form_1120","nonrecurring_gains_losses","year1")) # 11c
            ws.cell(row=71, column=8, value=v("form_1120","nonrecurring_gains_losses","year2"))
            ws.cell(row=72, column=7, value=v("form_1120","nonrecurring_other_income_loss","year1")) # 11d
            ws.cell(row=72, column=8, value=v("form_1120","nonrecurring_other_income_loss","year2"))
            ws.cell(row=73, column=7, value=v("form_1120","depreciation","year1"))  # 11e
            ws.cell(row=73, column=8, value=v("form_1120","depreciation","year2"))
            ws.cell(row=74, column=7, value=v("form_1120","depletion","year1"))    # 11f
            ws.cell(row=74, column=8, value=v("form_1120","depletion","year2"))
            ws.cell(row=75, column=7, value=v("form_1120","amortization_casualty","year1")) # 11g
            ws.cell(row=75, column=8, value=v("form_1120","amortization_casualty","year2"))
            ws.cell(row=76, column=7, value=v("form_1120","nol_special_deductions","year1")) # 11h
            ws.cell(row=76, column=8, value=v("form_1120","nol_special_deductions","year2"))
            ws.cell(row=77, column=7, value=v("form_1120","mortgages_notes_lt1yr","year1")) # 11i
            ws.cell(row=77, column=8, value=v("form_1120","mortgages_notes_lt1yr","year2"))
            ws.cell(row=78, column=7, value=v("form_1120","non_ded_te","year1"))   # 11j
            ws.cell(row=78, column=8, value=v("form_1120","non_ded_te","year2"))
            ws.cell(row=80, column=7, value=v("form_1120","dividends_paid_to_borrower","year1")) # 11l
            ws.cell(row=80, column=8, value=v("form_1120","dividends_paid_to_borrower","year2"))

            # Save directly to BytesIO
            xlsx_buf = io.BytesIO()
            wb.save(xlsx_buf)
            xlsx_buf.seek(0)
            file_bytes = xlsx_buf.getvalue()

            # Verify the file is valid before appending
            try:
                from openpyxl import load_workbook as _lw_verify
                _lw_verify(io.BytesIO(file_bytes))
                print(f"  ~ Form 1084 verified OK: {len(file_bytes)} bytes")
            except Exception as verify_err:
                print(f"  ~ Form 1084 verify FAILED: {verify_err} — skipping this business")
                continue

            safe_biz = re.sub(r"[^A-Za-z0-9_]", "_", biz)[:30]
            fname = f"Form_1084_{borrower.replace(' ','_').replace(',','')}_{safe_biz}.xlsx"
            generated_files.append((file_bytes, fname))

        # Single business → return file directly
        if len(generated_files) == 1:
            file_bytes, fname = generated_files[0]
            print(f"  OK Form 1084: {fname}")
            return send_file(
                io.BytesIO(file_bytes),
                as_attachment=True,
                download_name=fname,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        # Multiple businesses → zip in memory
        import zipfile as _zf
        zip_buf = io.BytesIO()
        with _zf.ZipFile(zip_buf, "w", _zf.ZIP_DEFLATED) as zf:
            for file_bytes, fname in generated_files:
                zf.writestr(fname, file_bytes)
        zip_buf.seek(0)
        zip_name = f"Form_1084_{borrower.replace(' ','_').replace(',','')}_all_businesses.zip"
        print(f"  OK Form 1084: {len(generated_files)} files — {zip_name}")
        return send_file(zip_buf, as_attachment=True, download_name=zip_name, mimetype="application/zip")


    except json.JSONDecodeError as e:
        return jsonify({"error": f"Could not parse SE income data: {e}"}), 400
    except Exception as e:
        print(f"  ERR /generate-form-1084: {e}")
        return jsonify({"error": str(e)}), 500




# ── /generate-form-1084-pdf route ────────────────────────────
FORM_1084_PDF_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "Form_1084.pdf")

# Field ID mapping: (year1_field, year2_field)
FORM_1084_FIELD_MAP = {
    "w2_se":           ("W-2 Income from Self-Employment",         "W-2 Income from Self-Employment_1"),
    "sch_b_interest":  ("Schedule B \u2013 Interest and Ordinary Dividends", "Schedule B \u2013 Interest and Ordinary Dividends_1"),
    "sch_b_dividends": ("Dividends from Self-Employment",          "Dividends from Self-Employment_2"),
    "sch_c_profit":    ("Net Profit or (Loss)",                    "Net Profit or (Loss)_1"),
    "sch_c_nonrec":    ("Nonrecurring Other (Income) Loss/Expenses", "Nonrecurring Other (Income) Loss/Expenses_1"),
    "sch_c_depletion": ("Depletion",                               "Depletion_1"),
    "sch_c_deprec":    ("Depreciation",                            "Depreciation_1"),
    "sch_c_meals":     ("Non-deductible Travel and Meals Expenses", "Non-deductible Travel and Meals Expenses_1"),
    "sch_c_home":      ("Business Use of Home",                    "Business Use of Home_1"),
    "sch_c_amort":     ("Amortization/Casualty Loss",              "Amortization/Casualty Loss_1"),
    "sch_d_gains":     ("Recurring Capital Gains",                 "Recurring Capital Gains_1"),
    "sch_e_royalties": ("Royalties Received",                      "Royalties Received_1"),
    "sch_e_expenses":  ("Total Expenses",                          "Total Expenses_1"),
    "sch_e_depletion": ("Depletion_2",                             "Depletion_3"),
    "sch_f_farm":      ("Net Farm Profit or (Loss)",               "Net Farm Profit or (Loss)_1"),
    "sch_f_coop":      ("Non-Tax Portion Ongoing Coop and CCC Payments", "Non-Tax Portion Ongoing Coop and CCC Payments_1"),
    "sch_f_nonrec":    ("Nonrecurring Other (Income) Loss_1",      "Nonrecurring Other (Income) Loss_2"),
    "sch_f_deprec":    ("Depreciation_2",                          "Depreciation_3"),
    "sch_f_amort":     ("Amortization/Casualty Loss/Depletion1",   "Amortization/Casualty Loss/Depletion2"),
    "sch_f_home":      ("Business Use of Home_2",                  "Business Use of Home_3"),
    "k1_1065_ordinary":("Ordinary Income (Loss)_1",                "Ordinary Income (Loss)_2"),
    "k1_1065_rental":  ("Net Rental Real Estate; Other Net Income (Loss)_11", "Net Rental Real Estate; Other Net Income (Loss)_12"),
    "k1_1065_guar":    ("Guaranteed Payments to Partner_1",        "Guaranteed Payments to Partner_2"),
    "f1065_other_pt":  ("Ordinary (Income) Loss from Other Partnerships", "Ordinary (Income) Loss from Other Partnerships_1"),
    "f1065_nonrec":    ("Nonrecurring Other (Income) Los_2",       "Nonrecurring Other (Income) Loss_22"),
    "f1065_deprec":    ("Depreciation_4",                          "Depreciation_5"),
    "f1065_depletion": ("Depletion_4",                             "Depletion_5"),
    "f1065_amort":     ("Amortization/Casualty Loss_2",            "Amortization/Casualty Loss_3"),
    "f1065_notes":     ("Mortgages or Notes Payable in Less than 1 Year", "Mortgages or Notes Payable in Less than 1 Year_1"),
    "f1065_te":        ("Non-deductible Travel and Entertainment Expenses", "Non-deductible Travel and Entertainment Expenses_1"),
    "f1065_subtotal":  ("Subtotal",                                "Subtotal_1"),
    "f1065_total":     ("Total Form 1065",                         "Total Form 1065_1"),
    "k1_1120s_ordinary":("Ordinary Income (Loss)",                 "Ordinary Income (Loss)_3"),
    "k1_1120s_rental": ("Net Rental Real Estate Other Net Rental Income Loss", "Net Rental Real Estate; Other Net Rental Income (Loss)_1"),
    "f1120s_nonrec":   ("Nonrecurring Other (Income) Loss",        "Nonrecurring Other (Income) Loss_3"),
    "f1120s_deprec":   ("Depreciation_6",                          "Depreciation_7"),
    "f1120s_depletion":("Depletion_6",                             "Depletion_7"),
    "f1120s_notes":    ("Mortgages or Notes Payable in Less than 1 Year_2", "Mortgages or Notes Payable in Less than 1 Year_3"),
    "f1120s_te":       ("Non-deductible Travel and Entertainment Expenses1_3", "Non-deductible Travel and Entertainment Expenses1_4"),
    "f1120s_subtotal": ("Subtotal_3",                              "Subtotal_4"),
    "f1120s_total":    ("Total Form 1120S_1",                      "Total Form 1120S"),
    "f1120_tax":       ("Total Tax",                               "Total Tax_1"),
    "f1120_gains":     ("Nonrecurring (Gains) Losses_11",          "Nonrecurring (Gains) Losses_12"),
    "f1120_nonrec":    ("Nonrecurring Other (Income) Loss_11",     "Nonrecurring Other (Income) Loss_12"),
    "f1120_deprec":    ("Depreciation_8",                          "Depreciation_9"),
    "f1120_depletion": ("Depletion_8",                             "Depletion_9"),
    "f1120_amort":     ("Amortization/Casualty Loss_5",            "Amortization/Casualty Loss_6"),
    "f1120_nol":       ("Net Operating Loss and Special Deductions", "Net Operating Loss and Special Deductions_1"),
    "f1120_notes":     ("Mortgages or Notes Payable in Less than 1 Year_4", "Mortgages or Notes Payable in Less than 1 Year_5"),
    "f1120_te":        ("Non-deductible Travel and Entertainment Expenses_3", "Non-deductible Travel and Entertainment Expenses_4"),
    "f1120_subtotal":  ("Subtotal_5",                              "Subtotal_6"),
    "f1120_dividends": ("Less: Dividends Paid to Borrower",        "Less: Dividends Paid to Borrower_1"),
    "f1120_total":     ("Total Form 1120",                         "Total Form 1120_1"),
}

def _fmt(val):
    """Format a number for PDF form field — empty string if zero."""
    if val is None or val == 0:
        return ""
    return f"{val:,.2f}" if isinstance(val, float) else str(val)

@app.route("/generate-form-1084-pdf", methods=["POST"])
def generate_form_1084_pdf():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True) or {}
        documents = body.get("documents", [])
        borrower  = (body.get("borrower") or "Borrower").strip()
        if not documents:
            return jsonify({"error": "No documents provided"}), 400

        # Build content — send tax return PDFs
        content = []
        total_pages = 0
        for doc in documents:
            b64  = doc.get("base64", "")
            name = doc.get("name", "document.pdf")
            if not b64: continue
            n = name.lower()
            limit = 20 if ("1040" in n or "tax return" in n or "1120" in n or "1065" in n or "k-1" in n or "k1" in n) else 6
            limit = min(limit, 80 - total_pages)
            if limit <= 0: continue
            try:
                pdf_bytes = base64.b64decode(b64)
                reader    = PdfReader(io.BytesIO(pdf_bytes))
                use       = min(len(reader.pages), limit)
                writer    = PdfWriter()
                for i in range(use): writer.add_page(reader.pages[i])
                buf = io.BytesIO(); writer.write(buf)
                b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                total_pages += use
            except Exception as e:
                print(f"  ~ 1084 pdf slice failed: {e}")
            content.append({"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}, "title": name})
        content.append({"type": "text", "text": f"Extract all SE income data for borrower: {borrower}. Return JSON only."})

        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": ANTHROPIC_MODEL_INCOME, "max_tokens": 6000, "system": FORM_1084_SYSTEM, "messages": [{"role": "user", "content": content}]},
            timeout=120,
        )
        r.raise_for_status()
        raw     = r.json()["content"][0]["text"].strip()
        raw     = re.sub(r"^```json\s*|\s*```$", "", raw.strip())
        parsed  = json.loads(raw)
        businesses = parsed if isinstance(parsed, list) else [parsed]
        print(f"  ~ Form 1084 PDF: {len(businesses)} business(es) for {borrower}")

        import zipfile as _zf
        pdf_files = []

        for idx, data in enumerate(businesses):
            biz   = data.get("business_name", f"Business_{idx+1}")
            y1    = data.get("year1", 2023)
            y2    = data.get("year2", 2024)
            bn    = data.get("borrower_name", borrower)
            own_pct_raw = data.get("ownership_pct", 100)
            own_pct = int(own_pct_raw if own_pct_raw <= 100 else own_pct_raw)
            print(f"  ~ Form 1084 PDF [{idx+1}]: {biz} | {data.get('business_type')} | {y1}-{y2}")

            def v(section, field, yr):
                sec = data.get(section, {})
                if not isinstance(sec, dict): return 0
                val = sec.get(field, {})
                if isinstance(val, dict): val = val.get(yr, 0)
                if val is None: return 0
                try: return float(val) if isinstance(val, float) else int(float(str(val).replace(",","")))
                except: return 0

            # Build AcroForm field values
            fields_data = {
                "Borrower Name":        bn,
                "Business Name optional": biz,
                "Year":                 str(y1),
                "Year_2":               str(y2),
                "Year_3":               str(y1),
                "Year_4":               str(y2),
                "Year_5":               str(y1),
                "Year_6":               str(y2),
                "Year 1":               str(y1),
                "Year 2":               str(y2),
                "Year 1_2":             str(y1),
                "Year 2_2":             str(y2),
            }

            # Helper to add year1/year2 values
            def add_field(key, section, field):
                f1, f2 = FORM_1084_FIELD_MAP.get(key, (None, None))
                if f1: fields_data[f1] = _fmt(v(section, field, "year1"))
                if f2: fields_data[f2] = _fmt(v(section, field, "year2"))

            add_field("w2_se",           "w2_se_income",        "year1")
            add_field("sch_b_interest",  "schedule_b",          "interest_se")
            add_field("sch_b_dividends", "schedule_b",          "dividends_se")
            add_field("sch_c_profit",    "schedule_c",          "net_profit_loss")
            add_field("sch_c_nonrec",    "schedule_c",          "nonrecurring_income_loss")
            add_field("sch_c_depletion", "schedule_c",          "depletion")
            add_field("sch_c_deprec",    "schedule_c",          "depreciation")
            add_field("sch_c_meals",     "schedule_c",          "non_ded_meals")
            add_field("sch_c_home",      "schedule_c",          "business_use_home")
            add_field("sch_c_amort",     "schedule_c",          "amortization_casualty")
            add_field("sch_d_gains",     "schedule_d",          "recurring_capital_gains")
            add_field("sch_e_royalties", "schedule_e_royalties","royalties_received")
            add_field("sch_e_expenses",  "schedule_e_royalties","total_expenses")
            add_field("sch_e_depletion", "schedule_e_royalties","depletion")
            add_field("sch_f_farm",      "schedule_f",          "net_farm_profit_loss")
            add_field("sch_f_coop",      "schedule_f",          "nontax_coop_ccc")
            add_field("sch_f_nonrec",    "schedule_f",          "nonrecurring_income_loss")
            add_field("sch_f_deprec",    "schedule_f",          "depreciation")
            add_field("sch_f_amort",     "schedule_f",          "amortization_casualty_depletion")
            add_field("sch_f_home",      "schedule_f",          "business_use_home")
            add_field("k1_1065_ordinary","form_1065",           "k1_ordinary_income_loss")
            add_field("k1_1065_rental",  "form_1065",           "k1_net_rental_income_loss")
            add_field("k1_1065_guar",    "form_1065",           "k1_guaranteed_payments")
            add_field("f1065_other_pt",  "form_1065",           "ordinary_loss_other_partnerships")
            add_field("f1065_nonrec",    "form_1065",           "nonrecurring_income_loss")
            add_field("f1065_deprec",    "form_1065",           "depreciation")
            add_field("f1065_depletion", "form_1065",           "depletion")
            add_field("f1065_amort",     "form_1065",           "amortization_casualty")
            add_field("f1065_notes",     "form_1065",           "mortgages_notes_lt1yr")
            add_field("f1065_te",        "form_1065",           "non_ded_te")
            add_field("k1_1120s_ordinary","form_1120s",         "k1_ordinary_income_loss")
            add_field("k1_1120s_rental", "form_1120s",         "k1_net_rental_income_loss")
            add_field("f1120s_nonrec",   "form_1120s",          "nonrecurring_income_loss")
            add_field("f1120s_deprec",   "form_1120s",          "depreciation")
            add_field("f1120s_depletion","form_1120s",          "depletion")
            add_field("f1120s_notes",    "form_1120s",          "mortgages_notes_lt1yr")
            add_field("f1120s_te",       "form_1120s",          "non_ded_te")
            add_field("f1120_tax",       "form_1120",           "total_tax")
            add_field("f1120_gains",     "form_1120",           "nonrecurring_gains_losses")
            add_field("f1120_nonrec",    "form_1120",           "nonrecurring_other_income_loss")
            add_field("f1120_deprec",    "form_1120",           "depreciation")
            add_field("f1120_depletion", "form_1120",           "depletion")
            add_field("f1120_amort",     "form_1120",           "amortization_casualty")
            add_field("f1120_nol",       "form_1120",           "nol_special_deductions")
            add_field("f1120_notes",     "form_1120",           "mortgages_notes_lt1yr")
            add_field("f1120_te",        "form_1120",           "non_ded_te")
            add_field("f1120_dividends", "form_1120",           "dividends_paid_to_borrower")

            # Fill PDF using pypdf AcroForm
            reader = PdfReader(FORM_1084_PDF_PATH)
            writer = PdfWriter()
            writer.append(reader)
            writer.update_page_form_field_values(writer.pages[0], fields_data, auto_regenerate=False)
            for pg in range(1, len(writer.pages)):
                writer.update_page_form_field_values(writer.pages[pg], fields_data, auto_regenerate=False)

            pdf_buf = io.BytesIO()
            writer.write(pdf_buf)
            pdf_buf.seek(0)
            pdf_bytes_out = pdf_buf.getvalue()

            safe_biz = re.sub(r"[^A-Za-z0-9_]", "_", biz)[:30]
            fname = f"Form_1084_{borrower.replace(' ','_').replace(',','')}_{safe_biz}.pdf"
            pdf_files.append((pdf_bytes_out, fname))
            print(f"  OK Form 1084 PDF: {fname} ({len(pdf_bytes_out)} bytes)")

        # Single file → return directly
        if len(pdf_files) == 1:
            file_bytes, fname = pdf_files[0]
            return send_file(io.BytesIO(file_bytes), as_attachment=True, download_name=fname, mimetype="application/pdf")

        # Multiple → zip
        import zipfile as _zf
        zip_buf = io.BytesIO()
        with _zf.ZipFile(zip_buf, "w", _zf.ZIP_DEFLATED) as zf:
            for file_bytes, fname in pdf_files:
                zf.writestr(fname, file_bytes)
        zip_buf.seek(0)
        zip_name = f"Form_1084_{borrower.replace(' ','_').replace(',','')}_all_businesses.zip"
        return send_file(zip_buf, as_attachment=True, download_name=zip_name, mimetype="application/zip")

    except Exception as e:
        print(f"  ERR /generate-form-1084-pdf: {e}")
        return jsonify({"error": str(e)}), 500


# ── /generate-form-1038 route ─────────────────────────────────
FORM_1038_BLANK = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "Form_1038a_blank.xlsx")

FORM_1038_SYSTEM = """You are a mortgage underwriter completing FNMA Form 1038 Rental Income Worksheet.
Extract rental income data from the provided tax returns (Schedule E) and/or lease agreements.

CRITICAL INSTRUCTIONS:
1. Find EVERY rental property listed on Schedule E — include all properties across all pages
2. IMPORTANT — there may be TWO Schedule E sections in the return:
   - A "Two Year Comparison Report" (preparer summary) — DO NOT use this for Fair Rental Days
   - The actual IRS Schedule E form pages — USE THESE for Fair Rental Days
   Look for the actual IRS Schedule E form which has:
   - Section 1a: Physical address of each property (A, B, C up to 3 per page)
   - Section 1b: Fair Rental Days and Personal Use Days columns
   - Lines 3-20: Income and expense detail per property
   For each property find:
   - Line 3:  Rents received (A1)
   - Line 20: Total expenses (A2)
   - Line 9:  Insurance (A3)
   - Line 12: Mortgage interest paid (A4)
   - Line 16: Taxes (A5)
   - Line 19: HOA dues (A6) — ONLY if supporting statement confirms 100% HOA. Otherwise 0.
   - Line 18: Depreciation (A7)
   - Line 17: Utilities — do NOT add back. Stays in A2 total expenses. Utilities are a legitimate recurring operating expense per Form 1038.
   - Line 18: Depreciation (A7)
   - Line 19: "Other" — add to A6 ONLY if supporting statement confirms 100% HOA.
             Amortization from Line 19 is NOT an allowed add-back on Form 1038.
             If mixed or unknown → do NOT add back, leave in A2.
3. Use the MOST RECENT year's Schedule E (2025 if available, otherwise 2024)
4. A10_pitia should be 0 unless you have the actual mortgage statement showing PITIA

Return a JSON object with this exact structure — no other text:
{
  "borrower_name": "Last, First",
  "tax_year": 2025,
  "properties": [
    {
      "address": "Full property address from Schedule E",
      "fair_rental_days": 365,
      "months_in_service": 12,
      "method": "schedule_e",
      "A1_rents_received": 0,
      "A2_total_expenses": 0,
      "A3_insurance": 0,
      "A4_mortgage_interest": 0,
      "A5_taxes": 0,
      "A6_hoa_dues": 0,
      "A7_depreciation": 0,
      "A8_extraordinary_expense": 0,
      "A10_pitia": 0,
      "notes": "any flags or missing data"
    }
  ]
}

- months_in_service = fair_rental_days / 30 (round to 1 decimal). If Fair Rental Days not found, use 12
- Extract EXACT figures — do not round or estimate
- Return ONLY valid JSON, no markdown, no other text"""

@app.route("/generate-form-1038", methods=["POST"])
def generate_form_1038():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True) or {}
        documents = body.get("documents", [])
        borrower  = (body.get("borrower") or "Borrower").strip()
        if not documents:
            return jsonify({"error": "No documents provided"}), 400

        content = []
        total_pages = 0
        for doc in documents:
            b64  = doc.get("base64","")
            name = doc.get("name","document.pdf")
            if not b64: continue
            n = name.lower()
            if "1040" in n or "tax return" in n or "schedule e" in n:
                # Scan all pages, deduplicate by content hash, rasterize unique Schedule E pages
                try:
                    import tempfile as _tf, subprocess as _sp, glob as _glob, os as _os, hashlib as _hl
                    pdf_bytes = base64.b64decode(b64)
                    reader = PdfReader(io.BytesIO(pdf_bytes))
                    total_doc_pages = len(reader.pages)

                    # Find all Schedule E pages, deduplicate by text hash
                    sch_e_pages = []
                    seen_hashes = set()
                    for pg_idx in range(min(total_doc_pages, 300)):
                        try:
                            pg_text = reader.pages[pg_idx].extract_text() or ""
                            pg_upper = pg_text.upper()
                            is_sch_e = (
                                ("SCHEDULE E" in pg_upper or "SUPPLEMENTAL INCOME" in pg_upper) and
                                "TWO YEAR" not in pg_upper and
                                "COMPARISON" not in pg_upper
                            )
                            if is_sch_e:
                                pg_hash = _hl.md5(pg_text.encode()).hexdigest()
                                if pg_hash not in seen_hashes:
                                    seen_hashes.add(pg_hash)
                                    sch_e_pages.append(pg_idx)
                        except:
                            pass

                    print(f"  ~ Form 1038: {len(sch_e_pages)} unique Schedule E pages in {total_doc_pages}-pg return: {[p+1 for p in sch_e_pages[:12]]}")

                    if not sch_e_pages:
                        sch_e_pages = list(range(29, min(45, total_doc_pages)))
                        print(f"  ~ Form 1038: fallback pages 30-45")

                    # Extract to temp PDF then rasterize as images
                    pdf_tmp = _tf.NamedTemporaryFile(suffix=".pdf", delete=False)
                    writer = PdfWriter()
                    for pg_idx in sch_e_pages[:12]:
                        writer.add_page(reader.pages[pg_idx])
                    writer.write(pdf_tmp)
                    pdf_tmp.close()

                    img_prefix = _tf.mktemp()
                    _sp.run(["pdftoppm", "-jpeg", "-r", "120", pdf_tmp.name, img_prefix],
                            capture_output=True, timeout=60)
                    img_files = sorted(_glob.glob(img_prefix + "*.jpg"))
                    print(f"  ~ Form 1038: rasterized {len(img_files)} images")

                    for img_path in img_files[:12]:
                        with open(img_path, "rb") as f_img:
                            img_b64 = base64.b64encode(f_img.read()).decode("ascii")
                        content.append({"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": img_b64}})
                        _os.unlink(img_path)
                    _os.unlink(pdf_tmp.name)
                    total_pages += len(img_files)
                    b64 = None
                except Exception as e:
                    print(f"  ~ Form 1038 rasterize failed: {e}")
                    b64 = None
            elif "lease" in n or "1007" in n:
                try:
                    pdf_bytes = base64.b64decode(b64)
                    reader = PdfReader(io.BytesIO(pdf_bytes))
                    use = min(10, len(reader.pages))
                    writer = PdfWriter()
                    for i in range(use): writer.add_page(reader.pages[i])
                    buf = io.BytesIO(); writer.write(buf)
                    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                    total_pages += use
                except: b64 = None
            else:
                try:
                    pdf_bytes = base64.b64decode(b64)
                    reader = PdfReader(io.BytesIO(pdf_bytes))
                    use = min(4, len(reader.pages))
                    writer = PdfWriter()
                    for i in range(use): writer.add_page(reader.pages[i])
                    buf = io.BytesIO(); writer.write(buf)
                    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                    total_pages += use
                except: b64 = None
            if b64 is not None:
                content.append({"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": b64}, "title": name})
        content.append({"type": "text", "text": f"Extract all rental property data for borrower: {borrower}. Return JSON only."})

        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": ANTHROPIC_MODEL, "max_tokens": 2000, "system": FORM_1038_SYSTEM, "messages": [{"role": "user", "content": content}]},
            timeout=120,
        )
        r.raise_for_status()
        raw  = r.json()["content"][0]["text"].strip()
        raw  = re.sub(r"^```json\s*|\s*```$", "", raw.strip())
        data = json.loads(raw)
        print(f"  ~ Form 1038 extracted {len(data.get('properties',[]))} properties")
        for p in data.get('properties',[]):
            print(f"    {p.get('address','')} | fair_rental_days={p.get('fair_rental_days')} | months={p.get('months_in_service')} | rents={p.get('A1_rents_received')}")

        wb = load_workbook(FORM_1038_BLANK)
        ws = wb.active

        # Remove all data validations — they block decimal months and PITIA entry
        ws.data_validations.dataValidation.clear()

        props         = data.get("properties", [])
        borrower_name = data.get("borrower_name", borrower)

        # Property columns F,G,H,I = cols 6,7,8,9 (verified from template mapping)
        prop_cols = list(range(6, 16))  # cols F-O = 10 properties

        # Write borrower name to title row (B2 is merged B2:I2)
        ws.cell(row=1, column=2, value=f"Rental Income Worksheet — {borrower_name}")

        for i, prop in enumerate(props[:10]):
            col = prop_cols[i]
            # Row 3: property address (F3,G3,H3,I3)
            ws.cell(row=3,  column=col, value=prop.get("address",""))
            # Row 8: months in service
            ws.cell(row=8,  column=col, value=prop.get("months_in_service", 12))
            # Calculate months from fair_rental_days — cap at 12 per FNMA guidelines
            fair_days = prop.get("fair_rental_days", 0)
            if fair_days and fair_days > 0:
                months = min(12, round(fair_days / 30, 1))
            else:
                months = min(12, prop.get("months_in_service", 12) or 12)
            if months <= 0:
                months = 12
            # Use integer if whole number (cleaner display, avoids Excel validation issues)
            if months == int(months):
                months = int(months)
            if prop.get("method","schedule_e") == "schedule_e":
                a1 = prop.get("A1_rents_received", 0)
                a2 = prop.get("A2_total_expenses", 0)
                a3 = prop.get("A3_insurance", 0)
                a4 = prop.get("A4_mortgage_interest", 0)
                a5 = prop.get("A5_taxes", 0)
                a6 = prop.get("A6_hoa_dues", 0)
                a7 = prop.get("A7_depreciation", 0)
                a8 = prop.get("A8_extraordinary_expense", 0) or 0
                a10 = prop.get("A10_pitia", 0)
                from openpyxl.utils import get_column_letter
                cl = get_column_letter(col)
                ws.cell(row=11, column=col, value=a1)
                ws.cell(row=12, column=col, value=a2)
                ws.cell(row=13, column=col, value=a3)
                ws.cell(row=14, column=col, value=a4)
                ws.cell(row=15, column=col, value=a5)
                ws.cell(row=16, column=col, value=a6)
                ws.cell(row=18, column=col, value=a7)
                ws.cell(row=19, column=col, value=a8)
                ws.cell(row=23, column=col, value=a10)
                # Write Excel formulas so A6, A8, A10 adjustments auto-recalculate
                ws.cell(row=20, column=col, value=f"={cl}11-{cl}12+{cl}13+{cl}14+{cl}15+{cl}16+{cl}18+{cl}19")
                ws.cell(row=21, column=col, value=months)
                ws.cell(row=22, column=col, value=f"=IF({cl}21=0,0,{cl}20/{cl}21)")
                ws.cell(row=25, column=col, value=f"={cl}22-{cl}23")
            else:
                b1 = prop.get("B1_gross_monthly_rent", 0)
                b3 = prop.get("A10_pitia", 0)
                ws.cell(row=28, column=col, value=b1)
                ws.cell(row=33, column=col, value=b3)
                adjusted = round(b1 * 0.75, 2)
                result   = round(adjusted - b3, 2)
                ws.cell(row=32, column=col, value=adjusted)
                ws.cell(row=34, column=col, value=result)

        # Write Step 3 summary totals
        # Calculate results from raw data (not cell values which are now formulas)
        all_results = []
        for i, prop in enumerate(props[:10]):
            col = prop_cols[i]
            months_val = prop.get("months_in_service", 12) or 12
            if prop.get("method","schedule_e") == "schedule_e":
                a1 = prop.get("A1_rents_received", 0) or 0
                a2 = prop.get("A2_total_expenses", 0) or 0
                a3 = prop.get("A3_insurance", 0) or 0
                a4 = prop.get("A4_mortgage_interest", 0) or 0
                a5 = prop.get("A5_taxes", 0) or 0
                a6 = prop.get("A6_hoa_dues", 0) or 0
                a7 = prop.get("A7_depreciation", 0) or 0
                a8 = prop.get("A8_extraordinary_expense", 0) or 0
                a10 = prop.get("A10_pitia", 0) or 0
                adjusted = a1 - a2 + a3 + a4 + a5 + a6 + a7 + a8
                monthly = round(adjusted / months_val, 2) if months_val else 0
                all_results.append(round(monthly - a10, 2))
            else:
                b1 = prop.get("B1_gross_monthly_rent", 0) or 0
                b3 = prop.get("A10_pitia", 0) or 0
                all_results.append(round(b1 * 0.75 - b3, 2))
        # Build Step 3 formula summing all result cells (row 25)
        from openpyxl.utils import get_column_letter as _gcl
        result_refs = ",".join([_gcl(prop_cols[i]) + "25" for i in range(min(len(props), 10))])
        if result_refs:
            ws.cell(row=36, column=6, value=f"=IF(SUM({result_refs})>0,SUM({result_refs}),"")")
            ws.cell(row=37, column=6, value=f"=IF(SUM({result_refs})<0,SUM({result_refs}),"")")
        total = round(sum(all_results), 2)
        print(f"  ~ Form 1038 Step 3 total: {total}")

        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        wb.save(tmp.name); tmp.close()

        filename = f"Form_1038_{borrower.replace(' ','_').replace(',','')}.xlsx"
        print(f"  OK Form 1038 generated for {borrower} — {len(props)} properties")
        return send_file(tmp.name, as_attachment=True, download_name=filename,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    except json.JSONDecodeError as e:
        return jsonify({"error": f"Could not parse rental data: {e}"}), 400
    except Exception as e:
        print(f"  ERR /generate-form-1038: {e}")
        return jsonify({"error": str(e)}), 500


# ── /generate-live-file route ────────────────────────────────
TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")

def fill_docx_template(template_path, field_map):
    """Fill a .docx template by replacing {{PLACEHOLDER}} tokens in XML. Returns bytes of filled docx."""
    import io, zipfile, re as _re
    with open(template_path, 'rb') as f:
        template_bytes = f.read()
    in_buf  = io.BytesIO(template_bytes)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(in_buf, 'r') as zin:
        with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in ('word/document.xml', 'word/header1.xml', 'word/footer1.xml'):
                    xml_str = data.decode('utf-8')

                    # Step 1: Collapse split placeholders.
                    # Word splits runs unpredictably — strip XML tags from within {{ ... }} spans.
                    tag_re = _re.compile(r'<[^>]+>')
                    def collapse_placeholders(xml):
                        def strip_tags(m):
                            inner = tag_re.sub('', m.group(1))
                            inner = inner.strip()
                            if _re.match(r'^[A-Z0-9_]+$', inner):
                                return '{{' + inner + '}}'
                            return m.group(0)
                        return _re.sub(r'\{\{((?:[^{}]|<[^>]+>){1,500}?)\}\}', strip_tags, xml)

                    for _ in range(8):
                        xml_str = collapse_placeholders(xml_str)

                    # Step 2: Replace all known placeholders
                    for placeholder, value in field_map.items():
                        safe_val = str(value) if value is not None else ''
                        safe_val = safe_val.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                        xml_str = xml_str.replace(placeholder, safe_val)

                    # Step 3: Remove any remaining unreplaced {{PLACEHOLDERS}} to avoid corrupt XML
                    xml_str = _re.sub(r'\{\{[A-Z0-9_]+\}\}', '', xml_str)

                    data = xml_str.encode('utf-8')
                zout.writestr(item, data)
    return out_buf.getvalue()

def arive_to_field_map(fields, loan_type):
    """Convert extracted Arive fields to {{PLACEHOLDER}} replacement map."""
    f = fields

    def v(key, fallback='—'):
        val = f.get(key) or ''
        return val.strip() if val.strip() else fallback

    def clean(key, fallback='—', strip_chars=''):
        """Get value and strip leading/trailing currency/percent symbols to avoid doubling in template."""
        val = v(key, fallback)
        if val != fallback:
            val = val.lstrip('$').rstrip('%').strip()
        return val if val else fallback

    # Build full client name including co-borrower
    primary = v('client_name')
    co = v('co_borrower', '')
    full_client_name = f"{primary} & {co}" if co and co != '—' else primary

    # Auto-apply second lien rules
    lien = v("lien_position","").lower()
    tx   = v("transaction_type","").lower()
    is_second = "second" in lien or "heloan" in tx or "2nd" in tx or "heloc" in tx
    if is_second:
        if not f.get("hoi"):      f["hoi"]      = "None on seconds"
        if not f.get("taxes"):    f["taxes"]     = "None on seconds"
        if not f.get("impounds"): f["impounds"]  = "None on seconds"
        if not f.get("hoa"):      f["hoa"]       = "NO"
        if not f.get("mi"):       f["mi"]        = "NO"

    # Common fields for both purchase and refi
    common = {
        "{{CLIENT_NAME}}":               full_client_name,
        "{{CLIENT_PHONE}}":              v("client_phone"),
        "{{CLIENT_EMAIL}}":              v("client_email"),
        "{{ARIVE_NUMBER}}":              v("arrive_num"),
        "{{LOAN_NUMBER}}":               v("loan_num"),
        "{{PROPERTY_ADDRESS}}":          v("property_address"),
        "{{PROGRAM}}":                   v("program"),
        "{{PREPAY_PENALTY}}":            v("prepay", "No"),
        "{{PREPAY_TERMS}}":              v("prepay_terms", "—"),
        "{{INVESTOR}}":                  v("investor"),
        "{{AUS}}":                       v("aus", "No AUS"),
        "{{OCCUPANCY}}":                 v("occupancy"),
        "{{CREDIT_SCORE}}":              v("fico"),
        "{{RATE}}":                      clean("rate"),
        "{{LOCKED}}":                    v("locked", "No"),
        "{{TEMP_BUYDOWN}}":              v("buydown", "No"),
        "{{COMP}}":                      v("comp"),
        "{{DISCOUNT_POINTS}}":           v("discount_points", "No"),
        "{{SELLER_CREDIT}}":             v("seller_credit", "—"),
        "{{EFFECTIVE_DISCOUNT_POINTS}}": v("eff_discount_points", "—"),
        "{{PROPERTY_TYPE}}":             v("prop_type"),
        "{{HOA}}":                       clean("hoa", "No"),
        "{{MI}}":                        v("mi", "No"),
        "{{HOI}}":                       clean("hoi", "—"),
        "{{NEW_INSURANCE}}":             v("new_insurance", "—"),
        "{{VESTING}}":                   v("vesting", "—"),
        "{{VESTING_VERIFIED}}":          v("vesting_verified", "—"),
        "{{TAXES}}":                     clean("taxes", "—"),
        "{{IMPOUNDS}}":                  v("impounds", "—"),
        "{{SOLAR}}":                     v("solar", "None"),
        "{{DTI}}":                       v("dti", "—"),
        "{{MAX_DTI}}":                   v("max_dti", "—"),
        "{{INCOME}}":                    v("income", "—"),
        "{{CASH_TO_CLOSE}}":             clean("assets"),
        "{{RESERVES}}":                  v("reserves", "—"),
        "{{LOAN_QUOTE_FINALIZED}}":      v("loan_quote_date", "—"),
        "{{NICKNAME}}":                  v("nickname", "—"),
        "{{COE_DATE}}":                  v("coe_date", "—"),
        "{{LOCK_EXPIRE}}":               v("lock_expiry", "—"),
        "{{TRANSACTION_TYPE}}":          v("transaction_type", "Purchase"),
        # Contacts
        "{{BUYERS_AGENT_NAME}}":         v("buyers_agent", "—"),
        "{{BUYERS_AGENT_EMAIL}}":        v("buyers_agent_email", "—"),
        "{{BUYERS_AGENT_PHONE}}":        v("buyers_agent_phone", "—"),
        "{{BUYERS_AGENT_TC}}":           v("buyers_agent_tc", "—"),
        "{{LISTING_AGENT_NAME}}":        v("listing_agent", "—"),
        "{{LISTING_AGENT_EMAIL}}":       v("listing_agent_email", "—"),
        "{{LISTING_AGENT_PHONE}}":       v("listing_agent_phone", "—"),
        "{{LISTING_AGENT_TC}}":          v("listing_agent_tc", "—"),
        "{{ESCROW_NAME}}":               v("escrow_officer", "—"),
        "{{ESCROW_EMAIL}}":              v("escrow_email", "—"),
        "{{ESCROW_PHONE}}":              v("escrow_phone", "—"),
        "{{ESCROW_TC}}":                 v("escrow_tc", "—"),
        "{{HOA_EMAIL}}":                 v("hoa_email", "N/A"),
        "{{HOA_PHONE}}":                 v("hoa_phone", "N/A"),
        "{{HOA_TC}}":                    v("hoa_tc", "N/A"),
    }

    if loan_type == 'purchase':
        common.update({
            "{{CONTRACT_ACCEPTANCE_DATE}}":  v("contract_date", "—"),
            "{{CONTRACT_EXECUTED_DATE}}":    v("contract_executed", "—"),
            "{{INSPECTION_DATE}}":           v("inspection_date", "—"),
            "{{APPRAISAL_CONTINGENCY_DATE}}": v("appraisal_contingency", "—"),
            "{{LOAN_CONTINGENCY_DATE}}":     v("loan_contingency", "—"),
            "{{INSPECTION_AS_CONTINGENCY}}": v("inspection_as_contingency", "—"),
            "{{PURCHASE_PRICE}}":            clean("purchase_price"),
            "{{DOWN_PAYMENT}}":              clean("down_pct"),
            "{{LOAN_AMOUNT}}":               clean("loan_amount"),
            "{{LOAN_TYPE}}":                 "Purchase",
            # Contingency dates from contract PDF
        })
    else:
        common.update({
            "{{VALUE}}":                     v("appraised_value", "—"),
            "{{LOAN_AMOUNT}}":               clean("loan_amount"),
            "{{PROPERTY_TYPE_DETAIL}}":      v("prop_type", "—"),
            "{{ZONING}}":                    v("zoning", "—"),
            "{{ZONING_VERIFIED}}":           v("zoning_verified", "—"),
            "{{CURRENT_RATE}}":              v("current_rate", "—"),
            "{{CURRENT_PAYMENT}}":           v("current_payment", "—"),
            "{{PAYOFF_AMOUNT}}":             v("payoff", "—"),
            "{{CURRENT_LENDER}}":            v("current_lender", "—"),
            "{{LOAN_PURPOSE}}":              v("transaction_type", "Refinance"),
            "{{LENDER_CREDIT}}":             v("lender_credit", "—"),
            "{{NOTES}}":                     v("notes", "—"),
        })

    return common

@app.route("/generate-live-file", methods=["POST"])
def generate_live_file():
    """
    Read Arive via Chrome extension, extract all loan fields,
    fill the Word template, and return the .docx for download.
    """
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True)
        arive_url     = (body.get("arive_url") or "").strip()
        file_num      = (body.get("file_num") or "").strip()
        loan_type     = (body.get("loan_type") or "purchase").strip()
        # Contract PDF removed — all data sourced from Arive
        contract_docs = []

        if not file_num:
            return jsonify({"error": "No file number — paste the Arive URL first"}), 400
        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set"}), 400

        # Extract base URL
        if "/app/loans/" not in arive_url:
            return jsonify({"error": "Invalid Arive URL"}), 400
        base_url = arive_url.split("/app/loans/")[0]

        # Navigate each Arive screen and collect text
        arive_screens = {
            "loan_info":   f"{base_url}/app/loans/{file_num}/loan-info",
            "borrowers":   f"{base_url}/app/loans/{file_num}/borrowers",
            "pricing":     f"{base_url}/app/loans/{file_num}/product-pricing/product",
            "financial":   f"{base_url}/app/loans/{file_num}/financial",
            "fees":        f"{base_url}/app/loans/{file_num}/update-fees",
            "audit":       f"{base_url}/app/loans/{file_num}/audit-dates",
            "loan_center": f"{base_url}/app/loans/{file_num}/loan-center",
        }

        # Try Chrome DevTools Protocol first
        page_texts = {}
        cdp_ok = False
        try:
            import urllib.request as _urllib
            tabs_data = json.loads(_urllib.urlopen("http://localhost:9222/json", timeout=2).read())
            arive_tab = next((t for t in tabs_data if "myarive.com" in t.get("url","")), None)
            if arive_tab:
                cdp_ok = True
        except Exception:
            pass

        contract_fields = {}  # contract PDF removed — dates filled manually after download
        contract_msg = ""

        # Step 2: Read Arive via Claude with Chrome extension MCP
        arive_data = body.get("arive_screens") or {}
        if arive_data:
            print(f"  Arive screens from browser: {len(arive_data)} screens")
        else:
            print(f"  Reading Arive via Claude + Chrome extension MCP...")
            try:
                base_url = "https://135622.myarive.com"
                screens = [
                    ("loan-info",   f"{base_url}/app/loans/{file_num}/loan-info"),
                    ("borrowers",   f"{base_url}/app/loans/{file_num}/borrowers"),
                    ("pricing",     f"{base_url}/app/loans/{file_num}/product-pricing/product"),
                    ("financial",   f"{base_url}/app/loans/{file_num}/financial"),
                    ("audit-dates", f"{base_url}/app/loans/{file_num}/audit-dates"),
                    ("loan-center", f"{base_url}/app/loans/{file_num}/loan-center"),
                ]
                browser_prompt = f"""Use the browser tools to read these Arive loan screens.
For each URL: navigate to it, wait 2 seconds, then get the page text.
Return ONLY a JSON object where keys are screen names and values are the extracted text (max 2000 chars each).

Screens:
{json.dumps(dict(screens), indent=2)}

Format: {{"loan-info": "text...", "borrowers": "text...", ...}}"""

                # Chrome extension MCP URL — device-specific SSE endpoint
                chrome_mcp_url = f"https://mcp.claude.ai/chrome-extension/978198d8-7d17-4131-8ddb-b7a259bee0b5/sse"
                r_chrome = requests.post(
                    "https://api.anthropic.com/v1/messages",
                    headers={"x-api-key": ANTHROPIC_API_KEY,
                             "anthropic-version": "2023-06-01",
                             "content-type": "application/json"},
                    json={
                        "model": "claude-sonnet-4-6",
                        "max_tokens": 8000,
                        "mcp_servers": [{"type": "url", "url": chrome_mcp_url, "name": "chrome-extension"}],
                        "messages": [{"role": "user", "content": browser_prompt}]
                    },
                    timeout=180,
                )
                if r_chrome.status_code == 200:
                    chrome_text = "".join(b.get("text","") for b in r_chrome.json().get("content",[]) if b.get("type")=="text")
                    clean = chrome_text.replace("```json","").replace("```","").strip()
                    start = clean.find("{")
                    if start >= 0:
                        arive_data = json.loads(clean[start:])
                        print(f"  Chrome extension: {len(arive_data)} Arive screens read")
                else:
                    print(f"  Chrome MCP error: {r_chrome.status_code} — {r_chrome.text[:200]}")
            except Exception as e:
                print(f"  Chrome extension read error: {e}")

        cdp_ok = bool(arive_data)

        # Step 3: Parse all Arive data with Claude
        arive_fields = {}
        if arive_data:
            combined = "\n\n".join(f"=== {k.upper()} ===\n{v}" for k,v in arive_data.items())
            extract_prompt = f"""Extract loan fields from these Arive LOS pages for a {loan_type} loan.
Return ONLY JSON with these exact keys (empty string if not found):
arrive_num, transaction_type, client_name, co_borrower, client_phone, client_email,
property_address, program, investor, loan_num, loan_amount, purchase_price,
appraised_value, down_pct, fico, rate, locked, lock_expiry, coe_date,
aus, occupancy, prop_type, zoning, zoning_verified, comp, comp_pct, comp_amt,
discount_points, lender_credit, hoa, hoi, taxes, mi, impounds, solar,
dti, max_dti, income, assets, reserves, vesting, vesting_verified,
prepay, prepay_terms, buydown, seller_credit, loan_quote_date, lien_position,
buyers_agent, buyers_agent_email, buyers_agent_phone, buyers_agent_tc,
zoning, zoning_verified, appraised_value, lender_credit,
appraisal_contingency, loan_contingency, inspection_date, contract_date, executed_date,
listing_agent, listing_agent_email, listing_agent_phone, listing_agent_tc,
escrow_officer, escrow_email, escrow_phone, escrow_tc, nickname

EXTRACTION RULES:
- property_address: SUBJECT PROPERTY address only — read from Loan & Property → Property Info → Subject Property Address field. This is NOT the borrower current address. These are different fields. The subject property is what is being purchased or refinanced.
- client_email: borrower email — found in Borrower Info → Personal Info → Email field (actual email address ending in @domain.com)
- appraisal_contingency: from loan-center screen "Setup Info" section → "Appraisal Contingency" date e.g. "Jun 13 2026" — format as MM-DD-YY
- loan_contingency: from loan-center screen "Setup Info" section → "Loan Contingency" date e.g. "Jun 17 2026" — format as MM-DD-YY
- inspection_date: not in Arive — output "Not listed in RPA"
- contract_date: not in Arive — output "Not listed in RPA"
- executed_date: not in Arive — output "Not listed in RPA"
- appraised_value: from Loan Info → Appraised Value field e.g. "1,200,000" (no $)
- zoning: from Title Info tab → Zoning field e.g. "R-1:SINGLE FAM-RES"
- zoning_verified: "YES" or "NO" from Title Info tab
- lender_credit: if LPC comp — dollar amount of lender credit e.g. "$3,820"; if BPC — empty string
- investor: lender/investor name — found in Loan Center right panel (e.g. "Ameritrust Mortgage", "Rise", "Homebridge", "New Rez") OR from Products & Pricing product header
- loan_num: lender loan number — found in Products & Pricing as "Manual Product # XXXXXXX" or "Product # XXXXXXX" — extract the number/code only e.g. "W26060276" or "2606203495". Also shown in Loan Center right panel next to lender name.
- taxes: property tax RATE as number only e.g. "1.25" — found in Loan Info → Proposed Monthly Payment → Property Taxes factor column (shows as percentage like "1.25%")
- hoi: HOI monthly amount as number only e.g. "130.78" — found in Loan Info → Proposed Monthly Payment → HOI → Monthly column
- impounds: read from Loan Info → Impound Waiver field — "None Waived" means impounds NOT waived so output "Not Waived"; if waived output "Waived"
- purchase_price: from Loan Info → Purchase Price field
- down_pct: from Loan Info → Down Payment percentage field e.g. "25" (no %)
- loan_amount: from Loan Info → Base Loan Amount field e.g. "738,750" (no $)
- transaction_type: be specific e.g. "Cash-Out Heloan 2nd", "R-T Refi", "VA IRRRL", "Purchase"
- program: exact program name as shown in Products & Pricing
- appraised_value: Value field from Loan Info (appraised value or purchase price)
- lien_position: "First Lien" or "Second Lien" — critical for HELOAN/2nd lien files
- comp: format as "BPC X.XXX%" or "LPC X.XXX%" using points percentage, NOT dollar amount
- comp_amt: dollar amount of compensation e.g. "$3,750"
- lender_credit: if LPC comp → "Yes LPC" with amount. If BPC → "Yes X% to cover BPC"
- discount_points: "No" if no borrower-paid discount points
- aus: from Dual AUS tab — "No AUS", "Fannie Mae - Approve/Eligible", "Cannot Run AUS", etc.
- income: brief income type e.g. "Full Doc S/E" or "Full Doc W-2 + SE"
- assets: concise format — account type, last 4, amount e.g. "Chase Checking #1834 $4,898 — CTC $261,273" — do NOT dump all liability data
- reserves: if zero say "Zero — confirmed"
- taxes: ALWAYS as percentage e.g. "1.25%" NOT as dollar/month amount
- hoi: dollar per month e.g. "$250/mo" — 2nd lien/HELOAN → "None on seconds"
- impounds: "Waived" or "Not Waived" — 2nd lien/HELOAN → "None on seconds"
- zoning: property type from Property Info tab e.g. "SFR"
- zoning_verified: "YES" or "NO" from Title Info
- max_dti: maximum DTI for this product e.g. "45%" or "NA" for DSCR
- dti: for DSCR loans output "DSCR" only — do NOT include the ratio number (that goes in income)
- income: for DSCR loans output "DSCR X.XX" e.g. "DSCR 1.28" using the ratio from loan header e.g. "45%" or "NA" for DSCR
- dti: for DSCR loans output "DSCR" only — do NOT include the ratio number (that goes in income field)
- income: for DSCR output "DSCR X.XX" e.g. "DSCR 1.28" using the DSCR ratio shown
- loan_quote_date: date loan quoted/locked or approved
- co_borrower: second borrower full name if present (e.g. "Aimee Chiavario"), else empty string
- client_name: PRIMARY borrower only (e.g. "Daniel Chiavario") — do NOT include co-borrower here
- client_email: borrower email address — check loan-center notes and borrower screen
- buyers_agent_tc: TC name, email, and phone for buyer's agent if shown
- listing_agent_tc: TC name, email, and phone for listing agent if shown  
- escrow_tc: TC name, email, and phone for escrow if separate from officer
- prepay_terms: prepayment penalty details e.g. "6 months interest for 12 months"
- locked: "Yes" if rate is locked, "No" if floating — check Lock Dates section
- down_pct: number only, NO percent sign e.g. "27" not "27%" (template adds %)
- rate: number only, NO percent sign e.g. "6.999" not "6.999%" (template adds %)
- purchase_price: number with commas, NO dollar sign e.g. "1,940,000" not "$1,940,000" (template adds $)
- loan_amount: number with commas, NO dollar sign e.g. "1,416,200" not "$1,416,200" (template adds $)
- hoa: "No" or number only e.g. "350" not "$350" (template adds $)
- taxes: number only, NO percent sign e.g. "1.25" not "1.25%" (template adds %)
- hoi: number only, NO dollar sign or /mo e.g. "250" not "$250/mo" (template formats this)
SECOND LIEN / HELOAN RULE:
If lien_position is "Second Lien" OR transaction type contains "HELOAN" or "2nd":
  - hoi = "None on seconds"
  - taxes = "None on seconds"  
  - impounds = "None on seconds"
  - hoa = "NO" (unless explicitly shown)
  - mi = "NO"

Arive data:
{combined[:14000]}"""

            try:
                r2 = requests.post(
                    "https://api.anthropic.com/v1/messages",
                    headers={"x-api-key": ANTHROPIC_API_KEY,
                             "anthropic-version": "2023-06-01",
                             "content-type": "application/json"},
                    json={"model": ANTHROPIC_MODEL, "max_tokens": 1200,
                          "messages": [{"role":"user","content": extract_prompt}]},
                    timeout=60,
                )
                r2.raise_for_status()
                text2 = "".join(b.get("text","") for b in r2.json().get("content",[]) if b.get("type")=="text")
                arive_fields = json.loads(text2.replace("```json","").replace("```","").strip())
                print(f"  Arive fields extracted: {len([v for v in arive_fields.values() if v])}")
            except Exception as e:
                print(f"  Arive extraction error: {e}")

        # Step 4: Merge arive + contract fields, fill template
        if arive_fields or contract_fields:
            merged = {**arive_fields}
            # Contract fields override where they have data
            # Fix field name mismatches between contract extraction and field map
            field_aliases = {
                "executed_date": "contract_executed",
                "buyers_tc": "buyers_agent_tc",
                "listing_tc": "listing_agent_tc",
                "buyers_agent_lic": "buyers_agent_lic",
            }
            for k, v_val in contract_fields.items():
                if v_val:
                    target = field_aliases.get(k, k)
                    merged[target] = v_val

            # Pick the right template
            template_name = "purchase_blank.docx" if loan_type == "purchase" else "refi_blank.docx"
            template_path = os.path.join(TEMPLATES_DIR, template_name)

            if not os.path.exists(template_path):
                return jsonify({
                    "ok": False,
                    "needs_arive_read": True,
                    "error": f"Template not found at {template_path}. Add templates folder to Downloads\\UW_Workbench\\",
                    "contract_fields": contract_fields,
                    "arive_fields": arive_fields,
                    "file_num": file_num,
                }), 200

            field_map = arive_to_field_map(merged, loan_type)
            docx_bytes = fill_docx_template(template_path, field_map)

            # Save to temp and return download URL
            borrower_last = (merged.get("client_name","Borrower") or "Borrower").split(",")[0].replace(" ","_")
            filename = f"{borrower_last}_{file_num}_Live_File.docx"
            tmp_path = os.path.join(tempfile.gettempdir(), filename)
            with open(tmp_path, "wb") as f_out:
                f_out.write(docx_bytes)

            print(f"  OK generated {filename}")
            return jsonify({
                "ok": True,
                "download_url": f"/download/{filename}",
                "filename": filename,
                "fields_filled": len([v for v in merged.values() if v]),
            }), 200

        # No CDP and no data — fall back to chat
        return jsonify({
            "ok": False,
            "needs_arive_read": True,
            "error": f"Chrome remote debugging not enabled. File #{file_num}.{contract_msg}",
            "contract_fields": contract_fields,
            "file_num": file_num,
            "loan_type": loan_type,
            "arive_url": arive_url,
        }), 200

    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ── /anthropic-proxy ─────────────────────────────────────────
@app.route("/anthropic-proxy", methods=["POST"])
def anthropic_proxy():
    """
    Proxy Anthropic API calls from the browser so the API key is never
    exposed client-side. The browser sends the full request body
    (model, messages, mcp_servers, etc.) and we inject the real API key.
    The browser's own fetch carries any cookies/auth needed for Chrome MCP.
    """
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body = request.get_json(force=True)
        headers_out = {
            "x-api-key": ANTHROPIC_API_KEY,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        }
        # Forward any beta headers the client requested
        beta = request.headers.get("anthropic-beta")
        # If request body includes mcp_servers, inject the required beta header
        if not beta and body and body.get("mcp_servers"):
            beta = "mcp-client-2025-04-04"
        if beta:
            headers_out["anthropic-beta"] = beta

        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers=headers_out,
            json=body,
            timeout=180,
        )
        return (r.content, r.status_code, {"Content-Type": "application/json"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ── /get-api-key — session-protected, used by browser for Chrome MCP calls ──
@app.route("/get-api-key", methods=["GET"])
def get_api_key():
    """Return the Anthropic API key to authenticated browser sessions only.
    Used so the browser can call api.anthropic.com directly with Chrome MCP
    (Chrome MCP auth requires the request to originate from the browser,
    not from a server-side proxy, so the cookies flow correctly)."""
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    return jsonify({"key": ANTHROPIC_API_KEY})

# ── /download-live-file route ─────────────────────────────────
@app.route("/download/<filename>")
def download_file(filename):
    """Serve generated files for download."""
    import glob
    # Look in temp dir
    tmp_path = os.path.join(tempfile.gettempdir(), filename)
    if os.path.exists(tmp_path):
        return send_file(tmp_path, as_attachment=True, download_name=filename)
    return jsonify({"error": "File not found"}), 404



# ── /analyze-income-dropbox route ────────────────────────────
INCOME_UW_SYSTEM = """Act as both:
1. Senior Mortgage Analyst
2. Senior Mortgage Underwriter

Perform the income analysis exactly as an experienced agency, jumbo, and Non-QM underwriter would, on behalf of the Simpson Team at C2 Financial Corporation.

ANALYSIS PROTOCOL:
1. Identify ALL income sources from the documents
2. For each source calculate qualifying income per FNMA B3-3.3-01 (base), B3-3.3-02 (OT/bonus/commission/tips), B3-3.3-07 (RSU), B3-3.5/B3-3.6 (SE), B3-3.8-01 (rental), B3-3.4 (other)
3. Check YOY trend — increasing/stable → 2yr avg; declining → use lower year or investigate
4. Flag any red flags per FNMA A3-4-03 (declining income, gaps, inconsistencies, one-time payments)
5. State conditions needed for each income type
6. Provide total qualifying monthly income

INCOME RULES (FNMA Selling Guide, verified March 2026):
- W-2 Salaried (B3-3.3-01 Fixed): current annual salary ÷ 12
- W-2 Hourly consistent (B3-3.3-01 Fixed): rate × std hours × pay periods ÷ 12
- W-2 Hourly inconsistent (B3-3.3-01 Variable): YTD ÷ months elapsed (12-mo min history required)
- OT/Bonus/Commission/Tips (B3-3.3-02) — YEAR-END PAYSTUB RULE (critical):
    A year-end paystub (final paystub of calendar year, dated 12/31 or showing full-year YTD)
    IS valid prior-year history under FNMA B3-3.3-02. Treat it the same as a prior-year W-2.
    When year-end paystub is present: CALCULATE variable income — do not exclude it.
    Calculation: prior year total from year-end paystub + current YTD annualized ÷ 2 ÷ 12
    Trend: current YTD annualized vs prior year → stable/increasing = 2yr avg; declining >10% = lower year
    Always show the full math. Always state the trend.
    Non-recurring (reimbursements, VTO, gift awards): ALWAYS exclude regardless of history.
- RSU/Restricted Stock (B3-3.3-07) — USE FNMA FORMULA, NOT W-2 SUM:
    Paid in shares: (200-day MA price × total vested shares pre-tax last 24mo) ÷ 24
    Paid in cash: (total cash value vested pre-tax last 24mo) ÷ 24
    History 12-24mo: divide by actual months received. Sign-on grants: INELIGIBLE.
    Always verify pay-frequency multiplier (biweekly=×26÷12). Double-check before reporting.
- SE Schedule C (B3-3.6-03): 2yr avg net income after add-backs; mileage add-back before loss; declining=lower year
- SE S-Corp/Partnership (B3-3.5): W-2 + business income per K-1/1120S, 2yr avg; watch double-count
- Retirement/Pension (B3-3.4-03): monthly amount; non-taxable → gross up 25% per B3-3.1-01
- VA Disability / Social Security: gross up 25% if non-taxable (B3-3.1-01); use award letter amount
- Rental/Schedule E (B3-3.8-01): net rental + depreciation add-back, 2yr avg; Fair Rental Days flags
- Capital gains (B3-3.4-05): 2yr avg if recurring; excluded if one-time
- Self-employed net loss: flag "RECOMMEND UW CONTACT PRIOR TO SUBMISSION"
- Crypto income: NOT eligible per B3-3.1-01

OUTPUT FORMAT:
============================================================
INCOME ANALYSIS — [BORROWER NAME]
Guideline: [FNMA/VA/FHA/etc]  |  Date: [today]
============================================================

INCOME SOURCES:
──────────────────────────────────────────────────────────
[For each source:]
▸ [Income Type] — [Employer/Source]
  2023: $X  |  2024: $X  |  Trend: ↑/→/↓
  Method: [calculation method]
  Monthly Qualifying: $X,XXX.XX
  Status: ✅ Qualifying / ⚠️ Conditions / ❌ Excluded
  Notes: [any flags or conditions]
──────────────────────────────────────────────────────────

SUMMARY:
  Total Qualifying Monthly Income: $X,XXX.XX
  Total Qualifying Annual Income:  $XX,XXX.XX

RED FLAGS:
  [list any flags]

CONDITIONS NEEDED:
  [list conditions]

UNDERWRITER NOTES:
  [narrative summary as UW notes for the file]
============================================================"""

@app.route("/analyze-income-dropbox", methods=["POST"])
def analyze_income_dropbox():
    """Pull income docs from Dropbox, analyze as senior UW, return formatted result."""
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True)
        borrower  = ", ".join(p.strip().title() for p in (body.get("borrower") or "").strip().split(",")) if "," in (body.get("borrower") or "") else (body.get("borrower") or "").strip().title()
        inc_type  = (body.get("inc_type") or "").strip()
        guideline = (body.get("guideline") or "fnma").strip().upper()

        if not borrower:
            return jsonify({"error": "No borrower name"}), 400
        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set"}), 400

        dropbox_tk = dropbox_token("team")
        if not dropbox_tk:
            return jsonify({"error": "Dropbox token expired — update config.txt"}), 400

        logs = []
        selected_paths = body.get("selected_paths") or []

        import urllib.request as _urllib

        if selected_paths:
            logs.append(f"Downloading {len(selected_paths)} selected doc(s) for {borrower}…")
            sorted_files = [{"path_display": p, "name": p.split("/")[-1]} for p in selected_paths]
        else:
            logs.append(f"Searching Dropbox for {borrower} income folder…")
            folders_to_try = [
                f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}/Refinance_Submission Folder - 2026/Income",
                f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}/Refinance_Submission Folder 2026/Income",
                f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}/Refinance_Submission Folder/Income",
                f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}/Purchase_Submission Folder - 2026/Income",
                f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}/Purchase_Submission Folder 2026/Income",
                f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}/Purchase_Submission Folder/Income",
            ]
            income_files = []
            income_path = None
            for folder in folders_to_try:
                try:
                    req_data = json.dumps({"path": folder, "include_non_downloadable_files": True}).encode()
                    req2 = _urllib.Request(
                        "https://api.dropboxapi.com/2/files/list_folder",
                        data=req_data,
                        headers={"Authorization": f"Bearer {dropbox_tk}", "Content-Type": "application/json"}
                    )
                    resp = _urllib.urlopen(req2, timeout=10)
                    result = json.loads(resp.read())
                    entries = result.get("entries", [])
                    income_files = [e for e in entries if e.get(".tag") == "file"]
                    if income_files:
                        income_path = folder
                        break
                except Exception:
                    continue
            if not income_files:
                return jsonify({
                    "error": f"No Income folder found for '{borrower}'. Check name format e.g. 'Alcala, Martin'",
                    "logs": logs
                }), 200
            logs.append(f"Found {len(income_files)} docs in {income_path}")
            PRIORITY_KEYWORDS = ["1040","w-2","w2","1099","paystub","pay stub","voe",
                                  "award","dfas","schedule c","k-1","1120s","p&l","profit",
                                  "retirement","pension","disability","ssa","social security"]
            def priority_score(name):
                nl = name.lower()
                return sum(1 for kw in PRIORITY_KEYWORDS if kw in nl)
            MAX_SIZE = 5 * 1024 * 1024
            sorted_files = sorted(
                [f for f in income_files if f.get("size", 0) < MAX_SIZE],
                key=lambda f: (-priority_score(f["name"]), f.get("size", 0))
            )[:6]

        logs.append(f"Analyzing {len(sorted_files)} doc(s)…")

        # Download and prepare for Claude
        content = []
        docs_analyzed = 0
        for file_entry in sorted_files:
            file_path = file_entry["path_display"]
            file_name = file_entry["name"]
            try:
                # Get download URL
                dl_req = _urllib.Request(
                    "https://api.dropboxapi.com/2/files/get_temporary_link",
                    data=json.dumps({"path": file_path}).encode(),
                    headers={"Authorization": f"Bearer {dropbox_tk}", "Content-Type": "application/json"}
                )
                dl_resp = _urllib.urlopen(dl_req, timeout=10)
                dl_data = json.loads(dl_resp.read())
                link = dl_data.get("link", "")
                if not link:
                    continue

                # Download file
                file_resp = _urllib.urlopen(link, timeout=30)
                file_bytes = file_resp.read()

                # Skip oversized raw files (> 8MB = likely scanned image PDF, will 400 the API)
                if len(file_bytes) > 8 * 1024 * 1024:
                    logs.append(f"  ⚠ {file_name} skipped ({round(len(file_bytes)/1024/1024,1)} MB — too large)")
                    continue

                # Limit to first 6 pages via pypdf
                try:
                    reader = PdfReader(io.BytesIO(file_bytes))
                    writer = PdfWriter()
                    for i in range(min(len(reader.pages), 6)):
                        writer.add_page(reader.pages[i])
                    buf = io.BytesIO(); writer.write(buf)
                    file_bytes = buf.getvalue()
                except Exception:
                    pass

                # Skip if still > 4MB after truncation (image-heavy pages)
                if len(file_bytes) > 4 * 1024 * 1024:
                    logs.append(f"  ⚠ {file_name} skipped after truncation ({round(len(file_bytes)/1024/1024,1)} MB — image-based PDF)")
                    continue

                b64 = base64.b64encode(file_bytes).decode("ascii")
                content.append({
                    "type": "document",
                    "source": {"type": "base64", "media_type": "application/pdf", "data": b64},
                    "title": file_name
                })
                docs_analyzed += 1
                logs.append(f"  ✓ {file_name}")
                if docs_analyzed >= 4:
                    logs.append("  (4-doc limit reached — run another batch for remaining docs)")
                    break
            except Exception as e:
                logs.append(f"  ✗ {file_name}: {str(e)[:40]}")

        if not content:
            return jsonify({"error": "Could not download income docs", "logs": logs}), 200

        content.append({"type": "text", "text": f"""Analyze income for {borrower} per {guideline} guidelines.
Income type hint: {inc_type or 'determine from documents'}.

Follow the analysis protocol and output format exactly as specified."""})

        # Inject live MKB guidelines as reference context
        mkb_guidelines = get_mkb_guidelines()
        if mkb_guidelines:
            content.append({
                "type": "text",
                "text": "LIVE MKB GUIDELINES — Simpson Team Reference:\n\n" + mkb_guidelines
            })

        logs.append(f"Running senior UW income analysis ({guideline})…")

        # Call Claude with income analysis prompt
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json={"model": ANTHROPIC_MODEL_INCOME, "max_tokens": 6000,
                  "system": INCOME_UW_SYSTEM,
                  "messages": [{"role": "user", "content": content}]},
            timeout=180,
        )
        if not r.ok:
            # Surface the REAL error from the API instead of generic 400
            try:
                err_body = r.json().get("error", {})
                err_msg = err_body.get("message", r.text[:300])
            except Exception:
                err_msg = r.text[:300]
            logs.append(f"API error ({r.status_code}): {err_msg}")
            return jsonify({"error": f"Claude API {r.status_code}: {err_msg}", "logs": logs}), 200
        result_text = "".join(b.get("text","") for b in r.json().get("content",[]) if b.get("type")=="text")

        # Generate Arive-format summary
        arive_prompt = f"""Condense this income analysis into a concise Arive underwriter note (max 8 lines).
Format:
INCOME ANALYSIS — [Borrower]
[Source]: $X/mo [method]
...
TOTAL QUALIFYING: $X,XXX/mo
[Any key flags or conditions in 1-2 lines]

Analysis:
{result_text[:3000]}"""

        r2 = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": ANTHROPIC_API_KEY,
                     "anthropic-version": "2023-06-01",
                     "content-type": "application/json"},
            json={"model": ANTHROPIC_MODEL, "max_tokens": 400,
                  "messages": [{"role": "user", "content": arive_prompt}]},
            timeout=30,
        )
        r2.raise_for_status()
        arive_summary = "".join(b.get("text","") for b in r2.json().get("content",[]) if b.get("type")=="text")

        logs.append("✓ Analysis complete")
        return jsonify({
            "ok": True,
            "result": result_text,
            "arive_summary": arive_summary,
            "docs_analyzed": docs_analyzed,
            "logs": logs
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ── /pull-income-docs route ───────────────────────────────────
@app.route("/pull-income-docs", methods=["POST"])
def pull_income_docs():
    """List income docs for a borrower from Dropbox."""
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body     = request.get_json(force=True)
        _raw = (body.get("borrower") or "").strip()
        borrower = ", ".join(p.strip().title() for p in _raw.split(",")) if "," in _raw else _raw.title()
        if not borrower:
            return jsonify({"error": "No borrower name provided"}), 400

        # Try to find the borrower folder
        dropbox_token = dropbox_token_team()
        if not dropbox_token:
            return jsonify({"error": "Dropbox token not set — update config.txt"}), 400

        import urllib.request as _urllib
        import urllib.parse  as _uparse

        base_path = f"/Danielle Golden/C2/CLIENTS - LOAN FILES/{borrower}"

        # Try all known submission folder naming variants
        income_files = []
        folders_to_try = [
            f"{base_path}/Refinance_Submission Folder - 2026/Income",
            f"{base_path}/Refinance_Submission Folder 2026/Income",
            f"{base_path}/Refinance_Submission Folder/Income",
            f"{base_path}/Purchase_Submission Folder - 2026/Income",
            f"{base_path}/Purchase_Submission Folder 2026/Income",
            f"{base_path}/Purchase_Submission Folder/Income",
        ]

        for folder in folders_to_try:
            try:
                data = json.dumps({"path": folder, "include_non_downloadable_files": True}).encode()
                req2 = _urllib.Request(
                    "https://api.dropboxapi.com/2/files/list_folder",
                    data=data,
                    headers={"Authorization": f"Bearer {dropbox_token}",
                             "Content-Type": "application/json"}
                )
                resp = _urllib.urlopen(req2, timeout=10)
                result = json.loads(resp.read())
                entries = result.get("entries", [])
                income_files = [
                    {"name": e["name"], "path": e["path_display"],
                     "size_kb": round(e.get("size",0)/1024, 1)}
                    for e in entries if e.get(".tag") == "file"
                ]
                if income_files:
                    print(f"  Found {len(income_files)} income docs in {folder}")
                    break
            except Exception as e:
                continue

        if not income_files:
            return jsonify({
                "ok": False,
                "error": f"No Income folder found for {borrower}. Check borrower name format e.g. 'Alcala, Martin'",
                "files": []
            }), 200

        return jsonify({"ok": True, "files": income_files, "borrower": borrower})

    except Exception as e:
        return jsonify({"error": str(e)}), 500

def dropbox_token_team():
    """Get the team Dropbox token from config."""
    return dropbox_token("team")

# ── /read-fees route ─────────────────────────────────────────
@app.route("/read-fees", methods=["POST", "OPTIONS"])
def read_fees():
    """
    Accept multiple images/PDFs (Arive screenshots or source document).
    For Arive: extract fee list dynamically from screenshots.
    For source doc: compare against Arive fees and flag discrepancies.
    """
    if request.method == "OPTIONS":
        return jsonify({"ok": True}), 200
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        side  = request.form.get("side", "arive")
        files = request.files.getlist("files")
        arive_fees_json = request.form.get("arive_fees", "")  # passed when reading source doc

        if not files:
            return jsonify({"error": "No files uploaded"}), 400

        label = "Arive" if side == "arive" else "Source Document"

        # ── ARIVE PROMPT ─────────────────────────────────────────────
        if side == "arive":
            prompt = """You are a Mortgage Closing Coordinator and Fee Reconciliation Specialist reviewing Arive LOS screenshots.

Your job is to extract ALL fees visible in these Arive Review Fees screenshots and build a complete fee list.

CRITICAL RULES:
1. Extract every fee line item visible — do not skip any
2. Capture the exact fee name as shown in Arive
3. Capture the dollar amount shown in the "At Closing" column
4. Map each fee to the correct Arive section (A/B/C/E/F/G/H)
5. Lender Credit = negative number
6. If a fee shows $0 or blank, still include it with amount 0

Section definitions:
- A = Origination Charges (Points, Originator Comp, Underwriting Fee, Lender Credit)
- B = Services Borrower Cannot/Did Not Shop For (Appraisal, Credit Report, Flood Cert, Doc Prep, etc.)
- C = Services Borrower Can/Did Shop For (Escrow, Title, Notary, Wire fees, etc.)
- E = Taxes and Other Government Fees (Recording Fees, Transfer Tax, Prorations, Release fees)
- F = Prepaids (Hazard Insurance Premium, Prepaid Interest, Property Taxes prepaid)
- G = Initial Escrow Payment at Closing (Hazard Reserve, Property Tax Reserve, Supplemental Tax, Aggregate Adjustment)
- H = Other

Return ONLY a valid JSON object:
{
  "loan_amount": 1999999.00,
  "borrower": "Steven Ball",
  "address": "3905 Haines Street",
  "fees": [
    {"id": "a1", "name": "1.649% of Loan Amount (Points)", "section": "A", "amount": 32979.98},
    {"id": "a2", "name": "Originator Compensation", "section": "A", "amount": 19999.00},
    {"id": "b1", "name": "Appraisal Fee", "section": "B", "amount": 1182.00}
  ]
}

Use these ID prefixes per section: a=A, b=B, c=C, e=E, f=F, g=G, h=H
Number sequentially within each section (a1, a2, b1, b2, etc.)
No explanation, no markdown — raw JSON only."""

        # ── SOURCE DOCUMENT PROMPT ───────────────────────────────────
        else:
            arive_fees = json.loads(arive_fees_json) if arive_fees_json else []
            arive_fee_list = "\n".join(
                f'- {f["name"]} (Section {f["section"]}): ${f["amount"]:,.2f}'
                for f in arive_fees
            ) if arive_fees else "No Arive fees provided"

            prompt = f"""You are a Mortgage Closing Coordinator and Fee Reconciliation Specialist.

You are reviewing a source document (Settlement Statement, ALTA, SmartFees, or Lender Fee Sheet).
Your job is to compare all fees in this document against the Arive LOS fees listed below.

ARIVE FEES (from LOS):
{arive_fee_list}

CRITICAL MAPPING RULES:
1. POINTS vs ORIGINATOR COMP:
   - Points = discount points only (e.g. "1.649% of Loan Amount")
   - Originator Compensation / Broker Fee = fee paid to broker
   - NEVER map Broker Fee to Points

2. APPRAISAL vs APPRAISAL DESK REVIEW:
   - Appraisal Fee = full property appraisal
   - Appraisal Review Fee / Desk Review Fee = desk review only
   - Match to correct Arive line

3. RECORDING FEES:
   - Only map base recording fee for mortgage/deed of trust
   - Affordable Housing Act, UCC Release = unrecognized (section E)

4. LENDER CREDIT = negative number

5. INSURANCE:
   - Prepaid premium (F section) vs Reserve/Impound (G section) — do not confuse

6. SUPPLEMENTAL TAXES = unrecognized (section G)

7. DOCUMENT PREPARATION FEE = Section B

8. PAYOFFS — NEVER include in fees:
   - Payoff of 1st mortgage, 2nd mortgage, HELOC, any loan payoff = EXCLUDE entirely
   - These are not closing fees and do not belong in any Arive fee section
   - Do not add payoffs to unrecognized fees

9. CALCULATING CASH TO CLOSE — extract separately:
   - Loan Amount
   - Total Closing Costs
   - Down Payment / Funds from Borrower
   - Earnest Money Deposit
   - Seller Credits
   - Estimated Total Payoffs
   - Cash from Borrower / Cash to Close

For each fee in the source document:
- If it matches an Arive fee (same name/type): include in "matched" with both amounts
- If it does NOT match any Arive fee: include in "unrecognized" with suggested section
- NEVER include loan payoffs in unrecognized fees

Return ONLY a valid JSON object:
{{
  "loan_amount": 1394000.00,
  "matched": [
    {{"arive_name": "Appraisal Fee", "arive_amount": 850.00, "doc_name": "Appraisal Fee to OCMBC", "doc_amount": 850.00, "section": "B", "match": true}},
    {{"arive_name": "Recording Fees - Mortgage", "arive_amount": 336.00, "doc_name": "Recording Fees to Riverside County", "doc_amount": 111.00, "section": "E", "match": false}}
  ],
  "unrecognized": [
    {{"name": "Affordable Housing Act", "amount": 225.00, "section": "E"}},
    {{"name": "UCC Release", "amount": 33.00, "section": "E"}}
  ],
  "cash_to_close": {{
    "loan_amount": 1394000.00,
    "total_closing_costs": 28268.50,
    "down_payment": 0.00,
    "earnest_money": 0.00,
    "seller_credits": 0.00,
    "lender_credits": 17425.00,
    "total_payoffs": 1367801.71,
    "cash_from_borrower": 33.43
  }}
}}

No explanation, no markdown — raw JSON only."""

        # ── BUILD CONTENT BLOCKS ──────────────────────────────────────
        content_blocks = []
        for f in files:
            file_bytes = f.read()
            mime = f.mimetype or "image/png"
            if mime == "application/pdf":
                try:
                    reader = PdfReader(io.BytesIO(file_bytes))
                    writer = PdfWriter()
                    for i in range(min(len(reader.pages), 6)):
                        writer.add_page(reader.pages[i])
                    buf = io.BytesIO()
                    writer.write(buf)
                    file_bytes = buf.getvalue()
                except Exception:
                    pass
                b64 = base64.b64encode(file_bytes).decode("ascii")
                content_blocks.append({
                    "type": "document",
                    "source": {"type": "base64", "media_type": "application/pdf", "data": b64}
                })
            else:
                b64 = base64.b64encode(file_bytes).decode("ascii")
                content_blocks.append({
                    "type": "image",
                    "source": {"type": "base64", "media_type": mime, "data": b64}
                })

        content_blocks.append({"type": "text", "text": prompt})

        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={
                "x-api-key": ANTHROPIC_API_KEY,
                "anthropic-version": "2023-06-01",
                "content-type": "application/json"
            },
            json={
                "model": ANTHROPIC_MODEL_INCOME,
                "max_tokens": 4000,
                "messages": [{"role": "user", "content": content_blocks}]
            },
            timeout=90
        )
        if not r.ok:
            return jsonify({"error": f"Claude API error {r.status_code}: {r.text[:200]}"}), 500

        text = "".join(b.get("text", "") for b in r.json().get("content", []) if b.get("type") == "text")
        clean = text.replace("```json", "").replace("```", "").strip()
        parsed = json.loads(clean)

        return jsonify({"ok": True, "side": side, "data": parsed})

    except Exception as e:
        return jsonify({"error": str(e)}), 500

    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ── Startup ──────────────────────────────────────────────────


# /generate-preuw-pdf  — Pre-UW Analyzer PDF Download
# ─────────────────────────────────────────────────────────────────────────────
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors as rl_colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
)
from reportlab.lib.enums import TA_CENTER, TA_LEFT
import datetime as _dt

_NAVY     = rl_colors.HexColor("#0D1B2A")
_RED_DK   = rl_colors.HexColor("#B91C1C")
_RED_LT   = rl_colors.HexColor("#FEE2E2")
_AMBER    = rl_colors.HexColor("#B45309")
_AMBER_LT = rl_colors.HexColor("#FEF3C7")
_GREEN_DK = rl_colors.HexColor("#166534")
_GREEN_LT = rl_colors.HexColor("#DCFCE7")
_BLUE_MID = rl_colors.HexColor("#1E40AF")
_BLUE_LT  = rl_colors.HexColor("#DBEAFE")
_GRAY_LT  = rl_colors.HexColor("#F3F4F6")
_GRAY_MID = rl_colors.HexColor("#D1D5DB")
_GRAY_DK  = rl_colors.HexColor("#374151")
_WHITE    = rl_colors.white
_BLACK    = rl_colors.black

_PW = 6.5 * inch

def _ps(name, **kw):
    return ParagraphStyle(name, **kw)

PS = {
    "banner":       _ps("banner",    fontSize=16, fontName="Helvetica-Bold",
                        textColor=_WHITE, alignment=TA_CENTER, leading=22),
    "subbanner":    _ps("subbanner", fontSize=9,  fontName="Helvetica",
                        textColor=_WHITE, alignment=TA_CENTER, leading=14),
    "h1":           _ps("h1",        fontSize=11, fontName="Helvetica-Bold",
                        textColor=_WHITE, alignment=TA_LEFT, leading=16),
    "h2":           _ps("h2",        fontSize=10, fontName="Helvetica-Bold",
                        textColor=_WHITE, alignment=TA_LEFT, leading=14),
    "h3":           _ps("h3",        fontSize=10, fontName="Helvetica-Bold",
                        textColor=_NAVY, leading=14, spaceBefore=6, spaceAfter=2),
    "body":         _ps("body",      fontSize=9,  fontName="Helvetica",
                        textColor=_BLACK, leading=14, spaceAfter=3),
    "bullet":       _ps("bullet",    fontSize=9,  fontName="Helvetica",
                        textColor=_BLACK, leading=14, leftIndent=14, spaceAfter=2),
    "bullet_red":   _ps("bul_r",     fontSize=9,  fontName="Helvetica",
                        textColor=_RED_DK, leading=14, leftIndent=14, spaceAfter=2),
    "bullet_amber": _ps("bul_a",     fontSize=9,  fontName="Helvetica",
                        textColor=_AMBER,  leading=14, leftIndent=14, spaceAfter=2),
    "bullet_green": _ps("bul_g",     fontSize=9,  fontName="Helvetica",
                        textColor=_GREEN_DK, leading=14, leftIndent=14, spaceAfter=2),
    "cb":           _ps("cb",        fontSize=9,  fontName="Helvetica",
                        textColor=_BLACK, leading=14, leftIndent=14, spaceAfter=2),
    "kv_key":       _ps("kv_key",    fontSize=9,  fontName="Helvetica-Bold",
                        textColor=_GRAY_DK, leading=13),
    "kv_val":       _ps("kv_val",    fontSize=9,  fontName="Helvetica",
                        textColor=_BLACK, leading=13),
    "tbl_hdr":      _ps("tbl_hdr",   fontSize=8,  fontName="Helvetica-Bold",
                        textColor=_WHITE, leading=12, alignment=TA_CENTER),
    "tbl_cell":     _ps("tbl_cell",  fontSize=8,  fontName="Helvetica",
                        textColor=_BLACK, leading=12),
    "tbl_cell_r":   _ps("tbl_cell_r",fontSize=8,  fontName="Helvetica",
                        textColor=_RED_DK, leading=12),
}

def _clean(text):
    text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
    text = re.sub(r'\*(.+?)\*',     r'\1', text)
    text = text.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')
    return text.strip()

def _bold(text):
    text = text.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')
    text = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', text)
    return text.strip()

def _classify_pdf(line):
    l = line.lower()
    if any(k in l for k in ["not provided","ineligible","hard stop","cannot","fail","critical","missing","exceeds"]):
        return "red"
    if any(k in l for k in ["warning","concern","flag","verify","pending","contingent","require","tbd"]):
        return "amber"
    if any(k in l for k in ["pass","meets","eligible","clear","strong","confirmed","approve","excellent"]):
        return "green"
    return "normal"

def _pdf_section_hdr(title, level=2):
    sty = PS["h1"] if level == 1 else PS["h2"]
    tbl = Table([[Paragraph(_clean(title), sty)]], colWidths=[_PW])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), _NAVY),
        ("ROWPADDING", (0,0), (-1,-1), 6),
    ]))
    return tbl

def _pdf_alert_box(text, style="red"):
    cmap = {"red":(_RED_LT,_RED_DK),"amber":(_AMBER_LT,_AMBER),
            "green":(_GREEN_LT,_GREEN_DK),"blue":(_BLUE_LT,_BLUE_MID)}
    bg, fg = cmap.get(style, (_RED_LT,_RED_DK))
    sty = _ps(f"ab_{style}", fontSize=9, fontName="Helvetica-Bold", textColor=fg, leading=13)
    tbl = Table([[Paragraph(_bold(text), sty)]], colWidths=[_PW])
    tbl.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),bg),
        ("ROWPADDING",(0,0),(-1,-1),7),
        ("BOX",(0,0),(-1,-1),1,fg),
    ]))
    return tbl

def _pdf_kv_row(key, val):
    tbl = Table([
        [Paragraph(_clean(key), PS["kv_key"]),
         Paragraph(_bold(val),  PS["kv_val"])]
    ], colWidths=[2.0*inch, 4.5*inch])
    tbl.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(0,0),_GRAY_LT),
        ("ROWPADDING",(0,0),(-1,-1),5),
        ("GRID",(0,0),(-1,-1),0.5,_GRAY_MID),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
    ]))
    return tbl

def _is_md_table_line(line):
    s = line.strip()
    return s.startswith("|") and "|" in s[1:]

def _parse_md_table(lines):
    rows = []
    header_done = False
    for line in lines:
        s = line.strip()
        if not s:
            continue
        # separator row (|---|---|)
        inner = s.strip("|").replace(" ","").replace("-","").replace("|","").replace(":","")
        if not inner:
            header_done = True
            continue
        cells = [c.strip() for c in s.strip("|").split("|")]
        if not header_done:
            rows.append([Paragraph(_clean(c), PS["tbl_hdr"]) for c in cells])
        else:
            cls = _classify_pdf(" ".join(cells))
            csty = PS["tbl_cell_r"] if cls == "red" else PS["tbl_cell"]
            rows.append([Paragraph(_bold(c), csty) for c in cells])
    if not rows:
        return None
    ncols = max(len(r) for r in rows)
    col_w = [_PW / ncols] * ncols
    tbl = Table(rows, colWidths=col_w, repeatRows=1)
    ts_cmds = [
        ("BACKGROUND", (0,0), (-1,0),  _NAVY),
        ("GRID",       (0,0), (-1,-1), 0.5, _GRAY_MID),
        ("ROWPADDING", (0,0), (-1,-1), 5),
        ("VALIGN",     (0,0), (-1,-1), "TOP"),
        ("ALIGN",      (0,0), (-1,0),  "CENTER"),
    ]
    for r_idx in range(1, len(rows)):
        bg = _WHITE if r_idx % 2 == 1 else _GRAY_LT
        ts_cmds.append(("BACKGROUND", (0, r_idx), (-1, r_idx), bg))
    tbl.setStyle(TableStyle(ts_cmds))
    return tbl

def _pdf_parse(raw_text, story):
    lines = raw_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]
        s = line.strip()
        i += 1

        if not s:
            story.append(Spacer(1, 4))
            continue

        # Markdown table block
        if _is_md_table_line(s):
            tbl_lines = [s]
            while i < len(lines):
                nxt = lines[i].strip()
                if _is_md_table_line(nxt):
                    tbl_lines.append(nxt)
                    i += 1
                elif nxt == "" and i + 1 < len(lines) and _is_md_table_line(lines[i + 1].strip()):
                    i += 1
                else:
                    break
            tbl = _parse_md_table(tbl_lines)
            if tbl:
                story.append(Spacer(1, 4))
                story.append(tbl)
                story.append(Spacer(1, 6))
            continue

        # Code block
        if s.startswith("```"):
            code_lines = []
            while i < len(lines):
                cl = lines[i].strip()
                i += 1
                if cl.startswith("```"):
                    break
                code_lines.append(_clean(cl))
            code_text = "<br/>".join(l for l in code_lines if l)
            if code_text:
                csty = _ps("code_b", fontSize=8, fontName="Courier",
                           textColor=_NAVY, leading=13, leftIndent=6)
                ctbl = Table([[Paragraph(code_text, csty)]], colWidths=[_PW])
                ctbl.setStyle(TableStyle([
                    ("BACKGROUND",(0,0),(-1,-1),_BLUE_LT),
                    ("ROWPADDING",(0,0),(-1,-1),8),
                    ("BOX",(0,0),(-1,-1),0.5,_BLUE_MID),
                ]))
                story.append(ctbl)
                story.append(Spacer(1, 6))
            continue

        # H1
        if re.match(r'^# ', s) and not s.startswith("##"):
            story.append(Spacer(1, 10))
            story.append(_pdf_section_hdr(re.sub(r'^# ', '', s), 1))
            story.append(Spacer(1, 4))
            continue

        # H2
        if re.match(r'^## ', s) and not s.startswith("###"):
            story.append(Spacer(1, 8))
            story.append(_pdf_section_hdr(re.sub(r'^## ', '', s), 2))
            story.append(Spacer(1, 4))
            continue

        # H3
        if re.match(r'^### ', s):
            story.append(Spacer(1, 6))
            story.append(Paragraph(_bold(re.sub(r'^### ', '', s)), PS["h3"]))
            story.append(HRFlowable(width=_PW, thickness=0.5, color=_GRAY_MID))
            story.append(Spacer(1, 3))
            continue

        # HR
        if re.match(r'^[-=]{3,}$', s):
            story.append(HRFlowable(width=_PW, thickness=0.5, color=_GRAY_MID))
            story.append(Spacer(1, 3))
            continue

        # Checkbox bullets: - [ ] / * [ ]
        if re.match(r'^[-*•]\s*\[[ xX]?\]', s):
            checked = bool(re.search(r'\[[xX]\]', s))
            content = re.sub(r'^[-*•]\s*\[[ xX]?\]\s*', '', s)
            story.append(Paragraph(("☑ " if checked else "☐ ") + _bold(content), PS["cb"]))
            continue

        # Regular bullets
        if re.match(r'^[-*•●]\s+', s):
            content = re.sub(r'^[-*•●]\s+', '', s)
            cls = _classify_pdf(content)
            bsty = {"red":PS["bullet_red"],"amber":PS["bullet_amber"],
                    "green":PS["bullet_green"]}.get(cls, PS["bullet"])
            story.append(Paragraph("• " + _bold(content), bsty))
            continue

        # Numbered list
        if re.match(r'^\d+\.\s+', s):
            num  = re.match(r'^(\d+)\.', s).group(1)
            content = re.sub(r'^\d+\.\s+', '', s)
            cls = _classify_pdf(content)
            col = {"red":_RED_DK,"amber":_AMBER,"green":_GREEN_DK}.get(cls,_BLACK)
            nsty = _ps(f"nl_{i}", fontSize=9, fontName="Helvetica",
                       textColor=col, leading=14, leftIndent=14, spaceAfter=2)
            story.append(Paragraph(f"{num}. " + _bold(content), nsty))
            continue

        # Standalone alert icons
        cls = _classify_pdf(s)
        if s[:1] in ("❌","⛔") or (cls == "red" and s.startswith("❌")):
            story.append(_pdf_alert_box(s, "red"))
            story.append(Spacer(1, 4))
            continue
        if s.startswith("⚠"):
            story.append(_pdf_alert_box(s, "amber"))
            story.append(Spacer(1, 4))
            continue
        if s.startswith("✅"):
            story.append(_pdf_alert_box(s, "green"))
            story.append(Spacer(1, 4))
            continue

        # Key: Value (short key ≤7 words, has a real value)
        if ":" in s and not s.startswith("http"):
            parts = s.split(":", 1)
            key_raw = re.sub(r'[*_]', '', parts[0]).strip()
            val_raw = parts[1].strip() if len(parts) > 1 else ""
            if key_raw and val_raw and len(key_raw) < 60 and len(key_raw.split()) <= 8:
                story.append(_pdf_kv_row(key_raw, val_raw))
                story.append(Spacer(1, 2))
                continue

        # Default body
        col = {"red":_RED_DK,"amber":_AMBER,"green":_GREEN_DK}.get(cls,_BLACK)
        dsty = _ps(f"d_{i}", fontSize=9, fontName="Helvetica",
                   textColor=col, leading=14, spaceAfter=3)
        story.append(Paragraph(_bold(s), dsty))


@app.route("/generate-preuw-pdf", methods=["POST"])
def generate_preuw_pdf():
    data     = request.get_json(force=True)
    raw_text = data.get("text", "").strip()
    borrower = (data.get("borrower", "") or "Borrower").strip()
    if not raw_text:
        return jsonify({"error": "No text provided"}), 400

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter,
        leftMargin=0.75*inch, rightMargin=0.75*inch,
        topMargin=0.6*inch, bottomMargin=0.7*inch)
    story = []

    today  = _dt.date.today().strftime("%B %d, %Y")
    banner = Table([
        [Paragraph("PRE-UNDERWRITING ANALYSIS", PS["banner"])],
        [Paragraph(f"{borrower}  |  C2 Financial Corporation — Simpson Team", PS["subbanner"])],
        [Paragraph(f"Prepared by Mark Luanio  |  {today}", PS["subbanner"])],
    ], colWidths=[_PW])
    banner.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),_NAVY),
        ("ROWPADDING",(0,0),(-1,-1),7),
    ]))
    story.append(banner)
    story.append(Spacer(1, 12))

    _pdf_parse(raw_text, story)

    def _footer(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(_GRAY_DK)
        canvas.drawCentredString(letter[0]/2, 0.4*inch,
            f"C2 Financial — Simpson Team  |  Mark Luanio  |  mark@simpson-team.com  |  "
            f"(619) 302-2020  |  CONFIDENTIAL — Internal Use Only  |  Page {doc.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)
    buf.seek(0)
    safe = re.sub(r"[^\w\s\-]", "", borrower).replace(" ", "_")
    return send_file(buf, as_attachment=True,
                     download_name=f"{safe}_PreUW_Analysis.pdf",
                     mimetype="application/pdf")


if __name__ == "__main__":
    print("\n  UW Workbench Server")
    print("  -------------------")
    print(f"  Anthropic API : {'OK' if ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith('YOUR_') else '!! not set'}")
    print(f"  Dropbox UWM   : {'OK' if dropbox_token('uwm') else '!! not set'}")
    print(f"  Dropbox Team  : {'OK' if dropbox_token('team') else '(optional) not set'}")
    print(f"  Model (label) : {ANTHROPIC_MODEL}")
    print(f"  Model (income): {ANTHROPIC_MODEL_INCOME}")
    print(f"\n  Server: http://localhost:{PORT}")
    print("  Leave this window open. Ctrl+C to stop.\n")
    port = int(os.environ.get("PORT", PORT))
    app.run(host="0.0.0.0", port=port, debug=False)