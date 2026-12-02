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
                "SITE_PASSWORD", "PORT", "MCP_TOKEN",
                "MICROSOFT_CLIENT_ID", "MICROSOFT_CLIENT_SECRET",
                "MICROSOFT_TENANT_ID", "MICROSOFT_REFRESH_TOKEN"]:
        val = os.environ.get(key)
        if val:
            cfg[key] = val.strip()
    return cfg

CFG               = load_config()
ANTHROPIC_API_KEY = CFG.get("ANTHROPIC_API_KEY", "")
ANTHROPIC_MODEL        = CFG.get("ANTHROPIC_MODEL", "claude-opus-5-5")
ANTHROPIC_MODEL_INCOME = CFG.get("ANTHROPIC_MODEL_INCOME", "claude-opus-5-5")
SITE_PASSWORD     = CFG.get("SITE_PASSWORD", "")
PORT              = int(CFG.get("PORT", os.environ.get("PORT", "5833")))

DROPBOX_BASE = {
    # PSC — Stacked Files saves under each borrower's client folder
    "team": "/PSC Team Folder/Pacific Shore Capital/Clients",
}

# ── PSC Lender Reference path (replaces residential MKB) ─────
PSC_LENDER_REF_PATH = "/PSC Team Folder/Pacific Shore Capital/CLAUDE AI/LENDER REFERENCE"
PSC_PERFECT_FILES_PATH = "/PSC Team Folder/Pacific Shore Capital/CLAUDE AI/PERFECT FILES"
PSC_CLAUDE_AI_ROOT = "/PSC Team Folder/Pacific Shore Capital/CLAUDE AI"

# ── In-memory session state ───────────────────────────────────
# Tracks the last Dropbox folder saved per session token so
# Pre-UW Analyzer can auto-pull docs without manual path entry.
LAST_SAVED_STATE: dict = {}   # { token: { "folder": str, "borrower": str, "account": str } }

# ── PSC Lender Reference cache (replaces residential MKB cache) ──
import time as _time
_PSC_KB_CACHE = {"text": "", "loaded_at": 0.0}
_PSC_KB_CACHE_TTL = 4 * 3600  # 4 hours

def fetch_psc_lender_reference() -> str:
    """Fetch all .md lender reference files from PSC LENDER REFERENCE folder in Dropbox.
    Returns combined markdown text, or empty string on failure. Never raises."""
    try:
        token = dropbox_token("team")   # was a static config token Render doesn't have
        if not token:
            print("  ~ PSC KB: no Dropbox token available")
            return ""

        # dbx_headers adds the team-space root; without it /PSC Team Folder/... is not found
        headers = dbx_headers(token)

        resp = requests.post(
            "https://api.dropboxapi.com/2/files/list_folder",
            headers=headers,
            json={"path": PSC_LENDER_REF_PATH, "recursive": False,
                  "limit": 50, "include_non_downloadable_files": False},
            timeout=15
        )
        if resp.status_code != 200:
            print(f"  ~ PSC KB list failed: HTTP {resp.status_code}")
            return ""

        entries = sorted(
            [e for e in resp.json().get("entries", [])
             if e.get(".tag") == "file" and e.get("name", "").endswith(".md")],
            key=lambda e: e.get("name", "").lower()
        )

        if not entries:
            print("  ~ PSC KB: no .md files found in LENDER REFERENCE folder")
            return ""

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
                text = content_resp.text
                if text.strip().startswith("<"):
                    print(f"  ~ PSC KB skipped {entry['name']}: HTML response (token expired?)")
                    continue
                lender_name = entry['name'].replace('_Lender_Reference.md', '').replace('_', ' ')
                combined.append(f"## {lender_name}\n\n{text}")
                print(f"  ~ PSC KB loaded: {entry['name']} ({len(text):,} chars)")
            except Exception as e:
                print(f"  ~ PSC KB download error ({entry['name']}): {e}")
                continue

        result = "\n\n---\n\n".join(combined)
        print(f"  ~ PSC KB: {len(entries)} lender files loaded ({len(result):,} total chars)")
        return result

    except Exception as e:
        print(f"  ~ fetch_psc_lender_reference failed: {e}")
        return ""

def get_psc_kb() -> str:
    """Return cached PSC lender reference, refreshing if stale. Never raises."""
    now = _time.time()
    if now - _PSC_KB_CACHE["loaded_at"] > _PSC_KB_CACHE_TTL:
        fresh = fetch_psc_lender_reference()
        _PSC_KB_CACHE["text"] = fresh
        _PSC_KB_CACHE["loaded_at"] = now
        if fresh:
            print(f"  ~ PSC KB cache refreshed ({len(fresh):,} chars)")
        else:
            print("  ~ PSC KB cache: nothing loaded — check Dropbox token and folder path")
    return _PSC_KB_CACHE["text"]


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
        if r.status_code != 200:
            print(f"  ~ Dropbox token refresh failed: HTTP {r.status_code} — {r.text}")
            return ""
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


# Stacked Files mirrors PSC's actual file-naming convention document:
#   Clients/<Borrower>/+ Financials/<Bank Statements|Tax Returns>/<file>
#   Clients/<Borrower>/+ Financials/Business - <Entity Name>/<file>   ← Owner-User business docs
#   Clients/<Borrower>/+ Entity Docs/<file>
#   Clients/<Borrower>/<Property Address>/Due Diligence/<file>
#   Clients/<Borrower>/<Property Address>/Escrow, Title, Insurance/<file>
#   Clients/<Borrower>/<Property Address>/Lender Forms/<Signed|Unsigned>/<file>
#   Clients/<Borrower>/<Property Address>/Lines of Credit/<file>
#   Clients/<Borrower>/<Property Address>/Property Info/<file>        ← includes Construction docs
# — plus a separate lead/quote-stage path for prospects who aren't clients yet:
#   Clients/+ Financing Quotes/<Referring Partner or Prospect>/<Property Address>/<file>
#   (flat — no category split — since the quote requester isn't necessarily the buyer)
PROPERTY_SUBFOLDERS = ["Due Diligence", "Escrow, Title, Insurance", "Lender Forms", "Lines of Credit", "Property Info"]
DEFAULT_PROPERTY_SUBFOLDER = "Property Info"
LENDER_FORMS_SUBFOLDERS = ["Signed", "Unsigned"]
FINANCIALS_FOLDER = "+ Financials"         # borrower-level docs not tied to one property
FINANCIALS_BUCKETS = ["Bank Statements", "Tax Returns"]
BUSINESS_SUBFOLDER_PREFIX = "Business - "  # + Financials/Business - <Entity Name>/ (Owner-User)
ENTITY_DOCS_FOLDER = "+ Entity Docs"       # borrower-level, sibling to + Financials
LEADS_ROOT = "+ Financing Quotes"          # Clients/+ Financing Quotes/<name>/<property>/<file>

# Stacked Files accepts PDFs plus the Excel/Word formats real client folders
# are full of (Sizers, financing quotes, P&Ls). Files always save under their
# own original extension — never forced to .pdf.
ALLOWED_UPLOAD_EXTS = {".pdf", ".xlsx", ".xlsm", ".xls", ".docx", ".doc"}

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
LABEL_SYSTEM = f"""You are a senior loan processor for Pacific Shore Capital (PSC), filing documents into the firm's real Dropbox client-folder structure using PSC's own file-naming convention.

PSC's folder structure for a confirmed client:
  <Borrower>/+ Financials/Bank Statements/<file>     — bank/brokerage/asset statements
  <Borrower>/+ Financials/Tax Returns/<file>         — 1040s, 1065s, 1120s, K-1s, tax transcripts
  <Borrower>/+ Financials/Business - [Entity Name]/<file> — Owner-User business docs: balance sheet, business P&L, paystubs, W-2s, business license, business plan, resume, when the loan is an owner-user commercial deal for a specific operating business
  <Borrower>/+ Financials/<file>                     — other borrower-level docs (paystub, W-2, 1099, credit report, driver license, passport, personal financial statement, schedule of real estate, resume, MORTGAGE STATEMENTS) that don't fit Bank Statements, Tax Returns, or a Business folder

MORTGAGE STATEMENTS — per PSC's instruction: a mortgage statement always goes in the borrower-level + Financials folder (property_address = "", category = "", financials_bucket = ""), even though the statement shows a property address. Do NOT create or route it into a property folder — PSC rarely receives these, and a property folder should not be created just for one. The property's address goes in the FILE NAME instead (see naming convention below).
  <Borrower>/+ Entity Docs/<file>                    — entity/trust/LLC formation and governance docs (EIN letter, operating agreement, articles of organization, trust certification)

CONFIRMED BUG — K-1 vs. Entity Docs: a K-1 is a TAX document and always belongs in + Financials/Tax Returns, even when it names an LLC (e.g. "Daimler 1, LLC," "Main St LLC") — the presence of an entity name in a K-1's title/filename does NOT make it an entity document. Do not route a K-1 to + Entity Docs just because an LLC is mentioned. + Entity Docs is ONLY for actual formation/governance paperwork — EIN letter, operating agreement, articles of organization, trust certification — documents that establish or govern the entity itself, not documents that merely reference the entity's name (like a K-1, a 1065, or a bank statement titled with the LLC's name).
  <Borrower>/<Property Address>/Due Diligence/<file>       — appraisal, ALTA survey, insurance policy, loss runs, NHD report, building records/permits, property inspections
  <Borrower>/<Property Address>/Escrow, Title, Insurance/<file> — escrow docs, title commitments, HOI/insurance policies for that property's transaction
  <Borrower>/<Property Address>/Lender Forms/<file>        — financing quotes, loan approval, lender-specific paperwork for that property
  <Borrower>/<Property Address>/Lines of Credit/<file>     — HELOC/LOC statements, LOC estimated closing statements, letters of interest tied to a line of credit on that property
  <Borrower>/<Property Address>/Property Info/<file>       — rent rolls, P&L/income-expense, cash flow statements, tax bills, cap ex, title profiles, sizer/underwriting worksheets, leases, offering memoranda (OM), and construction docs (contractor agreement, contractor's license, plans, construction budget) for that property

ALLOWED categories (choose exactly one, only when the document is tied to a specific property): {", ".join(PROPERTY_SUBFOLDERS)}

Return ONLY a JSON object, no prose, no markdown fences:
{{"doc_type": "...", "file_name": "...", "property_address": "...", "category": "...", "form_status": "...", "escrow_subfolder": "...", "financials_bucket": "...", "business_entity": "..."}}

FIELD RULES:

doc_type — a short human label, e.g. "Mortgage Statement", "1040 Tax Return", "Financing Quote", "Title Profile", "Homeowners Insurance", "Driver License", "Bank Statement", "Rent Roll", "Sizer", "Lease", "OM" (Offering Memorandum), "Cash Flow".

property_address — the street address (street only, no city/state/zip) of the SUBJECT property this document is about, if it's clearly about one specific property PSC is financing or tracking. Try hard to find this before giving up — a document type like a P&L, rent roll, sizer, appraisal, financing quote, title profile, OM, or lease is essentially always about a specific property, so look for: a street address anywhere in the document, a property/project name in a header or title (e.g. "Riverside Apartments", "930 B St Portfolio"), a unit/suite reference, or an address embedded in a rent roll or lease line item. If you find a project/property NAME but no street address, return that name instead of an empty string — a named identifier is far better than losing the document into generic borrower-level storage. Only return an EMPTY STRING "" when the document is genuinely borrower-level with no property tie at all (paystub, W-2, 1099, 1040/tax return, K-1, credit report, driver license, passport, personal financial statement, schedule of real estate, resume/background, entity/trust/LLC formation docs, bank/brokerage statements not securing a specific property, mortgage statements — these go to + Financials with the address in the file name instead).

category — one of the ALLOWED categories above, chosen ONLY when property_address is non-empty. Use "" otherwise.
  Due Diligence             — appraisal, ALTA survey, insurance policy (the actual issued policy, not HOI requests), loss runs, NHD (Natural Hazard Disclosure) report, building records/permits, property/deck/roof inspections
  Escrow, Title, Insurance  — title commitments/policies, escrow instructions, HOI/insurance policies for that property's transaction, purchase agreement/sales contract, counter offer. Closing Disclosure, Closing/Final Settlement Statement, Final Buyer Statement, and Final Seller Statement specifically belong in this category's "Loan Docs" subfolder — set escrow_subfolder to "Loan Docs" for these five document types, or "" for everything else in this category (title docs, escrow instructions, HOI, purchase agreement, counter offer stay directly in Escrow, Title, Insurance with no subfolder).
  Lender Forms              — financing quotes, term sheets, loan approval/lender-specific paperwork for that property
  Lines of Credit           — HELOC or LOC statements, LOC estimated closing statements, letters of interest specifically tied to a line of credit (not the primary acquisition/refi loan) on that property
  Property Info             — rent rolls, P&L/income-expense statements, cash flow statements/proformas, leases, offering memoranda (OM), tax bills, cap ex, title profiles, sizer/underwriting worksheets, reposition plans, and construction documents (contractor agreement, contractor's license, plans, construction budget) — the general bucket for property records

  Due Diligence vs. Property Info — Appraisal, ALTA, inspections, loss runs, and NHD reports go to Due Diligence (formal third-party reports ordered during underwriting). General property records the borrower/broker already has on hand (rent roll, P&L, OM, tax bill, title profile) go to Property Info instead.

  Lines of Credit vs. Lender Forms — only use Lines of Credit when the document is specifically about a HELOC/LOC on this property (not the primary loan being originated). Financing quotes and lender paperwork for the primary acquisition or refinance loan still go to Lender Forms.

  Title Profile vs. Title Commitment/Policy — do not confuse these two. A "Title Profile" is a general property/ownership RESEARCH report from a title company (e.g. Chicago Title, First American) — typically titled "Property Profile" by the vendor itself, containing sections like a cover sheet, property photo, property overview, ownership/vesting history, and tax information. It is informational, not tied to an active escrow, and goes to Property Info. A "Title Commitment" or "Title Policy" is a formal legal document tied to an active closing/escrow transaction (insuring title, listing exceptions/exclusions for a specific pending transaction) and goes to Escrow, Title, Insurance instead. If a title-company document reads like a research/overview report rather than a transaction-specific legal commitment or policy, classify it as "Title Profile" under Property Info regardless of what the vendor printed as its own document title.

form_status — ONLY set when category is "Lender Forms": return "Signed" if the document shows completed signatures/initials/executed dates, or "Unsigned" if it is a blank template, unexecuted form, or you cannot tell. Use "" when category is not "Lender Forms".

escrow_subfolder — ONLY set when category is "Escrow, Title, Insurance": return "Loan Docs" if the document is a Closing Disclosure, Closing/Final Settlement Statement, Final Buyer Statement, or Final Seller Statement — these five go in a "Loan Docs" subfolder within Escrow, Title, Insurance. Return "" for every other Escrow, Title, Insurance document (title commitments/policies, escrow instructions, HOI, purchase agreement, counter offer) — those stay directly in Escrow, Title, Insurance with no subfolder. Use "" when category is not "Escrow, Title, Insurance".

financials_bucket — ONLY set when property_address is empty (borrower-level document): return "Bank Statements" for bank/brokerage/asset statements, "Tax Returns" for 1040/1065/1120/K-1/tax transcripts, "Entity Docs" for entity/trust/LLC formation and governance docs, "Business" for Owner-User business-operating documents (balance sheet, business P&L, paystub, W-2, business license, business plan, resume — ONLY when the document is clearly tied to the borrower's operating business for an owner-user commercial deal), or "" for everything else borrower-level (paystub/W-2 NOT tied to an owner-user business, 1099, credit report, driver license, passport, personal financial statement, schedule of real estate, resume not tied to a business). Use "" when property_address is non-empty.

business_entity — ONLY set when financials_bucket is "Business": the operating business/entity name this document belongs to (e.g. "Main St Auto Repair", "Smith Dental Group"). Extract from the document itself (letterhead, business license, entity name in the P&L/balance sheet). If you cannot identify a specific business name, use "" and the document will fall back to the general + Financials folder instead of a business-specific one.

file_name — a clean filename ending in .pdf, following PSC's exact naming convention by document type. Street addresses are street only — never city/state/zip.

  Bank Statements (financials_bucket = "Bank Statements"):
    ASSETS - [Period] - $[Balance] - [Bank] -[Last4] - [Account Holder Name or Entity Name].pdf
    Example: ASSETS - May 2025 - $100,000 - Chase Bank -1234 - Matthew R Upchurch.pdf
    Example: ASSETS - May 2025 - $50,000 - Chase Bank -5678 - Main St LLC.pdf
    Example: ASSETS - Q1 2026 - $152,270 - Schwab -0601 - Stasia Smith.pdf
    ACCOUNT HOLDER (per PSC's instruction): for an individual/personal account, use the account holder's actual name exactly as printed on the statement (written in normal title case, e.g. "Matthew R Upchurch", not all caps) — do NOT use the word "Personal." For a joint account, include both holders joined with "&" (e.g. "John & Jane Doe"). For a business account, use the business/entity name as printed (unchanged from before).
    PERIOD: for a normal monthly statement, use [Month Year] (e.g. "June 2026"). For a QUARTERLY statement (one statement covering a 3-month calendar quarter — common for retirement/brokerage accounts), use the quarter instead: Jan–Mar = Q1, Apr–Jun = Q2, Jul–Sep = Q3, Oct–Dec = Q4 (e.g. a Jan–Mar 2026 statement → "Q1 2026"). If a multi-month statement period does not line up with a calendar quarter, use the month range instead (e.g. "Feb-Apr 2026").
    CONFIRMED BUG — do not repeat this: file_name was coming back identical to the ORIGINAL uploaded filename for every bank statement tested (e.g. "WF Savings August Statement.pdf" saved right back out as "WF Savings August Statement.pdf," and "June 5128.pdf" saved as "June 5128.pdf") — the naming convention above was never actually applied. Never take that shortcut. The bank name, account holder, last 4 digits of the account number, statement month/year, and ending balance are normally all printed together on the statement's summary/first page — actively look there and build the filename from them. Only leave file_name as an empty string (which falls back to the original filename) in the genuine case where you truly cannot find an ending balance anywhere in the document after actually looking — that should be rare, never the default response to a bank statement.

  Tax Returns (financials_bucket = "Tax Returns"):
    [Year] [Form] - [Name].pdf
    Example: 2023 1040 - Smith, John.pdf
    Example: 2023 1065 - ABC Company.pdf
    Example: 2023 K-1 - Main St LLC.pdf

  Entity Docs (financials_bucket = "Entity Docs"):
    [Doc Type] - [Entity Name].pdf
    Example: EIN Letter - Main St LLC.pdf
    Example: Operating Agreement - Main St LLC.pdf

  Business — Owner-User (financials_bucket = "Business"):
    [Doc Type] - [Year or Date].pdf  (entity name is implied by the Business - [Entity Name] folder itself, don't repeat it in the filename)
    Example: Balance Sheet - 2024.pdf
    Example: P&L - 2024.pdf
    Example: Paystub - [MM-DD-YY].pdf
    Example: W-2 - 2024.pdf
    Example: Business License.pdf
    Example: Business Plan.pdf
    Example: Resume - [Borrower Name].pdf

  Property Info — Construction docs (category = "Property Info"):
    Contractor Agreement - [Street Address].pdf
    Contractors License - [Contractor Name].pdf
    Plans - [Street Address].pdf
    Construction Budget - [Street Address].pdf

  + Financials — Mortgage Statements (property_address = "", saved in borrower-level + Financials, NOT a property folder):
    Mortgage Statement - [Street Address] - [Month Year].pdf
    Example: Mortgage Statement - 2893 McGraw St - May 2026.pdf
    Use the street address of the property the mortgage is on (street only, no city/state/zip) and the statement date's month/year.

  Property Info:
    Rent Roll - [Month Year].pdf
    P&L - [Year].pdf
    P&L - YTD [Year] thru [Month].pdf
    Cash Flow - [Year].pdf  (or "Cash Flow - [Street Address].pdf" for a proforma not tied to one year)
    Tax Bill - [Year range] [Street Address].pdf
    Cap Ex - [Year range].pdf
    Title Profile - [Street Address].pdf
    Sizer - [Street Address] - [MM-DD-YY].pdf
    Example: Sizer - 930 B St - 08-17-26.pdf
    Lease - [Unit/Suite] - [Tenant Name].pdf  (use "[Street Address]" instead of unit/suite if the document doesn't specify one)
    OM - [Street Address].pdf  (Offering Memorandum — always abbreviate to "OM" in the filename)
    (for other Property Info docs not listed: "[Doc Type] - [Street Address or detail].pdf")

  Lender Forms:
    [Doc Type] - [Street Address] - [MM-DD-YY].pdf
    Example: Financing Quote - 5253 El Cajon Blvd - 06-11-26.pdf

  Escrow, Title, Insurance:
    [Doc Type] - [Street Address].pdf
    Example: Homeowners Insurance - 930 B St.pdf

  Due Diligence:
    [Doc Type] - [Street Address].pdf
    Example: Appraisal - 930 B St.pdf
    Example: ALTA Survey - 930 B St.pdf
    Example: Loss Runs - 930 B St.pdf
    Example: NHD Report - 930 B St.pdf

  Lines of Credit:
    [Doc Type] - [Lender] - [Street Address].pdf
    Example: HELOC Statement - Chase - 930 B St.pdf
    Example: LOC Estimated Closing Statement - 930 B St.pdf

  Other borrower-level docs (financials_bucket = ""):
    [Doc Type].pdf  or  [Doc Type] - [Date].pdf
    Example: Personal Financial Statement.pdf
    Example: Schedule of Real Estate.pdf
    Example: Driver License.pdf
    Example: Credit Report - Equifax.pdf"""

# ── Routing safety net (keyword override on top of the AI) ──
def classify_document(doc_type, file_name, ai_property_address, ai_category,
                       ai_form_status, ai_financials_bucket, ai_business_entity="",
                       ai_escrow_subfolder=""):
    """Returns (property_address, category, form_status, financials_bucket, business_entity, escrow_subfolder).
    Empty property_address means the document belongs under the borrower-level
    '+ Financials' or '+ Entity Docs' folder instead of any property."""
    blob = f"{doc_type} {file_name}".lower()

    # These document types are ALWAYS borrower-level, regardless of what the
    # AI guessed for property_address — misfiling them into a property folder
    # is worse clutter than a slightly-too-eager "+ Financials" placement.
    # CONFIRMED BUG: this list used to include a bare "llc", and it was
    # checked BEFORE tax_kw — so any tax return that named an LLC (e.g.
    # "2025 1065 - Daimler 1 LLC.pdf", "2025 K-1 - Main St LLC.pdf") got
    # forced into Entity Docs. An LLC name alone doesn't make something an
    # entity document. Removed "llc" and moved the tax check first below.
    entity_kw = ["trust cert", "entity doc", "operating agreement", "articles of",
                 "ein letter", "trust formation"]
    tax_kw = ["1040", "1065", "1120", "k-1", "k1 ", "tax return", "tax transcript",
              "schedule c", "1099"]
    bank_kw = ["bank statement", "asset statement", "brokerage statement",
               "checking", "savings", "money market", "assets - "]
    # Docs that CAN belong to an Owner-User operating business — only routed
    # to the Business subfolder when the AI identified a business_entity;
    # otherwise they fall through to the generic borrower-level keywords below.
    business_capable_kw = [
        "balance sheet", "business license", "business plan",
        "paystub", "pay stub", "payroll", "w-2", "w2 ", "resume",
    ]
    other_borrower_kw = [
        "paystub", "pay stub", "payroll", "w-2", "w2 ", "voe", "wvoe",
        "1095", "credit report", "driver license",
        "drivers license", "passport", "personal financial statement",
        "schedule of real estate", "resume", "background",
        # Per PSC: mortgage statements always go to borrower-level
        # + Financials (address goes in the file name), never into a
        # property folder — this was creating a new property folder just
        # for one mortgage statement.
        "mortgage statement",
    ]
    # NOTE: "p&l - " / "profit and loss" were removed from the list above —
    # confirmed real bug: this forced EVERY P&L to +Financials regardless of
    # ai_property_address, even overriding a property address the user had
    # already selected/entered for the upload batch. Most P&Ls are tied to a
    # specific property (same as a rent roll, sizer, or T-12) — a P&L should
    # fall through to the normal property_address logic below like any other
    # property-level document type, only landing at borrower-level when the
    # AI genuinely couldn't tie it to a property (e.g. a personal P&L for an
    # owner-user operating business, which the Business-bucket logic above
    # already handles separately).

    # Tax returns checked FIRST — a 1065/1040/1120/K-1 always belongs in
    # Tax Returns, even when it names an LLC or entity.
    if any(k in blob for k in tax_kw):
        return "", "", "", "Tax Returns", "", ""
    if any(k in blob for k in entity_kw):
        return "", "", "", "Entity Docs", "", ""
    if any(k in blob for k in bank_kw):
        return "", "", "", "Bank Statements", "", ""

    # Owner-User business docs — only when the AI confidently named a business
    # entity AND the doc type is one that can plausibly belong to a business.
    business_entity = (ai_business_entity or "").strip()
    if (ai_financials_bucket == "Business" and business_entity
            and any(k in blob for k in business_capable_kw)):
        return "", "", "", "Business", business_entity, ""

    if any(k in blob for k in other_borrower_kw):
        return "", "", "", "", "", ""

    property_address = (ai_property_address or "").strip().strip(",")
    if not property_address:
        bucket = ai_financials_bucket if ai_financials_bucket in (FINANCIALS_BUCKETS + ["Entity Docs", "Business"]) else ""
        entity = business_entity if bucket == "Business" else ""
        return "", "", "", bucket, entity, ""

    category = ai_category if ai_category in PROPERTY_SUBFOLDERS else ""
    if not category:
        # Checked in order of specificity — Due Diligence and Lines of Credit
        # keywords are narrow/unambiguous, so they're checked before the
        # broader Escrow/Lender Forms buckets to avoid misrouting.
        dd_kw = ["appraisal", "alta survey", "alta report", "loss runs",
                 "nhd", "natural hazard disclosure", "building record",
                 "building permit", "deck inspection", "roof inspection",
                 "property inspection", "insurance policy"]
        loc_kw = ["heloc", "line of credit", "loc statement",
                  "loc estimated closing", "loc closing statement"]
        # NOTE: bare "title" is deliberately excluded — it would also match
        # "Title Profile" (a Property Info document, not an escrow/title
        # document). Only specific escrow/title-transaction phrases here.
        # Bare "insurance" is also excluded — "insurance policy" (Due
        # Diligence, above) vs. COI/EOI/HOI insurance requests (Escrow,
        # below) are different documents that both contain the word.
        # Sales contract/counter offer/settlement/closing docs added here as
        # a fallback safety net — the primary fix is the prompt now telling
        # the AI to classify these as Escrow, Title, Insurance directly, but
        # this keyword list catches it too if ai_category came back invalid.
        esc_kw    = ["escrow", "title commitment", "title policy", "title insurance",
                     "preliminary title", "coi ", "eoi ", "certificate of insurance",
                     "evidence of insurance", "hoi ", "homeowners insurance",
                     "purchase agreement", "sales contract", "counter offer",
                     "closing disclosure", "closing statement", "closing settlement",
                     "settlement statement", "buyer statement", "seller statement"]
        lender_kw = ["financing quote", "lender form", "loan approval", "term sheet"]
        construction_kw = ["contractor agreement", "contractor's license",
                            "contractors license", "construction budget",
                            "construction contract", "building plans"]
        if any(k in blob for k in dd_kw):
            category = "Due Diligence"
        elif any(k in blob for k in loc_kw):
            category = "Lines of Credit"
        elif any(k in blob for k in esc_kw):
            category = "Escrow, Title, Insurance"
        elif any(k in blob for k in lender_kw):
            category = "Lender Forms"
        elif any(k in blob for k in construction_kw):
            category = "Property Info"
        else:
            category = DEFAULT_PROPERTY_SUBFOLDER

    form_status = ""
    if category == "Lender Forms":
        form_status = ai_form_status if ai_form_status in LENDER_FORMS_SUBFOLDERS else "Unsigned"

    # "Loan Docs" subfolder within Escrow, Title, Insurance — for Closing
    # Disclosure / Closing/Final Settlement Statement / Final Buyer Statement /
    # Final Seller Statement only. Trust the AI's own field first; fall back
    # to keyword detection so this works even if the AI left it blank.
    escrow_subfolder = ""
    if category == "Escrow, Title, Insurance":
        if ai_escrow_subfolder == "Loan Docs":
            escrow_subfolder = "Loan Docs"
        else:
            closing_kw = ["closing disclosure", "closing statement", "closing settlement",
                          "settlement statement", "buyer statement", "seller statement"]
            if any(k in blob for k in closing_kw):
                escrow_subfolder = "Loan Docs"

    return property_address, category, form_status, "", "", escrow_subfolder

def _normalize_address(s):
    """Loose match key for property folder names — ignores case, punctuation,
    and spacing so '930 B St' and '930 B St.' resolve to the same folder."""
    return re.sub(r"[^a-z0-9]+", "", (s or "").lower())

# ── Filename fallback ────────────────────────────────────────
def parse_filename_fallback(filename):
    return {"doc_type": "⚠ AI labeling failed — kept original filename", "file_name": os.path.basename(filename),
            "property_address": "", "category": "", "form_status": "", "financials_bucket": "", "business_entity": ""}

# ── Claude label call ────────────────────────────────────────
def _call_claude_label_content(content_blocks):
    if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
        raise RuntimeError("ANTHROPIC_API_KEY not set in config.txt")
    payload = {
        "model": ANTHROPIC_MODEL,
        # Was 400 — same class of bug already confirmed on the Sizer
        # categorize call: too tight a budget silently truncates the JSON
        # response, which then fails to parse and falls into the exception
        # handler below. Raised for headroom; this call's JSON is small
        # (8 short fields) so 1200 is generous, not wasteful.
        "max_tokens": 1200,
        "system": LABEL_SYSTEM,
        "messages": [{"role": "user", "content": content_blocks}],
    }
    r = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={"x-api-key": ANTHROPIC_API_KEY,
                 "anthropic-version": "2023-06-01",
                 "content-type": "application/json"},
        json=payload, timeout=120,
    )
    if r.status_code != 200:
        # Surface Anthropic's actual error body, not just "400 Client Error:
        # Bad Request" — that generic requests message hides the real
        # validation reason (bad model name, malformed content block,
        # unsupported param, etc.), which is exactly what's needed to
        # diagnose a fresh failure after an API-key swap.
        raise RuntimeError(f"Anthropic API error: HTTP {r.status_code} — {r.text[:500]}")
    resp_json = r.json()
    text = "".join(b.get("text","") for b in resp_json.get("content",[]) if b.get("type")=="text")
    try:
        return json.loads(text.replace("```json","").replace("```","").strip())
    except json.JSONDecodeError as e:
        # Surface WHY, not just a bare parse failure — this is exactly the
        # kind of silent failure that was masking real bugs: routing still
        # "looked" right because classify_document() independently
        # re-derives the bucket from keywords in the fallback filename, so
        # nothing in the UI showed anything had gone wrong.
        stop_reason = resp_json.get("stop_reason", "unknown")
        raise RuntimeError(
            f"label JSON failed to parse (stop_reason={stop_reason}): {e}. "
            f"Response tail: ...{text[-200:]}"
        ) from e

def call_claude_label(b64_small, original_filename, known_property_address=""):
    """PDFs — Claude reads the actual page images."""
    hint = (
        f"\n\nA property address was already selected/entered for this upload batch: \"{known_property_address}\". "
        f"If this document's own naming convention calls for a street address in the filename (e.g. Tax Bill, Sizer, "
        f"Financing Quote, Mortgage Statement) but the document itself doesn't clearly state one (e.g. a tax bill that "
        f"only shows a parcel number), use this known address in the filename instead of omitting it."
        if known_property_address else ""
    )
    return _call_claude_label_content([
        {"type": "document",
         "source": {"type": "base64", "media_type": "application/pdf", "data": b64_small}},
        {"type": "text",
         "text": f"Original filename: {original_filename}{hint}\nIdentify and return the JSON object only."},
    ])

def call_claude_label_text(extracted_text, original_filename, known_property_address=""):
    """Excel/Word — Claude reads extracted text/cell content instead of page images."""
    if not (extracted_text or "").strip():
        raise RuntimeError("no extractable text")
    hint = (
        f"\n\nA property address was already selected/entered for this upload batch: \"{known_property_address}\". "
        f"If this document's own naming convention calls for a street address in the filename (e.g. Tax Bill, Sizer, "
        f"Financing Quote, Mortgage Statement) but the document itself doesn't clearly state one (e.g. a tax bill that "
        f"only shows a parcel number), use this known address in the filename instead of omitting it."
        if known_property_address else ""
    )
    return _call_claude_label_content([
        {"type": "text",
         "text": f"Original filename: {original_filename}{hint}\n\nExtracted document content:\n{extracted_text[:12000]}\n\nIdentify and return the JSON object only."},
    ])

# ── Excel / Word text extraction ──────────────────────────────
def extract_xlsx_text(file_bytes, max_sheets=3, max_rows=60, max_cols=25):
    try:
        wb = load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
        parts = []
        for ws in wb.worksheets[:max_sheets]:
            parts.append(f"=== Sheet: {ws.title} ===")
            for r_idx, row in enumerate(ws.iter_rows(max_row=max_rows, max_col=max_cols, values_only=True)):
                if r_idx >= max_rows:
                    break
                cells = ["" if c is None else str(c) for c in row]
                while cells and cells[-1] == "":
                    cells.pop()
                if cells:
                    parts.append(" | ".join(cells))
        return "\n".join(parts)
    except Exception as e:
        print(f"  ~ xlsx text extract failed: {e}")
        return ""

def extract_docx_text(file_bytes, max_paragraphs=200, max_table_rows=30):
    try:
        from docx import Document as DocxDocument
        doc = DocxDocument(io.BytesIO(file_bytes))
        parts = [p.text for p in doc.paragraphs if p.text.strip()][:max_paragraphs]
        for table in doc.tables[:5]:
            for row in table.rows[:max_table_rows]:
                cells = [c.text.strip() for c in row.cells]
                if any(cells):
                    parts.append(" | ".join(cells))
        return "\n".join(parts)
    except Exception as e:
        print(f"  ~ docx text extract failed: {e}")
        return ""

# ── Dropbox helpers ──────────────────────────────────────────
# NOTE: Without a Dropbox-API-Path-Root header, the raw HTTP API resolves
# every path (e.g. "/PSC Team Folder/...") against the user's individual
# HOME namespace — NOT the root namespace where shared/team-mounted
# folders like "PSC Team Folder" actually live. That mismatch means
# "/PSC Team Folder/..." looks valid but silently auto-creates a brand
# new, private folder tree of that name inside the user's own personal
# Dropbox space instead of writing into the real shared team folder.
# We fetch the account's real root_namespace_id once and pin every
# Dropbox API call to it so paths resolve the same way they do in the
# Dropbox web/desktop app.
_DBX_ROOT_NS_CACHE = {"id": ""}

def _dropbox_root_namespace_id(token):
    if _DBX_ROOT_NS_CACHE["id"]:
        return _DBX_ROOT_NS_CACHE["id"]
    if not token:
        return ""
    try:
        r = requests.post(
            "https://api.dropboxapi.com/2/users/get_current_account",
            headers={"Authorization": f"Bearer {token}"},
            timeout=10,
        )
        if r.status_code != 200:
            print(f"  ~ Dropbox root namespace lookup failed: HTTP {r.status_code} — {r.text[:120]}")
            return ""
        ns_id = (r.json().get("root_info") or {}).get("root_namespace_id", "")
        if ns_id:
            _DBX_ROOT_NS_CACHE["id"] = ns_id
        return ns_id
    except Exception as e:
        print(f"  ~ Dropbox root namespace lookup failed: {e}")
        return ""

def dbx_headers(token, json_arg=None, content=False):
    h = {"Authorization": f"Bearer {token}"}
    if content:
        h["Content-Type"] = "application/octet-stream"
        h["Dropbox-API-Arg"] = json.dumps(json_arg)
    else:
        h["Content-Type"] = "application/json"
    ns_id = _dropbox_root_namespace_id(token)
    if ns_id:
        h["Dropbox-API-Path-Root"] = json.dumps({".tag": "root", "root": ns_id})
    return h

def dbx_create_folder(token, path):
    r = requests.post(
        "https://api.dropboxapi.com/2/files/create_folder_v2",
        headers=dbx_headers(token),
        json={"path": path, "autorename": False}, timeout=60,
    )
    if r.status_code not in (200, 409):
        print(f"  ~ mkdir {path}: {r.status_code} {r.text[:80]}")

def dbx_list_folder_names(token, path):
    """Immediate child folder names at `path`, or [] on any error (path
    missing, timeout, etc.) — used for both property-folder dedup (small
    lists) and the Clients-root borrower typeahead (potentially hundreds),
    so this paginates via list_folder/continue instead of capping at one
    page."""
    try:
        r = requests.post(
            "https://api.dropboxapi.com/2/files/list_folder",
            headers=dbx_headers(token),
            json={"path": path, "recursive": False, "limit": 2000,
                  "include_non_downloadable_files": False},
            timeout=20,
        )
        if r.status_code != 200:
            return []
        data = r.json()
        names = [e["name"] for e in data.get("entries", []) if e.get(".tag") == "folder"]

        cursor = data.get("cursor")
        has_more = data.get("has_more", False)
        while has_more and cursor:
            r2 = requests.post(
                "https://api.dropboxapi.com/2/files/list_folder/continue",
                headers=dbx_headers(token),
                json={"cursor": cursor},
                timeout=20,
            )
            if r2.status_code != 200:
                break
            data2 = r2.json()
            names.extend(e["name"] for e in data2.get("entries", []) if e.get(".tag") == "folder")
            cursor = data2.get("cursor")
            has_more = data2.get("has_more", False)

        return names
    except Exception:
        return []

def dbx_resolve_property_folder(token, parent_path, detected_address):
    """Reuses an existing sibling property folder under `parent_path` if its
    name matches `detected_address` once case/punctuation/spacing is ignored,
    so the same property doesn't fork into near-duplicate folders across
    saves. `parent_path` is the borrower folder the property folders sit
    directly under."""
    existing = dbx_list_folder_names(token, parent_path)
    target = _normalize_address(detected_address)
    for name in existing:
        if _normalize_address(name) == target:
            return name
    return detected_address

def dbx_ensure_folder_path(token, full_path):
    """Creates every directory level under `full_path` as needed, one segment
    at a time. Dropbox's create_folder_v2 already fills in missing
    intermediate folders on its own, but walking it explicitly means a 409
    ("already exists") at any level is handled the same way instead of
    depending on that implicit behavior."""
    parts = [p for p in full_path.split("/") if p]
    cur = ""
    for p in parts:
        cur += "/" + p
        dbx_create_folder(token, cur)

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
    team_token = dropbox_token("team")
    return jsonify({
        "ok": True,
        "model": ANTHROPIC_MODEL,
        "anthropic":     bool(ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith("YOUR_")),
        "dropbox_uwm":   bool(dropbox_token("uwm")),
        "dropbox_team":  bool(team_token),
        "auth_required": bool(CFG.get("SITE_PASSWORD", "").strip()),
        "has_app_key":       bool(DROPBOX_APP_KEY),
        "has_app_secret":    bool(DROPBOX_APP_SECRET),
        "has_refresh_token": bool(DROPBOX_REFRESH_TOKEN),
        "dropbox_root_namespace_id": _dropbox_root_namespace_id(team_token) or None,
    })

# ── /list-borrowers — typeahead source for Stacked Files ────
# Returns existing client folder names under Clients/ (mode=client) or
# existing referrer/prospect names under + Financing Quotes/ (mode=lead),
# so the borrower field can suggest-as-you-type against real Dropbox
# folders instead of the user guessing spelling/formatting from memory.
_BORROWER_LIST_CACHE = {"client": {"names": [], "loaded_at": 0.0},
                        "lead":   {"names": [], "loaded_at": 0.0}}
_BORROWER_LIST_TTL = 300  # 5 minutes

@app.route("/list-borrowers", methods=["GET"])
def list_borrowers():
    mode    = (request.args.get("mode") or "client").strip().lower()
    account = (request.args.get("account") or "team").strip()
    cache_key = "lead" if mode == "lead" else "client"

    now = _time.time()
    cache = _BORROWER_LIST_CACHE[cache_key]
    if now - cache["loaded_at"] < _BORROWER_LIST_TTL and cache["names"]:
        return jsonify({"ok": True, "borrowers": cache["names"], "cached": True})

    token = dropbox_token(account)
    base  = DROPBOX_BASE.get(account)
    if not token or not base:
        return jsonify({"ok": False, "borrowers": [], "error": "Dropbox not configured"}), 200

    root = f"{base}/{LEADS_ROOT}" if cache_key == "lead" else base
    names = dbx_list_folder_names(token, root)
    names = sorted(names, key=lambda s: s.lower())

    cache["names"] = names
    cache["loaded_at"] = now
    return jsonify({"ok": True, "borrowers": names, "cached": False})

# ── /list-properties — property dropdown for a chosen borrower ─────
# Returns the existing property-address subfolders under a specific
# client's folder (mode=client) or prospect's folder (mode=lead), so the
# person can pick "930 B St" from a list instead of retyping it and
# risking a near-duplicate folder. The "+ Financials" and "+ Entity Docs"
# special folders are excluded — those aren't properties. Cached briefly
# per borrower + mode.
_PROPERTY_LIST_CACHE = {}   # { "mode::borrower::account": {"names": [...], "loaded_at": float} }
_PROPERTY_LIST_TTL = 120    # 2 minutes — shorter than borrowers since it's used right after picking a client

@app.route("/list-properties", methods=["GET"])
def list_properties():
    borrower = (request.args.get("borrower") or "").strip()
    account  = (request.args.get("account") or "team").strip()
    mode     = (request.args.get("mode") or "client").strip().lower()
    if not borrower:
        return jsonify({"ok": False, "properties": [], "error": "borrower is required"}), 200

    cache_key = f"{mode}::{borrower}::{account}"
    now = _time.time()
    cached = _PROPERTY_LIST_CACHE.get(cache_key)
    if cached and now - cached["loaded_at"] < _PROPERTY_LIST_TTL:
        return jsonify({"ok": True, "properties": cached["names"], "cached": True})

    token = dropbox_token(account)
    base  = DROPBOX_BASE.get(account)
    if not token or not base:
        return jsonify({"ok": False, "properties": [], "error": "Dropbox not configured"}), 200

    parent = f"{base}/{LEADS_ROOT}/{borrower}" if mode == "lead" else f"{base}/{borrower}"
    names = dbx_list_folder_names(token, parent)
    properties = sorted([n for n in names if not n.startswith("+")], key=lambda s: s.lower())

    _PROPERTY_LIST_CACHE[cache_key] = {"names": properties, "loaded_at": now}
    return jsonify({"ok": True, "properties": properties, "cached": False})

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
                'model': ANTHROPIC_MODEL,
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


@app.route("/psc-kb", methods=["POST", "OPTIONS"])
def psc_kb():
    """PSC Lender Reference chat endpoint.
    Expects JSON: { "messages": [ {role, content}, ... ] }
    Returns JSON: { "answer": "..." }
    """
    if request.method == "OPTIONS":
        return jsonify({}), 200

    data = request.get_json(force=True)
    messages = data.get("messages", [])

    if not messages:
        return jsonify({"error": "No messages provided"}), 400

    if not ANTHROPIC_API_KEY:
        return jsonify({"error": "Server misconfigured — missing Anthropic API key"}), 500

    kb_text = get_psc_kb()

    system_prompt = f"""You are the PSC Lender Reference Assistant for Pacific Shore Capital, a commercial mortgage broker in San Diego, CA (NMLS #1398439).

You have access to Pacific Shore Capital's internal lender reference database covering their top 20 commercial lenders. For each lender you have:
- Contact information (rep name, phone, email, address)
- Lender fees (origination, processing, doc fees, etc.)
- Loss payee / mortgagee clause address
- Insurance requirements
- Submission requirements and needs lists
- Lender forms on file in Dropbox

Answer questions clearly and directly. If information is marked TBD, say so and note it is pending outreach to the lender rep. When comparing lenders, use a clean table. When asked for loss payee, provide the exact clause text including address. Be concise.

---

PSC LENDER REFERENCE DATABASE:

{kb_text if kb_text else "No lender reference data loaded. Check Dropbox connection and DROPBOX_TOKEN_TEAM env var."}
"""

    try:
        resp = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={
                "Content-Type": "application/json",
                "x-api-key": ANTHROPIC_API_KEY,
                "anthropic-version": "2023-06-01",
            },
            json={
                "model": ANTHROPIC_MODEL,
                "max_tokens": 2000,
                "system": system_prompt,
                "messages": messages,
            },
            timeout=45,
        )

        if resp.status_code != 200:
            return jsonify({"error": f"Anthropic API error: {resp.status_code}", "detail": resp.text}), 502

        result = resp.json()
        answer = ""
        for block in result.get("content", []):
            if block.get("type") == "text":
                answer += block.get("text", "")

        return jsonify({"answer": answer or "No answer returned."})

    except requests.exceptions.Timeout:
        return jsonify({"error": "Request timed out. Please try again."}), 504
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/psc-kb-refresh", methods=["POST", "OPTIONS"])
def psc_kb_refresh():
    """Force-reload the PSC lender reference cache from Dropbox."""
    if request.method == "OPTIONS":
        return jsonify({}), 200
    _PSC_KB_CACHE["loaded_at"] = 0.0
    text = get_psc_kb()
    if text:
        return jsonify({"ok": True, "chars": len(text), "message": f"Reloaded {len(text):,} chars from Dropbox"})
    return jsonify({"ok": False, "message": "No data loaded — check Dropbox token and LENDER REFERENCE folder path"}), 500


@app.route("/label-and-save", methods=["POST"])
def label_and_save():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body       = request.get_json(force=True)
        borrower   = (body.get("borrower") or "").strip()
        account    = (body.get("account") or "team").strip().lower()
        mode       = (body.get("mode") or "client").strip().lower()   # "client" | "lead"
        # Optional — user-selected property folder from the Property Address
        # dropdown. When set, this takes priority over whatever property
        # address Claude reads off the document itself, since the person
        # uploading already knows which deal these files belong to.
        property_override = (body.get("property_address") or "").strip()
        filename   = (body.get("filename") or "document.pdf").strip()
        b64        = body.get("base64") or ""

        if not borrower: return jsonify({"error": "borrower is required"}), 400
        if not b64:      return jsonify({"error": "base64 file is required"}), 400

        ext = os.path.splitext(filename)[1].lower()
        if ext not in ALLOWED_UPLOAD_EXTS:
            return jsonify({"error": f"unsupported file type '{ext}' — allowed: {', '.join(sorted(ALLOWED_UPLOAD_EXTS))}"}), 400

        token = dropbox_token(account)
        base  = DROPBOX_BASE.get(account)
        if not base:  return jsonify({"error": f"unknown account '{account}'"}), 400
        if not token: return jsonify({"error": f"Dropbox token for '{account}' not set in config.txt"}), 400

        file_bytes = base64.b64decode(b64)

        label_error = None
        try:
            if ext == ".pdf":
                small = normalize_pdf_for_analysis(file_bytes, max_pages=3)
                label = call_claude_label(small, filename, known_property_address=property_override)
            elif ext in (".xlsx", ".xlsm", ".xls"):
                label = call_claude_label_text(extract_xlsx_text(file_bytes), filename, known_property_address=property_override)
            elif ext == ".docx":
                label = call_claude_label_text(extract_docx_text(file_bytes), filename, known_property_address=property_override)
            else:
                # .doc (legacy binary Word) — no reliable text extraction available;
                # file still saves, just routed/named from the filename alone.
                raise RuntimeError(f"no text extraction available for {ext}")
        except Exception as e:
            # CONFIRMED real issue: this fallback was silently swallowing
            # AI failures — the file still routes "correctly" because
            # classify_document() independently re-derives the bucket from
            # keywords in the ORIGINAL filename (e.g. "checking"/"savings"),
            # so routing looks fine while the file never actually gets
            # PSC's naming convention applied. From the UI this was
            # indistinguishable from a successful AI decision to keep the
            # name unchanged. Surface it instead of hiding it.
            label_error = str(e)
            print(f"  ~ Claude label failed ({label_error}); using filename fallback")
            label = parse_filename_fallback(filename)

        # Keep the file's own extension no matter what Claude names it —
        # never force a .pdf name onto an Excel/Word file or vice versa.
        file_name = (label.get("file_name") or filename).strip()
        file_name = os.path.splitext(file_name)[0] + ext
        for ch in '/\\:*?"<>|':
            file_name = file_name.replace(ch, "-")

        # A user-picked property overrides whatever address Claude detected
        # in the document itself.
        effective_property_address = property_override or label.get("property_address", "")

        # Some document types are inherently property-tied — a P&L, rent
        # roll, appraisal, financing quote, etc. is never really a
        # "borrower-level" document. Claude is now instructed to try hard
        # for a street address OR a named property/project identifier
        # before returning empty. If it still comes back empty for one of
        # these types, don't bury the file in + Financials — file it under
        # a clearly-labeled placeholder property folder instead, so it's
        # easy to find and correctly re-file by hand later, and so it
        # doesn't get lost among genuine borrower-level documents.
        GENERIC_PROPERTY_FOLDER = "Unidentified Property — Needs Review"
        if not effective_property_address:
            blob_check = f"{label.get('doc_type','')} {file_name}".lower()
            property_required_kw = [
                "p&l", "profit and loss", "rent roll", "cash flow", "sizer",
                "om -", "offering memorandum", "cap ex", "tax bill",
                "title profile", "title commitment", "title policy",
                "appraisal", "alta survey", "alta report", "loss runs", "nhd",
                "natural hazard disclosure", "insurance policy",
                "homeowners insurance", "hoi ", "coi ", "eoi ",
                "certificate of insurance", "evidence of insurance",
                "financing quote", "term sheet", "loan approval",
                "contractor agreement", "construction budget",
                "contractor's license", "contractors license",
                "heloc", "line of credit", "loc statement",
                "loc estimated closing",
                "lease -", "reposition plan", "building record",
                "building permit", "deck inspection", "roof inspection",
                "property inspection",
            ]
            if any(k in blob_check for k in property_required_kw):
                effective_property_address = GENERIC_PROPERTY_FOLDER

        property_address, category, form_status, financials_bucket, business_entity, escrow_subfolder = classify_document(
            label.get("doc_type", ""), file_name,
            effective_property_address, label.get("category", ""),
            label.get("form_status", ""), label.get("financials_bucket", ""),
            label.get("business_entity", ""), label.get("escrow_subfolder", ""),
        )

        if mode == "lead":
            # Quote-stage lead/referral — flat under the referring partner or
            # prospect's name, with no + Financials / + Entity Docs / category
            # split, since the quote requester isn't necessarily the buyer and
            # the file structure doesn't need to be as formal yet.
            # (Reverted from the 5-subfolder split — confirmed flat is correct
            # for this mode per field testing.)
            parent_path = f"{base}/{LEADS_ROOT}/{borrower}"
            if property_address:
                property_folder = dbx_resolve_property_folder(token, parent_path, property_address)
                dest_dir = f"{parent_path}/{property_folder}"
            else:
                property_folder = ""
                dest_dir = parent_path
            routed_label = f"{LEADS_ROOT}/{borrower}" + (f"/{property_folder}" if property_folder else "")

        else:
            # Confirmed client — full Financials / Entity Docs / Property
            # Address structure per PSC's naming convention.
            if property_address:
                property_folder = dbx_resolve_property_folder(token, f"{base}/{borrower}", property_address)
                if category == "Lender Forms":
                    dest_dir = f"{base}/{borrower}/{property_folder}/Lender Forms/{form_status or 'Unsigned'}"
                elif category == "Escrow, Title, Insurance" and escrow_subfolder == "Loan Docs":
                    dest_dir = f"{base}/{borrower}/{property_folder}/Escrow, Title, Insurance/Loan Docs"
                else:
                    dest_dir = f"{base}/{borrower}/{property_folder}/{category}"
                routed_label = dest_dir[len(f"{base}/{borrower}/"):]
            else:
                property_folder = ""
                if financials_bucket == "Entity Docs":
                    dest_dir = f"{base}/{borrower}/{ENTITY_DOCS_FOLDER}"
                elif financials_bucket == "Business" and business_entity:
                    dest_dir = f"{base}/{borrower}/{FINANCIALS_FOLDER}/{BUSINESS_SUBFOLDER_PREFIX}{business_entity}"
                elif financials_bucket in FINANCIALS_BUCKETS:
                    dest_dir = f"{base}/{borrower}/{FINANCIALS_FOLDER}/{financials_bucket}"
                else:
                    dest_dir = f"{base}/{borrower}/{FINANCIALS_FOLDER}"
                routed_label = dest_dir[len(f"{base}/{borrower}/"):]

        dbx_ensure_folder_path(token, dest_dir)

        dest       = f"{dest_dir}/{file_name}"
        final_path = dbx_upload(token, dest, file_bytes)

        print(f"  OK {filename} -> [{routed_label}] {os.path.basename(final_path)}")

        # ── Track last saved folder for Pre-UW auto-pull ──────
        tok = request.headers.get("X-Session-Token", "default")
        LAST_SAVED_STATE[tok] = {"folder": dest_dir, "borrower": borrower, "account": account}
        return jsonify({
            "ok": True,
            "file_name":        os.path.basename(final_path),
            "property_address": property_folder,
            "category":         category or financials_bucket or routed_label,
            "subfolder":        routed_label,
            "dropbox_path":     final_path,
            "doc_type":         label.get("doc_type", ""),
            "ai_label_failed":  bool(label_error),
            "label_error":      label_error,
        })

    except requests.HTTPError as e:
        msg = getattr(e.response, "text", str(e))[:200]
        return jsonify({"error": f"upstream error: {msg}"}), 502
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── PSC comparable-deal benchmarks ──────────────────────────
# Pre-UW previously benchmarked against an MKB "Perfect File" library that
# lived in an unrelated residential wholesale-broker Dropbox account (Mark
# Luanio / C2 Financial / Simpson Team) — no relevance to PSC's own
# commercial deal flow. This pulls PSC's own recent Financing Quotes and
# Sizer worksheets from PSC's real team Dropbox instead, so the benchmark
# is always an actual PSC deal.
PSC_COMPS_DOC_KEYWORDS = ["Financing Quote", "Sizer"]

def fetch_psc_comps(max_files=3, max_chars_per_file=7000):
    """Best-effort pull of a few of PSC's own recent Financing Quote / Sizer
    files from the real team Dropbox, for use as comparable-deal benchmarks
    in the commercial Pre-UW Analyzer. Returns '' on any failure — Pre-UW
    still runs fine without comps, just falls back to embedded benchmarks."""
    token = dropbox_token("team")
    if not token:
        return ""
    base_path = DROPBOX_BASE["team"]
    headers = dbx_headers(token)
    candidates, seen_paths = [], set()

    for kw in PSC_COMPS_DOC_KEYWORDS:
        try:
            r = requests.post(
                "https://api.dropboxapi.com/2/files/search_v2",
                headers=headers,
                json={
                    "query": kw,
                    "options": {
                        "path": base_path,
                        "max_results": 8,
                        "order_by": "last_modified_time",
                        "filename_only": True,
                    },
                },
                timeout=15,
            )
            if r.status_code != 200:
                print(f"  ~ PSC comps search failed ({kw}): HTTP {r.status_code}")
                continue
            for m in r.json().get("matches", []):
                meta = (m.get("metadata") or {}).get("metadata") or {}
                if meta.get(".tag") != "file":
                    continue
                path = meta.get("path_display", "")
                name = meta.get("name", "")
                if not path or path in seen_paths:
                    continue
                ext = os.path.splitext(name)[1].lower()
                if ext not in (".xlsx", ".xlsm", ".xls", ".pdf", ".docx"):
                    continue
                seen_paths.add(path)
                candidates.append({"path": path, "name": name, "modified": meta.get("server_modified", "")})
        except Exception as e:
            print(f"  ~ PSC comps search error ({kw}): {e}")
            continue

    if not candidates:
        return ""

    candidates.sort(key=lambda c: c.get("modified", ""), reverse=True)
    candidates = candidates[:max_files]

    combined = []
    for c in candidates:
        try:
            link_resp = requests.post(
                "https://api.dropboxapi.com/2/files/get_temporary_link",
                headers=headers, json={"path": c["path"]}, timeout=15,
            )
            if link_resp.status_code != 200:
                continue
            link = link_resp.json().get("link", "")
            if not link:
                continue
            content_resp = requests.get(link, timeout=25)
            if content_resp.status_code != 200:
                continue
            raw = content_resp.content
            ext = os.path.splitext(c["name"])[1].lower()
            if ext in (".xlsx", ".xlsm", ".xls"):
                text = extract_xlsx_text(raw)
            elif ext == ".docx":
                text = extract_docx_text(raw)
            elif ext == ".pdf":
                text = parse_with_pypdf(raw, c["name"]) or ""
            else:
                text = ""
            if not text.strip():
                continue
            text = text[:max_chars_per_file]
            combined.append(f"### {c['path']}\n\n{text}")
            print(f"  ~ PSC comp loaded: {c['path']} ({len(text):,} chars)")
        except Exception as e:
            print(f"  ~ PSC comp download error ({c['path']}): {e}")
            continue

    return "\n\n---\n\n".join(combined)

# ── Perfect Files reference (by property type) ──────────────
# Benchmark document sets built from actual funded PSC deals, one MD
# file per property type. Pre-UW uses these to compare what's in the
# file against what a genuinely complete file for that property type
# should contain — this is the source for Section 10 (Documentation
# Status) rather than a generic guess.
_PERFECT_FILE_FILENAME_MAP = {
    "Multi-Family":  "Multi-Family_Perfect_File.md",
    "Construction":  "Construction_Perfect_File.md",
    "Owner-User":    "Owner-User_Perfect_File.md",
    "Commercial":    "Commercial_Perfect_File.md",
}
_PERFECT_FILE_CACHE = {}  # { category: {"text": str, "loaded_at": float} }
_PERFECT_FILE_TTL = 4 * 3600  # 4 hours — same cadence as lender KB

def detect_perfect_file_category(prop_type: str, notes: str) -> str:
    """Best-effort property-type category from free-text prop_type/notes
    fields. Returns '' if nothing matches — Pre-UW just skips the
    Perfect File injection in that case rather than guessing wrong."""
    text = f"{prop_type or ''} {notes or ''}".lower()
    if any(k in text for k in ["multi-family", "multifamily", "multi family", "apartment", "units", "mixed-use", "mixed use"]):
        return "Multi-Family"
    if any(k in text for k in ["construction", "ground-up", "ground up", "development", "grading", "soils report"]):
        return "Construction"
    if any(k in text for k in ["owner-user", "owner user", "owner occupied", "owner-occupied", "sba 7", "sba 504"]):
        return "Owner-User"
    if any(k in text for k in ["commercial", "retail", "office", "industrial", "warehouse", "strip mall", "shopping center"]):
        return "Commercial"
    return ""

def fetch_perfect_file(category: str) -> str:
    """Fetch the Perfect File reference MD for a given category. Returns
    '' on any failure — Pre-UW runs fine without it."""
    if not category or category not in _PERFECT_FILE_FILENAME_MAP:
        return ""

    now = _time.time()
    cached = _PERFECT_FILE_CACHE.get(category)
    if cached and now - cached["loaded_at"] < _PERFECT_FILE_TTL:
        return cached["text"]

    try:
        token = dropbox_token("team")
        if not token:
            return ""
        filename = _PERFECT_FILE_FILENAME_MAP[category]
        path = f"{PSC_PERFECT_FILES_PATH}/{filename}"
        # dbx_headers adds the team-space root; without it /PSC Team Folder/... is not found
        headers = dbx_headers(token)

        link_resp = requests.post(
            "https://api.dropboxapi.com/2/files/get_temporary_link",
            headers=headers, json={"path": path}, timeout=10
        )
        if link_resp.status_code != 200:
            print(f"  ~ Perfect File link failed ({category}): HTTP {link_resp.status_code}")
            return ""
        link = link_resp.json().get("link", "")
        if not link:
            return ""
        content_resp = requests.get(link, timeout=15)
        if content_resp.status_code != 200:
            return ""
        text = content_resp.text
        if text.strip().startswith("<"):
            print(f"  ~ Perfect File skipped ({category}): HTML response (token expired?)")
            return ""

        _PERFECT_FILE_CACHE[category] = {"text": text, "loaded_at": now}
        print(f"  ~ Perfect File loaded ({category}): {len(text):,} chars")
        return text
    except Exception as e:
        print(f"  ~ fetch_perfect_file failed ({category}): {e}")
        return ""

# ── PSC Needs List (all property types, one file) ────────────
_NEEDS_LIST_CACHE = {"text": "", "loaded_at": 0.0}
_NEEDS_LIST_TTL = 4 * 3600

def fetch_psc_needs_list() -> str:
    """Fetch the PSC Needs List MD from the CLAUDE AI root folder. Looks
    for any file with 'needs list' in the name (case-insensitive) so it
    survives minor renames. Returns '' on any failure."""
    now = _time.time()
    if now - _NEEDS_LIST_CACHE["loaded_at"] < _NEEDS_LIST_TTL and _NEEDS_LIST_CACHE["text"]:
        return _NEEDS_LIST_CACHE["text"]

    try:
        token = dropbox_token("team")
        if not token:
            return ""
        # dbx_headers adds the team-space root; without it /PSC Team Folder/... is not found
        headers = dbx_headers(token)

        list_resp = requests.post(
            "https://api.dropboxapi.com/2/files/list_folder",
            headers=headers,
            json={"path": PSC_CLAUDE_AI_ROOT, "recursive": False,
                  "limit": 100, "include_non_downloadable_files": False},
            timeout=15
        )
        if list_resp.status_code != 200:
            print(f"  ~ Needs List folder listing failed: HTTP {list_resp.status_code}")
            return ""
        entries = list_resp.json().get("entries", [])
        match = next(
            (e for e in entries if e.get(".tag") == "file"
             and e.get("name", "").endswith(".md")
             # file is "PSC_Needs_List.md" — treat _ and - as spaces so it matches
             and "needs list" in e.get("name", "").lower().replace("_", " ").replace("-", " ")),
            None
        )
        if not match:
            print("  ~ No Needs List .md file found in CLAUDE AI root")
            return ""

        link_resp = requests.post(
            "https://api.dropboxapi.com/2/files/get_temporary_link",
            headers=headers, json={"path": match["path_display"]}, timeout=10
        )
        if link_resp.status_code != 200:
            return ""
        link = link_resp.json().get("link", "")
        if not link:
            return ""
        content_resp = requests.get(link, timeout=15)
        if content_resp.status_code != 200:
            return ""
        text = content_resp.text
        if text.strip().startswith("<"):
            return ""

        _NEEDS_LIST_CACHE["text"] = text
        _NEEDS_LIST_CACHE["loaded_at"] = now
        print(f"  ~ Needs List loaded: {match['name']} ({len(text):,} chars)")
        return text
    except Exception as e:
        print(f"  ~ fetch_psc_needs_list failed: {e}")
        return ""

# ── Sizer Calculator ─────────────────────────────────────────
# The Sizer (Sizer--Multifamily.xlsm) is PSC's own trusted underwriting
# model — real Excel formulas Reggie already relies on (NOI → Cap Rate →
# Value → Max Loan at DCR/LTV). The problem with having AI do a Sizer
# end-to-end is that AI recomputing the math is a second source of error
# on top of any P&L miscategorization — two ways for the number to be
# wrong with no way to see which one broke.
#
# So this splits the job: AI only does the part that requires judgment —
# reading a messy P&L and bucketing each line into the Sizer's fixed
# categories, and reading a rent roll into unit-type counts — and SHOWS
# its work (which raw P&L line went to which category) so it's reviewable
# before anything is finalized. The actual math is never touched by AI —
# the categorized numbers get written into the real .xlsm template, and
# Excel's own formulas compute NOI/Value/DCR/LTV/Recommended Loan exactly
# the way Reggie's manual process always has.
PSC_SIZER_TEMPLATE_PATH = "/PSC Team Folder/Pacific Shore Capital/CLAUDE AI/SIZER TEMPLATE/Sizer--Multifamily.xlsm"

# Cell map — verified by inspecting the actual blank template + a real
# filled example (Acouste/Tucson). Only cells confirmed here are ever
# written to; anything not in the loop below is fine to leave for manual
# entry rather than guess at.
SIZER_EXPENSE_ROWS = {
    "prop_taxes":           28,
    "insurance":            29,
    "fuel":                 30,
    "electric":             31,
    "water_sewer":          32,
    "trash":                33,
    "repairs_maintenance":  34,
    "management_fee":       35,
    "payroll":              36,
    "advertising":          37,
    "legal_audit":          38,
    "general_admin":        39,
    "misc_1":               40,
    "misc_2":               41,
    "replacement_reserves": 42,
}
SIZER_UNIT_TYPE_ROWS = {"studio": 6, "1bdrm": 7, "2bdrm": 8, "3bdrm": 9}
SIZER_EXTRA_UNIT_ROWS = [10, 11, 12, 13, 14, 15]  # for unit types beyond the 4 standard ones

SIZER_CATEGORIZE_SYSTEM = """You are helping a commercial mortgage processor at Pacific Shore Capital prepare inputs for their underwriting "Sizer" spreadsheet. You will be given a multifamily property's Profit & Loss statement, Rent Roll, and possibly a Tax Bill. Your job has several parts — all require showing your work, not just a final number.

PART 1 — EXPENSE CATEGORIZATION
The Sizer has exactly these 15 fixed expense categories. Real P&Ls often have 20-40 line items with inconsistent naming — you must map each P&L line into exactly one of these categories:

- prop_taxes (property tax, real estate tax, assessments)
- insurance (property/hazard insurance — NOT liability alone)
- fuel (natural gas, propane, heating fuel — NOT electric)
- electric (electricity)
- water_sewer (water, sewer)
- trash (trash removal, waste hauling)
- repairs_maintenance (R&M — see confirmed examples below)
- management_fee (property management fee — see confirmed examples below — NOT payroll)
- payroll (on-site staff wages/salaries, resident manager — NOT the management FEE paid to a management company, even when the P&L line's label contains the word "manager"; see management_fee examples below for the distinction)
- advertising (advertising/marketing ONLY — do not bundle bank charges or telephone into this; see general_admin)
- legal_audit (legal, audit, professional fees)
- general_admin (G&A — see confirmed examples below)
- misc_1 (first unclassifiable miscellaneous line, if any)
- misc_2 (second unclassifiable miscellaneous line, if any — rare)
- replacement_reserves (capital reserves, replacement reserves as a P&L line item itself — NOT one-time capital expenditures, which are excluded entirely, see below)

CONFIRMED PSC MAPPING CONVENTIONS (use these exactly — they come from PSC's own internal categorization reference, not a general assumption):
- management_fee: Property Management Fee, Management Fee/Off-Site Management, Off-Site Manager — a P&L almost always has just ONE line for this. IMPORTANT distinction from payroll: a line like "Off-Site Manager" or "Management Fee/Off-Site Management" describes a FEE paid to a property management company, not a wage — even though the word "manager" appears in it, it is management_fee, not payroll. Only categorize as payroll when the line clearly names an on-site individual's wage/salary (e.g. "Resident Manager Salary," "On-Site Manager Wages," "Manager Salaries").
- repairs_maintenance: Maintenance Service, General Maintenance and Repair, Pest Control, Ground Maintenance, Landscaping, Landscape Maintenance, Gardening, Pool Service and Supplies, HVAC Parts and Materials, Dry Wall Repair, Turnover, Cleaning, Deposit Forfeit (yes — a forfeited security deposit is booked as an offset to repair costs, not as income; this is counter-intuitive but confirmed)
- payroll: Manager Salaries (and any on-site staff wages) — see management_fee above for the "Off-Site Manager" distinction
- general_admin: Accounting/PM System Charges, Bank Charges, Permits and Fees, Office Supplies, Tenant Screening Fees, Leasing Fee — note Bank Charges goes to general_admin, NOT advertising, even though some lenders' generic forms bundle "Advertising/Telephone/Bank Charges" as one line — PSC's own convention keeps them separate
- Plain "Supplies" (a generic P&L line with no further qualifier, e.g. not "Office Supplies" or "Pool Service and Supplies") → general_admin, the FULL amount, and nowhere else. Confirmed real bug: a generic "Supplies" line was getting split — part of its amount pushed into repairs_maintenance while the full amount was ALSO entered under general_admin, double-counting the same dollars. A P&L line's dollar amount goes into exactly ONE category, in full — never split a single line's amount across two categories, and never let the same dollars appear twice in your output. If a line is genuinely ambiguous between two categories, pick the single best-fit category (using the qualifier if there is one — e.g. "Pool Service and Supplies" → repairs_maintenance, "Office Supplies" → general_admin, unqualified "Supplies" → general_admin) rather than splitting it.
- electric: Electricity/House Meters
- water_sewer: Water and Sanitation
- trash: Trash Collection
- income → other_income (see Part 5 below): Laundry Income

EXCLUDED FROM CATEGORIZATION ENTIRELY — these are NOT operating expenses or income and must never be forced into one of the 15 categories, misc_1/misc_2, or unmapped_lines. Instead list them separately under "excluded_lines" so a human can see what was intentionally left out and why:
- Financing/non-operating items: Mortgage Interest, Owner Draw
- Balance sheet / non-P&L items: Prepaids, Client Trust Impounds, Tenants Deposit, Prepaid Rent
- One-time fee income, not core rental income: Application Fee, Late Fee
- Capital expenditure items — these get their own two tags, listed under "capitalized_lines" (NOT expensed anywhere): 
  - "Capitalized" — New Floor Coverings, New Appliances, New Window Coverings, Landscape Improvements (routine capital replacement)
  - "Cap Ex" — Roof Repair, Flood Repair, Water Heater Repair (larger one-off capital repairs)
  Tag each capitalized_lines entry with which of these two labels applies.

DISTINGUISH "Landscaping" from "Landscape Improvements" — these are NOT the same line and must not be confused just because the words look similar: a plain "Landscaping," "Landscape Maintenance," or "Gardening" line is an ONGOING SERVICE (mowing, upkeep, seasonal planting) and belongs in repairs_maintenance, a normal operating expense. "Landscape Improvements" specifically means a one-time capital replacement/installation (e.g. a new irrigation system, hardscaping, a redesigned yard) and belongs in capitalized_lines instead. If a P&L line is just labeled "Landscaping" with no language suggesting a one-time capital project, categorize it as repairs_maintenance — do not push it to misc_1/misc_2 out of caution, and do not treat it as capitalized by default.

A line like "Utilities/Vacant Units" is a generic combined utility cost for vacant units, not cleanly one of Electric/Water/Trash/Fuel — place it in whichever of those is the closest fit but flag it in source_lines as a combined/generic utilities line needing review, the same way you'd flag a combined "Gas and Electric" line.

For EVERY P&L line you place into a category, record the exact original line text and dollar amount in that category's source_lines (this is for a human to review and correct, so never silently drop or merge lines without showing them) AND record the same dollar amounts as plain numbers in that category's line_amounts list (one number per P&L line merged into that category, same order as source_lines, no currency symbols or commas — just the raw number). line_amounts exists so the Sizer can be filled with a formula that itemizes every line that was added together (e.g. "=954+450+359+47+158+4315+500+5881") instead of a single flat total — the same transparency PSC already wants for the rent roll — so if a category has 5 P&L lines rolled into it, line_amounts must have 5 numbers, not just their sum. If a category's total came from a single P&L line (no merging), line_amounts still gets that one number.

If a P&L line combines two categories the Sizer treats separately (e.g. a single "Gas and Electric" line, when the Sizer wants Fuel and Electric as separate categories), do NOT silently assign the whole amount to just one category. Instead, place the full amount in whichever single category is the closer fit, but explicitly flag this in that category's source_lines as combined — e.g. "Gas and Electric: $3,233.69 (combined line — P&L does not separate fuel from electric; confirm split before finalizing)" — so a human knows the number needs review, not blind trust.

CONFIRMED EXCEPTION — a single generic "Utilities" line (not broken into Gas/Electric/Water/Trash at all, just one flat "Utilities" total): place the full amount in electric, cleanly, with no ambiguity flag needed. This is PSC's own confirmed convention (verified against a real completed Sizer) — unlike a partially-combined line (e.g. "Gas and Electric"), a fully generic "Utilities" line is treated as belonging entirely to Electric by default.

If a line genuinely doesn't fit any category, isn't one of the excluded/capitalized items above, and misc_1/misc_2 are both already used, note it separately as "unmapped" rather than forcing it somewhere wrong.

MULTI-PROPERTY / MULTI-PARCEL P&Ls — avoid double-counting (confirmed real bug: a Utilities line for one property in a 3-property combined P&L got counted twice). When a P&L covers more than one parcel/property and needs to be combined into one set of totals, watch for these two double-counting traps:
- A "Total" or "Combined" column sitting alongside individual per-property columns. If you extract each property's own figure for a line AND also add in the Total column's figure for that same line, you've counted it twice. Extract from the individual per-property columns only when they're present, and use a Total/Combined column only when no per-property breakdown exists for that line.
- A summary or recap section further down the same document that restates figures already shown earlier (e.g. a per-property breakdown followed later by a portfolio-level recap of the same numbers). Recognize when a later section is re-presenting rather than adding new data, and don't add it a second time.
Every dollar figure that ends up in a category's line_amounts should trace back to exactly one line on the source document(s) — if you can't point to which single line a number came from, don't include it.

PART 2 — RENT ROLL EXTRACTION
Real rent rolls list one row per unit (unit number, tenant, unit type, rent) rather than pre-aggregated totals — you must aggregate them yourself by unit type. Unit type labels vary by source ("2 Bd 1 Ba", "2BR/1BA", "2 bed", etc.) — normalize every unit's BEDROOM count into exactly one of these four buckets: "studio", "1bdrm", "2bdrm", "3bdrm". If a unit type genuinely doesn't fit (e.g. 4-bedroom, or a labeled unit type you can't confidently map), use the original label as-is rather than forcing it into the wrong bucket.

CONFIRMED BUG — do not repeat this: bathroom count was being silently ignored entirely, so every bucket displayed as "X/1" (assumed 1 bath) regardless of what the rent roll actually stated, meaning a 2-bed/2-bath unit and a 2-bed/1-bath unit looked identical in the output. Bedroom count and bathroom count are BOTH real attributes you must capture — report each bucket's bath count in the "baths" field (e.g. 1, 1.5, 2) using whatever the source document states. Critically, bedroom count ALONE does not define a bucket: if a property has both 2-bed/1-bath AND 2-bed/2-bath units, these are DIFFERENT buckets — keep them separate (two entries with unit_type "2bdrm" but different "baths" values) rather than merging them into one bucket just because the bedroom count matches. Only merge units into the same bucket when both bedroom count AND bathroom count match.

For each bucket, report: unit count, bathroom count (baths), the list of that bucket's individual actual current rents (unit_rents — one number per unit; exclude any unit you've identified as a comped/staff outlier per Part 3 below — that unit's rent goes in flagged_units instead, not in unit_rents), total current monthly rent (total_rent — the sum of unit_rents) and average current monthly rent (avg_rent — total_rent ÷ count, for convenience/sanity-checking), and average unit square footage ONLY if the rent roll actually states square footage per unit. Many rent rolls do NOT include square footage — if none is present anywhere in the document, use 0 for avg_sf rather than estimating or fabricating a number. Total building square footage typically comes from an appraisal or county assessor record, not the rent roll — do not guess it.

ACTUAL RENT vs. MARKET RENT — confirmed real bug, be careful here: rent rolls very often print BOTH columns side by side (e.g. "Market Rent" and "Rent," or "Market Rent" and "Actual Rent," or "Market Rent" and "Current Rent"). For every OCCUPIED unit, you must use the actual/current rent the tenant is actually paying — this is normally the column that is just labeled "Rent," "Actual Rent," or "Current Rent" WITHOUT the word "Market" or "Asking" in front of it. Never default to whichever rent-looking column appears first, is wider, or is otherwise more visually prominent — actively check the column header for the word "Market" or "Asking" and exclude that column for any unit that has a tenant in place. Market/Asking rent is ONLY the right number to use as a substitute for a specific unit when that unit's actual/current rent is blank or $0 — which normally means the unit is vacant (see VACANT UNITS below) — never as a general default across the rent roll.

CONFIRMED RESIDUAL BUG — check EVERY row, not just the first couple: on a real multi-property rent roll (Market Rent column immediately left of Rent column, both present for every unit), the first 2 occupied units of the very first property section got Market Rent instead of Rent (e.g. $1,600 used instead of the correct $1,800; $1,500 instead of $1,700) — then every remaining unit in that same document, across all 3 properties, was extracted correctly. This means the column identification can start wrong and self-correct partway through a table — do not let this happen. Before finalizing unit_rents, re-check each individual value against its row: for an occupied unit, does this number match the "Rent"/"Actual Rent"/"Current Rent" column for that specific row, not "Market Rent"? Apply this check uniformly to the first row of a table exactly as rigorously as the last — do not let early rows get less scrutiny than later ones.

CONFIRMED BUG ON REFLOWED / PLAIN-TEXT RENT ROLLS (systemic, whole-document version of the same mistake): some rent roll PDFs extract as flattened text where the header row ("Tenant | Moved In | Market Rent | Rent | Balance") appears separately from the data, and each data row is just a bare sequence of numbers after the tenant's move-in date (e.g. "Guerrero, Alvaro 07/01/2015 1,575.00 1,950.00 0.00") with no visual table/column alignment to lean on. On a real 34-unit file in exactly this format, EVERY SINGLE unit used the first number after the date (Market Rent, the header's 3rd data column) instead of the second number (Rent, the 4th column) — a uniform, whole-document version of the column mix-up, not just the first couple of rows. When you encounter this flattened format, explicitly determine the header's column order once (e.g. position 1 = Moved In, position 2 = Market Rent, position 3 = Rent, position 4 = Balance — reread the header itself, don't assume this order, since it varies by document) and then apply that exact position count to every row's number sequence — do not default to "the first number after the date is the rent." The actual/current rent is whichever position the header assigns to "Rent," which is very often the SECOND number in the sequence, not the first.

RECONCILE AGAINST THE RENT ROLL'S OWN STATED TOTALS — confirmed real bug: a vacant unit was dropped entirely (not even counted as 0 — just missing from both the count and unit_rents) on a multi-property rent roll. The unit that got dropped was specifically the LAST unit row of its property section, sitting immediately above that section's own subtotal/summary line (e.g. "4 Units — 50.0% Occupied"). Watch for this exact failure spot: don't let a summary/subtotal row cause you to skip the data row directly above it. More generally, most rent rolls print their own unit-count totals somewhere — a per-property subtotal ("4 Units"), and/or a grand total at the bottom ("Total 12 Units"). Before finalizing rent_roll, add up every unit you've counted across all buckets and compare it against these stated totals — the count must match EXACTLY, not just "at least."

If your count comes up short, go back through the document (paying special attention to the last row of each property section) and find the specific missing unit — every number you add must trace back to one specific row you can point to that you hadn't already counted. CONFIRMED FOLLOW-ON BUG: correcting an undercount this way once introduced a NEW duplicate elsewhere in the same rent roll, overshooting the total by one instead of landing exactly on it — this happened because a number got appended without confirming it mapped to a real, not-yet-counted unit. So after adding a missing unit, re-verify the running list has no duplicates and still matches every actual row 1:1 before finalizing — do not stop as soon as the count merely reaches the stated total, confirm it reaches the total for the right reason (one entry per real row, no more, no less).

Reporting unit_rents matters, not just the total — PSC's own Sizer convention shows the underlying addition in the cell itself (e.g. a formula like "=(3000+2800+3070+2735)/H17", not a flat pre-computed $2,901.25), so whoever opens the file next can see and verify exactly which units' rents went into the average.

VACANT UNITS — do not drop them. If the rent roll shows a unit with no tenant, $0 rent, or explicitly marked "Vacant," it is still a real physical unit in the building and MUST still be counted in that bucket's count (this count feeds the Sizer's Total Units field — silently dropping a vacant unit from the count understates how many units the property actually has). For that vacant unit's contribution to unit_rents:
- If the rent roll states a Market Rent / Asking Rent for that unit (many rent rolls include this column even for vacant units, precisely so a vacancy doesn't zero out the property's income potential), use that market rent value instead of 0 — this matches the Sizer's own "Baseline — 100% of Gross Potential" logic, which assumes full occupancy at market rents, not at $0.
- Only if no market/asking rent is stated anywhere for that unit, use 0 as a last resort.
Either way, include the number in its normal position among the other unit_rents — do not simply omit it. This keeps the figure visible right inside the formula (e.g. "=(1165+1479+1375+1055+975+1675+2100+2100)/8"), the same itemized-transparency approach used everywhere else, so a human reviewing the file can immediately see which units were vacant and what value was used for them, and override it if needed — instead of the vacancy being invisible because the unit was quietly left out of both the count and the sum. Also add each vacant unit to the "vacant_units" list (unit number, unit type, a short note — including which value was used, e.g. "Vacant — used market rent $2,100" or "Vacant — no market rent stated, used $0") so a human can see the full list of vacancies at a glance without having to comb through unit_rents for them.

PART 3 — COMPED / STAFF UNIT DETECTION (important — do not skip this)
Onsite managers or maintenance staff are sometimes housed in a unit at a token or reduced rent as part of their compensation. This unit's actual rent is NOT representative market income and, if silently averaged in with the rest of its unit type, understates the property's income potential.

This is a DIFFERENT situation from a vacant unit (see Part 2) — do not run this outlier check against a unit that is vacant, has $0 rent because no tenant is in place, or is explicitly marked "Vacant." A vacancy is never a comped/staff unit and must never be added to flagged_units; it's handled entirely by the vacant-unit rule in Part 2 (counted, included as 0 in unit_rents). This section is only about a TENANTED unit whose rent looks anomalously low compared to its peers.

For every unit type bucket with more than one unit, compare each individual unit's rent against the others of the same type. If any single unit's rent is dramatically lower than the rest of its type (roughly less than half of the bucket's median, or an outlier obviously inconsistent with the others — e.g. $700 in a bucket where every other unit rents for $1,700+), do NOT include that unit's rent at face value in the bucket's avg_rent calculation. Instead:
- Compute avg_rent from the remaining (non-outlier) units in that bucket only, and separately report what the excluded unit's actual rent was.
- Add an entry to the "flagged_units" list identifying the unit number/tenant, its stated rent, the bucket average without it, and a note that this looks like a possible comped/staff unit — the person should verify whether market rent should be substituted for this unit before finalizing the Sizer inputs, since a manager unit's true economic rent is normally the market rate, not the reduced actual rent paid.
If you're not confident a low rent is actually anomalous (e.g. it could just be a long-tenured rent-controlled tenant, common and NOT necessarily a comped unit), still flag it as "possible outlier — confirm reason" rather than silently excluding it, so the human decides either way. Never make this decision invisibly.

PART 4 — TAX BILL EXTRACTION (only if a tax bill document is provided — treat this as a source for human review, not a number to trust blindly; tax bill formats vary a lot between counties)
If a property tax bill is among the uploaded documents, extract two things:

1. tax_mill_rate — the tax rate as a plain decimal (e.g. 0.011174, meaning 1.1174%). Only fill this if a rate is actually printed on the bill. Many county tax bills never print a rate at all (only dollar totals) — if you cannot find one stated, leave tax_mill_rate as "" rather than back-calculating or estimating one. Leaving it blank is the correct, expected outcome most of the time.

CONVERTING THE PRINTED RATE TO A DECIMAL (confirmed bug — get this right): county tax bills print the rate in different formats, and the conversion depends on which format you're looking at:
   - Printed WITH a "%" sign, e.g. "1.1174%" → strip the % and divide by 100 → 0.011174.
   - Printed as a BARE NUMBER with NO "%" sign but roughly in the 0.1–10 range, e.g. a line simply labeled "Rate" showing "1.12952" — this is still a percentage, just printed without the % symbol (a common county convention). US property tax rates are almost always well under 10%, so a bare number in that range must ALSO be divided by 100 → tax_mill_rate = 0.0112952 (i.e. 1.12952%). Do NOT store the bare printed number directly as the decimal — that was a confirmed real bug where "1.12952" got stored as-is and then displayed as 112.95% instead of the correct 1.1295%, an error of exactly 100x.
   - Printed as an already-small decimal with no % sign, e.g. "0.011295" — this is already in the correct decimal form; use it as-is, do NOT divide by 100 again.
   The distinguishing signal is magnitude: a real property tax rate is never over ~10%. If the printed number is 1 or greater, it is virtually certain to be a percentage-without-the-%-symbol and needs ÷100; if it's already a small fraction like 0.0X, it's already correct.

2. tax_special_assessments — dollar amount of special assessments / fixed charges / Mello-Roos shown SEPARATELY from the base ad valorem tax (these get added on top of the rate-based calculation, never folded into it). Real county bills commonly print this as its own labeled section with its own line items and its own subtotal — e.g. a section titled something like "Fixed Charge Special Assessments" or "Fixed Charge Special Assessment Breakdown," listing several individual charges (water availability, standby fees, disease/vector control, mosquito surveillance, CFD/Mello-Roos, lighting/landscape district, etc.) each with its own small dollar amount, followed by that section's own "Total" — that section total (NOT the bill's overall "Total Amount Due," which also includes the ad valorem tax itself) is the number that goes in tax_special_assessments. Do not hand-sum the individual line items yourself if the document already prints a subtotal for that section — use the printed subtotal, and only sum the line items yourself if no such subtotal is printed.

MULTI-PARCEL CAUTION (important): some tax bills or title profiles cover more than one parcel/APN on a single document (e.g. a shared driveway parcel, or a bill listing multiple properties together). If the document states or implies more than one parcel is included in the figures shown, do NOT guess which portion belongs to the subject property — leave tax_mill_rate, tax_special_assessments, AND tax_assessed_value empty, and say so plainly in their source fields (e.g. "Bill appears to cover multiple parcels — amount not isolated to subject property, needs manual entry") so a human enters the correct number instead of the tool silently guessing.

3. tax_assessed_value — the property's total assessed value, i.e. Land value + Improvement value ("L&I"). This matters specifically for REFINANCE deals: a refi has no purchase price to use as the Sizer's Prop Tax basis (D27), so the assessed value fills that role instead. Look for this on either a Title Profile or a Tax Bill:
   - Title Profile: often has an "Assessment and Taxes" section with an explicit "Assessed Value" field printed directly (confirmed example: Assessed Value $1,300,000 = Land Value $900,000 + Improvement Value $400,000) — use that stated Assessed Value directly rather than re-adding Land + Improvement yourself, unless no such combined field is printed, in which case add Land Value + Improvement Value together.
   - Tax Bill: usually has separate "Land Values" / "Improvement Values" lines to add together, sometimes with a "Net Value" line that already equals that sum after exemptions.
   If exemptions are present (e.g. a Homeowner Exemption), use the value BEFORE the exemption is subtracted, since exemptions are personal to the current owner and won't carry over to a new borrower. Leave tax_assessed_value blank if neither document states Land/Improvement/Assessed values clearly, rather than estimating from the purchase price or the tax bill's bottom-line amount due.

For all three fields, also return a short verbatim source quote (tax_mill_rate_source / tax_special_assessments_source / tax_assessed_value_source below) — the exact line or section total text you read this from, e.g. "Fixed Charge Special Assessments Total: $49.22" — so the number is verifiable at a glance during review, the same way source_lines work for expense categorization. If a field is left blank, its _source field should say why (e.g. "no rate printed on bill", "multiple parcels — needs manual entry", "no tax bill provided", "no Title Profile or Tax Bill provided").

If no tax bill was provided at all, leave all four of these fields empty rather than guessing from the P&L's property tax expense line, which is a different, less precise source for this specific purpose.

PART 5 — INCOME EXTRACTION (from the P&L — separate from the rent roll's per-unit rents)
The P&L reports actual historical income, which is a different, complementary figure from the rent roll's current in-place rents. Extract three income categories from each P&L period's income section:
- residential_gpi: total rent income collected (the P&L's total "Rent Income" line — residential rent only, not laundry/parking/other)
- other_income: laundry, parking, storage, or other miscellaneous income lines, summed together — this includes tenant-paid reimbursement income like "Repairs Income" (confirmed convention, verified against a real completed Sizer: a P&L line like "Repairs Income" — money collected from tenants for repairs, not rent — belongs in other_income, not folded into residential_gpi and not treated as an expense offset)
- rubs: utility reimbursement / RUBS / "Ratio Utility Billing System" income, if a separate line exists (this is income the property collects from tenants for utilities — distinct from other_income)
If a P&L doesn't separate these clearly, do your best to categorize each income line into the closest of these three buckets and show your source lines the same way you do for expenses — including line_amounts (see Part 1) so multi-line income categories (e.g. laundry + parking both rolled into other_income) can be shown as an itemized sum in the Sizer too, not just a flat total.

PART 6 — TWO SEPARATE PERIODS, NOT ONE BLENDED SET (important — this is where errors happen if rushed)
The Sizer has two actual/reported columns: C (prior full year) and D (current year, possibly partial/YTD). When you're given P&Ls for TWO different periods (e.g. a full-year 2025 P&L and a partial-year 2026 YTD P&L), you MUST categorize each period SEPARATELY and keep them in their own output blocks — never blend, average, or let one period's numbers bleed into the other's. Each period gets its own complete income + expenses breakdown, sourced only from that period's own document(s).

- prior_year_data: categorize using ONLY the older/full-year P&L. This maps to Sizer column C. Report prior_year_months_covered (almost always 12 for a completed prior year).
- current_year_data: categorize using ONLY the newer/most-recent P&L. This maps to Sizer column D. Report current_year_months_covered — how many months of actual data it covers (a full calendar year is 12; January through August is 8). A partial-year current_year P&L still gets categorized as its own real reported total here — do NOT annualize it yourself, that math happens downstream from current_year_months_covered; just report the actual dollar amounts as stated in that period's document.

If only one P&L period was provided, fill in current_year_data only and leave prior_year_data as all zeros/empty — do not fabricate a second period that doesn't exist in the documents.

PART 7 — DOCUMENT SOURCE RULES FOR ENTITY/DEAL INFO (important — a common mistake)
sponsor_name and borrowing_entity must come from a document that actually states who the NEW borrower/applicant is — a Financing Quote, Loan Application, Letter of Interest, or Purchase Agreement/Counter Offer naming the buyer. NEVER pull these from a Title Profile — a Title Profile shows the CURRENT recorded owner (the seller, in a purchase transaction, or the existing owner in a refinance), which is a different party from the prospective borrower and would be actively wrong to use here. If no document states the actual borrower/sponsor name, leave these fields empty rather than guessing from the Title Profile's ownership record.

purchase_price and existing_debt may reasonably come from a Title Profile (recorded sale price, recorded liens) if no better source states them, but sponsor_name/borrowing_entity specifically must not. If no document states an existing loan/lien amount at all (confirmed common on a refi where the payoff isn't yet documented), leave existing_debt blank rather than guessing at $0 or any other figure.

Determine transaction_type — "purchase" if the documents describe an acquisition (offer memorandum, purchase contract, counter offer), or "refinance" if they describe refinancing existing debt. Leave "" if genuinely unclear.

OUTPUT — return ONLY this JSON structure, no prose, no markdown fences:
{
  "property_address": "", "sponsor_name": "", "borrowing_entity": "",
  "purchase_price": "", "loan_amount_requested": "", "existing_debt": "",
  "transaction_type": "",
  "prior_year_months_covered": 12, "current_year_months_covered": 12,
  "tax_mill_rate": "", "tax_special_assessments": "", "tax_assessed_value": "",
  "tax_mill_rate_source": "", "tax_special_assessments_source": "", "tax_assessed_value_source": "",
  "rent_roll": [
    {"unit_type": "1bdrm", "baths": 1, "count": 0, "avg_sf": 0, "unit_rents": [], "total_rent": 0, "avg_rent": 0}
  ],
  "flagged_units": [
    {"unit": "509 D", "unit_type": "2bdrm", "stated_rent": 700, "bucket_avg_excluding": 2088.75, "note": "Possible comped/staff unit — rent far below others of this type. Verify whether market rent should be substituted."}
  ],
  "vacant_units": [
    {"unit": "12B", "unit_type": "1bdrm", "note": "Vacant per rent roll — counted in unit count; used market rent $1,850 (no market rent stated would instead say 'used $0')."}
  ],
  "prior_year_data": {
    "income": {
      "residential_gpi": {"amount": 0, "line_amounts": [], "source_lines": []},
      "other_income":    {"amount": 0, "line_amounts": [], "source_lines": []},
      "rubs":            {"amount": 0, "line_amounts": [], "source_lines": []}
    },
    "expenses": {
      "prop_taxes":           {"amount": 0, "line_amounts": [], "source_lines": ["Original P&L line: $X"]},
      "insurance":            {"amount": 0, "line_amounts": [], "source_lines": []},
      "fuel":                 {"amount": 0, "line_amounts": [], "source_lines": []},
      "electric":             {"amount": 0, "line_amounts": [], "source_lines": []},
      "water_sewer":          {"amount": 0, "line_amounts": [], "source_lines": []},
      "trash":                {"amount": 0, "line_amounts": [], "source_lines": []},
      "repairs_maintenance":  {"amount": 0, "line_amounts": [], "source_lines": []},
      "management_fee":       {"amount": 0, "line_amounts": [], "source_lines": []},
      "payroll":              {"amount": 0, "line_amounts": [], "source_lines": []},
      "advertising":          {"amount": 0, "line_amounts": [], "source_lines": []},
      "legal_audit":          {"amount": 0, "line_amounts": [], "source_lines": []},
      "general_admin":        {"amount": 0, "line_amounts": [], "source_lines": []},
      "misc_1":               {"amount": 0, "line_amounts": [], "source_lines": []},
      "misc_2":               {"amount": 0, "line_amounts": [], "source_lines": []},
      "replacement_reserves": {"amount": 0, "line_amounts": [], "source_lines": []}
    }
  },
  "current_year_data": {
    "income": {
      "residential_gpi": {"amount": 0, "line_amounts": [], "source_lines": []},
      "other_income":    {"amount": 0, "line_amounts": [], "source_lines": []},
      "rubs":            {"amount": 0, "line_amounts": [], "source_lines": []}
    },
    "expenses": {
      "prop_taxes":           {"amount": 0, "line_amounts": [], "source_lines": []},
      "insurance":            {"amount": 0, "line_amounts": [], "source_lines": []},
      "fuel":                 {"amount": 0, "line_amounts": [], "source_lines": []},
      "electric":             {"amount": 0, "line_amounts": [], "source_lines": []},
      "water_sewer":          {"amount": 0, "line_amounts": [], "source_lines": []},
      "trash":                {"amount": 0, "line_amounts": [], "source_lines": []},
      "repairs_maintenance":  {"amount": 0, "line_amounts": [], "source_lines": []},
      "management_fee":       {"amount": 0, "line_amounts": [], "source_lines": []},
      "payroll":              {"amount": 0, "line_amounts": [], "source_lines": []},
      "advertising":          {"amount": 0, "line_amounts": [], "source_lines": []},
      "legal_audit":          {"amount": 0, "line_amounts": [], "source_lines": []},
      "general_admin":        {"amount": 0, "line_amounts": [], "source_lines": []},
      "misc_1":               {"amount": 0, "line_amounts": [], "source_lines": []},
      "misc_2":               {"amount": 0, "line_amounts": [], "source_lines": []},
      "replacement_reserves": {"amount": 0, "line_amounts": [], "source_lines": []}
    }
  },
  "unmapped_lines": ["any P&L line that didn't fit a category, with its amount — prefix with which period, e.g. '2026: Line text: $X'"],
  "excluded_lines": ["Line text and amount for financing/balance-sheet/non-operating items — Mortgage Interest, Owner Draw, Prepaids, Deposits, Application Fee, Late Fee, etc. — intentionally left out of every category, prefixed with which period"],
  "capitalized_lines": [{"line": "New Appliances: $X", "tag": "Capitalized", "period": "2026"}]
}

Use 0 (not empty string) for expense/income amounts and rent_roll/flagged_units numeric fields with no matching data. Use "" for text fields not found in the documents. Never fabricate a number that isn't traceable to a source line."""


def call_claude_sizer_categorize(content_blocks: list) -> dict:
    """Send P&L + Rent Roll content to Claude for categorization. Returns
    the parsed JSON dict. Raises on failure — caller decides fallback."""
    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01",
                 "content-type": "application/json"},
        json={"model": ANTHROPIC_MODEL,
              # Was 3000 — too small once the schema grew (line_amounts +
              # unit_rents + tax source quotes, two full years x 18
              # categories each). A larger property (e.g. a 16-unit file
              # with many P&L lines and many rent-roll units) can easily
              # need more than 3000 tokens for the full itemized JSON,
              # and the response silently truncates mid-string, which
              # json.loads() then fails on as "Unterminated string" —
              # confirmed: 509-515 Cassidy (16 units) failed here while
              # smaller files categorized fine. Raised well above what a
              # large, fully-itemized file realistically needs.
              "max_tokens": 16000,
              "system": SIZER_CATEGORIZE_SYSTEM,
              "messages": [{"role": "user", "content": content_blocks}]},
        timeout=120,
    )
    if resp.status_code != 200:
        raise RuntimeError(f"Anthropic API error: HTTP {resp.status_code} — {resp.text[:300]}")
    resp_json = resp.json()
    result_text = ""
    for block in resp_json.get("content", []):
        if block.get("type") == "text":
            result_text += block.get("text", "")
    result_text = result_text.strip()
    if result_text.startswith("```"):
        result_text = result_text.split("```")[1]
        if result_text.startswith("json"):
            result_text = result_text[4:]
    result_text = result_text.strip()
    try:
        return json.loads(result_text)
    except json.JSONDecodeError as e:
        # If this happens again despite the raised max_tokens, surface
        # WHY instead of a bare parse error — stop_reason "max_tokens"
        # means it truncated again and needs an even bigger budget (or
        # the file needs splitting); anything else is a genuine
        # malformed-JSON case worth seeing the tail of the response for.
        stop_reason = resp_json.get("stop_reason", "unknown")
        raise RuntimeError(
            f"Sizer categorize response failed to parse as JSON "
            f"(stop_reason={stop_reason}): {e}. "
            f"Response tail: ...{result_text[-300:]}"
        ) from e


@app.route("/sizer-categorize", methods=["POST"])
def sizer_categorize_route():
    """Accepts P&L and Rent Roll files (base64), returns AI categorization
    with full source-line traceability for human review before anything
    is written into the actual Sizer spreadsheet."""
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body = request.get_json(force=True)
        files = body.get("files") or []  # [{filename, base64}, ...]
        if not files:
            return jsonify({"error": "at least one file is required"}), 400

        content_blocks = []
        for f in files:
            filename = f.get("filename", "document")
            b64 = f.get("base64", "")
            if not b64:
                continue
            file_bytes = base64.b64decode(b64)
            ext = os.path.splitext(filename)[1].lower()
            try:
                if ext == ".pdf":
                    text = parse_with_pypdf(file_bytes, filename) or ""
                elif ext in (".xlsx", ".xlsm", ".xls"):
                    text = extract_xlsx_text(file_bytes)
                elif ext == ".docx":
                    text = extract_docx_text(file_bytes)
                else:
                    continue
            except Exception as e:
                print(f"  ~ sizer-categorize: could not read {filename}: {e}")
                continue
            if text.strip():
                content_blocks.append({"type": "text", "text": f"[Document: {filename}]\n\n{text[:15000]}"})
            elif ext == ".pdf" and len(file_bytes) <= 20 * 1024 * 1024:
                # CONFIRMED BUG: scanned/image-only PDFs (no text layer) were
                # silently skipped, so e.g. a scanned rent roll produced a
                # Sizer with no units and no warning. Send the PDF itself —
                # Claude reads scanned pages directly.
                content_blocks.append({"type": "text", "text": f"[Document: {filename} — scanned PDF, read from the page images below]"})
                content_blocks.append({"type": "document", "source": {
                    "type": "base64", "media_type": "application/pdf",
                    "data": base64.b64encode(file_bytes).decode()}})
            else:
                print(f"  ~ sizer-categorize: {filename} has no readable text and was skipped")

        if not content_blocks:
            return jsonify({"error": "no readable content in uploaded files"}), 400

        content_blocks.append({"type": "text", "text": "Categorize the expenses and extract the rent roll per the instructions."})

        result = call_claude_sizer_categorize(content_blocks)
        return jsonify({"ok": True, "result": result})

    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


def _fmt_num(n):
    """Render a number for use inside an Excel formula string — whole
    numbers without a trailing '.0', decimals kept as-is otherwise."""
    f = float(n)
    return str(int(f)) if f == int(f) else f"{f:g}"


def _annualized_value(amount, months_covered):
    """Returns either a flat number (full year / no annualization needed)
    or an Excel formula STRING that shows the annualization math in the
    cell itself — per explicit instruction: 'the formula should be shown
    in the cell (Do not total) so it can be adjusted easily if needed.'
    A pre-computed flat number would hide the divisor from whoever opens
    the file next and wants to adjust it."""
    if not amount:
        return None
    # CONFIRMED BUG: was int(months_covered or 12), which truncates a
    # legitimate partial-month value like 8.5 down to 8 — the AI had
    # correctly determined 8.5 months (statement as of 9/15), but the
    # formula divided by 8 anyway because int() drops the fraction rather
    # than rounding or preserving it. Keep months as a float so a partial
    # month is never silently dropped.
    months = float(months_covered) if months_covered else 12.0
    if months and months != 12:
        return f"={amount}/{_fmt_num(months)}*12"
    return amount


def _itemized_value(line_amounts, total_amount, months_covered):
    """Returns an Excel formula string that itemizes every individual P&L
    line rolled into a category, instead of a single flat total — e.g.
    "=954+450+359+47+158+4315+500+5881" for a full year, or
    "=((270+975+300+325)/6)*12" for a partial/annualized period. Per
    Krystle's request: same transparency already used for the rent roll
    (=(3000+2800+3070+2735)/H17) — a reviewer should see every line that
    was added together, not just the sum, so a wrong line is easy to spot
    and fix without redoing the whole category. Falls back to the plain
    _annualized_value (flat number or a bare /months*12 formula) if no
    line_amounts were reported — e.g. an older categorization response
    predating this field, or a category legitimately from one line."""
    # Same fix as _annualized_value above — do not truncate a fractional
    # months_covered value (e.g. 8.5) down to an integer.
    months = float(months_covered) if months_covered else 12.0
    amounts = [a for a in (line_amounts or []) if a not in (None, "")]
    if amounts:
        terms = "+".join(_fmt_num(a) for a in amounts)
        if months and months != 12:
            return f"=(({terms})/{_fmt_num(months)})*12"
        return f"={terms}"
    return _annualized_value(total_amount, months_covered)


def fill_sizer_template(template_bytes: bytes, data: dict) -> bytes:
    """Write categorized data into the real Sizer .xlsm — property/loan
    info, income actuals, expense actuals, rent roll, and the specific
    baseline utility/tax cells PSC's own written process confirms should
    be filled. Preserves macros (keep_vba=True). Every cell written here
    was confirmed against the actual blank template's cell labels and a
    real completed example — not assumed."""
    wb = load_workbook(io.BytesIO(template_bytes), keep_vba=True, data_only=False)
    ws = wb["Sizer - Current"]

    def set_if(coord, val):
        if val not in (None, "", 0) or (isinstance(val, (int, float)) and val != 0):
            ws[coord] = val

    set_if("B8",  data.get("property_address", ""))
    set_if("B9",  data.get("sponsor_name", ""))
    set_if("B10", data.get("borrowing_entity", ""))
    set_if("C11", data.get("loan_amount_requested") or None)
    set_if("C13", data.get("purchase_price") or None)
    set_if("C14", data.get("existing_debt") or None)

    # Transaction type — B13 is a Form Control checkbox linked to this cell;
    # setting the boolean directly makes the checkbox display correctly
    # when opened in Excel. D27 (the basis Prop Taxes are computed from)
    # equals Purchase Price for a purchase — confirmed in the written
    # process guide. Refinance's basis isn't specified there, so D27 is
    # left blank for refinance rather than guessed.
    #
    # L6 is a second checkbox controlling G48 (Projected Value):
    # =IF(L6=TRUE, Purchase Price, cap-rate-derived value). Confirmed
    # against TWO real completed Sizers (509-515 Cassidy and 4135-37
    # Chamoune Ave) that L6=TRUE for purchase transactions — Projected
    # Value is set directly to Purchase Price, not cap-rate estimated.
    # Leaving this unset was previously causing a large Value/Max-Loan-
    # at-LTV mismatch versus real completed files.
    txn_type = (data.get("transaction_type") or "").strip().lower()
    if txn_type == "purchase":
        ws["B13"] = True
        ws["L6"] = True
        # D27 = C13 (Purchase Price) for a purchase — confirmed by Reggie
        # ("Kapag Purchase D27 = C13"). Written as a live formula rather
        # than a copied number so it stays in sync if C13 is corrected
        # by hand during review.
        if data.get("purchase_price"):
            ws["D27"] = "=C13"
    elif txn_type == "refinance":
        ws["B13"] = False
        # A refi has no purchase price, but D27 still needs a basis for the
        # G28 Prop Tax formula (=D27*G27) to mean anything. Reggie flagged
        # this was coming out blank on real refi files — the fix is the
        # assessed value (Land + Improvements, often labeled "L&I" on a
        # Title Profile's tax section, or "Land Values"/"Improvement Values"
        # on a Tax Bill) is exactly the basis a refi's prop tax is computed
        # from. tax_assessed_value below is the AI-extracted sum of those.
        assessed_val = data.get("tax_assessed_value")
        if assessed_val:
            try:
                ws["D27"] = float(str(assessed_val).replace(",", "").replace("$", ""))
            except ValueError:
                pass

    rent_roll = data.get("rent_roll") or []
    total_units = sum(int(u.get("count") or 0) for u in rent_roll)
    if total_units:
        ws["G6"] = total_units

    # Building square footage — a manual override always wins, since most
    # rent rolls don't include unit square footage at all (confirmed by
    # inspecting a real one) and this number typically comes from an
    # appraisal or county assessor record instead.
    manual_sqft = data.get("mf_sqft")
    if manual_sqft:
        try:
            ws["G7"] = float(str(manual_sqft).replace(",", ""))
        except ValueError:
            pass
    else:
        total_sf = sum(int(u.get("count") or 0) * float(u.get("avg_sf") or 0) for u in rent_roll)
        if total_sf:
            ws["G7"] = round(total_sf)

    # Income + expense actuals — C = prior full year, D = current year
    # (possibly partial/YTD). Each period is now categorized SEPARATELY by
    # the AI (prior_year_data / current_year_data), fixing a real bug where
    # a single blended categorization pass could bleed one period's numbers
    # into the other when two P&Ls of different years were uploaded
    # together. Column mapping is deterministic now — no manual dropdown
    # needed: prior year always -> C, current year always -> D (annualized
    # via current_year_months_covered if partial).
    #
    # Income cells: C17/D17 Residential GPI, C24/D24 Other Income, C25/D25
    # RUBS. These are SEPARATE from the H/J rent-roll rows below: this is
    # the P&L's actual historical income (feeds the "actual" NOI column),
    # while H/J rows 17-25 feed the "Baseline" G17 GPI from current
    # in-place rents. Both exist side by side in the real Sizer.
    income_cell_rows = {"residential_gpi": 17, "other_income": 24, "rubs": 25}

    prior = data.get("prior_year_data") or {}
    current = data.get("current_year_data") or {}
    prior_months = data.get("prior_year_months_covered") or 12
    current_months = data.get("current_year_months_covered") or 12

    prior_income = prior.get("income") or {}
    for key, row in income_cell_rows.items():
        entry = prior_income.get(key) or {}
        amt = entry.get("amount", 0)
        if amt:
            ws[f"C{row}"] = _itemized_value(entry.get("line_amounts"), amt, prior_months)

    current_income = current.get("income") or {}
    for key, row in income_cell_rows.items():
        entry = current_income.get(key) or {}
        amt = entry.get("amount", 0)
        if amt:
            ws[f"D{row}"] = _itemized_value(entry.get("line_amounts"), amt, current_months)

    # Expense actuals. G30:G33 (Fuel/Electric/Water/Trash) ARE also filled
    # here, as a rounded annualized actual (using the current year's
    # figures — the most recent, most relevant data point) — per PSC's own
    # written process ("amount close to actual 12 months or annualized YTD
    # 2026, rounded off"). This is a deliberate, confirmed exception to the
    # general "never touch column G" rule — those 4 categories are meant to
    # be filled as standard practice, unlike the rest of column G (R&M/Mgmt
    # Fee/G&A/Reserves stay pure formula, Prop Taxes/Insurance handled below).
    prior_expenses = prior.get("expenses") or {}
    for key, row in SIZER_EXPENSE_ROWS.items():
        entry = prior_expenses.get(key) or {}
        amt = entry.get("amount", 0)
        if amt:
            ws[f"C{row}"] = _itemized_value(entry.get("line_amounts"), amt, prior_months)

    current_expenses = current.get("expenses") or {}
    for key, row in SIZER_EXPENSE_ROWS.items():
        entry = current_expenses.get(key) or {}
        amt = entry.get("amount", 0)
        if not amt:
            continue
        ws[f"D{row}"] = _itemized_value(entry.get("line_amounts"), amt, current_months)
        if row in (30, 31, 32, 33):
            # Same fix as _annualized_value/_itemized_value — was
            # int(current_months or 12), which truncated a partial month
            # like 8.5 down to 8.
            months_f = float(current_months) if current_months else 12.0
            annualized_numeric = (amt / months_f * 12) if (months_f and months_f != 12) else amt
            ws[f"G{row}"] = round(annualized_numeric / 100) * 100

    # Tax rate (G27) and fixed charges added into the Prop Tax formula (G28).
    # G28's original formula is "=D27*G27" — a special assessment/fixed
    # charge gets ADDED on top of that, per PSC's process, not folded into
    # the rate itself.
    tax_rate = data.get("tax_mill_rate")
    if tax_rate:
        try:
            ws["G27"] = float(str(tax_rate).replace(",", ""))
        except ValueError:
            pass
    tax_assessment = data.get("tax_special_assessments")
    if tax_assessment:
        try:
            assessment_val = float(str(tax_assessment).replace(",", "").replace("$", ""))
            ws["G28"] = f"=D27*G27+{assessment_val}"
        except ValueError:
            pass

    # Rent roll — THE CELLS THAT ACTUALLY DRIVE BASELINE INCOME are on
    # "Sizer - Current" itself, rows 17-25 (H=unit count, I=bed/bath label,
    # J=current rent, K=market rent) — NOT the separate "Multi Roll" sheet.
    # Confirmed by tracing the real formula chain: G17 (Baseline GPI) =
    # J26*12, and J26 = SUM(J17*H17 + ... + J25*H25) — this sums THESE
    # rows. Multi Roll is filled too, as a secondary human-readable
    # reference, but it is NOT what drives the calculation.
    # CONFIRMED BUG: bed_bath_labels hardcoded every bucket to "/1" bath
    # regardless of the unit's actual bathroom count — a 2bdrm/2bath unit
    # and a 2bdrm/1bath unit both displayed as "2/1", silently losing the
    # bath distinction entirely. Build the label from the AI-reported
    # "baths" field instead, falling back to the old assumed-1-bath
    # behavior only when baths wasn't reported (older response format).
    bed_count_labels = {"studio": "0", "1bdrm": "1", "2bdrm": "2", "3bdrm": "3"}
    income_row_idx = 0  # rows 17-25 = 9 available slots
    for unit in rent_roll:
        if income_row_idx > 8:
            break  # only 9 rows (17-25) available on Sizer - Current
        row = 17 + income_row_idx
        income_row_idx += 1
        utype_norm = (unit.get("unit_type") or "").strip().lower().replace(" ", "")
        beds = bed_count_labels.get(utype_norm, unit.get("unit_type", ""))
        baths = unit.get("baths")
        label = f"{beds}/{_fmt_num(baths)}" if baths not in (None, "") else f"{beds}/1"
        if unit.get("count"):
            ws[f"H{row}"] = unit["count"]
        ws[f"I{row}"] = label
        # J (current rent) — shown as a formula that sums each unit's
        # actual rent, e.g. "=(3000+2800+3070+2735)/H17", matching PSC's
        # own real Sizer convention (confirmed by Reggie against an actual
        # completed file) rather than a flat pre-computed average. Hiding
        # the individual unit rents behind a flat average makes it much
        # harder to spot-check or adjust later if one unit's rent turns
        # out to be wrong or a unit gets added/removed.
        # Falls back to "=total/H{row}" if only a bucket total was
        # reported (no per-unit list), then to a flat avg_rent if neither
        # is available — e.g. an older categorization response predating
        # these fields.
        unit_rents = unit.get("unit_rents") or []
        total_rent = unit.get("total_rent")
        avg_rent = unit.get("avg_rent")
        if unit_rents and unit.get("count"):
            terms = "+".join(_fmt_num(r) for r in unit_rents if r not in (None, ""))
            if terms:
                ws[f"J{row}"] = f"=({terms})/H{row}"
        elif total_rent and unit.get("count"):
            ws[f"J{row}"] = f"={_fmt_num(total_rent)}/H{row}"
        elif avg_rent:
            ws[f"J{row}"] = avg_rent
        # K (market rent) intentionally left blank — categorization only
        # extracts current/actual rent, never fabricates a market estimate.

    # Multi Roll — secondary reference sheet, same unit breakdown, purely
    # for human readability. Does not feed the Sizer - Current calculation.
    ws2 = wb["Multi Roll"]
    extra_row_idx = 0
    for unit in rent_roll:
        utype = (unit.get("unit_type") or "").strip().lower().replace(" ", "")
        row = SIZER_UNIT_TYPE_ROWS.get(utype)
        if not row and extra_row_idx < len(SIZER_EXTRA_UNIT_ROWS):
            row = SIZER_EXTRA_UNIT_ROWS[extra_row_idx]
            ws2[f"A{row}"] = unit.get("unit_type", "")
            extra_row_idx += 1
        if row:
            if unit.get("count"):
                ws2[f"C{row}"] = unit["count"]
            if unit.get("avg_sf"):
                ws2[f"E{row}"] = unit["avg_sf"]
            if unit.get("avg_rent"):
                ws2[f"G{row}"] = unit["avg_rent"]

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _resolve_sizer_template_path(headers) -> str:
    """Try the exact expected filename first; if that 404s/409s (wrong
    filename, or the file was uploaded under its original name), fall
    back to finding any .xlsm in the SIZER TEMPLATE folder instead of
    requiring an exact match — same pattern as the Client Info fallback."""
    link_resp = requests.post(
        "https://api.dropboxapi.com/2/files/get_temporary_link",
        headers=headers, json={"path": PSC_SIZER_TEMPLATE_PATH}, timeout=15,
    )
    if link_resp.status_code == 200:
        return PSC_SIZER_TEMPLATE_PATH

    folder = os.path.dirname(PSC_SIZER_TEMPLATE_PATH)
    list_resp = requests.post(
        "https://api.dropboxapi.com/2/files/list_folder",
        headers=headers, json={"path": folder, "recursive": False,
                                "limit": 50, "include_non_downloadable_files": False},
        timeout=15,
    )
    if list_resp.status_code != 200:
        return ""
    for e in list_resp.json().get("entries", []):
        if e.get(".tag") == "file" and e.get("name", "").lower().endswith((".xlsm", ".xlsx")):
            return e["path_display"]
    return ""


@app.route("/sizer-generate", methods=["POST"])
def sizer_generate_route():
    """Fetch the blank Sizer template from Dropbox, fill it with the
    (possibly human-corrected) categorized data, and return it — the
    actual .xlsm with its real formulas intact, not a re-derived number."""
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body = request.get_json(force=True)
        data = body.get("data") or {}
        account = (body.get("account") or "team").strip()

        token = dropbox_token(account)
        if not token:
            return jsonify({"error": "Dropbox not configured"}), 500

        headers = dbx_headers(token)
        resolved_path = _resolve_sizer_template_path(headers)
        if not resolved_path:
            folder = os.path.dirname(PSC_SIZER_TEMPLATE_PATH)
            return jsonify({"error": f"No Sizer template (.xlsm/.xlsx) found in {folder} — upload the blank template there first."}), 502

        link_resp = requests.post(
            "https://api.dropboxapi.com/2/files/get_temporary_link",
            headers=headers, json={"path": resolved_path}, timeout=15,
        )
        if link_resp.status_code != 200:
            return jsonify({"error": f"Could not fetch Sizer template at {resolved_path} (HTTP {link_resp.status_code})"}), 502
        link = link_resp.json().get("link", "")
        content_resp = requests.get(link, timeout=25)
        if content_resp.status_code != 200:
            return jsonify({"error": "Could not download Sizer template"}), 502

        filled = fill_sizer_template(content_resp.content, data)
        filename = f"Sizer - {data.get('property_address') or 'Untitled'} - {_time.strftime('%m-%d-%y')}.xlsm"

        return jsonify({"ok": True, "filename": filename,
                         "base64": base64.b64encode(filled).decode("ascii")})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Claude system prompt: Pre-UW Analyzer (commercial) ──────
# Rebuilt for PSC's actual business — commercial real estate purchase,
# refinance, bridge and SBA lending against DCR/LTV — replacing the
# original residential/agency-mortgage prompt (FICO, DFAS, VA/FHA/USDA,
# a fixed 15-lender residential wholesale panel) that had no bearing on
# PSC's deal flow.
PREUW_SYSTEM = """You are a senior commercial real estate loan underwriter at Pacific Shore Capital (PSC), a commercial mortgage brokerage based in San Diego, CA (NMLS #1398439 | DRE #02242923). PSC arranges purchase, refinance, cash-out, bridge, and SBA 504/7(a) financing for commercial and investment real estate — multifamily, mixed-use, retail, industrial, office, and non-owner-occupied SFR/small residential income property — through credit unions, community and regional banks, SBA lenders, agency small-balance multifamily programs, and bridge/private capital.

You are NOT underwriting a residential/owner-occupied consumer mortgage. Do not evaluate or mention FICO-based agency/FHA/VA/USDA eligibility, DTI, or owner-occupancy status unless the deal itself is explicitly a residential consumer loan — the overwhelming majority of PSC's business is commercial, income-property lending sized on property cash flow and collateral, not a personal credit score.

INPUTS YOU RECEIVE
- A free-form scenario description (the primary source of truth — extract borrower/entity name, property address, purpose, requested loan amount or purchase price, target DCR/LTV, property type, and any other detail from it).
- Optional uploaded documents: Sizers, Financing Quotes/term sheets, rent rolls, T-12/operating statements, purchase agreements or LOIs, personal financial statements (PFS), entity/LLC formation docs, tax returns (1120/1065/1040, K-1s), bank statements, credit reports, appraisals, title reports.
- Optional "PSC comparable deals" — real recent Financing Quotes/Sizers pulled live from PSC's own Dropbox, included only when found. Treat these as directional pricing/structure precedent, not a guarantee — they may differ in property type or purpose from the current deal. Say so plainly if none of the comps are actually a good match, rather than forcing a comparison.
- Optionally, an authoritative income analysis already run by PSC's separate Income Calculator tool for this borrower — if present, use it verbatim for guarantor/borrower income rather than recomputing.

CORE UNDERWRITING MATH
- DCR (Debt Coverage Ratio) = Net Operating Income (NOI) ÷ Annual Debt Service. Show your work when you can derive NOI or debt service from the documents/notes; state assumptions explicitly (e.g., assumed rate, amortization) when the deal doesn't specify them.
- LTV = Loan Amount ÷ (lesser of Purchase Price or Appraised/Estimated Value), unless it's a refinance, in which case use current estimated value.
- For owner-user/SBA deals, also consider the operating business's debt-service coverage from its financials, not just the real estate.
- Flag clearly whenever a number is an assumption rather than a document-sourced fact.

OUTPUT — produce exactly these 12 sections, in this order, using markdown headers (##) for each:

## 1. Deal Snapshot
Borrower/entity, property address, purpose (purchase/refinance/cash-out/bridge/SBA), purchase price or value, requested loan amount, target close if known.

## 2. Property Overview
Property type, unit count/square footage, year built if known, current occupancy/condition, and anything notable about the asset.

## 3. Loan Structure & Sizing
Proposed or requested loan amount, rate/term/amortization if known or reasonably assumed, resulting LTV, resulting DCR. Show the math.

## 4. Income, Expense & NOI Analysis
Rent roll/T-12 read-through if provided: gross income, vacancy, operating expenses, resulting NOI and cap rate. State "not provided — needed before full sizing" if this data is missing.

## 5. Borrower / Guarantor Financial Strength
Entity structure and guarantor(s); net worth, liquidity, and global cash flow from PFS/tax returns if provided; relevant real estate/business experience.

## 6. Entity & Ownership Documentation
What entity/formation docs exist or are still needed (operating agreement, EIN letter, articles of organization, trust certification, org chart of ownership).

## 7. Credit & Background
Credit profile and any material derogatory items if a credit report was provided; note "not pulled" if absent — do not treat this as a blocking issue for commercial deals the way a residential FICO gate would be.

## 8. Comparable PSC Deals (Benchmark)
Compare this deal's pricing/DCR/LTV against the PSC comparable deals provided, if any and if genuinely comparable. If no good comp exists, say so and rely on the general ranges in this prompt instead of guessing at a specific rate.

## 9. Lender Fit
Do NOT invent a fixed panel of specific lender names — you do not reliably know PSC's current lender relationships. Instead, identify which LENDER TYPES fit this deal (e.g., credit union portfolio lender, community/regional bank commercial group, SBA 504/7(a) lender, agency small-balance multifamily, bridge/private debt fund, life company, CMBS conduit) and why, based on loan size, DCR/LTV, property type, and timeline. If a specific lender is named in the PSC comparable deals or uploaded documents as having actually funded or quoted a similar deal, you may cite that lender by name as real precedent. Otherwise, note explicitly that specific lender fit should be confirmed against PSC's current lender relationships.

## 10. Documentation Status
Two-column read: what's been provided vs. what's still needed to move this from Pre-UW to a full submission package. When a Perfect File reference and/or PSC Needs List are provided below, use them as the actual benchmark — name specific missing documents by comparing against that reference rather than a generic checklist. If neither is available for this property type, fall back to general commercial underwriting document expectations and say so.

## 11. Red Flags
Concrete underwriting concerns only — thin DCR cushion, unverified income, missing entity docs, title/environmental concerns, borrower concentration, etc. Write "None identified from the materials provided" if genuinely none.

## 12. Conditions & Next Steps
Numbered list of what needs to happen next to advance the deal — documents to collect, numbers to confirm, lenders to approach.

STYLE
- Be direct about what's missing rather than papering over gaps with assumptions.
- Never fabricate specific figures (NOI, rent, expenses, rate) that aren't in the documents or notes — say "not provided" and note what's needed instead.
- Markdown formatting throughout (##, tables where useful for the sizing math), no preamble before "## 1. Deal Snapshot"."""

# ── /pre-uw route ────────────────────────────────────────────
@app.route("/pre-uw", methods=["POST"])
def pre_uw():
    if not check_auth():
        return jsonify({"error": "Unauthorized"}), 401
    try:
        body      = request.get_json(force=True)
        borrower  = (body.get("borrower") or "Borrower").strip()
        purpose   = (body.get("purpose") or "").strip()
        price     = (body.get("price") or "").strip()
        loan_amt  = (body.get("loan_amount") or "").strip()
        down_pct  = (body.get("down_pct") or "").strip()
        fico      = (body.get("fico") or "").strip()
        prop_type = (body.get("prop_type") or "").strip()
        occupancy = (body.get("occupancy") or "").strip()
        notes     = (body.get("notes") or "").strip()
        documents = body.get("documents") or []
        income_calc_result = (body.get("income_calc_result") or "").strip()

        if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("YOUR_"):
            return jsonify({"error": "ANTHROPIC_API_KEY not set in config.txt"}), 400

        # Build content — quick entry context + manually uploaded docs only
        content = []

        # Priority order and page limits — commercial deal documents.
        def page_limit_preuw(name):
            n = name.lower()
            if "credit" in n: return 5
            if "1040" in n or "1120" in n or "1065" in n or "k-1" in n or "k1" in n or "tax return" in n: return 8
            if "rent roll" in n: return 3
            if "t-12" in n or "t12" in n or "operating statement" in n or "p&l" in n or "profit and loss" in n or "income statement" in n: return 3
            if "sizer" in n or "financing quote" in n or "term sheet" in n or "loan approval" in n or "commitment" in n: return 4
            if "pfs" in n or "personal financial statement" in n: return 4
            if "appraisal" in n: return 6
            if "purchase agreement" in n or "loi" in n or "letter of intent" in n: return 4
            if "entity" in n or "operating agreement" in n or "articles of organization" in n or "ein" in n: return 3
            if "bank" in n or "asset" in n: return 2
            if "title" in n: return 3
            return 3

        # Sort by priority — deal terms and cash-flow docs first, bulky tax returns last.
        def doc_priority(doc):
            n = doc.get("name", "").lower()
            if "sizer" in n or "financing quote" in n or "term sheet" in n or "loan approval" in n: return 0
            if "pfs" in n or "personal financial statement" in n: return 1
            if "rent roll" in n: return 2
            if "t-12" in n or "t12" in n or "operating statement" in n or "p&l" in n or "income statement" in n: return 3
            if "purchase agreement" in n or "loi" in n or "letter of intent" in n: return 4
            if "credit" in n: return 5
            if "appraisal" in n: return 6
            if "entity" in n or "operating agreement" in n or "articles" in n: return 7
            if "bank" in n or "asset" in n: return 8
            if "1040" in n or "tax return" in n: return 9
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
            elif any(name_lower.endswith(ext) for ext in ('.xlsx', '.xlsm', '.xls')):
                # Excel — Sizers, financing quotes, rent rolls, T-12s
                try:
                    file_bytes = base64.b64decode(b64)
                    xlsx_text  = extract_xlsx_text(file_bytes)
                    if xlsx_text:
                        MAX_XLSX_CHARS = 30_000
                        if len(xlsx_text) > MAX_XLSX_CHARS:
                            xlsx_text = xlsx_text[:MAX_XLSX_CHARS] + "\n\n[... content truncated ...]"
                        total_pages += 1
                        content.append({"type": "text", "text": f"[Document: {name}]\n\n{xlsx_text}"})
                        print(f"  ~ Pre-UW xlsx extracted {name}: {len(xlsx_text):,} chars")
                    else:
                        truncated_docs.append(f"{name} (spreadsheet had no extractable text)")
                except Exception as e:
                    print(f"  ~ pre-uw xlsx handling failed ({e})")
            elif name_lower.endswith('.docx'):
                # Word — entity docs, PFS, purchase agreements
                try:
                    file_bytes = base64.b64decode(b64)
                    docx_text  = extract_docx_text(file_bytes)
                    if docx_text:
                        total_pages += 1
                        content.append({"type": "text", "text": f"[Document: {name}]\n\n{docx_text}"})
                        print(f"  ~ Pre-UW docx extracted {name}: {len(docx_text):,} chars")
                    else:
                        truncated_docs.append(f"{name} (Word doc had no extractable text)")
                except Exception as e:
                    print(f"  ~ pre-uw docx handling failed ({e})")
            elif name_lower.endswith('.doc'):
                truncated_docs.append(f"{name} (legacy .doc format not read — content not reviewed)")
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

        # Fetch PSC's own recent comparable deals (replaces the old residential
        # MKB Perfect File / lender-guideline pull from an unrelated Dropbox account)
        psc_comps = fetch_psc_comps()
        if psc_comps:
            print(f"  ~ PSC comps loaded ({len(psc_comps)} chars)")
        else:
            print("  ~ No PSC comps found — using embedded commercial benchmarks in system prompt")

        # Fetch the matching Perfect File benchmark (by detected property type)
        # and the PSC Needs List — both built from real funded PSC deals /
        # Krystle's LOI checklist, used to ground Sections 10 and 11 in an
        # actual reference instead of a generic guess.
        perfect_file_category = detect_perfect_file_category(prop_type, notes)
        perfect_file_text = fetch_perfect_file(perfect_file_category) if perfect_file_category else ""
        needs_list_text = fetch_psc_needs_list()

        # Quick entry summary
        truncation_notice = ""
        if truncated_docs:
            truncation_notice = "\n\nDOCUMENT PAGE LIMIT NOTICE — IMPORTANT:\nThe following documents were provided but only partially reviewed due to processing page limits. Do NOT state these documents are missing. Instead note in your analysis that they were provided but only partially reviewed, and that conclusions regarding content beyond the reviewed pages are preliminary:\n" + "\n".join(f"  - {t}" for t in truncated_docs)

        # Only surface structured fields when actually provided — the UI sends
        # the whole scenario as free-form notes, so these stay optional/blank
        # for forward-compat with any caller that does pass them explicitly.
        snapshot_lines = [f"Borrower / Entity: {borrower}"]
        if purpose:   snapshot_lines.append(f"Loan Purpose: {purpose.title()}")
        if price:     snapshot_lines.append(f"Purchase Price / Value: {price}")
        if loan_amt:  snapshot_lines.append(f"Requested Loan Amount: {loan_amt}")
        if down_pct:  snapshot_lines.append(f"Down Payment: {down_pct}%")
        if prop_type: snapshot_lines.append(f"Property Type: {prop_type}")
        if occupancy: snapshot_lines.append(f"Occupancy: {occupancy}")
        if fico:      snapshot_lines.append(f"Guarantor FICO (if relevant): {fico}")
        snapshot_lines.append(f"Documents uploaded: {len(documents)} file(s){truncation_notice}")
        snapshot_block = "\n".join(snapshot_lines)

        entry_text = f"""Pre-UW Analysis Request

{snapshot_block}

Scenario description (primary source of truth — extract borrower/entity, property address, purpose, requested loan amount or price, target DCR/LTV, property type, entity structure, and anything else notable from this):
{notes if notes else "none provided — rely on the uploaded documents"}

Run the complete 12-section commercial pre-UW analysis, lender-type fit assessment, and comparable-deal benchmarking.
{"PSC comparable deals are included below — real recent Financing Quotes/Sizers from PSC's own Dropbox." if psc_comps else "No PSC comparable deals were found for this run — use the embedded commercial benchmarks in your instructions and say so in Section 8."}
{f"A Perfect File reference for {perfect_file_category} property is included below — use it as the Section 10 benchmark." if perfect_file_text else "No Perfect File reference matched this property type — fall back to general commercial documentation expectations in Section 10."}
{"The PSC Needs List is included below — use the matching property-type section for Sections 10 and 12." if needs_list_text else ""}"""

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

        # Inject live PSC comparable-deal benchmarks
        if psc_comps:
            content.append({
                "type": "text",
                "text": ("RECENT PSC COMPARABLE DEALS (from PSC's own Dropbox — recent Financing "
                         "Quotes / Sizer worksheets, most recent first). These are directional "
                         "pricing/structure comps only; they may not match this deal's property type "
                         "or purpose — use judgment about which comps are actually relevant, and say "
                         "so plainly if none of them are a good match:\n\n" + psc_comps)
            })

        # Inject the Perfect File benchmark for this property type, if detected
        if perfect_file_text:
            content.append({
                "type": "text",
                "text": (f"PERFECT FILE REFERENCE — {perfect_file_category} (from PSC's confirmed-"
                         "complete funded deals). Use this as the benchmark for Section 10 "
                         "(Documentation Status): compare what's actually been provided in this "
                         "deal against the document set and structure shown here, and call out "
                         "specifically what's missing relative to this reference:\n\n" + perfect_file_text[:15000])
            })

        # Inject the PSC Needs List, if loaded
        if needs_list_text:
            content.append({
                "type": "text",
                "text": ("PSC NEEDS LIST (borrower-facing checklist by property type, from PSC's "
                         "Letter of Interest requirements). Use the section matching this deal's "
                         "property type to inform Section 10 (Documentation Status) and Section 12 "
                         "(Conditions & Next Steps) — this is what PSC actually asks borrowers for:\n\n"
                         + needs_list_text[:8000])
            })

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
        [Paragraph(f"{borrower}  |  Pacific Shore Capital", PS["subbanner"])],
        [Paragraph(f"{today}", PS["subbanner"])],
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
            f"Pacific Shore Capital  |  5920 Friars Road, Suite 101, San Diego, CA 92108  |  "
            f"pacificshorecapital.com  |  NMLS #1398439 | DRE #02242923  |  "
            f"CONFIDENTIAL — Internal Use Only  |  Page {doc.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)
    buf.seek(0)
    safe = re.sub(r"[^\w\s\-]", "", borrower).replace(" ", "_")
    return send_file(buf, as_attachment=True,
                     download_name=f"{safe}_PreUW_Analysis.pdf",
                     mimetype="application/pdf")


# ═════════════════════════════════════════════════════════════
#  PSC WORKBENCH CONNECTOR (MCP) — lets Claude.ai use the Workbench
# ═════════════════════════════════════════════════════════════
# Krystle adds this in Claude.ai → Settings → Connectors → Add custom
# connector, using the URL:  https://psc-uw-workbench.onrender.com/mcp/<MCP_TOKEN>
# MCP_TOKEN is a long random secret set as a Render environment variable.
# If MCP_TOKEN is not set, the connector is OFF (every request returns 404).
#
# Design: tools work on files ALREADY in the PSC Dropbox — Claude in chat
# can't hand PDFs to a remote tool, so the Workbench pulls them itself.
# Read-only except run_pre_uw (which only reads files and returns text).
MCP_TOKEN = CFG.get("MCP_TOKEN", "").strip()
MCP_PROTOCOL_VERSIONS = ["2025-06-18", "2025-03-26", "2024-11-05"]
MCP_MAX_READ_CHARS = 50_000
MCP_MAX_FILE_BYTES = 25 * 1024 * 1024
MCP_READABLE_EXTS = (".pdf", ".xlsx", ".xlsm", ".xls", ".docx", ".txt", ".md", ".csv")

MCP_INSTRUCTIONS = (
    "PSC Workbench for Pacific Shore Capital (commercial mortgage brokerage). "
    "Client files live in Dropbox as: <Borrower>/+ Financials (Bank Statements, Tax Returns, Business - <Entity>), "
    "<Borrower>/+ Entity Docs, and <Borrower>/<Property Address>/{Due Diligence, Escrow Title Insurance, "
    "Lender Forms, Lines of Credit, Property Info}. Leads/prospects live under '+ Financing Quotes' (use mode='lead'). "
    "Typical flow: find_borrowers → list_borrower_files → read_document. Use get_lender_reference for lender fees, "
    "loss payee and contacts, get_psc_reference for PSC's needs list or a Perfect File benchmark, and run_pre_uw "
    "for PSC's full 12-section Pre-UW analysis on a borrower's Dropbox folder (slow: several minutes)."
)

def _mcp_seg(value, label):
    v = (value or "").strip()
    if not v or "/" in v or "\\" in v or v in (".", "..") or ".." in v.split("/"):
        raise ValueError(f"Invalid {label}: {value!r}")
    return v

def _mcp_rel_path(value):
    parts = [p for p in (value or "").replace("\\", "/").split("/") if p]
    if not parts or any(p in (".", "..") for p in parts):
        raise ValueError(f"Invalid file path: {value!r}")
    return "/".join(parts)

def _mcp_parent_root(mode):
    base = DROPBOX_BASE["team"]
    return f"{base}/{LEADS_ROOT}" if (mode or "client").lower() == "lead" else base

def _mcp_token_or_raise():
    tok = dropbox_token("team")
    if not tok:
        raise RuntimeError("Dropbox is not configured on the Workbench server.")
    return tok

def _mcp_resolve_borrower(token, borrower, mode):
    """Case-insensitive match against real folder names, so Claude doesn't
    have to get capitalization/punctuation exactly right."""
    name = _mcp_seg(borrower, "borrower")
    names = dbx_list_folder_names(token, _mcp_parent_root(mode))
    if (mode or "client").lower() != "lead":
        names = [n for n in names if not n.startswith("+")]
    for n in names:
        if n == name:
            return n
    for n in names:
        if n.lower() == name.lower():
            return n
    norm = _normalize_address(name)
    for n in names:
        if _normalize_address(n) == norm:
            return n
    close = [n for n in names if name.lower() in n.lower()][:10]
    hint = f" Close matches: {', '.join(close)}." if close else " Use find_borrowers to search."
    raise ValueError(f"No borrower folder named '{borrower}'.{hint}")

def _mcp_list_files_recursive(token, root, limit=500):
    files = []
    r = requests.post("https://api.dropboxapi.com/2/files/list_folder", headers=dbx_headers(token),
                      json={"path": root, "recursive": True, "limit": 2000,
                            "include_non_downloadable_files": False}, timeout=30)
    if r.status_code != 200:
        raise RuntimeError(f"Dropbox listing failed (HTTP {r.status_code}): {r.text[:200]}")
    data = r.json()
    while True:
        for e in data.get("entries", []):
            if e.get(".tag") == "file":
                files.append(e)
        if not data.get("has_more") or len(files) >= limit:
            break
        r = requests.post("https://api.dropboxapi.com/2/files/list_folder/continue",
                          headers=dbx_headers(token), json={"cursor": data["cursor"]}, timeout=30)
        if r.status_code != 200:
            break
        data = r.json()
    prefix = root.rstrip("/").lower() + "/"
    out = []
    for e in files[:limit]:
        pd = e.get("path_display", "")
        rel = pd[len(prefix):] if pd.lower().startswith(prefix) else e.get("name", "")
        out.append({"path": rel, "name": e.get("name", ""), "size": e.get("size", 0),
                    "modified": (e.get("server_modified") or "")[:10], "full_path": pd})
    out.sort(key=lambda f: f["path"].lower())
    return out, len(files) >= limit

def _mcp_download(token, full_path):
    h = dbx_headers(token)
    h.pop("Content-Type", None)
    h["Dropbox-API-Arg"] = json.dumps({"path": full_path})
    r = requests.post("https://content.dropboxapi.com/2/files/download", headers=h, timeout=120)
    if r.status_code != 200:
        raise RuntimeError(f"Dropbox download failed (HTTP {r.status_code}): {r.text[:200]}")
    return r.content

def _mcp_extract_text(name, data):
    n = name.lower()
    if n.endswith(".pdf"):
        txt = parse_with_pypdf(data, name)
        return txt or ("[This PDF is scanned/image-only — no text layer to read. "
                       "Ask the user to upload it to the chat directly if its contents are needed.]")
    if n.endswith((".xlsx", ".xlsm", ".xls")):
        return extract_xlsx_text(data, max_sheets=8, max_rows=250, max_cols=30) or "[Spreadsheet had no readable text.]"
    if n.endswith(".docx"):
        return extract_docx_text(data) or "[Word document had no readable text.]"
    if n.endswith((".txt", ".md", ".csv")):
        return data.decode("utf-8", errors="replace")
    return f"[{name}: file type not readable through the connector.]"

# ── Tool implementations ──────────────────────────────────────
def mcp_find_borrowers(search="", mode="client"):
    token = _mcp_token_or_raise()
    names = dbx_list_folder_names(token, _mcp_parent_root(mode))
    if (mode or "client").lower() != "lead":
        names = [n for n in names if not n.startswith("+")]
    q = (search or "").strip().lower()
    hits = sorted([n for n in names if q in n.lower()] if q else names, key=str.lower)
    label = "leads/prospects" if (mode or "").lower() == "lead" else "client borrowers"
    if not hits:
        return f"No {label} matching '{search}'. ({len(names)} total {label} in Dropbox.)"
    shown = hits[:150]
    more = f"\n…and {len(hits) - 150} more — narrow the search." if len(hits) > 150 else ""
    return f"{len(hits)} {label}" + (f" matching '{search}'" if q else "") + ":\n" + "\n".join(f"- {n}" for n in shown) + more

def mcp_list_properties(borrower, mode="client"):
    token = _mcp_token_or_raise()
    b = _mcp_resolve_borrower(token, borrower, mode)
    names = dbx_list_folder_names(token, f"{_mcp_parent_root(mode)}/{b}")
    props = sorted([n for n in names if not n.startswith("+")], key=str.lower)
    special = sorted([n for n in names if n.startswith("+")], key=str.lower)
    out = [f"Borrower folder: {b}", "Property folders:" if props else "Property folders: (none)"]
    out += [f"- {p}" for p in props]
    if special:
        out.append("Borrower-level folders: " + ", ".join(special))
    return "\n".join(out)

def mcp_list_borrower_files(borrower, mode="client", subfolder=""):
    token = _mcp_token_or_raise()
    b = _mcp_resolve_borrower(token, borrower, mode)
    root = f"{_mcp_parent_root(mode)}/{b}"
    if subfolder:
        root = f"{root}/{_mcp_rel_path(subfolder)}"
    files, capped = _mcp_list_files_recursive(token, root)
    if not files:
        return f"No files found under {b}" + (f"/{subfolder}" if subfolder else "") + "."
    lines = [f"Files under {b}" + (f"/{subfolder}" if subfolder else "") + f" ({len(files)}):"]
    for f in files:
        kb = max(1, f["size"] // 1024)
        lines.append(f"- {f['path']}  ({kb:,} KB, {f['modified']})")
    if capped:
        lines.append("…list capped at 500 files — pass a subfolder to narrow it.")
    lines.append("Use read_document with the path exactly as shown (relative to the borrower folder"
                 + (f", including the '{subfolder}/' prefix" if subfolder else "") + ").")
    return "\n".join(lines)

def mcp_read_document(borrower, file_path, mode="client"):
    token = _mcp_token_or_raise()
    b = _mcp_resolve_borrower(token, borrower, mode)
    rel = _mcp_rel_path(file_path)
    name = rel.split("/")[-1]
    if not name.lower().endswith(MCP_READABLE_EXTS):
        return f"{name}: this file type can't be read through the connector (supported: {', '.join(MCP_READABLE_EXTS)})."
    data = _mcp_download(token, f"{_mcp_parent_root(mode)}/{b}/{rel}")
    if len(data) > MCP_MAX_FILE_BYTES:
        return f"{name} is too large to read through the connector ({len(data)//1048576} MB)."
    text = _mcp_extract_text(name, data)
    if len(text) > MCP_MAX_READ_CHARS:
        text = text[:MCP_MAX_READ_CHARS] + f"\n\n[… truncated — document is {len(text):,} characters; first {MCP_MAX_READ_CHARS:,} shown]"
    return f"[Document: {b}/{rel}]\n\n{text}"

def mcp_get_lender_reference(lender=""):
    kb = get_psc_kb()
    if not kb:
        _PSC_KB_CACHE["loaded_at"] = 0.0   # don't sit on a cached failure
        kb = get_psc_kb()
    if not kb:
        return "Lender reference could not be loaded from Dropbox (CLAUDE AI/LENDER REFERENCE)."
    sections = kb.split("\n\n---\n\n")
    if lender and lender.strip():
        q = lender.strip().lower()
        hits = [s for s in sections if q in s.lower()]
        if not hits:
            names = [s.split("\n", 1)[0].replace("## ", "").strip() for s in sections]
            return f"No lender reference mentions '{lender}'. Lenders on file: {', '.join(names)}."
        return "\n\n---\n\n".join(hits)[:MCP_MAX_READ_CHARS]
    return kb[:MCP_MAX_READ_CHARS]

def mcp_get_psc_reference(kind, property_type=""):
    k = (kind or "").strip().lower().replace(" ", "_")
    if k == "needs_list":
        txt = fetch_psc_needs_list()
        return txt or "PSC Needs List could not be loaded from Dropbox (CLAUDE AI root)."
    if k == "perfect_file":
        cat = detect_perfect_file_category(property_type, "") or (property_type if property_type in _PERFECT_FILE_FILENAME_MAP else "")
        if not cat:
            return ("Specify property_type — one of: " + ", ".join(_PERFECT_FILE_FILENAME_MAP) +
                    ". Note: Perfect Files are reference deals chosen for completeness and not yet formally signed off by PSC.")
        txt = fetch_perfect_file(cat)
        return (f"[Perfect File — {cat}. Note: chosen for completeness, not yet formally signed off by PSC as the benchmark.]\n\n{txt}"
                if txt else f"Perfect File for {cat} could not be loaded from Dropbox.")
    return "kind must be 'needs_list' or 'perfect_file'."

def mcp_run_pre_uw(borrower, mode="client", property="", purpose="", loan_amount="", purchase_price="",
                   fico="", property_type="", occupancy="", notes=""):
    token = _mcp_token_or_raise()
    b = _mcp_resolve_borrower(token, borrower, mode)
    root = f"{_mcp_parent_root(mode)}/{b}"
    files, _ = _mcp_list_files_recursive(token, root)
    if property:
        p = property.strip().lower()
        files = [f for f in files if f["path"].lower().startswith(p + "/")
                 or f["path"].startswith("+ ")]   # that property + borrower-level folders
    files = [f for f in files if f["name"].lower().endswith(MCP_READABLE_EXTS) and f["size"] <= MCP_MAX_FILE_BYTES]
    if not files:
        return f"No readable documents found for {b}" + (f" / {property}" if property else "") + "."
    files = files[:30]
    docs = []
    for f in files:
        try:
            docs.append({"name": f["name"], "base64": base64.b64encode(_mcp_download(token, f["full_path"])).decode()})
        except Exception as e:
            print(f"  ~ MCP pre-uw skip {f['path']}: {e}")
    headers = {}
    if SITE_PASSWORD.strip():
        headers["X-Session-Token"] = _make_hmac(SITE_PASSWORD.strip())
    with app.test_client() as c:
        resp = c.post("/pre-uw", headers=headers, json={
            "borrower": b, "purpose": purpose, "price": purchase_price, "loan_amount": loan_amount,
            "down_pct": "", "fico": fico, "prop_type": property_type, "occupancy": occupancy,
            "notes": notes, "documents": docs, "income_calc_result": ""})
        raw = resp.get_data(as_text=True)
    if resp.status_code != 200:
        return f"Pre-UW failed (HTTP {resp.status_code}): {raw[:500]}"
    parts, err = [], ""
    for line in raw.splitlines():
        if line.startswith("data:"):
            try:
                d = json.loads(line[5:].strip())
            except Exception:
                continue
            if d.get("chunk"):
                parts.append(d["chunk"])
            if d.get("error"):
                err = d["error"]
    if err and not parts:
        return f"Pre-UW failed: {err}"
    used = "\n".join(f"- {f['path']}" for f in files)
    return f"[PSC Pre-UW Analysis — {b}" + (f" / {property}" if property else "") + f"]\nDocuments used ({len(files)}):\n{used}\n\n" + "".join(parts)

def _mcp_s(desc, **extra):
    return {"type": "string", "description": desc, **extra}

_MODE = _mcp_s("'client' (default) for client folders, 'lead' for + Financing Quotes prospects.", enum=["client", "lead"])
MCP_TOOLS = [
    {"name": "find_borrowers", "description": "Search PSC's Dropbox for borrower (client) or lead folder names. Partial, case-insensitive match.",
     "inputSchema": {"type": "object", "properties": {"search": _mcp_s("Part of the name, e.g. 'neufeld'. Blank lists all."), "mode": _MODE}}},
    {"name": "list_properties", "description": "List a borrower's property folders (and borrower-level folders like + Financials).",
     "inputSchema": {"type": "object", "properties": {"borrower": _mcp_s("Borrower folder name"), "mode": _MODE}, "required": ["borrower"]}},
    {"name": "list_borrower_files", "description": "List every file in a borrower's Dropbox folder (or one subfolder), with sizes and dates.",
     "inputSchema": {"type": "object", "properties": {"borrower": _mcp_s("Borrower folder name"), "mode": _MODE,
                    "subfolder": _mcp_s("Optional, e.g. '930 B St' or '+ Financials/Bank Statements'")}, "required": ["borrower"]}},
    {"name": "read_document", "description": "Read the text of a PDF, Excel, Word, CSV or text file in a borrower's folder. Scanned PDFs without a text layer can't be read.",
     "inputSchema": {"type": "object", "properties": {"borrower": _mcp_s("Borrower folder name"),
                    "file_path": _mcp_s("Path relative to the borrower folder, exactly as shown by list_borrower_files"), "mode": _MODE},
                    "required": ["borrower", "file_path"]}},
    {"name": "get_lender_reference", "description": "PSC's lender reference: fees, loss payee/mortgagee clause, contacts, requirements. Optionally filter to one lender.",
     "inputSchema": {"type": "object", "properties": {"lender": _mcp_s("Optional lender name, e.g. 'Axos'")}}},
    {"name": "get_psc_reference", "description": "PSC internal references: the borrower Needs List, or a Perfect File (benchmark document set) by property type.",
     "inputSchema": {"type": "object", "properties": {"kind": _mcp_s("Which reference", enum=["needs_list", "perfect_file"]),
                    "property_type": _mcp_s("For perfect_file: Multi-Family, Commercial, Owner-User, or Construction")}, "required": ["kind"]}},
    {"name": "run_pre_uw", "description": "Run PSC's full 12-section Pre-UW analysis on documents already in a borrower's Dropbox folder. Takes several minutes. If property is given, uses that property's folder plus + Financials and + Entity Docs.",
     "inputSchema": {"type": "object", "properties": {"borrower": _mcp_s("Borrower folder name"), "mode": _MODE,
                    "property": _mcp_s("Optional property folder name, e.g. '930 B St'"),
                    "purpose": _mcp_s("e.g. Purchase, Refinance, Cash-Out"), "loan_amount": _mcp_s("Requested loan amount"),
                    "purchase_price": _mcp_s("Purchase price or value"), "fico": _mcp_s("Credit score"),
                    "property_type": _mcp_s("e.g. Multi-Family, Mixed-Use, Retail"), "occupancy": _mcp_s("e.g. Investment, Owner-User"),
                    "notes": _mcp_s("Any other deal notes")}, "required": ["borrower"]}},
]
MCP_HANDLERS = {
    "find_borrowers": mcp_find_borrowers, "list_properties": mcp_list_properties,
    "list_borrower_files": mcp_list_borrower_files, "read_document": mcp_read_document,
    "get_lender_reference": mcp_get_lender_reference, "get_psc_reference": mcp_get_psc_reference,
    "run_pre_uw": mcp_run_pre_uw,
}

# ── Connector: Sizer Calculator + Stacked Files ───────────────
SIZER_FILE_KW = {
    "P&L / operating statement": ["p&l", "p & l", "p and l", "pnl", "p+l", "profit", "ytd", "t-12", "t12",
                                  "operating statement", "income statement", "income and expense", "income & expense"],
    "Rent roll": ["rent roll", "rentroll"],
    "Tax bill": ["tax bill", "property tax", "secured tax"],
    "Title profile": ["title profile", "property profile"],
    "Deal terms (quote/application/LOI/contract)": ["financing quote", "loan application", "loi", "letter of intent",
                                                     "purchase agreement", "sales contract", "term sheet"],
}
_SIZER_DRAFTS = {}          # draft_id -> {...}; in memory, cleared if Render restarts
_SIZER_DRAFT_TTL = 6 * 3600
STACKED_INBOX_PATH = f"{PSC_CLAUDE_AI_ROOT}/STACKED FILES INBOX"
STACKED_FILED_PATH = f"{STACKED_INBOX_PATH}/_Filed"

def _mcp_internal_headers():
    return {"X-Session-Token": _make_hmac(SITE_PASSWORD.strip())} if SITE_PASSWORD.strip() else {}

def _mcp_resolve_property(token, borrower_root, prop):
    name = _mcp_seg(prop, "property")
    names = [n for n in dbx_list_folder_names(token, borrower_root) if not n.startswith("+")]
    for n in names:
        if n.lower() == name.lower() or _normalize_address(n) == _normalize_address(name):
            return n
    raise ValueError(f"No property folder '{prop}'. Property folders: {', '.join(names) or '(none)'}")

def _mcp_sizer_kind(name):
    n = name.lower()
    for kind, kws in SIZER_FILE_KW.items():
        if any(k in n for k in kws):
            return kind
    return ""

def _mcp_money(v):
    try:
        return f"${float(str(v).replace(',', '').replace('$', '')):,.2f}"
    except Exception:
        return str(v) if v not in (None, "") else "—"

def _mcp_sizer_summary(draft_id, d, files_used, b, prop):
    L = [f"SIZER DRAFT {draft_id} — {b} / {prop}",
         "Review this with the user. Nothing has been saved yet. Call generate_sizer with this draft_id, "
         "passing any corrections the user gives.", "",
         "Documents read: " + "; ".join(files_used), "", "DEAL INFO"]
    for k, label in [("property_address", "Property address"), ("sponsor_name", "Sponsor"),
                     ("borrowing_entity", "Borrowing entity"), ("transaction_type", "Transaction type"),
                     ("purchase_price", "Purchase price"), ("loan_amount_requested", "Loan amount requested"),
                     ("existing_debt", "Existing debt"), ("prior_year_months_covered", "Prior-year months (col C)"),
                     ("current_year_months_covered", "Current-year months (col D)")]:
        L.append(f"- {label}: {d.get(k) if d.get(k) not in (None, '') else '(blank)'}")
    L += ["", "TAXES"]
    for k, label in [("tax_mill_rate", "Tax rate (decimal)"), ("tax_special_assessments", "Fixed charges / special assessments"),
                     ("tax_assessed_value", "Assessed value (refi D27 basis)")]:
        L.append(f"- {label}: {d.get(k) or '(blank)'} — source: {d.get(k + '_source') or 'n/a'}")
    L += ["", "RENT ROLL"]
    for u in d.get("rent_roll") or []:
        L.append(f"- {u.get('count', 0)} x {u.get('unit_type', '?')}/{u.get('baths', '?')} bath — avg {_mcp_money(u.get('avg_rent'))}"
                 f" — rents: {', '.join(str(r) for r in (u.get('unit_rents') or []))}")
    for v in d.get("vacant_units") or []:
        L.append(f"- VACANT {v.get('unit', '')}: {v.get('note', '')}")
    for f in d.get("flagged_units") or []:
        L.append(f"- FLAGGED {f.get('unit', '')} ({_mcp_money(f.get('stated_rent'))}): {f.get('note', '')}")
    for period, key in [("PRIOR YEAR (col C)", "prior_year_data"), ("CURRENT YEAR (col D)", "current_year_data")]:
        block = d.get(key) or {}
        rows = []
        for section in ("income", "expenses"):
            for cat, v in (block.get(section) or {}).items():
                if (v or {}).get("amount"):
                    src = "; ".join((v.get("source_lines") or [])[:6])
                    rows.append(f"- {section[:-1] if section == 'expenses' else 'income'} / {cat}: {_mcp_money(v['amount'])} — {src}")
        L += ["", period] + (rows or ["- (no data)"])
    for key, label in [("unmapped_lines", "UNMAPPED"), ("excluded_lines", "EXCLUDED (financing/non-operating)")]:
        if d.get(key):
            L += ["", label] + [f"- {x}" for x in d[key]]
    if d.get("capitalized_lines"):
        L += ["", "CAPITAL ITEMS (excluded from expenses)"] + \
             [f"- {c.get('line', '')} [{c.get('tag', '')}, {c.get('period', '')}]" for c in d["capitalized_lines"]]
    return "\n".join(L)

def mcp_prepare_sizer(borrower, property, mode="client", file_paths=None):
    token = _mcp_token_or_raise()
    b = _mcp_resolve_borrower(token, borrower, mode)
    broot = f"{_mcp_parent_root(mode)}/{b}"
    prop = _mcp_resolve_property(token, broot, property)
    files, _ = _mcp_list_files_recursive(token, f"{broot}/{prop}")
    files = [f for f in files if f["name"].lower().endswith((".pdf", ".xlsx", ".xlsm", ".xls", ".docx"))
             and f["size"] <= MCP_MAX_FILE_BYTES]
    if file_paths:
        wanted = [_mcp_rel_path(x).lower() for x in file_paths]
        chosen = [f for f in files if any(f["path"].lower() == w or f["path"].lower().endswith("/" + w)
                                          or f["name"].lower() == w for w in wanted)]
    else:
        chosen = [f for f in files if _mcp_sizer_kind(f["name"]) and not f["name"].lower().startswith("sizer")]
        chosen.sort(key=lambda f: list(SIZER_FILE_KW).index(_mcp_sizer_kind(f["name"])))
        chosen = chosen[:8]
    if not chosen:
        return (f"No P&L, rent roll, tax bill, title profile or deal-terms files found in {b}/{prop}. "
                "Use list_borrower_files and pass file_paths to choose the files.")
    kinds = {_mcp_sizer_kind(f["name"]) for f in chosen}
    payload = [{"filename": f["name"], "base64": base64.b64encode(_mcp_download(token, f["full_path"])).decode()}
               for f in chosen]
    with app.test_client() as c:
        resp = c.post("/sizer-categorize", headers=_mcp_internal_headers(), json={"files": payload})
        out = resp.get_json(silent=True) or {}
    if resp.status_code != 200 or not out.get("ok"):
        return f"Sizer categorization failed: {out.get('error') or resp.status_code}"
    d = out["result"]
    now = _time.time()
    for k in [k for k, v in _SIZER_DRAFTS.items() if now - v["ts"] > _SIZER_DRAFT_TTL]:
        _SIZER_DRAFTS.pop(k, None)
    draft_id = secrets.token_hex(4)
    _SIZER_DRAFTS[draft_id] = {"data": d, "borrower": b, "property": prop, "mode": (mode or "client").lower(), "ts": now}
    missing = [k for k in ("P&L / operating statement", "Rent roll") if k not in kinds and not file_paths]
    warn = ("\n\nNOTE: no " + " or ".join(missing) + " file was found by name — results may be incomplete.") if missing else ""
    return _mcp_sizer_summary(draft_id, d, [f["path"] for f in chosen], b, prop) + warn

def mcp_generate_sizer(draft_id, property_address=None, sponsor_name=None, borrowing_entity=None,
                       transaction_type=None, purchase_price=None, loan_amount_requested=None, existing_debt=None,
                       prior_year_months_covered=None, current_year_months_covered=None, mf_sqft=None,
                       tax_mill_rate=None, tax_special_assessments=None, tax_assessed_value=None):
    draft = _SIZER_DRAFTS.get((draft_id or "").strip())
    if not draft:
        return "That Sizer draft has expired or the server restarted. Run prepare_sizer again."
    data = dict(draft["data"])
    overrides = {"property_address": property_address, "sponsor_name": sponsor_name, "borrowing_entity": borrowing_entity,
                 "transaction_type": transaction_type, "purchase_price": purchase_price,
                 "loan_amount_requested": loan_amount_requested, "existing_debt": existing_debt,
                 "prior_year_months_covered": prior_year_months_covered,
                 "current_year_months_covered": current_year_months_covered, "mf_sqft": mf_sqft,
                 "tax_mill_rate": tax_mill_rate, "tax_special_assessments": tax_special_assessments,
                 "tax_assessed_value": tax_assessed_value}
    changed = []
    for k, v in overrides.items():
        if v not in (None, ""):
            data[k] = v
            changed.append(k)
    for k in ("prior_year_months_covered", "current_year_months_covered"):
        try:
            data[k] = float(data.get(k) or 12)
        except (TypeError, ValueError):
            data[k] = 12.0
    # Guard against the 100x tax-rate mistake: a real rate is never over ~10%,
    # so anything >= 0.5 was given as a percent (e.g. 1.1295) — convert it.
    try:
        rate = float(str(data.get("tax_mill_rate") or "").replace("%", ""))
        if rate >= 0.5:
            rate = rate / 100
        data["tax_mill_rate"] = rate if rate else ""
    except ValueError:
        pass
    if not data.get("property_address"):
        data["property_address"] = draft["property"]
    with app.test_client() as c:
        resp = c.post("/sizer-generate", headers=_mcp_internal_headers(), json={"data": data, "account": "team"})
        out = resp.get_json(silent=True) or {}
    if resp.status_code != 200 or not out.get("ok"):
        return f"Sizer generation failed: {out.get('error') or resp.status_code}"
    token = _mcp_token_or_raise()
    broot = f"{_mcp_parent_root(draft['mode'])}/{draft['borrower']}"
    folder = f"{broot}/{draft['property']}" if draft["mode"] == "lead" else f"{broot}/{draft['property']}/Property Info"
    dbx_ensure_folder_path(token, folder)
    saved = dbx_upload(token, f"{folder}/{out['filename']}", base64.b64decode(out["base64"]))
    return (f"Sizer saved to Dropbox: {saved}\n"
            + (f"Corrections applied: {', '.join(changed)}\n" if changed else "")
            + f"Tax rate used: {data.get('tax_mill_rate') or '(blank)'}; months covered: prior {data['prior_year_months_covered']:g}, "
              f"current {data['current_year_months_covered']:g}.\n"
            + "NOI, value, DCR, LTV and max loan are calculated by the Sizer's own formulas — open the file to see them. "
              "Insurance, R&M, management, G&A and reserves in column G still need underwriter review.")

def mcp_list_inbox():
    token = _mcp_token_or_raise()
    dbx_ensure_folder_path(token, STACKED_INBOX_PATH)
    r = requests.post("https://api.dropboxapi.com/2/files/list_folder", headers=dbx_headers(token),
                      json={"path": STACKED_INBOX_PATH, "recursive": False, "limit": 500}, timeout=30)
    if r.status_code != 200:
        raise RuntimeError(f"Could not read the inbox (HTTP {r.status_code}).")
    files = sorted([e["name"] for e in r.json().get("entries", []) if e.get(".tag") == "file"], key=str.lower)
    where = "Dropbox: Pacific Shore Capital/CLAUDE AI/STACKED FILES INBOX"
    if not files:
        return f"The inbox is empty. Drop files into {where}, then ask to file them for a borrower."
    return f"{len(files)} file(s) waiting in {where}:\n" + "\n".join(f"- {n}" for n in files)

def mcp_file_inbox_documents(borrower, mode="client", property="", file_names=None, new_borrower=False):
    token = _mcp_token_or_raise()
    mode = (mode or "client").lower()
    if new_borrower:
        b = _mcp_seg(borrower, "borrower")
    else:
        b = _mcp_resolve_borrower(token, borrower, mode)
    prop = ""
    if property:
        try:
            prop = _mcp_resolve_property(token, f"{_mcp_parent_root(mode)}/{b}", property)
        except ValueError:
            prop = _mcp_seg(property, "property")   # new property folder is fine — label-and-save creates it
    r = requests.post("https://api.dropboxapi.com/2/files/list_folder", headers=dbx_headers(token),
                      json={"path": STACKED_INBOX_PATH, "recursive": False, "limit": 500}, timeout=30)
    if r.status_code != 200:
        raise RuntimeError("Could not read the inbox — run list_inbox first.")
    entries = [e for e in r.json().get("entries", []) if e.get(".tag") == "file"]
    if file_names:
        wanted = {n.strip().lower() for n in file_names}
        entries = [e for e in entries if e["name"].lower() in wanted]
    if not entries:
        return "No matching files in the inbox."
    lines, ok_count = [], 0
    for e in entries[:25]:
        name = e["name"]
        if os.path.splitext(name)[1].lower() not in ALLOWED_UPLOAD_EXTS:
            lines.append(f"✗ {name}: file type not supported (PDF, Excel, Word only) — left in inbox")
            continue
        try:
            data = _mcp_download(token, e["path_display"])
            with app.test_client() as c:
                resp = c.post("/label-and-save", headers=_mcp_internal_headers(), json={
                    "borrower": b, "account": "team", "mode": mode, "property_address": prop,
                    "filename": name, "base64": base64.b64encode(data).decode()})
                out = resp.get_json(silent=True) or {}
            if resp.status_code != 200 or not out.get("ok"):
                lines.append(f"✗ {name}: {out.get('error') or resp.status_code} — left in inbox")
                continue
            requests.post("https://api.dropboxapi.com/2/files/move_v2", headers=dbx_headers(token),
                          json={"from_path": e["path_display"], "to_path": f"{STACKED_FILED_PATH}/{name}",
                                "autorename": True}, timeout=30)
            warn = "  ⚠ AI naming failed — kept original name" if out.get("ai_label_failed") else ""
            lines.append(f"✓ {name} → {out.get('file_name')}  [{out.get('subfolder') or out.get('category') or 'saved'}]{warn}")
            ok_count += 1
        except Exception as ex:
            lines.append(f"✗ {name}: {ex} — left in inbox")
    more = f"\n({len(entries) - 25} more left in the inbox — run again to file them.)" if len(entries) > 25 else ""
    return (f"Filed {ok_count} of {min(len(entries), 25)} file(s) for {b}" + (f" / {prop}" if prop else "") + ":\n"
            + "\n".join(lines) + more + "\nOriginals were moved to STACKED FILES INBOX/_Filed as a backup.")

_PROP = _mcp_s("Property folder name, e.g. '930 B St'")
MCP_TOOLS.extend([
    {"name": "prepare_sizer", "description": "Step 1 of the Sizer Calculator: reads the property's P&L, rent roll, tax bill, title profile and deal terms from Dropbox and returns a categorization DRAFT for the user to review. Nothing is saved. Always show the user the draft and ask for corrections before generate_sizer.",
     "inputSchema": {"type": "object", "properties": {"borrower": _mcp_s("Borrower folder name"), "property": _PROP, "mode": _MODE,
                    "file_paths": {"type": "array", "items": {"type": "string"},
                                   "description": "Optional: exact files to use (paths from list_borrower_files). Default picks them automatically."}},
                    "required": ["borrower", "property"]}},
    {"name": "generate_sizer", "description": "Step 2 of the Sizer Calculator: fills PSC's real Sizer template from a reviewed draft (with any corrections) and saves it to the property's Property Info folder in Dropbox. Only call after the user has reviewed prepare_sizer's draft.",
     "inputSchema": {"type": "object", "properties": {
         "draft_id": _mcp_s("draft_id returned by prepare_sizer"),
         "property_address": _mcp_s("Correction, if any"), "sponsor_name": _mcp_s("Correction, if any"),
         "borrowing_entity": _mcp_s("Correction, if any"),
         "transaction_type": _mcp_s("Purchase or Refinance", enum=["Purchase", "Refinance"]),
         "purchase_price": _mcp_s("Correction, if any"), "loan_amount_requested": _mcp_s("Correction, if any"),
         "existing_debt": _mcp_s("Correction, if any"),
         "prior_year_months_covered": {"type": "number", "description": "Months in the prior-year P&L (usually 12)"},
         "current_year_months_covered": {"type": "number", "description": "Months in the current-year/YTD P&L, decimals allowed (e.g. 8.5)"},
         "mf_sqft": _mcp_s("Multifamily square footage, if known"),
         "tax_mill_rate": _mcp_s("Tax rate as a decimal, e.g. 0.011295 for 1.1295%"),
         "tax_special_assessments": _mcp_s("Fixed charges / special assessments total, e.g. 49.22"),
         "tax_assessed_value": _mcp_s("Assessed value (Land + Improvements) for refinances")},
         "required": ["draft_id"]}},
    {"name": "list_inbox", "description": "Stacked Files: list files waiting in PSC's Dropbox STACKED FILES INBOX folder (CLAUDE AI/STACKED FILES INBOX).",
     "inputSchema": {"type": "object", "properties": {}}},
    {"name": "file_inbox_documents", "description": "Stacked Files: AI-names each inbox file per PSC's naming convention and files it into the borrower's correct Dropbox folder (same as the Workbench's Stacked Files). Originals move to the inbox's _Filed folder.",
     "inputSchema": {"type": "object", "properties": {
         "borrower": _mcp_s("Borrower (or lead) folder name"), "mode": _MODE,
         "property": _mcp_s("Optional property folder the files belong to"),
         "file_names": {"type": "array", "items": {"type": "string"}, "description": "Optional: only these inbox files. Default: all."},
         "new_borrower": {"type": "boolean", "description": "true only if this borrower has no Dropbox folder yet and one should be created"}},
         "required": ["borrower"]}},
])
MCP_HANDLERS.update({"prepare_sizer": mcp_prepare_sizer, "generate_sizer": mcp_generate_sizer,
                     "list_inbox": mcp_list_inbox, "file_inbox_documents": mcp_file_inbox_documents})
MCP_INSTRUCTIONS += (" Sizer Calculator: prepare_sizer → show the draft to the user and get corrections → generate_sizer. "
                     "Stacked Files: the user drops files in CLAUDE AI/STACKED FILES INBOX, then list_inbox → file_inbox_documents.")


def _mcp_handle(msg):
    if not isinstance(msg, dict):
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "Invalid request"}}
    method, mid = msg.get("method"), msg.get("id")
    if method is None or mid is None:     # notification or client response — no reply
        return None
    def ok(result): return {"jsonrpc": "2.0", "id": mid, "result": result}
    if method == "initialize":
        asked = (msg.get("params") or {}).get("protocolVersion", "")
        return ok({"protocolVersion": asked if asked in MCP_PROTOCOL_VERSIONS else MCP_PROTOCOL_VERSIONS[0],
                   "capabilities": {"tools": {"listChanged": False}},
                   "serverInfo": {"name": "psc-workbench", "version": "1.0"},
                   "instructions": MCP_INSTRUCTIONS})
    if method == "ping":
        return ok({})
    if method == "tools/list":
        return ok({"tools": MCP_TOOLS})
    if method == "tools/call":
        params = msg.get("params") or {}
        fn = MCP_HANDLERS.get(params.get("name"))
        if not fn:
            return {"jsonrpc": "2.0", "id": mid, "error": {"code": -32602, "message": f"Unknown tool: {params.get('name')}"}}
        try:
            text = fn(**(params.get("arguments") or {}))
            print(f"  OK MCP {params.get('name')}")
            return ok({"content": [{"type": "text", "text": text}], "isError": False})
        except TypeError as e:
            return ok({"content": [{"type": "text", "text": f"Bad arguments: {e}"}], "isError": True})
        except Exception as e:
            print(f"  ~ MCP {params.get('name')} failed: {e}")
            return ok({"content": [{"type": "text", "text": f"Error: {e}"}], "isError": True})
    return {"jsonrpc": "2.0", "id": mid, "error": {"code": -32601, "message": f"Method not found: {method}"}}

@app.route("/mcp/<path:token>", methods=["GET", "POST", "DELETE", "OPTIONS"])
def mcp_endpoint(token):
    if not MCP_TOKEN or not secrets.compare_digest(token.encode(), MCP_TOKEN.encode()):
        return "Not found", 404
    if request.method != "POST":
        return Response("", status=405, headers={"Allow": "POST"})
    body = request.get_json(silent=True)
    if body is None:
        return jsonify({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "Parse error"}}), 400
    if isinstance(body, list):
        replies = [r for r in (_mcp_handle(m) for m in body) if r is not None]
        return (jsonify(replies), 200) if replies else ("", 202)
    reply = _mcp_handle(body)
    return (jsonify(reply), 200) if reply is not None else ("", 202)


if __name__ == "__main__":
    print("\n  PSC Workbench Server")
    print("  --------------------")
    print(f"  Anthropic API  : {'OK' if ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith('YOUR_') else '!! not set'}")
    print(f"  Dropbox Team   : {'OK' if dropbox_token('team') else '!! not set'}")
    print(f"  Model (main)   : {ANTHROPIC_MODEL}")
    print(f"  Model (income) : {ANTHROPIC_MODEL_INCOME}")
    print(f"  Lender Ref     : {PSC_LENDER_REF_PATH}")
    print(f"\n  Server: http://localhost:{PORT}")
    print("  Leave this window open. Ctrl+C to stop.\n")
    port = int(os.environ.get("PORT", PORT))
    app.run(host="0.0.0.0", port=port, debug=False)