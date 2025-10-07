import os
import re
import json
import mimetypes
import sqlite3
import shutil
import requests
import logging
import time
from datetime import datetime, timedelta
from flask import (
    Flask, render_template, request, redirect, url_for, session,
    send_file, abort, flash, jsonify
)
from werkzeug.utils import secure_filename
from dateutil import parser
from docx import Document
from dotenv import load_dotenv

load_dotenv()  # Load .env FIRST

# -------------------------------------------------------------------
# App + logging
# -------------------------------------------------------------------
app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY")
if not app.secret_key:
    raise ValueError("FLASK_SECRET_KEY must be set in environment")
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

# -------------------------------------------------------------------
# Paths / Storage
# -------------------------------------------------------------------
DB_FILE = "opportunities.db"
BASE_UPLOAD = os.environ.get("BIDSENSE_UPLOAD_DIR", os.path.join(os.getcwd(), "uploads"))
BASE_UPLOAD = os.path.abspath(BASE_UPLOAD)
os.makedirs(BASE_UPLOAD, exist_ok=True)
app.config["UPLOAD_FOLDER"] = BASE_UPLOAD
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024
ALLOWED_EXTENSIONS = {"pdf", "doc", "docx", "xls", "xlsx", "csv", "txt", "png", "jpg", "jpeg", "gif"}
TRAINING_FILE = "../rfp_training.jsonl"
NAICS_FILE = "../config/naics.json"
# -------------------------------------------------------------------
# Optional deps
# -------------------------------------------------------------------
try:
    import PyPDF2
except ImportError:
    PyPDF2 = None
try:
    from pdfminer.high_level import extract_text as pdfminer_extract_text
except Exception:
    try:
        from pdfminer_high_level import extract_text as pdfminer_extract_text
    except Exception:
        pdfminer_extract_text = None
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
except ImportError:
    Workbook = Font = Alignment = None
# -------------------------------------------------------------------
# Jinja helpers
# -------------------------------------------------------------------
def from_json(value):
    if isinstance(value, dict):
        return value
    if not value:
        return {}
    try:
        return json.loads(value)
    except Exception:
        return {}
app.jinja_env.filters["from_json"] = from_json
# -------------------------------------------------------------------
# Config / NAICS
# -------------------------------------------------------------------
def load_naics():
    if os.path.exists(NAICS_FILE):
        with open(NAICS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    logger.warning(f"{NAICS_FILE} not found, using empty config")
    return {"company": {}, "evaluations": {}}
NAICS_CONFIG = load_naics()
# -------------------------------------------------------------------
# Helpers
# -------------------------------------------------------------------
def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS
def fetch_with_retry(source, max_retries=5, backoff_factor=1, days_back=30, limit=50, posted_from=None, posted_to=None):
    retries = 0
    while retries < max_retries:
        try:
            results = source.fetch(days_back, limit, posted_from, posted_to)
            return results
        except requests.exceptions.HTTPError as e:
            response = getattr(e.response, "status_code", None)
            if response == 429:
                print("⚠️ SAM.gov rate limited (429). Try again later.")
                raise Exception("SAM.gov failed due to rate limits")
            elif retries == max_retries - 1:
                raise Exception(f"{source.name} failed after {max_retries} retries: {str(e)}")
            wait_time = backoff_factor * (2 ** retries)
            print(f"⚠️ {source.name} error ({response if response else 'Unknown'}). Retrying in {wait_time}s...")
            time.sleep(wait_time)
            retries += 1
        except Exception as e:
            if retries == max_retries - 1:
                raise Exception(f"{source.name} failed after {max_retries} retries: {str(e)}")
            wait_time = backoff_factor * (2 ** retries)
            print(f"⚠️ {source.name} error. Retrying in {wait_time}s...")
            time.sleep(wait_time)
            retries += 1
    raise Exception(f"{source.name} failed after {max_retries} retries")
def get_db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn
def to_float(val, default=None):
    if val in (None, "", "None"):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    try:
        cleaned = re.sub(r"[^\d.\-]", "", str(val))
        return float(cleaned) if cleaned not in ("", ".", "-") else default
    except Exception:
        return default
def to_int(val, default=None):
    f = to_float(val, None)
    if f is None:
        return default
    try:
        return int(round(f))
    except Exception:
        return default
def json_str(obj):
    """Ensure the value is serialized JSON (templates expect a string)."""
    if obj is None:
        return "{}"
    if isinstance(obj, str):
        return obj
    try:
        return json.dumps(obj, ensure_ascii=False)
    except Exception:
        return "{}"
def ensure_opp_dir(opp_id: int) -> str:
    if not isinstance(opp_id, int) or opp_id <= 0:
        raise ValueError("Invalid opportunity ID")
    base = os.path.abspath(BASE_UPLOAD)
    folder = os.path.abspath(os.path.join(base, f"opp_{opp_id}"))
    # Safe path check
    if os.path.commonpath([folder, base]) != base:
        raise ValueError("Invalid path detected")
    os.makedirs(folder, exist_ok=True)
    return folder
def get_opp_dir(opp_id: int) -> str:
    base = os.path.abspath(BASE_UPLOAD)
    folder = os.path.abspath(os.path.join(base, f"opp_{opp_id}"))
    if os.path.commonpath([folder, base]) != base:
        raise ValueError("Invalid path detected")
    return folder
def delete_opp_dir(opp_id: int) -> bool:
    try:
        p = get_opp_dir(opp_id)
    except ValueError:
        return False
    if os.path.isdir(p):
        shutil.rmtree(p, ignore_errors=True)
    return True
def _parse_json(s, default=None):
    if isinstance(s, dict):
        return s
    if not s:
        return default if default is not None else {}
    try:
        return json.loads(s)
    except Exception:
        return default if default is not None else {}
def normalize_date(date_str):
    if not date_str:
        return ""
    try:
        return parser.parse(date_str).strftime("%Y-%m-%d")
    except Exception:
        logger.warning(f"Failed to parse date: {date_str}")
        return date_str
# -------------------------------------------------------------------
# DB init + seed
# -------------------------------------------------------------------
def init_db():
    with sqlite3.connect(DB_FILE) as conn:
        cur = conn.cursor()
        print(f"Creating database tables in {DB_FILE}...")
        cur.execute("""
            CREATE TABLE IF NOT EXISTS opportunities (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT,
                agency TEXT,
                source TEXT,
                solicitation_id TEXT,
                issue_date TEXT,
                due_date TEXT,
                category TEXT,
                url TEXT,
                budget REAL,
                budget_published REAL,
                my_costs REAL,
                capital_outlay REAL,
                summary TEXT,
                scope_of_work TEXT,
                requirements TEXT,
                poc TEXT,
                location TEXT,
                terms TEXT,
                critical_reqs TEXT,
                raw_text TEXT,
                ai_score INTEGER,
                human_score INTEGER,
                reasons TEXT,
                status TEXT,
                equipment_cost REAL,
                labor_cost REAL,
                admin_cost REAL,
                total_cost REAL,
                suggested_bid REAL,
                profit_margin REAL,
                contacts TEXT,
                submission_method TEXT,
                qna_deadline TEXT,
                prebid TEXT,
                prebid_required TEXT,
                set_aside TEXT,
                bonding TEXT,
                insurance TEXT,
                scope_summary TEXT,
                tech_requirements TEXT,
                external_id TEXT,
                system_type TEXT,
                coverage_goal TEXT,
                vendor TEXT,
                distributor TEXT,
                area_sqft REAL,
                rf_notes TEXT,
                extra_json TEXT,
                status_reason TEXT,
                status_notes TEXT,
                updated_at TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS scores (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                opp_id INTEGER,
                ai_score INTEGER,
                human_score INTEGER,
                reasons TEXT,
                score INTEGER
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS corrections (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                opp_id INTEGER,
                field TEXT,
                parsed_value TEXT,
                corrected_value TEXT,
                timestamp DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS attachments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                opp_id INTEGER,
                stored_path TEXT,
                original_name TEXT,
                mime TEXT,
                size INTEGER,
                source_url TEXT,
                note TEXT,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                actor TEXT,
                action TEXT,
                details TEXT,
                outcome TEXT,
                timestamp DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        """)
        conn.commit()
        print("Database tables created successfully.")
def seed_training():
    if not os.path.exists(TRAINING_FILE):
        logger.warning(f"{TRAINING_FILE} not found, skipping seeding")
        return
    with get_db() as conn:
        cur = conn.cursor()
        with open(TRAINING_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    item = json.loads(line)
                except json.JSONDecodeError:
                    logger.warning(f"Invalid JSON in {TRAINING_FILE}: {line}")
                    continue
                ext_id = item.get("id")
                if not ext_id:
                    continue
                cur.execute("SELECT 1 FROM opportunities WHERE external_id=?", (ext_id,))
                if cur.fetchone():
                    continue
                tech = item.get("tech_requirements")
                tech_str = ", ".join(tech) if isinstance(tech, list) else (tech or "")
                cur.execute("""
                    INSERT INTO opportunities
                    (title, agency, source, issue_date, due_date, url, category, budget, status,
                     contacts, submission_method, qna_deadline, prebid, prebid_required,
                     set_aside, bonding, insurance, scope_summary, tech_requirements, external_id,
                     system_type, coverage_goal, vendor, distributor, area_sqft, rf_notes, extra_json)
                    VALUES (?, ?, 'Training Dataset', ?, ?, '', ?, ?, 'Open',
                            ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                            ?, ?, ?, ?, ?, ?, ?)
                """, (
                    item.get("title", ""),
                    item.get("agency", ""),
                    normalize_date(item.get("issue_date", "")),
                    normalize_date(item.get("due_date", "")),
                    item.get("category", ""),
                    to_float(item.get("budget"), None),
                    item.get("contacts", ""),
                    item.get("submission_method", ""),
                    normalize_date(item.get("qna_deadline", "")),
                    item.get("prebid", ""),
                    item.get("prebid_required", ""),
                    item.get("set_aside", ""),
                    item.get("bonding", ""),
                    item.get("insurance", ""),
                    item.get("scope_summary", ""),
                    tech_str,
                    ext_id,
                    None, None, None, None, None, None, "{}"
                ))
                opp_id = cur.lastrowid
                ae = auto_evaluate(item)
                score_val = ae[0] if isinstance(ae, tuple) else int(ae)
                cur.execute("INSERT INTO scores (opp_id, score, ai_score, reasons) VALUES (?, ?, ?, ?)",
                            (opp_id, int(score_val), int(score_val), ""))
        conn.commit()
# -------------------------------------------------------------------
# Doc helpers
# -------------------------------------------------------------------
def generate_vol2_doc(opp):
    doc = Document()
    doc.add_heading(f"Technical Proposal\n{opp['title']}", 0)
    doc.add_paragraph(f"Agency: {opp['agency']}")
    doc.add_paragraph(f"Due Date: {opp['due_date']}")
    doc.add_paragraph(f"Solicitation: {opp.get('external_id', 'N/A')}")
    doc.add_page_break()
    doc.add_heading("Company Profile", level=1)
    company = NAICS_CONFIG.get("company", {})
    doc.add_paragraph(company.get("name", "Manley Solutions, Inc."))
    doc.add_paragraph(f"CAGE Code: {company.get('cage', '4XRL9')}")
    doc.add_paragraph(f"DUNS: {company.get('duns', '79-108-1735')}")
    doc.add_paragraph(f"EIN: {company.get('ein', '20-8307879')}")
    doc.add_paragraph(f"GSA Schedule: {company.get('gsa_schedule', 'GS-35F-0386Y')}")
    doc.add_paragraph(f"Address: {company.get('address', 'Ponte Vedra Beach, FL')}")
    doc.add_page_break()
    doc.add_heading("Technical Solution", level=1)
    cat = (opp.get("category") or "").lower()
    if "pots" in cat:
        doc.add_paragraph("Manley Solutions proposes a POTS replacement solution leveraging the RTL platform with CSA edge devices, providing resilient analog-to-VoIP transition with E911 compliance.")
    elif "das" in cat:
        doc.add_paragraph("Manley Solutions proposes a Distributed Antenna System (DAS) deployment using Nextivity SHIELD SOLO public safety boosters and dome antennas to ensure NFPA/IFC code-compliant coverage.")
    elif "voip" in cat:
        doc.add_paragraph("Manley Solutions proposes a secure VoIP telephony migration leveraging Telnyx SIP trunks, CSA edge devices, and cloud PBX integration with Microsoft Teams Voice.")
    else:
        doc.add_paragraph("Manley Solutions proposes an Out-of-Band (OOB) replacement solution leveraging Inseego FX3110 modems with secure cellular connectivity. This solution provides redundant out-of-band management, meeting NDAA/TAA compliance, leveraging AWS GovCloud integration, and supporting FedRAMP security requirements.")
    doc.add_page_break()
    doc.add_heading("Certifications & Compliance", level=1)
    doc.add_paragraph("• NDAA/TAA Compliant")
    doc.add_paragraph("• FCC Part 90 Compliant (for DAS)")
    doc.add_paragraph("• FedRAMP / GovCloud Ready")
    doc.add_paragraph("• Insurance & bonding available as required")
    return doc
# -------------------------------------------------------------------
# Parsing
# -------------------------------------------------------------------
def _extract_text(filepath):
    text = ""
    try:
        if filepath.lower().endswith(".docx"):
            d = docx.Document(filepath)
            text = "\n".join(p.text for p in d.paragraphs)
        elif filepath.lower().endswith(".pdf"):
            if PyPDF2:
                try:
                    with open(filepath, "rb") as f:
                        reader = PyPDF2.PdfReader(f)
                        pages = []
                        for pg in reader.pages:
                            try:
                                pages.append(pg.extract_text() or "")
                            except Exception:
                                pages.append("")
                        text = "\n".join(pages)
                except Exception as e:
                    logger.error(f"PyPDF2 failed: {e}")
                    if pdfminer_extract_text:
                        try:
                            text = pdfminer_extract_text(filepath)
                        except Exception as e2:
                            logger.error(f"pdfminer failed: {e2}")
                    else:
                        logger.error("pdfminer not available")
            else:
                logger.error("PyPDF2 not available")
        else:
            with open(filepath, "rb") as f:
                text = f.read().decode(errors="ignore")
    except Exception as e:
        logger.error(f"Extraction error: {e}")
    text = (text or "").replace("\xa0", " ").replace("\r", "")
    text = re.sub(r"[ \t]+", " ", text)
    return text
def _find(patterns, text, flags=re.I):
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            try:
                return (m.group(m.lastindex) or m.group(0)).strip()
            except Exception:
                return m.group(0).strip()
    return ""
def _money(text):
    m = re.search(r"\$\s*([\d,]+(?:\.\d{2})?)", text)
    if m:
        try:
            return float(m.group(1).replace(",", ""))
        except Exception:
            return None
    return None
def _category(text):
    t = (text or "").lower()
    if re.search(r"\b(das|distributed antenna|neutral[- ]host|bda|public safety)\b", t):
        return "DAS / In-Building Cellular"
    if re.search(r"\b(pots[- ]?in[- ]a[- ]box|pots replacement|analog line|fxs|ata)\b", t):
        return "POTS Replacement / Analog Modernization"
    if re.search(r"\b(voip|pbx|sip|teams voice|telephony)\b", t):
        return "VoIP / Telephony"
    if re.search(r"\b(cctv|video surveillance|camera|alpr)\b", t):
        return "CCTV / Camera / ALPR"
    return "Uploaded RFP"
def parse_rfp(filepath):
    text = _extract_text(filepath)
    if not text:
        return {
            "title": os.path.basename(filepath),
            "agency": "Unknown Agency",
            "source": "Manual Upload",
            "issue_date": "", "due_date": "", "url": "",
            "category": "Uploaded RFP", "budget": None, "contacts": "",
            "submission_method": "Not Specified", "qna_deadline": "",
            "prebid": "", "prebid_required": "N/A", "set_aside": "None",
            "bonding": "Not Mentioned", "insurance": "Not Mentioned",
            "scope_summary": "Not parsed", "tech_requirements": "Not parsed",
            "external_id": None
        }
    lower = text.lower()
    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
    external_id = _find([
        r"(RFP[- ]?\d[\w\-./#]*)", r"(RFQ[- ]?\d[\w\-./#]*)", r"(RFB[- ]?\d[\w\-./#]*)",
        r"(ITB[- ]?\d[\w\-./#]*)", r"(BPA[- ]?\d[\w\-./#]*)",
        r"(CC[#\- ]\d{2,}[- ]\d+)", r"(\d{5}25R\d+)", r"(W\d{4,}[A-Z0-9]+)"
    ], text)
    title = _find([r"(RFP|RFB|RFQ|ITB).{0,12}[:\- ]?\s*(.{6,140})"], text, re.I) or (lines[0][:120] if lines else "Uploaded RFP")
    agency = _find([
        r"(City of [A-Z][A-Za-z .'-]+)", r"(County of [A-Z][A-Za-z .'-]+)",
        r"(Borough of [A-Z][A-Za-z .'-]+)", r"(University of [A-Z][A-Za-z .'-]+)",
        r"([A-Z][A-Za-z .'-]+ University)", r"(School District of [A-Z][A-Za-z .'-]+)",
        r"(Department of [A-Z][A-Za-z .'-]+)", r"([A-Z][A-Za-z .'-]+ Authority)",
        r"(U\.?S\.? [A-Z][A-Za-z .'-]+)"
    ], text) or "Unknown Agency"
    date_pat = r"(\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|[A-Za-z]{3,9}\s+\d{1,2},\s+\d{4}|\d{4}-\d{2}-\d{2})\b)"
    issue_date = normalize_date(_find([r"Issue(?:d)? Date[: ]+" + date_pat, r"Release Date[: ]+" + date_pat], text))
    due_date = normalize_date(_find([r"(Due Date|Closing Date|Proposals Due|Bid Due)[: ]+" + date_pat], text))
    qna_deadline = normalize_date(_find([r"(Q&A Deadline|Questions Due|Inquiry Deadline)[: ]+" + date_pat], text))
    submission_method = "Not Specified"
    for portal in ["BidNet", "PlanetBids", "DemandStar", "Public Purchase", "SAM.gov", "email", "portal", "sealed bid", "hand delivery", "electronic"]:
        if portal.lower() in lower:
            submission_method = portal.capitalize()
            break
    prebid = _find([r"(Pre[- ]?(bid|proposal)[^.\n]{0,120})"], text)
    prebid_required = "Mandatory" if ("mandatory" in lower and prebid) else ("Optional" if prebid else "N/A")
    set_aside = _find([r"(8[ -]?a|WOSB|SDVOSB|MBE|WBE|DBE|Section 3|Small Business Set[- ]Aside)"], text) or "None"
    bonding = "Required" if re.search(r"(bid bond|performance bond|payment bond)", lower) else "Not Mentioned"
    insurance = "Required" if "insurance" in lower else "Not Mentioned"
    budget = _money(text)
    emails = re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)
    phones = re.findall(r"\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}", text)
    contacts = " | ".join(dict.fromkeys(emails + phones)) if (emails or phones) else ""
    scope = _find([r"(Scope of Work|Project Description|Summary)[:\n]\s*(.{80,600})"], text, re.I | re.S) or "Not parsed"
    tech_bits = []
    if "das" in lower or "distributed antenna" in lower or "neutral host" in lower or "bda" in lower:
        tech_bits.append("DAS / Neutral Host")
    if "pots" in lower or "analog" in lower or "fxs" in lower or "ata" in lower:
        tech_bits.append("POTS / Analog")
    if "voip" in lower or "pbx" in lower or "sip" in lower or "teams" in lower or "telephony" in lower:
        tech_bits.append("VoIP / Telephony")
    tech_requirements = ", ".join(dict.fromkeys(tech_bits)) if tech_bits else "Not parsed"
    category = _category(text)
    return {
        "title": title, "agency": agency, "source": "Manual Upload",
        "issue_date": issue_date, "due_date": due_date, "url": "",
        "category": category, "budget": budget, "contacts": contacts,
        "submission_method": submission_method, "qna_deadline": qna_deadline,
        "prebid": prebid, "prebid_required": prebid_required,
        "set_aside": set_aside, "bonding": bonding, "insurance": insurance,
        "scope_summary": scope, "tech_requirements": tech_requirements,
        "external_id": external_id
    }
# -------------------------------------------------------------------
# NAICS / evaluation config
# -------------------------------------------------------------------
def load_naics():
    if os.path.exists(NAICS_FILE):
        with open(NAICS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    logger.warning(f"{NAICS_FILE} not found, using empty config")
    return {"company": {}, "evaluations": {}}
NAICS_CONFIG = load_naics()
# -------------------------------------------------------------------
# Helpers
# -------------------------------------------------------------------
def auto_evaluate(opp, evals=None):
    """Return (score, reasons). Handles str/num safely."""
    evals = evals or NAICS_CONFIG.get("evaluations", {})
    company = NAICS_CONFIG.get("company", {})
    score = 75
    reasons = []
    budget = to_float(opp.get("budget"), None)
    min_budget = to_float(evals.get("min_budget"), 0.0) or 0.0
    if budget is not None:
        if budget < min_budget:
            score -= 20
            reasons.append(f"Budget {budget:g} < min {min_budget:g}")
        else:
            reasons.append(f"Budget {budget:g} >= min {min_budget:g}")
    due_str = opp.get("due_date")
    try:
        due_dt = parser.parse(due_str) if due_str else None
    except Exception:
        due_dt = None
    if due_dt:
        days_to_due = (due_dt - datetime.now()).days
        max_days = to_int(evals.get("max_days_to_due", 30), 30)
        if days_to_due < 0 or days_to_due > max_days:
            score -= 15
            reasons.append(f"Due date out of window ({days_to_due} days)")
    if opp.get("set_aside") and evals.get("required_set_asides"):
        if opp.get("set_aside") not in evals.get("required_set_asides", []):
            score -= 10
            reasons.append("Set-aside not a match")
    if opp.get("bonding") == "Required":
        blim = to_float(company.get("bonding_limit"), None)
        if blim is not None and (budget or 0) > blim:
            score -= 15
            reasons.append("Budget exceeds bonding limit")
    if opp.get("insurance") == "Required":
        ilim = to_float(company.get("insurance_limit", None))
        if ilim is not None and (budget or 0) > ilim:
            score -= 10
            reasons.append("Budget exceeds insurance limit")
    score = max(0, min(100, score))
    return score, "; ".join(reasons)
def ingest_opportunity(item: dict) -> int:
    """
    Normalize/compute fields, insert into DB, insert a score row, return opp_id.
    """
    # Normalize numeric inputs
    budget_value = to_float(item.get("budget"), None)
    eq_cost = to_float(item.get("equipment_cost"), 0.0)
    labor_cost = to_float(item.get("labor_cost"), 0.0)
    admin_cost = to_float(item.get("admin_cost"), 0.0)
    total_cost = (eq_cost or 0.0) + (labor_cost or 0.0) + (admin_cost or 0.0)
    suggested_bid = round(total_cost * 1.20, 2) if total_cost else None
    profit_margin = round((suggested_bid - total_cost) / suggested_bid, 4) if suggested_bid else None
    # Score
    score_val, reasons = auto_evaluate({"budget": budget_value, "due_date": item.get("due_date"),
                                        "set_aside": item.get("set_aside"),
                                        "bonding": item.get("bonding"),
                                        "insurance": item.get("insurance")})
    row = {
        "title": item.get("title", ""),
        "agency": item.get("agency", ""),
        "source": item.get("source", "Manual Upload"),
        "solicitation_id": item.get("solicitation_id", ""),
        "issue_date": normalize_date(item.get("issue_date", "")),
        "due_date": normalize_date(item.get("due_date", "")),
        "url": item.get("url", ""),
        "category": item.get("category", ""),
        "budget": budget_value,
        "status": item.get("status", "Open"),
        "contacts": item.get("contacts", ""),
        "submission_method": item.get("submission_method", ""),
        "qna_deadline": normalize_date(item.get("qna_deadline", "")),
        "prebid": item.get("prebid", ""),
        "prebid_required": item.get("prebid_required", ""),
        "set_aside": item.get("set_aside", ""),
        "bonding": item.get("bonding", ""),
        "insurance": item.get("insurance", ""),
        "scope_summary": item.get("scope_summary", ""),
        "tech_requirements": item.get("tech_requirements", ""),
        "external_id": item.get("external_id", None),
        "system_type": item.get("system_type", None),
        "coverage_goal": item.get("coverage_goal", None),
        "vendor": item.get("vendor", None),
        "distributor": item.get("distributor", None),
        "area_sqft": to_float(item.get("area_sqft", None)),
        "rf_notes": item.get("rf_notes", None),
        "extra_json": json_str(item.get("extra") or item.get("extra_json")),
        "budget_published": to_float(item.get("budget_published", None)),
        "my_costs": to_float(item.get("my_costs", None)),
        "capital_outlay": to_float(item.get("capital_outlay", None)),
        "summary": item.get("summary", ""),
        "scope_of_work": item.get("scope_of_work", ""),
        "requirements": item.get("requirements", ""),
        "poc": item.get("poc", ""),
        "location": item.get("location", ""),
        "terms": item.get("terms", ""),
        "critical_reqs": item.get("critical_reqs", ""),
        "raw_text": item.get("raw_text", ""),
        "ai_score": int(score_val),
        "human_score": to_int(item.get("human_score", None)),
        "reasons": reasons,
        "equipment_cost": eq_cost,
        "labor_cost": labor_cost,
        "admin_cost": admin_cost,
        "total_cost": total_cost if total_cost else None,
        "suggested_bid": suggested_bid,
        "profit_margin": profit_margin,
        "status_reason": item.get("status_reason", ""),
        "status_notes": item.get("status_notes", ""),
        "updated_at": datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S"),
    }
    cols = ", ".join(row.keys())
    placeholders = ", ".join(["?"] * len(row))
    values = list(row.values())
    with sqlite3.connect(DB_FILE) as conn:
        cur = conn.cursor()
        cur.execute(f"INSERT INTO opportunities ({cols}) VALUES ({placeholders})", values)
        opp_id = cur.lastrowid
        cur.execute(
            "INSERT INTO scores (opp_id, ai_score, human_score, reasons, score) VALUES (?, ?, ?, ?, ?)",
            (opp_id, row["ai_score"], row["human_score"], reasons, row["ai_score"]),
        )
        conn.commit()
    return opp_id
def log_corrections(opp_id, parsed, corrected):
    with get_db() as conn:
        cur = conn.cursor()
        for field, parsed_val in parsed.items():
            corr_val = corrected.get(field)
            if str(parsed_val) != str(corr_val):
                cur.execute("""
                    INSERT INTO corrections (opp_id, field, parsed_value, corrected_value)
                    VALUES (?, ?, ?, ?)
                """, (opp_id, field, str(parsed_val), str(corr_val)))
        conn.commit()
# -------------------------------------------------------------------
# Mode + routes
# -------------------------------------------------------------------
@app.before_request
def set_mode():
    if "training_mode" not in session:
        session["training_mode"] = True
@app.route("/toggle_mode")
def toggle_mode():
    session["training_mode"] = not session.get("training_mode", True)
    return redirect(url_for("index"))
@app.route("/")
def index():
    status_filter = request.args.get("status")
    sort_by = request.args.get("sort_by", "due_date")
    page = request.args.get("page", 1, type=int)
    per_page = request.args.get("per_page", 25, type=int)
    offset = (page - 1) * per_page
    sort_mapping = {
        "title": "o.title",
        "due_date": "o.due_date",
        "score": "s.score"
    }
    sort_column = sort_mapping.get(sort_by, "o.due_date")
    with get_db() as conn:
        cur = conn.cursor()
        if status_filter:
            cur.execute(f"""
                SELECT o.*, s.score
                FROM opportunities o
                LEFT JOIN scores s ON o.id = s.opp_id
                WHERE o.status = ?
                ORDER BY {sort_column} ASC
                LIMIT ? OFFSET ?
            """, (status_filter, per_page, offset))
        else:
            cur.execute(f"""
                SELECT o.*, s.score
                FROM opportunities o
                LEFT JOIN scores s ON o.id = s.opp_id
                ORDER BY {sort_column} ASC
                LIMIT ? OFFSET ?
            """, (per_page, offset))
        opportunities = [dict(r) for r in cur.fetchall()]
    return render_template("index.html", opportunities=opportunities, training_mode=session.get("training_mode", True), sort_by=sort_by, page=page, per_page=per_page)
@app.route("/fetch_new", methods=["POST"])
def fetch_new():
    try:
        from sources.sam_source import SAMSource
        from sources.openmarket_source import OpenMarketSource
        from common import upsert_opportunity
        from datetime import timedelta
        # Configure fetch parameters with fallback for missing keywords.json
        keywords = []
        try:
            with open("../config/keywords.json", "r") as f:
                keywords = json.load(f).get("telecom", [])
        except FileNotFoundError:
            flash("⚠️ keywords.json not found, using empty keyword list.", "warning")
            keywords = []
        naics_code = NAICS_CONFIG.get("company", {}).get("naics_codes", ["541519"])[0]
        posted_from = (datetime.now() - timedelta(days=7)).strftime("%m/%d/%Y")
        posted_to = datetime.now().strftime("%m/%d/%Y")
        days_back = 7
        limit = 10
        # SAM.gov
        sam_source = SAMSource()
        sam_results = fetch_with_retry(sam_source, days_back=days_back, limit=limit, posted_from=posted_from, posted_to=posted_to)
        sam_inserted = 0
        for r in sam_results:
            mapped_opp = {
                "title": r.get("title", ""),
                "agency": r.get("fullParentPathName", "").split(".")[-1],
                "source": "SAM.gov",
                "solicitation_id": r.get("solicitationNumber", ""),
                "issue_date": r.get("postedDate", ""),
                "due_date": r.get("responseDeadLine", ""),
                "category": _category(r.get("description", "")) if r.get("description") else "Uploaded RFP",
                "url": r.get("uiLink", ""),
                "budget": None,
                "budget_published": None,
                "my_costs": None,
                "capital_outlay": None,
                "summary": "",
                "scope_of_work": r.get("description", ""),
                "requirements": "",
                "poc": r.get("pointOfContact", [{}])[0].get("email", "") if r.get("pointOfContact") else "",
                "location": r.get("placeOfPerformance", {}).get("city", {}).get("name", "") if r.get("placeOfPerformance") else "",
                "terms": "",
                "critical_reqs": "",
                "raw_text": r.get("description", ""),
                "ai_score": None,
                "human_score": None,
                "reasons": "",
                "status": "Open",
                "equipment_cost": None,
                "labor_cost": None,
                "admin_cost": None,
                "total_cost": None,
                "suggested_bid": None,
                "profit_margin": None,
                "contacts": r.get("pointOfContact", [{}])[0].get("email", "") if r.get("pointOfContact") else "",
                "submission_method": "",
                "qna_deadline": "",
                "prebid": "",
                "prebid_required": "",
                "set_aside": r.get("typeOfSetAsideDescription", ""),
                "bonding": "",
                "insurance": "",
                "scope_summary": r.get("description", ""),
                "tech_requirements": "",
                "external_id": r.get("noticeId", None),
                "system_type": None,
                "coverage_goal": None,
                "vendor": None,
                "distributor": None,
                "area_sqft": None,
                "rf_notes": None,
                "extra_json": "{}",
                "status_reason": "",
                "status_notes": "",
                "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            external_id = upsert_opportunity(mapped_opp)
            cur = get_db().cursor()
            cur.execute("SELECT COUNT(*) FROM opportunities WHERE external_id = ?", (external_id,))
            if cur.fetchone()[0] > 0:
                print(f"Skipped duplicate SAM opportunity: {mapped_opp['title']} (external_id: {external_id})")
            else:
                sam_inserted += 1
                print(f"Inserted SAM opportunity: {mapped_opp['title']} (external_id: {external_id})")
        # OpenMarket
        openmarket_source = OpenMarketSource()
        openmarket_results = fetch_with_retry(openmarket_source, days_back=days_back, limit=limit, posted_from=posted_from, posted_to=posted_to)
        openmarket_inserted = 0
        for r in openmarket_results:
            mapped_opp = {
                "title": r.get("title", ""),
                "agency": r.get("agency", ""),
                "source": r.get("source", "OpenMarket"),
                "solicitation_id": "",
                "issue_date": r.get("issue_date", ""),
                "due_date": r.get("due_date", ""),
                "category": r.get("category", _category(r.get("tech_requirements", "")) if r.get("tech_requirements") else "Uploaded RFP"),
                "url": r.get("url", ""),
                "budget": r.get("est_value", None),
                "budget_published": None,
                "my_costs": None,
                "capital_outlay": None,
                "summary": "",
                "scope_of_work": r.get("scope_summary", ""),
                "requirements": "",
                "poc": "",
                "location": "",
                "terms": "",
                "critical_reqs": "",
                "raw_text": r.get("raw", {}).get("title", ""),
                "ai_score": None,
                "human_score": None,
                "reasons": "",
                "status": r.get("status", "Open"),
                "equipment_cost": None,
                "labor_cost": None,
                "admin_cost": None,
                "total_cost": None,
                "suggested_bid": None,
                "profit_margin": None,
                "contacts": r.get("contacts", ""),
                "submission_method": r.get("submission_method", ""),
                "qna_deadline": r.get("qna_deadline", ""),
                "prebid": r.get("prebid", ""),
                "prebid_required": r.get("prebid_required", ""),
                "set_aside": r.get("set_aside", ""),
                "bonding": r.get("bonding", ""),
                "insurance": r.get("insurance", ""),
                "scope_summary": r.get("scope_summary", ""),
                "tech_requirements": r.get("tech_requirements", ""),
                "external_id": r.get("external_id", None),
                "system_type": None,
                "coverage_goal": None,
                "vendor": None,
                "distributor": None,
                "area_sqft": None,
                "rf_notes": None,
                "extra_json": "{}",
                "status_reason": "",
                "status_notes": "",
                "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            external_id = upsert_opportunity(mapped_opp)
            cur = get_db().cursor()
            cur.execute("SELECT COUNT(*) FROM opportunities WHERE external_id = ?", (external_id,))
            if cur.fetchone()[0] > 0:
                print(f"Skipped duplicate OpenMarket opportunity: {mapped_opp['title']} (external_id: {external_id})")
            else:
                openmarket_inserted += 1
                print(f"Inserted OpenMarket opportunity: {mapped_opp['title']} (external_id: {external_id})")
        total_inserted = sam_inserted + openmarket_inserted
        flash(f"✅ Fetched and inserted {total_inserted} new opportunities!", "success")
    except ImportError as e:
        flash(f"❌ Fetch scripts or dependencies not found: {e}. Ensure sources/ and common.py exist.", "danger")
    except Exception as e:
        print(f"Fetch exception: {e}")
        flash(f"❌ Fetch failed: {e}", "danger")
    return redirect(url_for("index"))
@app.route("/upload", methods=["GET", "POST"])
def upload_rfp():
    if request.method == "POST":
        session.pop("parsed_rfp", None)
        session.pop("pending_attachment", None)
        file = request.files.get("file")
        if not file or file.filename == "":
            flash("❌ No file selected.", "danger")
            return redirect(url_for("upload_rfp"))
        if not allowed_file(file.filename):
            flash("❌ Invalid file type.", "danger")
            return redirect(url_for("upload_rfp"))
        filename = secure_filename(file.filename)
        path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
        i = 1
        base, ext = os.path.splitext(filename)
        while os.path.exists(path):
            filename = f"{base}_{i}{ext}"
            path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
            i += 1
        try:
            file.save(path)
        except Exception as e:
            flash(f"❌ Failed to save file: {e}", "danger")
            return redirect(url_for("upload_rfp"))
        parsed = parse_rfp(path)
        if session.get("training_mode", True):
            session["parsed_rfp"] = {k: (v if isinstance(v, (str, int, float)) or v is None else str(v)) for k, v in parsed.items()}
            session["pending_attachment"] = {
                "path": path, "original": filename,
                "mime": mimetypes.guess_type(path)[0] or "application/octet-stream",
                "size": os.path.getsize(path),
                "note": "Uploaded file", "source_url": None
            }
            return render_template("review.html", data=session["parsed_rfp"])
        else:
            opp_id = ingest_opportunity(parsed)
            folder = ensure_opp_dir(opp_id)
            dest = os.path.join(folder, filename)
            try:
                shutil.move(path, dest)
            except Exception as e:
                flash(f"⚠️ Failed to move file: {e}", "warning")
                dest = path
            with get_db() as conn:
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO attachments (opp_id, stored_path, original_name, mime, size, source_url, note)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (opp_id, dest, filename,
                      mimetypes.guess_type(dest)[0] or "application/octet-stream",
                      os.path.getsize(dest), None, "Uploaded file"))
                conn.commit()
            flash("✅ RFP uploaded and processed.", "success")
            return redirect(url_for("opportunity_detail", opp_id=opp_id))
    return render_template("upload.html")
@app.route("/upload_url", methods=["POST"])
def upload_rfp_url():
    opp_id = request.args.get("opp_id", type=int)
    session.pop("parsed_rfp", None)
    session.pop("pending_attachment", None)
    url = request.form.get("url", "").strip()
    note = request.form.get("note", "")
    if not url:
        flash("❌ URL required.", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id) if opp_id else url_for("upload_rfp"))
    try:
        r = requests.get(url, timeout=30)
        r.raise_for_status()
        cd = r.headers.get("content-disposition", "")
        m = re.search(r'filename="?([^";]+)"?', cd)
        fname = m.group(1) if m else url.split("/")[-1].split("?")[0] or "downloaded_file"
        fname = secure_filename(fname)
        if "." not in fname:
            fname += ".pdf"
        if not allowed_file(fname):
            flash("❌ Unsupported file type from URL.", "danger")
            return redirect(url_for("opportunity_detail", opp_id=opp_id) if opp_id else url_for("upload_rfp"))
        stored = fname
        path = os.path.join(app.config["UPLOAD_FOLDER"], stored)
        i = 1
        name, ext = os.path.splitext(stored)
        while os.path.exists(path):
            stored = f"{name}_{i}{ext}"
            path = os.path.join(app.config["UPLOAD_FOLDER"], stored)
            i += 1
        with open(path, "wb") as f:
            f.write(r.content)
        if _too_large(stored, path):
            os.remove(path)
            flash("❌ File too large for its type.", "danger")
            return redirect(url_for("opportunity_detail", opp_id=opp_id) if opp_id else url_for("upload_rfp"))
        if opp_id:
            if not _get_opportunity(opp_id):
                abort(404)
            folder = ensure_opp_dir(opp_id)
            dest = os.path.join(folder, stored)
            try:
                shutil.move(path, dest)
            except Exception as e:
                flash(f"⚠️ Failed to move file: {e}", "warning")
                dest = path
            with get_db() as conn:
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO attachments (opp_id, stored_path, original_name, mime, size, source_url, note)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (opp_id, dest, stored,
                      mimetypes.guess_type(dest)[0] or "application/octet-stream",
                      os.path.getsize(dest), url, note))
                conn.commit()
            flash("✅ Attachment added from URL.", "success")
            return redirect(url_for("opportunity_detail", opp_id=opp_id))
        else:
            parsed = parse_rfp(path)
            if session.get("training_mode", True):
                session["parsed_rfp"] = {k: (v if isinstance(v, (str, int, float)) or v is None else str(v)) for k, v in parsed.items()}
                session["pending_attachment"] = {
                    "path": path, "original": stored,
                    "mime": mimetypes.guess_type(path)[0] or "application/octet-stream",
                    "size": os.path.getsize(path), "note": note, "source_url": url
                }
                return render_template("review.html", data=session["parsed_rfp"])
            else:
                opp_id = ingest_opportunity(parsed)
                folder = ensure_opp_dir(opp_id)
                dest = os.path.join(folder, stored)
                try:
                    shutil.move(path, dest)
                except Exception as e:
                    flash(f"⚠️ Failed to move file: {e}", "warning")
                    dest = path
                with get_db() as conn:
                    cur = conn.cursor()
                    cur.execute("""
                        INSERT INTO attachments (opp_id, stored_path, original_name, mime, size, source_url, note)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                    """, (opp_id, dest, stored,
                          mimetypes.guess_type(dest)[0] or "application/octet-stream",
                          os.path.getsize(dest), url, note))
                    conn.commit()
                flash("✅ RFP fetched and processed.", "success")
                return redirect(url_for("opportunity_detail", opp_id=opp_id))
    except Exception as e:
        flash(f"❌ Fetch failed: {e}", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id) if opp_id else url_for("upload_rfp"))
# -------------------------------------------------------------------
# Custom Jinja Filters
# -------------------------------------------------------------------
from datetime import datetime

@app.template_filter('datetimeformat')
def datetimeformat(value, format="%Y-%m-%d"):
    """Format a date or string as YYYY-MM-DD."""
    if not value:
        return ""
    if isinstance(value, datetime):
        return value.strftime(format)
    try:
        return datetime.strptime(str(value), "%Y-%m-%d").strftime(format)
    except Exception:
        return str(value)

@app.template_filter('date_diff_days')
def date_diff_days(value):
    """Return number of days between now and given date (negative = past due)."""
    if not value:
        return 0
    if isinstance(value, str):
        try:
            value = datetime.strptime(value, "%Y-%m-%d")
        except Exception:
            return 0
    delta = value - datetime.utcnow()
    return delta.days

@app.route("/review", methods=["POST"])
def review_rfp():
    parsed = session.get("parsed_rfp", {})
    corrected = {k: request.form.get(k, parsed.get(k, "")) for k in parsed.keys()}
    opp_id = ingest_opportunity(corrected)
    log_corrections(opp_id, parsed, corrected)
    att = session.pop("pending_attachment", None)
    if att:
        folder = ensure_opp_dir(opp_id)
        dest = os.path.join(folder, att["original"])
        try:
            shutil.move(att["path"], dest)
        except Exception as e:
            flash(f"⚠️ Failed to move file: {e}", "warning")
            dest = att["path"]
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO attachments (opp_id, stored_path, original_name, mime, size, source_url, note)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (opp_id, dest, att["original"], att["mime"], att["size"], att.get("source_url"), att.get("note")))
            conn.commit()
    flash("✅ RFP saved.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/update_status/<int:opp_id>/<status>")
def update_status(opp_id, status):
    valid_statuses = ["Open", "Lost", "No-Go", "Submitted", "BID SELECTED"]
    if status not in valid_statuses:
        flash("Invalid status.", "warning")
        return redirect(url_for("index"))
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("UPDATE opportunities SET status=? WHERE id=?", (status, opp_id))
        conn.commit()
    flash(f"Status updated to {status}.", "success")
    return redirect(url_for("index"))
@app.route("/status_update/<int:opp_id>", methods=["POST"])
def status_update(opp_id):
    status = request.form.get("status")
    if status not in ("Lost", "No-Go"):
        flash("Invalid status submitted.", "warning")
        return redirect(url_for("opportunity_detail", opp_id=opp_id))
    selected_reasons = request.form.getlist("reasons")
    notes = request.form.get("notes", "").strip()
    payload = {"selected": selected_reasons, "notes": notes}
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            UPDATE opportunities
            SET status=?, status_reason=?, status_notes=?, updated_at=?
            WHERE id=?
        """, (status, json.dumps(payload), notes, datetime.utcnow().strftime("%Y-%m-%d"), opp_id))
        conn.commit()
    flash(f"Status updated to {status}.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/analytics")
def analytics():
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT status, status_reason FROM opportunities WHERE status IN ('Lost','No-Go')")
        rows = cur.fetchall()
        cur.execute("SELECT status, COUNT(*) as count FROM opportunities GROUP BY status")
        status_counts = {row["status"]: row["count"] for row in cur.fetchall()}
        cur.execute("SELECT AVG(s.score) as avg_score FROM scores s JOIN opportunities o ON s.opp_id = o.id")
        avg_score = cur.fetchone()["avg_score"] or 0
    counters = {"Lost": {}, "No-Go": {}}
    for r in rows:
        try:
            data = json.loads(r["status_reason"] or "{}")
            for reason in data.get("selected", []):
                counters[r["status"]][reason] = counters[r["status"]].get(reason, 0) + 1
        except json.JSONDecodeError as e:
            logger.error(f"Invalid JSON in status_reason: {e}")
            continue
    lost_labels = list(counters["Lost"].keys())
    lost_values = list(counters["Lost"].values())
    nogo_labels = list(counters["No-Go"].keys())
    nogo_values = list(counters["No-Go"].values())
    lost_chart = {
        "type": "bar",
        "data": {"labels": lost_labels, "datasets": [{"label": "Lost Opportunities by Reason", "data": lost_values, "backgroundColor": "rgba(220, 53, 69, 0.6)", "borderColor": "rgba(220, 53, 69, 1)", "borderWidth": 1}]},
        "options": {"responsive": True, "plugins": {"legend": {"display": False}, "tooltip": {"enabled": True}, "title": {"display": True, "text": "Reasons for Lost Opportunities"}}, "scales": {"y": {"beginAtZero": True, "title": {"display": True, "text": "Count"}}, "x": {"title": {"display": True, "text": "Reason"}}}}
    }
    nogo_chart = {
        "type": "bar",
        "data": {"labels": nogo_labels, "datasets": [{"label": "No-Go Opportunities by Reason", "data": nogo_values, "backgroundColor": "rgba(255, 193, 7, 0.6)", "borderColor": "rgba(255, 193, 7, 1)", "borderWidth": 1}]},
        "options": {"responsive": True, "plugins": {"legend": {"display": False}, "tooltip": {"enabled": True}, "title": {"display": True, "text": "Reasons for No-Go Decisions"}}, "scales": {"y": {"beginAtZero": True, "title": {"display": True, "text": "Count"}}, "x": {"title": {"display": True, "text": "Reason"}}}}
    }
    return render_template(
        "analytics.html",
        lost_labels=lost_labels, lost_values=lost_values,
        nogo_labels=nogo_labels, nogo_values=nogo_values,
        lost_chart=lost_chart, nogo_chart=nogo_chart,
        status_counts=status_counts, avg_score=round(avg_score, 1)
    )
@app.route("/delete/<int:opp_id>")
def delete_opportunity(opp_id):
    with sqlite3.connect(DB_FILE) as conn:
        conn.execute("DELETE FROM opportunities WHERE id=?", (opp_id,))
        conn.execute("DELETE FROM scores WHERE opp_id=?", (opp_id,))
        conn.execute("DELETE FROM attachments WHERE opp_id=?", (opp_id,))
        conn.commit()
    if not delete_opp_dir(opp_id):
        logger.error("Failed to delete folder for opp_id %s: Invalid path detected", opp_id)
    return redirect(url_for("index"))
def _get_opportunity(opp_id):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT o.*, s.score FROM opportunities o LEFT JOIN scores s ON o.id = s.opp_id WHERE o.id=?", (opp_id,))
        row = cur.fetchone()
    return dict(row) if row else None
def _list_attachments(opp_id):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT * FROM attachments WHERE opp_id=? ORDER BY created_at DESC", (opp_id,))
        return [dict(r) for r in cur.fetchall()]
@app.route("/opportunity/<int:opp_id>")
def opportunity_detail(opp_id):
    opp = _get_opportunity(opp_id)
    if not opp:
        abort(404)
    atts = _list_attachments(opp_id)
    if not opp.get("system_type") and ("public safety" in (opp.get("category", "").lower())):
        opp["system_type"] = "Public Safety DAS"
    opp["extra"] = _parse_json(opp.get("extra_json"))
    return render_template("opportunity.html", o=opp, attachments=atts, training_mode=session.get("training_mode", True))
@app.route("/opportunity/<int:opp_id>/attach", methods=["POST"])
def opportunity_attach(opp_id):
    file = request.files.get("file")
    note = request.form.get("note", "")
    if not file or file.filename == "":
        flash("❌ No file selected for attachment.", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id))
    if not allowed_file(file.filename):
        flash("❌ Invalid file type.", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id))
    filename = secure_filename(file.filename)
    folder = ensure_opp_dir(opp_id)
    dest = os.path.join(folder, filename)
    i = 1
    base, ext = os.path.splitext(filename)
    while os.path.exists(dest):
        filename = f"{base}_{i}{ext}"
        dest = os.path.join(folder, filename)
        i += 1
    try:
        file.save(dest)
    except Exception as e:
        logger.exception(e)
        flash(f"❌ Failed to save file: {e}", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id))
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO attachments (opp_id, stored_path, original_name, mime, size, source_url, note)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            opp_id, dest, filename,
            mimetypes.guess_type(dest)[0] or "application/octet-stream",
            os.path.getsize(dest), None, note
        ))
        conn.commit()
    flash("✅ Attachment uploaded.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/attachment/<int:att_id>")
def attachment_download(att_id):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT stored_path, original_name, mime FROM attachments WHERE id=?", (att_id,))
        att = cur.fetchone()
    if not att:
        abort(404)
    return send_file(att["stored_path"], as_attachment=True, download_name=att["original_name"], mimetype=att["mime"])
@app.route("/attachment/delete/<int:att_id>")
def attachment_delete(att_id):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT stored_path, opp_id FROM attachments WHERE id=?", (att_id,))
        att = cur.fetchone()
        if not att:
            abort(404)
        opp_id = att["opp_id"]
        try:
            if os.path.exists(att["stored_path"]):
                os.remove(att["stored_path"])
        except Exception as e:
            logger.error(f"Failed to delete attachment {att['stored_path']}: {e}")
        cur.execute("DELETE FROM attachments WHERE id=?", (att_id,))
        conn.commit()
    flash("✅ Attachment deleted.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/opportunity/<int:opp_id>/set_category", methods=["POST"])
def opportunity_set_category(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    category = request.form.get("category")
    if not category:
        flash("❌ Category required.", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id))
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("UPDATE opportunities SET category=? WHERE id=?", (category, opp_id))
        conn.commit()
    flash("✅ Category updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/opportunity/<int:opp_id>/update_core", methods=["POST"])
def opportunity_update_core(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    fields = [
        "title", "agency", "issue_date", "due_date", "qna_deadline",
        "submission_method", "prebid", "prebid_required", "set_aside",
        "bonding", "insurance", "contacts", "external_id", "url",
        "category", "scope_summary", "tech_requirements"
    ]
    updates = {field: request.form.get(field, "") for field in fields}
    updates["issue_date"] = normalize_date(updates["issue_date"])
    updates["due_date"] = normalize_date(updates["due_date"])
    updates["qna_deadline"] = normalize_date(updates["qna_deadline"])
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            UPDATE opportunities SET
                title=?, agency=?, issue_date=?, due_date=?, qna_deadline=?,
                submission_method=?, prebid=?, prebid_required=?, set_aside=?,
                bonding=?, insurance=?, contacts=?, external_id=?, url=?,
                category=?, scope_summary=?, tech_requirements=?
            WHERE id=?
        """, (
            updates["title"], updates["agency"], updates["issue_date"], updates["due_date"],
            updates["qna_deadline"], updates["submission_method"], updates["prebid"],
            updates["prebid_required"], updates["set_aside"], updates["bonding"],
            updates["insurance"], updates["contacts"], updates["external_id"],
            updates["url"], updates["category"], updates["scope_summary"],
            updates["tech_requirements"], opp_id
        ))
        conn.commit()
    flash("✅ Core fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/opportunity/<int:opp_id>/update", methods=["POST"])
def opportunity_update(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    fields = ["system_type", "coverage_goal", "vendor", "distributor", "area_sqft", "rf_notes"]
    updates = {field: request.form.get(field, "") for field in fields}
    updates["area_sqft"] = to_float(updates["area_sqft"], None)
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            UPDATE opportunities SET
                system_type=?, coverage_goal=?, vendor=?, distributor=?,
                area_sqft=?, rf_notes=?
            WHERE id=?
        """, (
            updates["system_type"], updates["coverage_goal"], updates["vendor"],
            updates["distributor"], updates["area_sqft"], updates["rf_notes"], opp_id
        ))
        conn.commit()
    flash("✅ Engineering fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/opportunity/<int:opp_id>/update_das", methods=["POST"])
def opportunity_update_das(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    das = {
        "booster_model": request.form.get("booster_model", ""),
        "antennas_count": request.form.get("antennas_count", ""),
        "splitters": request.form.get("splitters", ""),
        "couplers": request.form.get("couplers", ""),
        "donor_antenna": request.form.get("donor_antenna", ""),
        "coax_type": request.form.get("coax_type", "")
    }
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT extra_json FROM opportunities WHERE id=?", (opp_id,))
        extra = _parse_json(cur.fetchone()["extra_json"])
        extra["das"] = das
        cur.execute("UPDATE opportunities SET extra_json=? WHERE id=?", (json.dumps(extra), opp_id))
        conn.commit()
    flash("✅ DAS BOM updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/opportunity/<int:opp_id>/update_pots", methods=["POST"])
def opportunity_update_pots(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    pots = {
        "lines_total": request.form.get("lines_total", ""),
        "devices": request.form.get("devices", ""),
        "provider": request.form.get("provider", ""),
        "battery_hours": request.form.get("battery_hours", ""),
        "monthly_target": request.form.get("monthly_target", ""),
        "site_walk_fee": request.form.get("site_walk_fee", ""),
        "travel_estimate": request.form.get("travel_estimate", "")
    }
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT extra_json FROM opportunities WHERE id=?", (opp_id,))
        extra = _parse_json(cur.fetchone()["extra_json"])
        extra["pots"] = pots
        cur.execute("UPDATE opportunities SET extra_json=? WHERE id=?", (json.dumps(extra), opp_id))
        conn.commit()
    flash("✅ POTS fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/opportunity/<int:opp_id>/update_voip", methods=["POST"])
def opportunity_update_voip(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    voip = {
        "seats": request.form.get("seats", ""),
        "numbers_port": request.form.get("numbers_port", ""),
        "analog_support": request.form.get("analog_support", ""),
        "provider_pref": request.form.get("provider_pref", "")
    }
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT extra_json FROM opportunities WHERE id=?", (opp_id,))
        extra = _parse_json(cur.fetchone()["extra_json"])
        extra["voip"] = voip
        cur.execute("UPDATE opportunities SET extra_json=? WHERE id=?", (json.dumps(extra), opp_id))
        conn.commit()
    flash("✅ VoIP fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/generate_vol1/<int:opp_id>")
def generate_vol1(opp_id):
    try:
        outdir = ensure_opp_dir(opp_id)
    except ValueError as e:
        logger.error("Opp dir error for %s: %s", opp_id, e)
        return abort(400, description=str(e))
    outfile = os.path.join(outdir, "Volume_I_Technical.docx")
    doc = Document()
    doc.add_heading("Volume I – Technical", level=1)
    with sqlite3.connect(DB_FILE) as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute("SELECT * FROM opportunities WHERE id=?", (opp_id,)).fetchone()
    if row:
        doc.add_paragraph(row["title"] or "")
        doc.add_paragraph(row["summary"] or "")
        doc.add_paragraph(row["scope_of_work"] or "")
    doc.save(outfile)
    return send_file(outfile, as_attachment=True, download_name=f"opp_{opp_id}_VolI.docx")
@app.route("/generate_vol2/<int:opp_id>")
def generate_vol2(opp_id):
    try:
        outdir = ensure_opp_dir(opp_id)
    except ValueError as e:
        logger.error("Opp dir error for %s: %s", opp_id, e)
        return abort(400, description=str(e))
    outfile = os.path.join(outdir, "Vol_II_Technical_{opp_id}.docx")
    doc = generate_vol2_doc(_get_opportunity(opp_id))
    doc.save(outfile)
    return send_file(outfile, as_attachment=True)
@app.route("/submit_bid/<int:opp_id>", methods=["POST"])
def submit_bid(opp_id):
    opp = _get_opportunity(opp_id)
    if not opp:
        abort(404)
    logger.info(f"Submitting bid for {opp['title']} (opp_id: {opp_id})")
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("UPDATE opportunities SET status='Submitted' WHERE id=?", (opp_id,))
        conn.commit()
    flash("✅ Bid submitted (stub—implement portal/email API).", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
@app.route("/evaluate", methods=["GET", "POST"])
def evaluate():
    with get_db() as conn:
        cur = conn.cursor()
        if request.method == "POST":
            opp_id = request.form.get("opp_id")
            if opp_id:
                cur.execute("UPDATE opportunities SET status='BID SELECTED' WHERE id=?", (opp_id,))
                conn.commit()
        category = request.args.get("category", "")
        search = request.args.get("search", "")
        min_score = request.args.get("min_score", "")
        query = """
            SELECT o.id, o.title, o.agency, o.category, o.due_date, s.score, o.status
            FROM opportunities o
            LEFT JOIN scores s ON o.id = s.opp_id
            WHERE 1=1
        """
        params = []
        if category:
            query += " AND o.category LIKE ?"
            params.append(f"%{category}%")
        if search:
            query += " AND (o.title LIKE ? OR o.agency LIKE ?)"
            params += [f"%{search}%", f"%{search}%"]
        if min_score:
            query += " AND s.score >= ?"
            params.append(int(min_score))
        query += " ORDER BY s.score DESC, o.due_date ASC"
        cur.execute(query, params)
        rfps = [dict(r) for r in cur.fetchall()]
    return render_template("evaluate.html", rfps=rfps, category=category, search=search, min_score=min_score)
# -------------------------------------------------------------------
# Health check
# -------------------------------------------------------------------
@app.route("/health")
def health():
    try:
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM opportunities")
            opps = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM scores")
            scores = cur.fetchone()[0]
        return jsonify({
            "db_file": os.path.abspath(DB_FILE),
            "opportunities": opps,
            "scores": scores
        })
    except Exception as e:
        return jsonify({
            "db_file": os.path.abspath(DB_FILE),
            "error": str(e)
        }), 500
# -------------------------------------------------------------------
# App start
# -------------------------------------------------------------------
if __name__ == "__main__":
    init_db()
    seed_training()
    app.run(debug=True, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))