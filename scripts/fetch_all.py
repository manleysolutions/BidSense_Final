
import os
import re
import json
import mimetypes
import sqlite3
import shutil
import requests
import logging
from docx import Document
import docx
from flask import (
    Flask, render_template, request, redirect, url_for, session,
    send_file, abort, flash, jsonify
)
from werkzeug.utils import secure_filename
from datetime import datetime
from dateutil import parser

# Conditional imports
try:
    import PyPDF2
except ImportError:
    PyPDF2 = None
try:
    from pdfminer.high_level import extract_text as pdfminer_extract_text
except ImportError:
    pdfminer_extract_text = None
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
except ImportError:
    Workbook = Font = Alignment = None

# Setup logging
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "dev-secret-key")
DB_FILE = "../opportunities.db"
BASE_UPLOAD = "/tmp/uploads"
os.makedirs(BASE_UPLOAD, exist_ok=True)
app.config["UPLOAD_FOLDER"] = BASE_UPLOAD
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024
ALLOWED_EXTENSIONS = {"pdf", "doc", "docx", "xls", "xlsx", "csv", "txt", "png", "jpg", "jpeg", "gif"}
TRAINING_FILE = "../rfp_training.jsonl"
NAICS_FILE = "../config/naics.json"

# Custom Jinja2 filter for safe JSON parsing
def from_json(value):
    try:
        return json.loads(value or "{}")
    except json.JSONDecodeError:
        return {}
app.jinja_env.filters['from_json'] = from_json

# Load company profile for evaluation
def load_naics():
    if os.path.exists(NAICS_FILE):
        with open(NAICS_FILE, "r") as f:
            return json.load(f)
    logger.warning(f"{NAICS_FILE} not found, using empty config")
    return {"company": {}, "evaluations": {}}

NAICS_CONFIG = load_naics()
# --------------------------
# Helpers
# --------------------------
def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

def get_db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def ensure_opp_dir(opp_id: int) -> str:
    if not isinstance(opp_id, int) or opp_id <= 0:
        raise ValueError("Invalid opportunity ID")
    folder = os.path.normpath(os.path.join(BASE_UPLOAD, f"opp_{opp_id}"))
    if not folder.startswith(BASE_UPLOAD):
        raise ValueError("Invalid path detected")
    os.makedirs(folder, exist_ok=True)
    return folder

def _parse_json(s, default=None):
    if not s:
        return default if default is not None else {}
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        return default if default is not None else {}

def normalize_date(date_str):
    if not date_str:
        return ""
    try:
        return parser.parse(date_str).strftime("%Y-%m-%d")
    except ValueError:
        logger.warning(f"Failed to parse date: {date_str}")
        return date_str

# Retry helper for rate-limited fetches
def fetch_with_retry(src, days_back, limit, retries=5, backoff_factor=2):
    """Fetch data from a source with retry on failure (like 429)."""
    for attempt in range(retries):
        try:
            return src.fetch(days_back=days_back, limit=limit)
        except Exception as e:
            err = str(e).lower()
            if "429" in err or "too many requests" in err:
                wait = backoff_factor ** attempt
                print(f"⚠️ {src.name} rate limited (429). Retrying in {wait}s...")
                time.sleep(wait)
            else:
                raise
    raise Exception(f"{src.name} failed after {retries} retries due to rate limits")

# --------------------------
# DB init + seed
# --------------------------
def init_db():
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS opportunities (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT,
                agency TEXT,
                source TEXT,
                issue_date TEXT,
                due_date TEXT,
                url TEXT,
                category TEXT,
                budget REAL,
                status TEXT DEFAULT 'Open',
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
                updated_at TEXT,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS scores (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                opp_id INTEGER,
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
        for col, ctype in [
            ("system_type", "TEXT"), ("coverage_goal", "TEXT"), ("vendor", "TEXT"),
            ("distributor", "TEXT"), ("area_sqft", "REAL"), ("rf_notes", "TEXT"),
            ("extra_json", "TEXT"), ("status_reason", "TEXT"), ("status_notes", "TEXT"),
            ("updated_at", "TEXT"), ("created_at", "DATETIME DEFAULT CURRENT_TIMESTAMP")
        ]:
            try:
                cur.execute(f"ALTER TABLE opportunities ADD COLUMN {col} {ctype}")
            except sqlite3.OperationalError:
                pass
        conn.commit()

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
                            NULL, NULL, NULL, NULL, NULL, NULL, NULL)
                """, (
                    item.get("title"), item.get("agency"),
                    normalize_date(item.get("issue_date")), normalize_date(item.get("due_date")),
                    item.get("category"), item.get("budget"),
                    item.get("contacts"), item.get("submission_method"),
                    normalize_date(item.get("qna_deadline")), item.get("prebid"), item.get("prebid_required"),
                    item.get("set_aside"), item.get("bonding"), item.get("insurance"),
                    item.get("scope_summary"), tech_str, ext_id
                ))
                opp_id = cur.lastrowid
                ev = item.get("evaluation_factors")
                if isinstance(ev, dict):
                    score = sum(v for v in ev.values() if isinstance(v, (int, float)))
                else:
                    score = auto_evaluate(item)
                cur.execute("INSERT INTO scores (opp_id, score) VALUES (?, ?)", (opp_id, int(score)))
        conn.commit()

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
# --------------------------
# Parsing
# --------------------------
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

# --------------------------
# Insert + corrections
# --------------------------
def auto_evaluate(opp):
    score = 75
    evals = NAICS_CONFIG.get("evaluations", {})
    company = NAICS_CONFIG.get("company", {})
    if opp.get("budget", 0) < evals.get("min_budget", 0):
        score -= 20
    if opp.get("due_date"):
        try:
            days_to_due = (datetime.strptime(opp["due_date"], "%Y-%m-%d") - datetime.now()).days
            if days_to_due < 0 or days_to_due > evals.get("max_days_to_due", 30):
                score -= 15
        except ValueError:
            logger.warning(f"Invalid due_date format: {opp['due_date']}")
    if opp.get("set_aside") not in evals.get("required_set_asides", []):
        score -= 10
    if opp.get("bonding") == "Required" and company.get("bonding_limit", 0) < opp.get("budget", float("inf")):
        score -= 15
    if opp.get("insurance") == "Required" and company.get("insurance_limit", 0) < opp.get("budget", float("inf")):
        score -= 10
    return max(0, min(100, score))

def ingest_opportunity(item, score=None):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO opportunities
            (title, agency, source, issue_date, due_date, url, category, budget, status,
             contacts, submission_method, qna_deadline, prebid, prebid_required,
             set_aside, bonding, insurance, scope_summary, tech_requirements, external_id,
             system_type, coverage_goal, vendor, distributor, area_sqft, rf_notes, extra_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'Open',
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                    NULL, NULL, NULL, NULL, NULL, NULL, NULL)
        """, (
            item.get("title"), item.get("agency"), item.get("source", "Manual Upload"),
            item.get("issue_date"), item.get("due_date"), item.get("url", ""),
            item.get("category"), item.get("budget"),
            item.get("contacts"), item.get("submission_method"),
            item.get("qna_deadline"), item.get("prebid"), item.get("prebid_required"),
            item.get("set_aside"), item.get("bonding"), item.get("insurance"),
            item.get("scope_summary"), item.get("tech_requirements"),
            item.get("external_id")
        ))
        opp_id = cur.lastrowid
        if score is None:
            score = auto_evaluate(item)
        cur.execute("INSERT INTO scores (opp_id, score) VALUES (?, ?)", (opp_id, int(score)))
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

# --------------------------
# Mode + routes
# --------------------------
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
            """, (status_filter,))
        else:
            cur.execute(f"""
                SELECT o.*, s.score
                FROM opportunities o
                LEFT JOIN scores s ON o.id = s.opp_id
                ORDER BY {sort_column} ASC
            """)
        opportunities = [dict(r) for r in cur.fetchall()]
    return render_template("index.html", opportunities=opportunities, training_mode=session.get("training_mode", True), sort_by=sort_by)

@app.route("/fetch_new", methods=["POST"])
def fetch_new():
    try:
        from sources.sam_source import SAMSource
        from sources.openmarket_source import OpenMarketSource
        from common import upsert_opportunity

        # Configure fetch parameters
        days_back = 7
        limit = 10
        keywords = json.load(open("../config/keywords.json")).get("telecom", [])
        naics_code = json.load(open("../config/naics.json")).get("company", {}).get("naics_codes", ["541519"])[0]

        # Fetch from SAM.gov
        sam_source = SAMSource()
        sam_results = fetch_with_retry(sam_source, days_back, limit)
        sam_inserted = 0
        for r in sam_results:
            ext_id = upsert_opportunity(r)
            sam_inserted += 1

        # Fetch from OpenMarket (as a proxy for open portals)
        openmarket_source = OpenMarketSource()
        openmarket_results = openmarket_source.fetch(days_back=days_back, limit=limit)
        openmarket_inserted = 0
        for r in openmarket_results:
            ext_id = upsert_opportunity(r)
            openmarket_inserted += 1

        total_inserted = sam_inserted + openmarket_inserted
        flash(f"✅ Fetched and inserted {total_inserted} new opportunities!", "success")
    except ImportError as e:
        flash(f"❌ Fetch scripts or dependencies not found: {e}. Ensure sources/ and common.py exist.", "danger")
    except Exception as e:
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
    valid_statuses = ["Open", "Lost", "No-Go", "Submitted"]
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
        "data": {
            "labels": lost_labels,
            "datasets": [{
                "label": "Lost Opportunities by Reason",
                "data": lost_values,
                "backgroundColor": "rgba(220, 53, 69, 0.6)",
                "borderColor": "rgba(220, 53, 69, 1)",
                "borderWidth": 1
            }]
        },
        "options": {
            "responsive": True,
            "plugins": {
                "legend": {"display": False},
                "tooltip": {"enabled": True},
                "title": {"display": True, "text": "Reasons for Lost Opportunities"}
            },
            "scales": {
                "y": {"beginAtZero": True, "title": {"display": True, "text": "Count"}},
                "x": {"title": {"display": True, "text": "Reason"}}
            }
        }
    }
    nogo_chart = {
        "type": "bar",
        "data": {
            "labels": nogo_labels,
            "datasets": [{
                "label": "No-Go Opportunities by Reason",
                "data": nogo_values,
                "backgroundColor": "rgba(255, 193, 7, 0.6)",
                "borderColor": "rgba(255, 193, 7, 1)",
                "borderWidth": 1
            }]
        },
        "options": {
            "responsive": True,
            "plugins": {
                "legend": {"display": False},
                "tooltip": {"enabled": True},
                "title": {"display": True, "text": "Reasons for No-Go Decisions"}
            },
            "scales": {
                "y": {"beginAtZero": True, "title": {"display": True, "text": "Count"}},
                "x": {"title": {"display": True, "text": "Reason"}}
            }
        }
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
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT stored_path FROM attachments WHERE opp_id=?", (opp_id,))
        for r in cur.fetchall():
            try:
                if os.path.exists(r["stored_path"]):
                    os.remove(r["stored_path"])
            except Exception as e:
                logger.error(f"Failed to delete attachment {r['stored_path']}: {e}")
        cur.execute("DELETE FROM attachments WHERE opp_id=?", (opp_id,))
        cur.execute("DELETE FROM scores WHERE opp_id=?", (opp_id,))
        cur.execute("DELETE FROM corrections WHERE opp_id=?", (opp_id,))
        cur.execute("DELETE FROM opportunities WHERE id=?", (opp_id,))
        conn.commit()
    try:
        shutil.rmtree(ensure_opp_dir(opp_id))
    except Exception as e:
        logger.error(f"Failed to delete folder for opp_id {opp_id}: {e}")
    flash("✅ Opportunity deleted.", "success")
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

@app.route("/generate_vol2/<int:opp_id>")
def generate_vol2(opp_id):
    opp = _get_opportunity(opp_id)
    if not opp:
        abort(404)
    doc = generate_vol2_doc(opp)
    outdir = ensure_opp_dir(opp_id)
    outfile = os.path.join(outdir, f"Vol_II_Technical_{opp_id}.docx")
    doc.save(outfile)
    return send_file(outfile, as_attachment=True)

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

@app.route("/generate_vol1/<int:opp_id>")
def generate_vol1(opp_id):
    if Workbook is None:
        flash("❌ Install openpyxl for Excel generation.", "danger")
        return redirect(url_for("opportunity_detail", opp_id=opp_id))
    opp = _get_opportunity(opp_id)
    if not opp:
        abort(404)
    outdir = ensure_opp_dir(opp_id)
    outfile = os.path.join(outdir, f"Vol_I_Pricing_{opp_id}.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "Pricing"
    headers = ["Field", "Value"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
    rows = [
        ("Title", opp["title"]),
        ("Agency", opp["agency"]),
        ("External ID", opp["external_id"]),
        ("Category", opp["category"]),
        ("Budget", opp["budget"]),
        ("Bonding", opp["bonding"]),
        ("Insurance", opp["insurance"]),
        ("Set-aside", opp["set_aside"]),
        ("Submission Method", opp["submission_method"]),
        ("Issue Date", opp["issue_date"]),
        ("Due Date", opp["due_date"]),
        ("Q&A Deadline", opp["qna_deadline"]),
        ("Pre-Bid", opp["prebid"]),
        ("Pre-Bid Required", opp["prebid_required"]),
        ("Contacts", opp["contacts"]),
        ("Coverage Goal", opp["coverage_goal"]),
        ("System Type", opp["system_type"]),
        ("Vendor", opp["vendor"]),
        ("Distributor", opp["distributor"]),
        ("Approx. Area (sqft)", opp["area_sqft"]),
        ("General Notes", opp["rf_notes"]),
    ]
    for r in rows:
        ws.append(r)
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = max_len + 2
    wb.save(outfile)
    return send_file(outfile, as_attachment=True, download_name=f"Vol_I_Pricing_{opp_id}.xlsx")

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
            updates["title"], updates["agency"], updates["issue_date"], updates["due_date"], updates["qna_deadline"],
            updates["submission_method"], updates["prebid"], updates["prebid_required"], updates["set_aside"],
            updates["bonding"], updates["insurance"], updates["contacts"], updates["external_id"], updates["url"],
            updates["category"], updates["scope_summary"], updates["tech_requirements"],
            opp_id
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
    updates["area_sqft"] = float(updates["area_sqft"]) if updates["area_sqft"] else None
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            UPDATE opportunities SET
                system_type=?, coverage_goal=?, vendor=?, distributor=?, area_sqft=?, rf_notes=?
            WHERE id=?
        """, (
            updates["system_type"], updates["coverage_goal"], updates["vendor"],
            updates["distributor"], updates["area_sqft"], updates["rf_notes"],
            opp_id
        ))
        conn.commit()
    flash("✅ Engineering fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))

@app.route("/opportunity/<int:opp_id>/update_das", methods=["POST"])
def opportunity_update_das(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    fields = ["booster_model", "antennas_count", "splitters", "couplers", "donor_antenna", "coax_type"]
    updates = {field: request.form.get(field, "") for field in fields}
    extra = _parse_json(_get_opportunity(opp_id).get("extra_json", "{}"))
    extra["das"] = updates
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("UPDATE opportunities SET extra_json=? WHERE id=?", (json.dumps(extra), opp_id))
        conn.commit()
    flash("✅ DAS fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))

@app.route("/opportunity/<int:opp_id>/update_pots", methods=["POST"])
def opportunity_update_pots(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    fields = ["lines_total", "devices", "provider", "battery_hours", "monthly_target", "site_walk_fee", "travel_estimate"]
    updates = {field: request.form.get(field, "") for field in fields}
    extra = _parse_json(_get_opportunity(opp_id).get("extra_json", "{}"))
    extra["pots"] = updates
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("UPDATE opportunities SET extra_json=? WHERE id=?", (json.dumps(extra), opp_id))
        conn.commit()
    flash("✅ POTS fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))

@app.route("/opportunity/<int:opp_id>/update_voip", methods=["POST"])
def opportunity_update_voip(opp_id):
    if not _get_opportunity(opp_id):
        abort(404)
    fields = ["seats", "numbers_port", "analog_support", "provider_pref"]
    updates = {field: request.form.get(field, "") for field in fields}
    extra = _parse_json(_get_opportunity(opp_id).get("extra_json", "{}"))
    extra["voip"] = updates
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("UPDATE opportunities SET extra_json=? WHERE id=?", (json.dumps(extra), opp_id))
        conn.commit()
    flash("✅ VoIP fields updated.", "success")
    return redirect(url_for("opportunity_detail", opp_id=opp_id))
