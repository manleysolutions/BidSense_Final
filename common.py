import os
import json
import sqlite3
import hashlib
from datetime import datetime

DB_FILE = "opportunities.db"  # Change from "../opportunities.db"

DEFAULT_KEYWORDS = [
    "DAS", "Distributed Antenna System", "Neutral Host", "Booster", "BDA", "ERRCS",
    "POTS replacement", "VoIP", "Elevator Phone", "Fire Alarm", "Monitoring",
    "5G", "Private LTE", "CBRS", "Private Networking",
    "Structured Cabling", "Fiber", "Small Cell",
    "IT Consulting", "Telecom", "Wireless"
]

DEFAULT_NAICS = [
    "517311", "517312", "517919", "517410",
    "238210", "541330", "541512", "541513", "541618"
]

def get_db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def log_event(action, details, outcome="ok", actor="system"):
    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO events (actor, action, details, outcome) VALUES (?,?,?,?)",
        (actor, action, details, outcome)
    )
    conn.commit()
    conn.close()

def ensure_schema_upgrade():
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS source_cache (
        source TEXT,
        external_id TEXT,
        payload_json TEXT,
        fetched_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        PRIMARY KEY (source, external_id)
    )
    """)
    cur.execute("""
    CREATE UNIQUE INDEX IF NOT EXISTS idx_opps_source_external
    ON opportunities(source, external_id)
    """)
    conn.commit()
    conn.close()

def load_keywords():
    if os.path.exists("keywords.json"):
        with open("keywords.json", "r", encoding="utf-8") as f:
            return json.load(f)
    return DEFAULT_KEYWORDS

def load_naics():
    if os.path.exists("naics.json"):
        with open("naics.json", "r", encoding="utf-8") as f:
            return [str(x) for x in json.load(f)]
    return DEFAULT_NAICS

def normalize_external_id(source: str, url: str = "", title: str = "") -> str:
    base = (url or "") + "::" + (title or "")
    if not base.strip():
        base = f"{source}::{datetime.utcnow().isoformat()}"
    return hashlib.sha256(base.encode("utf-8")).hexdigest()[:32]

def upsert_cache(source: str, external_id: str, payload_json: str):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
    INSERT OR REPLACE INTO source_cache (source, external_id, payload_json)
    VALUES (?,?,?)
    """, (source, external_id, payload_json))
    conn.commit()
    conn.close()

def upsert_opportunity(op):
    """
    op keys:
      title, agency, source, solicitation_id, issue_date, due_date, category, url,
      budget, budget_published, my_costs, capital_outlay, summary, scope_of_work,
      requirements, poc, location, terms, critical_reqs, raw_text, ai_score,
      human_score, reasons, status, equipment_cost, labor_cost, admin_cost,
      total_cost, suggested_bid, profit_margin, contacts, submission_method,
      qna_deadline, prebid, prebid_required, set_aside, bonding, insurance,
      scope_summary, tech_requirements, external_id, system_type, coverage_goal,
      vendor, distributor, area_sqft, rf_notes, extra_json, status_reason,
      status_notes, updated_at
    """
    required = ["source", "title"]
    for r in required:
        if r not in op:
            raise ValueError(f"Missing required field: {r}")
    external_id = op.get("external_id") or normalize_external_id(op["source"], op.get("url", ""), op.get("title", ""))
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
        INSERT OR IGNORE INTO opportunities
        (title, agency, source, solicitation_id, issue_date, due_date, category, url,
         budget, budget_published, my_costs, capital_outlay, summary, scope_of_work,
         requirements, poc, location, terms, critical_reqs, raw_text, ai_score,
         human_score, reasons, status, equipment_cost, labor_cost, admin_cost,
         total_cost, suggested_bid, profit_margin, contacts, submission_method,
         qna_deadline, prebid, prebid_required, set_aside, bonding, insurance,
         scope_summary, tech_requirements, external_id, system_type, coverage_goal,
         vendor, distributor, area_sqft, rf_notes, extra_json, status_reason,
         status_notes, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        op.get("title", ""),
        op.get("agency", ""),
        op.get("source", ""),
        op.get("solicitation_id", ""),
        op.get("issue_date", ""),
        op.get("due_date", ""),
        op.get("category", ""),
        op.get("url", ""),
        op.get("budget", None),
        op.get("budget_published", None),
        op.get("my_costs", None),
        op.get("capital_outlay", None),
        op.get("summary", ""),
        op.get("scope_of_work", ""),
        op.get("requirements", ""),
        op.get("poc", ""),
        op.get("location", ""),
        op.get("terms", ""),
        op.get("critical_reqs", ""),
        op.get("raw_text", ""),
        op.get("ai_score", None),
        op.get("human_score", None),
        op.get("reasons", ""),
        op.get("status", "Open"),
        op.get("equipment_cost", None),
        op.get("labor_cost", None),
        op.get("admin_cost", None),
        op.get("total_cost", None),
        op.get("suggested_bid", None),
        op.get("profit_margin", None),
        op.get("contacts", ""),
        op.get("submission_method", ""),
        op.get("qna_deadline", ""),
        op.get("prebid", ""),
        op.get("prebid_required", ""),
        op.get("set_aside", ""),
        op.get("bonding", ""),
        op.get("insurance", ""),
        op.get("scope_summary", ""),
        op.get("tech_requirements", ""),
        op.get("external_id", external_id),
        op.get("system_type", None),
        op.get("coverage_goal", None),
        op.get("vendor", None),
        op.get("distributor", None),
        op.get("area_sqft", None),
        op.get("rf_notes", None),
        op.get("extra_json", "{}"),
        op.get("status_reason", ""),
        op.get("status_notes", ""),
        op.get("updated_at", "")
    ))
    conn.commit()
    conn.close()
    return external_id