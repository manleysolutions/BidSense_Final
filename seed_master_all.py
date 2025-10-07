# -*- coding: utf-8 -*-
"""
BidSense Master Seeder (Final Stable Version)
---------------------------------------------
Reads bidsense_all_rfps.csv and inserts rows into the opportunities
and scores tables in opportunities.db, ensuring all required columns exist.
"""

import csv
import sqlite3
import os
import datetime
import sys

# --- Console encoding fix for Windows ---
if sys.platform.startswith("win"):
    sys.stdout.reconfigure(encoding="utf-8")

DB_FILE = "opportunities.db"
CSV_FILE = "bidsense_all_rfps.csv"

def get_db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def ensure_columns():
    """Ensure that all required columns exist in the 'opportunities' table."""
    REQUIRED_COLUMNS = {
        "naics": "TEXT",
        "keywords": "TEXT",
        "bonding_insurance": "TEXT",
        "contact_name": "TEXT",
        "contact_email": "TEXT",
        "contact_phone": "TEXT",
        "source_link": "TEXT",
        "date_found": "TEXT"
    }

    conn = get_db()
    cur = conn.cursor()
    cur.execute("PRAGMA table_info(opportunities)")
    existing = [r[1] for r in cur.fetchall()]

    for col, dtype in REQUIRED_COLUMNS.items():
        if col not in existing:
            cur.execute(f"ALTER TABLE opportunities ADD COLUMN {col} {dtype}")
            print(f"✅ Added missing column: {col}")

    conn.commit()
    conn.close()

def insert_from_csv():
    """Load CSV and insert all RFPs into the database safely."""
    if not os.path.exists(CSV_FILE):
        print(f"❌ CSV file not found: {CSV_FILE}")
        return

    conn = get_db()
    cur = conn.cursor()

    with open(CSV_FILE, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            try:
                # Handle budget safely
                try:
                    budget = float(row["budget"])
                except (ValueError, TypeError):
                    budget = None

                # Insert opportunity
                cur.execute("""
                    INSERT INTO opportunities (
                        title, agency, source, issue_date, due_date, url, category,
                        budget, naics, keywords, bonding_insurance, contact_name,
                        contact_email, contact_phone, source_link, date_found
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    row.get("title"),
                    row.get("agency"),
                    row.get("source"),
                    row.get("issue_date"),
                    row.get("due_date"),
                    row.get("url"),
                    row.get("category"),
                    budget,
                    row.get("naics"),
                    row.get("keywords"),
                    row.get("bonding_insurance"),
                    row.get("contact_name"),
                    row.get("contact_email"),
                    row.get("contact_phone"),
                    row.get("source_link"),
                    row.get("date_found") or datetime.datetime.now().strftime("%Y-%m-%d")
                ))

                opp_id = cur.lastrowid

                # Safe bid_score parsing
                raw_score = row.get("bid_score", "")
                try:
                    score = int(raw_score)
                except (ValueError, TypeError):
                    score = 0

                cur.execute("INSERT INTO scores (opp_id, score) VALUES (?, ?)", (opp_id, score))

                print(f"✅ Inserted: {row.get('title', 'Untitled')} ({row.get('agency', 'Unknown')})")

            except Exception as e:
                print(f"⚠️ Error inserting row: {e}")

    conn.commit()
    conn.close()
    print("✅ Seeding complete.\n")

if __name__ == "__main__":
    ensure_columns()
    insert_from_csv()
