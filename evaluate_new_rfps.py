# -*- coding: utf-8 -*-
"""
Phase 2 - BidSense Auto-Scoring Engine
--------------------------------------
This module reads unscored opportunities and generates a bid_score
based on keywords, NAICS codes, and strategic priorities (DAS, POTS, etc.)
"""

import sqlite3
import re

DB_FILE = "opportunities.db"

# Weighted keyword groups by priority sector
KEYWORD_WEIGHTS = {
    "DAS": ["distributed antenna", "neutral host", "bda", "signal booster", "in-building wireless"],
    "POTS": ["analog replacement", "pots", "fxs", "ata", "voip", "elevator", "fire panel", "alarm"],
    "NETWORK": ["fiber", "cat6", "wifi", "network infrastructure"],
    "GOV": ["usps", "city", "county", "school district", "university"],
    "SECURITY": ["fire", "911", "emergency", "safety", "resilient"]
}

NAICS_PRIORITY = {
    "517312": 10,  # Wireless Telecom Carriers
    "238210": 9,   # Electrical Contractors
    "541519": 8,   # Other Computer Related Services
    "334220": 7,   # Radio and TV Equipment
    "517911": 6    # Telecom Resellers
}

def connect_db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def compute_score(text, naics):
    """Compute a weighted score for one RFP."""
    score = 0
    text = (text or "").lower()

    # Keyword scoring
    for category, keywords in KEYWORD_WEIGHTS.items():
        for kw in keywords:
            if re.search(rf"\b{re.escape(kw)}\b", text):
                score += 10

    # NAICS weighting
    if naics and naics.strip() in NAICS_PRIORITY:
        score += NAICS_PRIORITY[naics.strip()]

    # Cap score at 100
    return min(score, 100)

def evaluate_new_rfps():
    conn = connect_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT o.id, o.title, o.category, o.keywords, o.naics
        FROM opportunities o
        LEFT JOIN scores s ON o.id = s.opp_id
        WHERE s.opp_id IS NULL
    """)

    new_rows = cur.fetchall()
    if not new_rows:
        print("✅ No new unscored RFPs found.")
        conn.close()
        return

    print(f"🔍 Found {len(new_rows)} new unscored RFP(s)...")

    for row in new_rows:
        text = " ".join(filter(None, [row["title"], row["category"], row["keywords"]]))
        score = compute_score(text, row["naics"])
        cur.execute("INSERT INTO scores (opp_id, score) VALUES (?, ?)", (row["id"], score))
        print(f"✅ Scored '{row['title']}' → {score}")

    conn.commit()
    conn.close()
    print("✅ Auto-scoring complete.\n")

if __name__ == "__main__":
    evaluate_new_rfps()
