# seed_2025_10_03_leads.py
from app import init_db, ingest_opportunity

init_db()

items = [
    # FEDERAL — DAS
    {
        "title": "DAS Installation – Buildings 837 & 851",
        "agency": "U.S. Federal (SAM.gov)",
        "source": "Lead Sweep",
        "issue_date": "",
        "due_date": "TBD",
        "url": "",
        "category": "DAS / In-Building Cellular",
        "budget": None,
        "status": "Open - Verify",
        "contacts": "",
        "submission_method": "SAM.gov (likely electronic)",
        "qna_deadline": "TBD",
        "prebid": "",
        "prebid_required": "N/A",
        "set_aside": "TBD",
        "bonding": "TBD",
        "insurance": "TBD",
        "scope_summary": "Design & install multi-carrier DAS across two federal buildings (listed as '1 Lot').",
        "tech_requirements": "Neutral-host DAS, multi-carrier support; possible public safety BDA.",
        "external_id": "FED-BLD-837-851-DAS"
    },

    # TEXAS — POTS
    {
        "title": "TMD Statewide Analog POTS Conversion Project",
        "agency": "Texas (TMD / Statewide)",
        "source": "Lead Sweep",
        "issue_date": "",
        "due_date": "TBD (likely Oct)",
        "url": "",
        "category": "POTS Replacement / Analog Modernization",
        "budget": None,
        "status": "Open - Verify",
        "contacts": "",
        "submission_method": "BidNet (likely electronic)",
        "qna_deadline": "TBD",
        "prebid": "",
        "prebid_required": "N/A",
        "set_aside": "TBD",
        "bonding": "State terms (TBD)",
        "insurance": "State terms (TBD)",
        "scope_summary": "Statewide migration from analog POTS to cellular/VoIP for alarms, elevators, fax, E911 lines.",
        "tech_requirements": "POTS-in-a-box, FXS/ATA, LTE/5G failover, battery backup.",
        "external_id": "TX-TMD-POTS-STATEWIDE-2025"
    },

    # SEATTLE — POTS
    {
        "title": "City of Seattle — POTS Modernization",
        "agency": "City of Seattle, WA",
        "source": "Lead Sweep",
        "issue_date": "",
        "due_date": "TBD",
        "url": "",
        "category": "POTS Replacement / Analog Modernization",
        "budget": None,
        "status": "Open - Verify",
        "contacts": "",
        "submission_method": "OpenGov / PlanetBids (TBD)",
        "qna_deadline": "TBD",
        "prebid": "",
        "prebid_required": "N/A",
        "set_aside": "TBD",
        "bonding": "Municipal terms (TBD)",
        "insurance": "Municipal terms (TBD)",
        "scope_summary": "Citywide migration of legacy analog lines to cellular/VoIP alternatives for public facilities.",
        "tech_requirements": "FXS/ATA, elevator/fire dialers, LTE/5G redundancy, 8+ hr battery.",
        "external_id": "SEA-POTS-MOD-2025"
    },
]

for it in items:
    opp_id = ingest_opportunity(it, score=60 if "POTS" in it["category"] else 50)
    print(f"✅ Inserted {it['title']} as ID {opp_id}")
