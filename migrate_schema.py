import sqlite3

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

conn = sqlite3.connect("opportunities.db")
cur = conn.cursor()

cur.execute("PRAGMA table_info(opportunities)")
existing = [r[1] for r in cur.fetchall()]

for col, dtype in REQUIRED_COLUMNS.items():
    if col not in existing:
        cur.execute(f"ALTER TABLE opportunities ADD COLUMN {col} {dtype}")
        print(f"✅ Added column: {col}")

conn.commit()
conn.close()
print("✅ Schema migration complete.")
