import sqlite3

DB_FILE = "opportunities.db"
conn = sqlite3.connect(DB_FILE)
cur = conn.cursor()

new_cols = [
    ("scope_summary", "TEXT"),
    ("tech_requirements", "TEXT")
]

for col, col_type in new_cols:
    try:
        cur.execute(f"ALTER TABLE opportunities ADD COLUMN {col} {col_type}")
        print(f"✅ Added column: {col}")
    except sqlite3.OperationalError:
        print(f"ℹ Column {col} already exists, skipping.")

conn.commit()
conn.close()
