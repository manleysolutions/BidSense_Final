import sqlite3, os

DB_FILE = "opportunities.db"

def main():
    path = os.path.abspath(DB_FILE)
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    print("Using DB:", path)

    # Group candidates: prefer external_id; else (title, agency, due_date)
    cur.execute("SELECT id, external_id, title, agency, IFNULL(due_date,'') AS due_date FROM opportunities")
    rows = cur.fetchall()

    groups = {}
    for r in rows:
        if r["external_id"]:
            key = ("E", r["external_id"])
        else:
            key = ("T", (r["title"] or "").strip().lower(),
                        (r["agency"] or "").strip().lower(),
                        (r["due_date"] or "").strip())
        groups.setdefault(key, []).append(r["id"])

    dup_groups = {k: v for k, v in groups.items() if len(v) > 1}
    print(f"Found {len(dup_groups)} duplicate groups.")

    deleted = 0
    merged_scores = 0

    for key, ids in dup_groups.items():
        ids = sorted(ids)               # keep the oldest id
        keep_id, *dups = ids            # <- correct destructuring
        # Get current best score on the keeper
        cur.execute("SELECT score FROM scores WHERE opp_id=?", (keep_id,))
        keep_scores = [r["score"] for r in cur.fetchall() if r["score"] is not None]
        keep_best = max(keep_scores) if keep_scores else None

        for d in dups:
            # Move attachments & corrections
            cur.execute("UPDATE attachments SET opp_id=? WHERE opp_id=?", (keep_id, d))
            cur.execute("UPDATE corrections SET opp_id=? WHERE opp_id=?", (keep_id, d))

            # Consolidate scores (keep highest)
            cur.execute("SELECT id, score FROM scores WHERE opp_id=?", (d,))
            for sid, s in [(r["id"], r["score"]) for r in cur.fetchall()]:
                if s is not None and (keep_best is None or s > keep_best):
                    # Put the better score on the keeper (single row strategy)
                    if keep_best is None:
                        cur.execute("INSERT INTO scores (opp_id, score) VALUES (?, ?)", (keep_id, int(s)))
                    else:
                        cur.execute("UPDATE scores SET score=? WHERE opp_id=?", (int(s), keep_id))
                    keep_best = s
                # Remove the duplicate score row
                cur.execute("DELETE FROM scores WHERE id=?", (sid,))
                merged_scores += 1

            # Remove the duplicate opportunity
            cur.execute("DELETE FROM opportunities WHERE id=?", (d,))
            deleted += 1

    # Uniqueness guards to prevent future duplicates
    cur.execute("""
        CREATE UNIQUE INDEX IF NOT EXISTS ux_opps_external_id
        ON opportunities(external_id) WHERE external_id IS NOT NULL
    """)
    cur.execute("""
        CREATE UNIQUE INDEX IF NOT EXISTS ux_opps_title_agency_due
        ON opportunities(title, agency, due_date) WHERE external_id IS NULL
    """)
    conn.commit()
    print(f"Deleted {deleted} duplicate rows; merged {merged_scores} score rows.")
    opps = cur.execute("SELECT COUNT(*) FROM opportunities").fetchone()[0]
    scores = cur.execute("SELECT COUNT(*) FROM scores").fetchone()[0]
    print(f"Now: opportunities={opps}, scores={scores}")

if __name__ == "__main__":
    main()
