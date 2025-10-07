import sqlite3

conn = sqlite3.connect("opportunities.db")
with open("backup.sql", "w") as f:
    for line in conn.iterdump():
        f.write(f"{line}\n")
conn.close()