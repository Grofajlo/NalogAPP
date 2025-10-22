import sqlite3 as sq
conn = sq.connect("SSPEvidencija.db")
c = conn.cursor()
c.execute("PRAGMA table_info(Klijenti)")
for col in c.fetchall():
    print(col[1])
