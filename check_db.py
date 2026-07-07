import sqlite3
conn = sqlite3.connect(r'C:\mimo\ang.db')
c = conn.cursor()
tables = [r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()]
print("TABLES:", tables)
print("COMPLAINTS:", c.execute("SELECT COUNT(*) FROM complaints").fetchone()[0])
print("CLOSED:", c.execute("SELECT COUNT(*) FROM complaints WHERE status='CLOSED'").fetchone()[0])
print("OPEN:", c.execute("SELECT COUNT(*) FROM complaints WHERE status IS NULL OR status != 'CLOSED'").fetchone()[0])
print("MASTERDATA:", c.execute("SELECT COUNT(*) FROM masterdata").fetchone()[0])
print()
print("LAST 5:")
for r in c.execute("SELECT complaint_no, bank_name, sol_id, status, quarter FROM complaints ORDER BY id DESC LIMIT 5").fetchall():
    print(r)
print()
print("BY QUARTER:")
for r in c.execute("SELECT quarter, COUNT(*) FROM complaints GROUP BY quarter").fetchall():
    print(r)
conn.close()
