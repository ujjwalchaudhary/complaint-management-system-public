import sqlite3
conn = sqlite3.connect(r'C:\mimo\ang.db')
c = conn.cursor()

c.execute("SELECT COUNT(*) FROM complaints WHERE quarter='Q1' AND UPPER(status)='OPEN'")
open_count = c.fetchone()[0]

c.execute("SELECT COUNT(*) FROM complaints WHERE quarter='Q1' AND UPPER(status)='CLOSED'")
closed_count = c.fetchone()[0]

c.execute("SELECT COUNT(*) FROM complaints WHERE quarter='Q1'")
total = c.fetchone()[0]

print(f"Q1 Total:   {total}")
print(f"Q1 Closed:  {closed_count}")
print(f"Q1 OPEN:    {open_count}")
print(f"Q1 Other:   {total - closed_count - open_count}")

# Breakdown by bank for open Q1
print("\nOpen Q1 by bank:")
c.execute("SELECT bank_name, COUNT(*) FROM complaints WHERE quarter='Q1' AND UPPER(status)='OPEN' GROUP BY bank_name ORDER BY COUNT(*) DESC")
for row in c.fetchall():
    print(f"  {row[0]}: {row[1]}")

conn.close()
