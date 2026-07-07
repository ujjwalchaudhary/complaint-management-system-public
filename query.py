import sqlite3

DB = "ang.db"
c = sqlite3.connect(DB)
c.row_factory = sqlite3.Row

print("=" * 100)
print("  ANG Complaint Database - Query Tool")
print("=" * 100)

# Summary
total = c.execute("SELECT COUNT(*) FROM complaints").fetchone()[0]
open_count = c.execute("SELECT COUNT(*) FROM complaints WHERE status='OPEN'").fetchone()[0]
closed_count = c.execute("SELECT COUNT(*) FROM complaints WHERE status='CLOSED'").fetchone()[0]
print(f"\n  Total: {total}  |  Open: {open_count}  |  Closed: {closed_count}")

# Bank-wise breakdown
print("\n  --- Complaints by Bank ---")
banks = c.execute(
    "SELECT bank_name, COUNT(*) as cnt, "
    "SUM(CASE WHEN status='OPEN' THEN 1 ELSE 0 END) as open_c, "
    "SUM(CASE WHEN status='CLOSED' THEN 1 ELSE 0 END) as closed_c "
    "FROM complaints GROUP BY bank_name ORDER BY cnt DESC"
).fetchall()
for r in banks:
    bn = str(r["bank_name"])[:40]
    print(f"    {bn:<42} Total:{r['cnt']:>5}  Open:{r['open_c']:>5}  Closed:{r['closed_c']:>5}")

# Recent 20 complaints
print("\n  --- Last 20 Complaints ---")
rows = c.execute(
    "SELECT complaint_no, bank_name, sol_id, status, received_date, nature_fault "
    "FROM complaints ORDER BY received_date DESC LIMIT 20"
).fetchall()
for r in rows:
    cn = str(r["complaint_no"])[:28]
    bn = str(r["bank_name"])[:12]
    sol = str(r["sol_id"])[:8]
    st = str(r["status"])[:6]
    dt = str(r["received_date"])[:10]
    ft = str(r["nature_fault"])[:35]
    print(f"    {cn:<30} {bn:<14} {sol:<10} {st:<8} {dt:<12} {ft}")

# Open complaints overdue
print("\n  --- Open Complaints (Tentative Date Passed) ---")
overdue = c.execute(
    "SELECT complaint_no, bank_name, sol_id, tentative_date, received_date "
    "FROM complaints WHERE status='OPEN' AND tentative_date < date('now') "
    "ORDER BY tentative_date ASC LIMIT 20"
).fetchall()
for r in overdue:
    cn = str(r["complaint_no"])[:28]
    bn = str(r["bank_name"])[:14]
    sol = str(r["sol_id"])[:8]
    td = str(r["tentative_date"])[:10]
    print(f"    {cn:<30} {bn:<16} {sol:<10} Due: {td}")
if not overdue:
    print("    (none)")

# MasterData count
md = c.execute("SELECT COUNT(*) FROM masterdata").fetchone()[0]
print(f"\n  MasterData entries: {md}")

# Log counts
for tbl in ["processed_ids", "missing_sol_log", "duplicate_log", "audit_log", "skip_log", "closure_log", "reminder_log", "reminders_sent"]:
    cnt = c.execute(f"SELECT COUNT(*) FROM {tbl}").fetchone()[0]
    print(f"  {tbl:<25} {cnt:>6} rows")

c.close()
print("\n  Done.")
