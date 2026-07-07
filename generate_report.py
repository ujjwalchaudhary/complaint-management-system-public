import sqlite3
import os
from datetime import datetime, date

DB = r"C:\mimo\ang.db"
REPORT_DIR = r"C:\mimo\weekly_reports"
TODAY = datetime.now().date()

os.makedirs(REPORT_DIR, exist_ok=True)

conn = sqlite3.connect(DB)
conn.row_factory = sqlite3.Row

rows = conn.execute("""
    SELECT complaint_no, bank_name, sol_id, zonal_manager, received_date,
           tentative_date, state, city, nature_fault, status
    FROM complaints
    WHERE status = 'OPEN' OR status IS NULL
    ORDER BY zonal_manager, received_date
""").fetchall()

managers = {}
for r in rows:
    mgr = (r["zonal_manager"] or "UNASSIGNED").strip()
    if mgr == "None" or mgr == "":
        mgr = "UNASSIGNED"
    if mgr not in managers:
        managers[mgr] = []

    recv_str = r["received_date"] or ""
    days = 0
    if recv_str:
        try:
            recv_dt = datetime.strptime(recv_str[:10], "%Y-%m-%d").date()
            days = (TODAY - recv_dt).days
        except:
            days = 0

    managers[mgr].append({
        "comp_no": r["complaint_no"],
        "bank": r["bank_name"] or "",
        "sol": str(r["sol_id"] or "").replace(".0", ""),
        "state": r["state"] or "",
        "city": r["city"] or "",
        "fault": r["nature_fault"] or "",
        "received": recv_str[:10],
        "days": days,
    })

sorted_mgrs = sorted(managers.items(), key=lambda x: -len(x[1]))

total = len(rows)
mgr_summary = []
for mgr, complaints in sorted_mgrs:
    count = len(complaints)
    overdue = sum(1 for c in complaints if c["days"] > 3)
    oldest = max(c["days"] for c in complaints) if complaints else 0
    mgr_summary.append((mgr, count, overdue, oldest, complaints))

overdue_total = sum(s[2] for s in mgr_summary)

# Generate Excel files for each manager
import csv
excel_files = {}
for mgr, count, overdue, oldest, complaints in mgr_summary:
    safe_name = mgr.replace(" ", "_").replace("/", "_")[:20]
    filename = f"{safe_name}_complaints.csv"
    filepath = os.path.join(REPORT_DIR, filename)
    complaints.sort(key=lambda x: -x["days"])
    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["#", "Complaint No", "Bank", "SOL", "State", "City", "Fault", "Received", "Days Pending"])
        for i, c in enumerate(complaints, 1):
            writer.writerow([i, c["comp_no"], c["bank"], c["sol"], c["state"], c["city"], c["fault"], c["received"], c["days"]])
    excel_files[mgr] = filename

# Generate HTML report
html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>ANG Complaint Summary Report</title>
<style>
body {{ font-family: 'Segoe UI', sans-serif; margin: 15px; color: #333; background: #f5f5f5; font-size: 13px; }}
h1 {{ color: #1a237e; border-bottom: 3px solid #1a237e; padding-bottom: 8px; font-size: 18px; margin-bottom: 10px; }}
.cards {{ display: flex; gap: 12px; margin-bottom: 15px; flex-wrap: wrap; }}
.card {{ background: white; border-radius: 8px; padding: 12px 18px; flex: 1; min-width: 140px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); text-align: center; }}
.card .num {{ font-size: 28px; font-weight: 700; }}
.card .label {{ font-size: 11px; color: #888; margin-top: 2px; }}
.card.open .num {{ color: #e65100; }}
.card.overdue .num {{ color: #c62828; }}
.card.total .num {{ color: #1565c0; }}
.card.mgrs .num {{ color: #2e7d32; }}
.top5 {{ background: white; border-radius: 8px; padding: 12px; margin-bottom: 15px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); }}
.top5 h3 {{ margin: 0 0 8px 0; font-size: 13px; color: #1a237e; }}
.top5 table {{ font-size: 11px; }}
.top5 th {{ background: #e8eaf6; color: #333; padding: 4px 8px; }}
table {{ border-collapse: collapse; width: 100%; font-size: 12px; }}
th {{ background: #1a237e; color: white; padding: 5px 8px; text-align: left; font-size: 11px; }}
td {{ padding: 4px 8px; border-bottom: 1px solid #e0e0e0; }}
tr.summary-row {{ background: white; cursor: pointer; }}
tr.summary-row:hover {{ background: #e8eaf6; }}
.red {{ color: #c62828; font-weight: bold; }}
.orange {{ color: #e65100; font-weight: bold; }}
.green {{ color: #2e7d32; font-weight: bold; }}
.total-row {{ background: #1a237e; color: white; font-weight: bold; }}
.total-row td {{ color: white; }}
details {{ margin: 0; }}
details summary {{ list-style: none; cursor: pointer; padding: 4px 8px; background: #f0f4f8; border-bottom: 1px solid #e0e0e0; font-size: 11px; color: #555; }}
details summary:hover {{ background: #e3f2fd; }}
details summary::-webkit-details-marker {{ display: none; }}
details summary::before {{ content: "\\25B6"; margin-right: 6px; font-size: 9px; }}
details[open] summary::before {{ content: "\\25BC"; }}
.detail-table {{ margin: 0; }}
.detail-table th {{ background: #5c6bc0; font-size: 10px; padding: 3px 6px; }}
.detail-table td {{ font-size: 10px; padding: 3px 6px; }}
.download-btn {{ background: #1565c0; color: white; padding: 2px 8px; border-radius: 4px; text-decoration: none; font-size: 10px; margin-left: 8px; }}
.download-btn:hover {{ background: #0d47a1; }}
.footer {{ margin-top: 15px; color: #888; font-size: 10px; text-align: center; }}
</style>
</head>
<body>
<h1>ANG India - Weekly Complaint Summary</h1>

<div class="cards">
<div class="card total"><div class="num">{total}</div><div class="label">Total Open</div></div>
<div class="card overdue"><div class="num">{overdue_total}</div><div class="label">Overdue (3+ days)</div></div>
<div class="card mgrs"><div class="num">{len(managers)}</div><div class="label">Zonal Managers</div></div>
</div>

<div class="top5">
<h3>All Managers Summary</h3>
<table>
<tr><th>#</th><th>Manager</th><th>Open</th><th>Overdue</th><th>Oldest</th></tr>
"""

for i, (mgr, count, overdue, oldest, _) in enumerate(mgr_summary, 1):
    html += f"<tr><td>{i}</td><td><b>{mgr}</b></td><td>{count}</td>"
    html += f'<td class="red">{overdue}</td>' if overdue else f"<td>{overdue}</td>"
    html += f'<td class="red">{oldest}d</td>' if oldest > 7 else f'<td class="orange">{oldest}d</td>' if oldest > 3 else f"<td>{oldest}d</td>"
    html += "</tr>\n"

html += f"""<tr class="total-row"><td></td><td><b>TOTAL</b></td><td><b>{total}</b></td><td><b>{overdue_total}</b></td><td></td></tr>
</table>
</div>

<h3 style="color:#1a237e;margin-bottom:8px;">All Managers - Click to Expand</h3>
<table>
<tr><th>#</th><th>Zonal Manager</th><th>Open</th><th>Overdue</th><th>Oldest</th></tr>
"""

for i, (mgr, count, overdue, oldest, complaints) in enumerate(mgr_summary, 1):
    mgr_id = f"mgr_{i}"
    csv_file = excel_files[mgr]
    html += f'<tr class="summary-row" onclick="document.getElementById(\'{mgr_id}\').toggleAttribute(\'open\')">'
    html += f"<td>{i}</td><td><b>{mgr}</b> <a class='download-btn' href='#' onclick=\"downloadCSV('{mgr_id}');return false;\">Download Excel</a></td><td>{count}</td>"
    html += f'<td class="red">{overdue}</td>' if overdue else f"<td>{overdue}</td>"
    html += f'<td class="red">{oldest}d</td>' if oldest > 7 else f'<td class="orange">{oldest}d</td>' if oldest > 3 else f"<td>{oldest}d</td>"
    html += "</tr>\n"

    complaints.sort(key=lambda x: -x["days"])

    html += f'<tr><td colspan="5" style="padding:0;border:none;"><details id="{mgr_id}"><summary>View {count} complaints</summary>'
    html += '<table class="detail-table"><tr><th>#</th><th>Comp No</th><th>Bank</th><th>SOL</th><th>City</th><th>Fault</th><th>Recvd</th><th>Days</th></tr>'
    for j, c in enumerate(complaints, 1):
        dc = "red" if c["days"] > 7 else ("orange" if c["days"] > 3 else "green")
        html += f'<tr><td>{j}</td><td><b>{c["comp_no"]}</b></td><td>{c["bank"][:12]}</td><td>{c["sol"]}</td><td>{c["city"][:12]}</td><td>{c["fault"][:30]}</td><td>{c["received"]}</td><td class="{dc}">{c["days"]}</td></tr>'
    html += '</table></details></td></tr>\n'

html += f'<tr class="total-row"><td></td><td><b>TOTAL</b></td><td><b>{total}</b></td><td><b>{overdue_total}</b></td><td></td></tr>\n'
html += "</table>\n\n"

# Build embedded CSV data as JS variable
html += "<script>\nvar csvData = {\n"
for mgr, count, overdue, oldest, complaints in mgr_summary:
    safe_key = mgr.replace("'", "\\'")
    csv_lines = ["Comp No,Bank,SOL,State,City,Fault,Received,Days Pending"]
    complaints.sort(key=lambda x: -x["days"])
    for c in complaints:
        row = f"{c['comp_no']},{c['bank']},{c['sol']},{c['state']},{c['city']},{c['fault']},{c['received']},{c['days']}"
        csv_lines.append(row)
    csv_content = "\\n".join(csv_lines)
    html += f"  '{safe_key}': \"{csv_content}\",\n"
html += """};

function downloadCSV(mgrId) {
  var mgrName = document.querySelector('#' + mgrId).closest('tr').querySelector('b').textContent;
  var data = csvData[mgrName];
  if (!data) { alert('No data for ' + mgrName); return; }
  var BOM = '\\uFEFF';
  var blob = new Blob([BOM + data], {type: 'text/csv;charset=utf-8;'});
  var url = URL.createObjectURL(blob);
  var a = document.createElement('a');
  a.href = url;
  a.download = mgrName.replace(/ /g, '_') + '_complaints.csv';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
</script>

"""

html += f"""
<div class="footer">
ANG Complaint System | {datetime.now().strftime('%d-%b-%Y %H:%M')} | ujjwal@angindia.in
</div>
</body></html>
"""

with open(r"C:\mimo\weekly_report.html", "w", encoding="utf-8") as f:
    f.write(html)

# Store snapshot in database
conn2 = sqlite3.connect(DB)
conn2.execute("""CREATE TABLE IF NOT EXISTS report_snapshots (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    report_date TEXT NOT NULL,
    total_open INTEGER,
    overdue_count INTEGER,
    managers_json TEXT,
    html_path TEXT,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
)""")
import json
managers_data = [{"name": m, "open": c, "overdue": o, "oldest_days": d} for m, c, o, d, _ in mgr_summary]
conn2.execute(
    "INSERT INTO report_snapshots (report_date, total_open, overdue_count, managers_json, html_path) VALUES (?, ?, ?, ?, ?)",
    (TODAY.strftime("%Y-%m-%d"), total, overdue_total, json.dumps(managers_data), r"C:\mimo\weekly_report.html")
)
conn2.commit()
conn2.close()

print(f"Report: {total} open | {overdue_total} overdue | {len(managers)} managers")
print(f"HTML: C:\\mimo\\weekly_report.html")
print(f"Excel files: C:\\mimo\\weekly_reports\\ ({len(excel_files)} files)")

conn.close()
