import sqlite3
import os
import subprocess
from flask import Flask, jsonify, render_template_string, request

app = Flask(__name__)
DB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ang.db")

def query(sql, params=()):
    conn = sqlite3.connect(DB, timeout=5)
    conn.row_factory = sqlite3.Row
    rows = conn.execute(sql, params).fetchall()
    conn.close()
    return [dict(r) for r in rows]

def scalar(sql, params=()):
    conn = sqlite3.connect(DB, timeout=5)
    val = conn.execute(sql, params).fetchone()[0]
    conn.close()
    return val

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>ANG Complaint Dashboard</title>
<style>
* { margin:0; padding:0; box-sizing:border-box; }
body { font-family:'Segoe UI',sans-serif; background:#f0f2f5; color:#333; }
.header { background:linear-gradient(135deg,#1a237e,#283593); color:#fff; padding:20px 30px; display:flex; justify-content:space-between; align-items:center; }
.header h1 { font-size:22px; }
.header-right { display:flex; gap:10px; align-items:center; }
.live-dot { width:10px; height:10px; background:#4caf50; border-radius:50%; animation:pulse 1.5s infinite; display:inline-block; }
@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.3} }
.header span { font-size:12px; opacity:.7; }
.btn { padding:8px 16px; border:none; border-radius:6px; cursor:pointer; font-size:12px; font-weight:600; }
.btn-sync { background:#ff9800; color:#fff; }
.btn-sync:hover { background:#f57c00; }
.cards { display:grid; grid-template-columns:repeat(4,1fr); gap:14px; padding:20px 30px; }
.card { background:#fff; border-radius:10px; padding:18px; box-shadow:0 2px 8px rgba(0,0,0,.07); text-align:center; transition:transform .15s; }
.card:hover { transform:translateY(-2px); }
.card .num { font-size:30px; font-weight:700; }
.card .label { font-size:12px; color:#888; margin-top:4px; }
.card.open .num { color:#e65100; }
.card.closed .num { color:#2e7d32; }
.card.overdue .num { color:#c62828; }
.card.total .num { color:#1565c0; }
.section { padding:0 30px 20px; }
.section h2 { font-size:15px; margin-bottom:10px; color:#555; }
table { width:100%; border-collapse:collapse; background:#fff; border-radius:8px; overflow:hidden; box-shadow:0 1px 4px rgba(0,0,0,.06); }
th { background:#e8eaf6; padding:10px 12px; text-align:left; font-size:11px; text-transform:uppercase; color:#666; }
td { padding:8px 12px; border-bottom:1px solid #f0f0f0; font-size:13px; }
tr:hover { background:#f5f5ff; }
.status-open { color:#e65100; font-weight:600; }
.status-closed { color:#2e7d32; font-weight:600; }
.bar-bg { width:100%; background:#eee; border-radius:4px; height:8px; }
.bar-fill { height:8px; border-radius:4px; background:#4caf50; transition:width .5s; }
.grid-2 { display:grid; grid-template-columns:1fr 1fr; gap:16px; }
.toast { position:fixed; bottom:20px; right:20px; background:#333; color:#fff; padding:10px 20px; border-radius:8px; font-size:13px; display:none; z-index:999; }
.toast.show { display:block; animation:fadeInOut 2s; }
@keyframes fadeInOut { 0%{opacity:0} 10%{opacity:1} 80%{opacity:1} 100%{opacity:0} }
#lastUpdate { font-size:11px; opacity:.6; }
</style>
</head>
<body>
<div class="header">
  <div>
    <h1>ANG India - Complaint Dashboard</h1>
    <span id="lastUpdate">Loading...</span>
  </div>
  <div class="header-right">
    <span class="live-dot"></span>
    <span>LIVE</span>
    <button class="btn btn-sync" onclick="syncDB()">Sync Excel</button>
  </div>
</div>

<div class="cards">
  <div class="card total"><div class="num" id="v-total">-</div><div class="label">Total Complaints</div></div>
  <div class="card open"><div class="num" id="v-open">-</div><div class="label">Open</div></div>
  <div class="card closed"><div class="num" id="v-closed">-</div><div class="label">Closed</div></div>
  <div class="card overdue"><div class="num" id="v-overdue">-</div><div class="label">Overdue (TAT Breach)</div></div>
</div>

<div class="section">
  <h2>Complaints by Bank</h2>
  <table id="bankTable">
    <tr><th>Bank</th><th>Total</th><th>Open</th><th>Closed</th><th>Closure %</th><th style="width:180px">Progress</th></tr>
  </table>
</div>

<div class="section">
  <div class="grid-2">
    <div>
      <h2>Recent Complaints</h2>
      <table id="recentTable">
        <tr><th>Complaint No</th><th>Bank</th><th>SOL</th><th>Status</th><th>Date</th></tr>
      </table>
    </div>
    <div>
      <h2>Overdue Complaints</h2>
      <table id="overdueTable">
        <tr><th>Complaint No</th><th>Bank</th><th>SOL</th><th>Due Date</th></tr>
      </table>
    </div>
  </div>
</div>

<div class="section">
  <h2>Today's Activity</h2>
  <div class="cards" style="padding:0;">
    <div class="card"><div class="num" id="v-tlog">-</div><div class="label">Logged</div></div>
    <div class="card"><div class="num" id="v-tclose">-</div><div class="label">Closed</div></div>
    <div class="card"><div class="num" id="v-tskip">-</div><div class="label">Skipped</div></div>
    <div class="card"><div class="num" id="v-tremind">-</div><div class="label">Reminders</div></div>
  </div>
</div>

<div class="section">
  <h2>Database Info</h2>
  <div class="cards" style="padding:0;">
    <div class="card"><div class="num" id="v-md">-</div><div class="label">MasterData SOLs</div></div>
    <div class="card"><div class="num" id="v-miss">-</div><div class="label">Missing SOL Logs</div></div>
    <div class="card"><div class="num" id="v-dup">-</div><div class="label">Duplicate Logs</div></div>
    <div class="card"><div class="num" id="v-skip">-</div><div class="label">Skip Logs</div></div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
function toast(msg) {
  var t = document.getElementById('toast');
  t.textContent = msg;
  t.className = 'toast show';
  setTimeout(function(){ t.className = 'toast'; }, 2500);
}

function setText(id, val) { document.getElementById(id).textContent = val; }

function refresh() {
  fetch('/api/dashboard').then(function(r){ return r.json(); }).then(function(d) {
    setText('v-total', d.total.toLocaleString());
    setText('v-open', d.open_c.toLocaleString());
    setText('v-closed', d.closed_c.toLocaleString());
    setText('v-overdue', d.overdue_c.toLocaleString());
    setText('v-tlog', d.today_log);
    setText('v-tclose', d.today_close);
    setText('v-tskip', d.today_skip);
    setText('v-tremind', d.today_remind);
    setText('v-md', d.md_total.toLocaleString());
    setText('v-miss', d.missing_count.toLocaleString());
    setText('v-dup', d.dup_count);
    setText('v-skip', d.skip_count);
    setText('lastUpdate', 'Last updated: ' + new Date().toLocaleTimeString());

    var bt = document.getElementById('bankTable');
    bt.innerHTML = '<tr><th>Bank</th><th>Total</th><th>Open</th><th>Closed</th><th>Closure %</th><th style="width:180px">Progress</th></tr>';
    d.banks.forEach(function(b) {
      bt.innerHTML += '<tr><td>' + b.bank_name + '</td><td><b>' + b.cnt + '</b></td><td class="status-open">' + b.open_c + '</td><td class="status-closed">' + b.closed_c + '</td><td>' + b.pct + '%</td><td><div class="bar-bg"><div class="bar-fill" style="width:' + b.pct + '%"></div></div></td></tr>';
    });

    var rt = document.getElementById('recentTable');
    rt.innerHTML = '<tr><th>Complaint No</th><th>Bank</th><th>SOL</th><th>Status</th><th>Date</th></tr>';
    d.recent.forEach(function(r) {
      var cls = r.status === 'CLOSED' ? 'status-closed' : 'status-open';
      rt.innerHTML += '<tr><td><b>' + r.complaint_no + '</b></td><td>' + (r.bank_name||'').substring(0,15) + '</td><td>' + r.sol_id + '</td><td class="' + cls + '">' + r.status + '</td><td>' + (r.received_date||'').substring(0,10) + '</td></tr>';
    });

    var ot = document.getElementById('overdueTable');
    ot.innerHTML = '<tr><th>Complaint No</th><th>Bank</th><th>SOL</th><th>Due Date</th></tr>';
    d.overdue.forEach(function(r) {
      ot.innerHTML += '<tr><td><b>' + r.complaint_no + '</b></td><td>' + (r.bank_name||'').substring(0,15) + '</td><td>' + r.sol_id + '</td><td class="status-open">' + (r.tentative_date||'').substring(0,10) + '</td></tr>';
    });
  }).catch(function(e) { console.error('Refresh error:', e); });
}

function syncDB() {
  toast('Syncing from Excel...');
  fetch('/api/sync', {method:'POST'}).then(function(r){ return r.json(); }).then(function(d) {
    toast(d.message);
    refresh();
  }).catch(function(e) { toast('Sync failed'); });
}

refresh();
setInterval(refresh, 5000);
</script>
</body>
</html>"""

@app.route("/")
def index():
    return render_template_string(HTML)

@app.route("/api/dashboard")
def api_dashboard():
    from datetime import datetime
    today = datetime.now().strftime("%Y-%m-%d")

    total = scalar("SELECT COUNT(*) FROM complaints")
    open_c = scalar("SELECT COUNT(*) FROM complaints WHERE status='OPEN'")
    closed_c = scalar("SELECT COUNT(*) FROM complaints WHERE status='CLOSED'")
    overdue_c = scalar("SELECT COUNT(*) FROM complaints WHERE status='OPEN' AND tentative_date < date('now')")

    banks = query(
        "SELECT bank_name, COUNT(*) as cnt, "
        "SUM(CASE WHEN status='OPEN' THEN 1 ELSE 0 END) as open_c, "
        "SUM(CASE WHEN status='CLOSED' THEN 1 ELSE 0 END) as closed_c, "
        "ROUND(100.0*SUM(CASE WHEN status='CLOSED' THEN 1 ELSE 0 END)/COUNT(*),1) as pct "
        "FROM complaints GROUP BY bank_name ORDER BY cnt DESC"
    )

    recent = query(
        "SELECT complaint_no, bank_name, sol_id, status, received_date "
        "FROM complaints ORDER BY received_date DESC LIMIT 10"
    )

    overdue = query(
        "SELECT complaint_no, bank_name, sol_id, tentative_date "
        "FROM complaints WHERE status='OPEN' AND tentative_date < date('now') "
        "ORDER BY tentative_date ASC LIMIT 10"
    )

    today_log = scalar(
        "SELECT COUNT(*) FROM complaints WHERE "
        "received_date LIKE ? OR received_date LIKE ? OR received_date LIKE ?",
        (today+"%", "02-Jul%", "2-Jul%")
    )
    today_close = scalar(
        "SELECT COUNT(*) FROM complaints WHERE status='CLOSED' AND ("
        "close_date LIKE ? OR close_date LIKE ? OR close_date LIKE ? OR close_date LIKE ?)",
        (today+"%", "02-Jul%", "2-Jul%", "%Jul 2%")
    )
    today_skip = scalar("SELECT COUNT(*) FROM skip_log WHERE logged_at LIKE ?", (today+"%",))
    today_remind = scalar("SELECT COUNT(*) FROM reminder_log WHERE action='REMINDER_SENT' AND logged_at LIKE ?", (today+"%",))

    md_total = scalar("SELECT COUNT(*) FROM masterdata")
    missing_count = scalar("SELECT COUNT(*) FROM missing_sol_log")
    dup_count = scalar("SELECT COUNT(*) FROM duplicate_log")
    skip_count = scalar("SELECT COUNT(*) FROM skip_log")

    return jsonify({
        "total": total, "open_c": open_c, "closed_c": closed_c, "overdue_c": overdue_c,
        "banks": banks, "recent": recent, "overdue": overdue,
        "today_log": today_log, "today_close": today_close,
        "today_skip": today_skip, "today_remind": today_remind,
        "md_total": md_total, "missing_count": missing_count,
        "dup_count": dup_count, "skip_count": skip_count,
    })

@app.route("/api/sync", methods=["POST"])
def api_sync():
    try:
        migrate_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "migrate.py")
        result = subprocess.run(
            ["C:\\python314\\python.exe", "-u", migrate_path],
            capture_output=True, text=True, timeout=120,
            cwd=os.path.dirname(os.path.abspath(__file__))
        )
        output = result.stdout[-500:] if result.stdout else ""
        return jsonify({"status": "ok", "message": "Sync complete. " + output.strip().split(chr(10))[-1]})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)})

if __name__ == "__main__":
    print("=" * 50)
    print("  ANG Dashboard: http://localhost:5000")
    print("  Auto-refresh: every 5 seconds (JS fetch)")
    print("=" * 50)
    app.run(host="0.0.0.0", port=5000, debug=False)
