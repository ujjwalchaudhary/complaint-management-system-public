# ══════════════════════════════════════════════════════════════════════════════
# migrate.py — Import Excel workbooks + TXT logs into SQLite (ang.db)
# RUN: python migrate.py
# Requires: Excel with COMPLAINTSQ*.xlsm and MASTERDATA.xlsx open
# ══════════════════════════════════════════════════════════════════════════════
import os
import sys
import sqlite3
import time
import win32com.client
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ang.db")
SCHEMA_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schema.sql")

from config import (
    COMPLAINTS_WB, MASTERDATA_WB, QUARTER_WB_NAMES,
    COL_COMPLAINT_NO, COL_BANK_NAME, COL_SOL_ID, COL_STATE, COL_CITY,
    COL_ADDRESS, COL_ZONAL_MANAGER, COL_RECEIVED_DATE, COL_NATURE_FAULT,
    COL_TENTATIVE_DATE, COL_ENGINEER_VISIT, COL_CLOSE_DATE, COL_STATUS,
    COL_CLOSE_REMARK, COL_SBI_SOL_BACKUP, COL_EMAIL_SOURCE,
    COL_MASTER_AMC_TYPE, PROCESSED_IDS_FILE,
    REMINDER_SENT_FILE, REMINDER_LAST_RUN_FILE,
)
from utils import norm_sol, norm_bank


# ── EXCEL HELPERS ──────────────────────────────────────────────────────────────
def get_excel():
    for _ in range(5):
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
            if xl:
                return xl
        except:
            pass
        time.sleep(2)
    return None


def find_wb(excel, name):
    for w in excel.Workbooks:
        if name.lower() in w.Name.lower():
            return w
    return None


def safe(val):
    if val is None:
        return None
    s = str(val).strip()
    if s in ("", "None", "0", "nan"):
        return None
    return s


# ── DATABASE SETUP ─────────────────────────────────────────────────────────────
def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    with open(SCHEMA_PATH, "r", encoding="utf-8") as f:
        conn.executescript(f.read())
    conn.commit()
    return conn


# ── MIGRATE MASTERDATA ─────────────────────────────────────────────────────────
def migrate_masterdata(conn, excel):
    wb = None
    for w in excel.Workbooks:
        if MASTERDATA_WB.lower() in w.Name.lower():
            wb = w
            break
    if not wb:
        print("  [SKIP] MasterData workbook not open.")
        return 0

    ws = wb.Sheets("Sheet1")
    last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    print(f"  MasterData: {last_row - 1} rows to import...")

    raw = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, COL_MASTER_AMC_TYPE)).Value

    rows = []
    for r in range(1, last_row):
        sol = safe(raw[r][0])
        if not sol:
            continue
        rows.append((
            sol,
            safe(raw[r][1] if len(raw[r]) > 1 else None),       # state
            safe(raw[r][2] if len(raw[r]) > 2 else None),       # city
            safe(raw[r][3] if len(raw[r]) > 3 else None),       # address
            safe(raw[r][4] if len(raw[r]) > 4 else None),       # bank_name
            safe(raw[r][5] if len(raw[r]) > 5 else None),       # zonal_manager
            safe(raw[r][6] if len(raw[r]) > 6 else None),       # atm_id
            safe(raw[r][COL_MASTER_AMC_TYPE - 1] if len(raw[r]) > COL_MASTER_AMC_TYPE - 1 else None),  # amc_type
        ))

    conn.executemany(
        "INSERT OR IGNORE INTO masterdata (sol_id, state, city, address, bank_name, zonal_manager, atm_id, amc_type) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        rows
    )
    conn.commit()
    print(f"  MasterData: {len(rows)} rows imported.")
    return len(rows)


# ── MIGRATE COMPLAINTS ────────────────────────────────────────────────────────
def migrate_complaints(conn, excel):
    total = 0
    for qname in QUARTER_WB_NAMES:
        wb = find_wb(excel, qname)
        if not wb:
            print(f"  [SKIP] {qname} not open.")
            continue

        quarter = "Q1"
        for q in ["Q1", "Q2", "Q3", "Q4"]:
            if q.lower() in qname.lower():
                quarter = q
                break

        for sh_idx in range(1, wb.Sheets.Count + 1):
            try:
                ws = wb.Sheets(sh_idx)
                sh_name = ws.Name
                if sh_name in ("MissingSOLs", "DuplicatesLog", "ClosureLog"):
                    continue

                last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
                if last_row < 2:
                    continue

                print(f"  {qname} -> {sh_name}: {last_row - 1} rows...")

                max_col = COL_EMAIL_SOURCE  # Col S = 19
                raw = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, max_col)).Value

                def fmt_date(val):
                    if val is None:
                        return None
                    if hasattr(val, "strftime"):
                        return val.strftime("%Y-%m-%d %H:%M:%S")
                    s = str(val).strip()
                    if s and s != "None":
                        return s
                    return None

                rows = []
                for r in range(1, last_row):
                    comp_no = safe(raw[r][0])
                    if not comp_no:
                        continue
                    rows.append((
                        comp_no,
                        safe(raw[r][1]),                          # bank_name
                        safe(raw[r][2]),                          # sol_id
                        safe(raw[r][3]),                          # state
                        safe(raw[r][4]),                          # city
                        safe(raw[r][5]),                          # address
                        safe(raw[r][6]),                          # zonal_manager
                        fmt_date(raw[r][7]),                      # received_date
                        safe(raw[r][8]),                          # nature_fault
                        fmt_date(raw[r][9]),                      # tentative_date
                        fmt_date(raw[r][10] if len(raw[r]) > 10 else None),  # engineer_visit
                        fmt_date(raw[r][13] if len(raw[r]) > 13 else None),  # close_date (col N)
                        safe(raw[r][14] if len(raw[r]) > 14 else None) or "OPEN",  # status (col O)
                        safe(raw[r][15] if len(raw[r]) > 15 else None),  # close_remark (col P)
                        safe(raw[r][17] if len(raw[r]) > 17 else None),  # sol_id_backup (col R)
                        safe(raw[r][18] if len(raw[r]) > 18 else None),  # email_source (col S)
                        quarter,
                    ))

                conn.executemany(
                    "INSERT INTO complaints "
                    "(complaint_no, bank_name, sol_id, state, city, address, zonal_manager, "
                    "received_date, nature_fault, tentative_date, engineer_visit, close_date, "
                    "status, close_remark, sol_id_backup, email_source, quarter) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) "
                    "ON CONFLICT(complaint_no) DO UPDATE SET "
                    "close_date = COALESCE(excluded.close_date, complaints.close_date), "
                    "close_remark = COALESCE(excluded.close_remark, complaints.close_remark), "
                    "engineer_visit = COALESCE(excluded.engineer_visit, complaints.engineer_visit), "
                    "status = CASE WHEN excluded.status = 'CLOSED' THEN 'CLOSED' ELSE complaints.status END",
                    rows
                )
                conn.commit()
                total += len(rows)
                print(f"    -> {len(rows)} imported.")

            except Exception as e:
                print(f"  Error on sheet {sh_name}: {e}")
                continue

    print(f"  Complaints: {total} rows imported total.")
    return total


# ── MIGRATE MISSING SOLS ──────────────────────────────────────────────────────
def migrate_missing_sols(conn, excel):
    total = 0
    for qname in QUARTER_WB_NAMES:
        wb = find_wb(excel, qname)
        if not wb:
            continue
        try:
            ws = wb.Sheets("MissingSOLs")
        except:
            continue

        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        if last_row < 2:
            continue

        raw = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, 5)).Value

        def fmt_date(val):
            if val is None:
                return None
            if hasattr(val, "strftime"):
                return val.strftime("%Y-%m-%d %H:%M:%S")
            s = str(val).strip()
            return s if s and s != "None" else None

        rows = []
        for r in range(1, last_row):
            if raw[r][0] is None:
                continue
            rows.append((
                safe(raw[r][0]),
                safe(raw[r][1]),
                safe(raw[r][2]),
                fmt_date(raw[r][3]),
                fmt_date(raw[r][4]),
            ))

        conn.executemany(
            "INSERT INTO missing_sol_log (sol_id, bank_name, subject, received_date, logged_at) "
            "VALUES (?, ?, ?, ?, ?)",
            rows
        )
        total += len(rows)

    conn.commit()
    if total:
        print(f"  MissingSOLs: {total} rows imported.")
    return total


# ── MIGRATE DUPLICATES LOG ────────────────────────────────────────────────────
def migrate_duplicates_log(conn, excel):
    total = 0
    for qname in QUARTER_WB_NAMES:
        wb = find_wb(excel, qname)
        if not wb:
            continue
        try:
            ws = wb.Sheets("DuplicatesLog")
        except:
            continue

        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        if last_row < 2:
            continue

        raw = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, 7)).Value

        def fmt_date(val):
            if val is None:
                return None
            if hasattr(val, "strftime"):
                return val.strftime("%Y-%m-%d %H:%M:%S")
            s = str(val).strip()
            return s if s and s != "None" else None

        rows = []
        for r in range(1, last_row):
            if raw[r][0] is None:
                continue
            rows.append((
                safe(raw[r][0]),
                safe(raw[r][1]),
                safe(raw[r][2]),
                safe(raw[r][3]),
                fmt_date(raw[r][4]),
                safe(raw[r][5]),
                fmt_date(raw[r][6]),
            ))

        conn.executemany(
            "INSERT INTO duplicate_log (sol_id, bank_name, sheet_name, nature_fault, received_date, subject, logged_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            rows
        )
        total += len(rows)

    conn.commit()
    if total:
        print(f"  DuplicatesLog: {total} rows imported.")
    return total


# ── MIGRATE TEXT FILES ─────────────────────────────────────────────────────────
def migrate_processed_ids(conn):
    path = PROCESSED_IDS_FILE
    if not os.path.exists(path):
        print(f"  [SKIP] {path} not found.")
        return 0

    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            parts = line.split("|")
            eid = parts[0]
            if len(parts) == 2:
                rows.append((eid, parts[1] + " 00:00:00"))
            else:
                rows.append((eid, None))

    conn.executemany(
        "INSERT OR IGNORE INTO processed_ids (entry_id, processed_at) VALUES (?, ?)",
        rows
    )
    conn.commit()
    print(f"  processed_ids.txt: {len(rows)} entries imported.")
    return len(rows)


def migrate_reminders_sent(conn):
    path = REMINDER_SENT_FILE
    if not os.path.exists(path):
        print(f"  [SKIP] {path} not found.")
        return 0

    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            parts = line.split("|")
            if len(parts) == 2:
                rows.append((parts[0].strip(), parts[1].strip()))

    conn.executemany(
        "INSERT OR REPLACE INTO reminders_sent (complaint_no, last_sent_date) VALUES (?, ?)",
        rows
    )
    conn.commit()
    print(f"  reminders_sent.txt: {len(rows)} entries imported.")
    return len(rows)


def migrate_reminder_last_run(conn):
    path = REMINDER_LAST_RUN_FILE
    if not os.path.exists(path):
        return 0

    with open(path, "r") as f:
        ds = f.read().strip()
    if ds:
        conn.execute(
            "INSERT OR REPLACE INTO reminder_last_run (id, last_run_date) VALUES (1, ?)",
            (ds,)
        )
        conn.commit()
        print(f"  reminder_last_run.txt: {ds}")
    return 1


def migrate_audit_log_file(conn):
    path = "sent_emails_audit.txt"
    if not os.path.exists(path):
        print(f"  [SKIP] {path} not found.")
        return 0

    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            # Format: [2026-06-26 12:39:43] LOGGED: sol=11030 bank=... subj=...
            ts_end = line.find("] ")
            if ts_end == -1:
                continue
            ts = line[1:ts_end]
            msg = line[ts_end + 2:]

            if msg.startswith("LOGGED:"):
                entry_type = "LOGGED"
            elif msg.startswith("SENT:"):
                entry_type = "SENT"
            elif msg.startswith("MASTERDATA MISS"):
                entry_type = "MASTERDATA_MISS"
            else:
                entry_type = "OTHER"

            rows.append((entry_type, msg[:500], ts))

    conn.executemany(
        "INSERT INTO audit_log (entry_type, details, logged_at) VALUES (?, ?, ?)",
        rows
    )
    conn.commit()
    print(f"  sent_emails_audit.txt: {len(rows)} entries imported.")
    return len(rows)


def migrate_skip_log_file(conn):
    path = "skipped_emails.txt"
    if not os.path.exists(path):
        print(f"  [SKIP] {path} not found.")
        return 0

    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            ts_end = line.find("] ")
            if ts_end == -1:
                continue
            ts = line[1:ts_end]
            msg = line[ts_end + 2:]

            # Extract reason from brackets
            reason = msg
            if msg.startswith("SKIP ["):
                bracket_end = msg.find("]: ")
                if bracket_end != -1:
                    reason = msg[6:bracket_end]
            elif msg.startswith("CLOSURE SKIP"):
                reason = "closure_skip"
            elif msg.startswith("QUOTATION SKIP"):
                reason = "quotation_skip"
            elif msg.startswith("REMINDER SKIP"):
                reason = "reminder_skip"
            elif msg.startswith("REMINDER ERROR"):
                reason = "reminder_error"
            elif msg.startswith("SEND CONTROL"):
                reason = "send_error"
            elif msg.startswith("NO DISPATCH MAP"):
                reason = "no_dispatch_map"
            elif msg.startswith("DISPATCH TIMEOUT"):
                reason = "dispatch_timeout"

            rows.append((reason, msg[:500], ts))

    conn.executemany(
        "INSERT INTO skip_log (reason, details, logged_at) VALUES (?, ?, ?)",
        rows
    )
    conn.commit()
    print(f"  skipped_emails.txt: {len(rows)} entries imported.")
    return len(rows)


def migrate_closure_log_file(conn):
    path = "closure_audit.txt"
    if not os.path.exists(path):
        print(f"  [SKIP] {path} not found.")
        return 0

    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            ts_end = line.find("] ")
            if ts_end == -1:
                continue
            ts = line[1:ts_end]
            msg = line[ts_end + 2:]

            if msg.startswith("CLOSED:"):
                action = "CLOSED"
            elif msg.startswith("ALREADY CLOSED"):
                action = "ALREADY_CLOSED"
            elif msg.startswith("QUOTATION CLOSED"):
                action = "QUOTATION_CLOSED"
            elif msg.startswith("CLOSURE SKIP"):
                action = "SKIP"
            elif msg.startswith("PYTHON CLOSURE"):
                action = "DETECTED"
            else:
                action = "OTHER"

            rows.append((action, msg[:500], ts))

    conn.executemany(
        "INSERT INTO closure_log (action, details, logged_at) VALUES (?, ?, ?)",
        rows
    )
    conn.commit()
    print(f"  closure_audit.txt: {len(rows)} entries imported.")
    return len(rows)


def migrate_reminder_log_file(conn):
    path = "reminder_audit.txt"
    if not os.path.exists(path):
        print(f"  [SKIP] {path} not found.")
        return 0

    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            ts_end = line.find("] ")
            if ts_end == -1:
                continue
            ts = line[1:ts_end]
            msg = line[ts_end + 2:]

            if msg.startswith("REMINDER SENT"):
                action = "REMINDER_SENT"
            elif msg.startswith("DISPATCH FOUND"):
                action = "DISPATCH_FOUND"
            else:
                action = "OTHER"

            rows.append((action, msg[:500], ts))

    conn.executemany(
        "INSERT INTO reminder_log (action, details, logged_at) VALUES (?, ?, ?)",
        rows
    )
    conn.commit()
    print(f"  reminder_audit.txt: {len(rows)} entries imported.")
    return len(rows)


# ── MAIN ───────────────────────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  ANG Complaint System -- Excel to SQLite Migration")
    print("=" * 60)

    # 1. Init database
    print("\n[1/9] Creating database...")
    conn = init_db()
    print(f"  Database: {DB_PATH}")

    # 2. Connect to Excel
    print("\n[2/9] Connecting to Excel...")
    excel = get_excel()
    if not excel:
        print("  ERROR: Excel not running. Open Excel with workbooks first.")
        conn.close()
        return
    print(f"  Connected. {len(excel.Workbooks)} workbooks open.")

    # 3. MasterData
    print("\n[3/9] Importing MasterData...")
    migrate_masterdata(conn, excel)

    # 4. Complaints
    print("\n[4/9] Importing Complaints...")
    migrate_complaints(conn, excel)

    # 5. Missing SOLs
    print("\n[5/9] Importing MissingSOLs...")
    migrate_missing_sols(conn, excel)

    # 6. Duplicates
    print("\n[6/9] Importing DuplicatesLog...")
    migrate_duplicates_log(conn, excel)

    # 7. Text file logs
    print("\n[7/9] Importing text file logs...")
    migrate_processed_ids(conn)
    migrate_reminders_sent(conn)
    migrate_reminder_last_run(conn)

    # 8. Audit/skip/closure logs
    print("\n[8/9] Importing audit logs...")
    migrate_audit_log_file(conn)
    migrate_skip_log_file(conn)
    migrate_closure_log_file(conn)
    migrate_reminder_log_file(conn)

    # 9. Summary
    print("\n[9/9] Summary:")
    tables = [
        ("masterdata", "SELECT COUNT(*) FROM masterdata"),
        ("complaints", "SELECT COUNT(*) FROM complaints"),
        ("processed_ids", "SELECT COUNT(*) FROM processed_ids"),
        ("missing_sol_log", "SELECT COUNT(*) FROM missing_sol_log"),
        ("duplicate_log", "SELECT COUNT(*) FROM duplicate_log"),
        ("audit_log", "SELECT COUNT(*) FROM audit_log"),
        ("skip_log", "SELECT COUNT(*) FROM skip_log"),
        ("closure_log", "SELECT COUNT(*) FROM closure_log"),
        ("reminder_log", "SELECT COUNT(*) FROM reminder_log"),
        ("reminders_sent", "SELECT COUNT(*) FROM reminders_sent"),
    ]
    for name, query in tables:
        count = conn.execute(query).fetchone()[0]
        print(f"  {name:25s} {count:>8,} rows")

    conn.close()
    print(f"\n  Done. Database saved to: {DB_PATH}")


if __name__ == "__main__":
    main()
