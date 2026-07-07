# ══════════════════════════════════════════════════════════════════════════════
# db_ops.py — SQLite equivalents of excel_ops.py
# Dual-write: every Excel write is mirrored to SQLite
# ══════════════════════════════════════════════════════════════════════════════
import os
import sqlite3
from datetime import datetime, date

from config import (
    COL_COMPLAINT_NO, COL_BANK_NAME, COL_SOL_ID, COL_STATE, COL_CITY,
    COL_ADDRESS, COL_ZONAL_MANAGER, COL_RECEIVED_DATE, COL_NATURE_FAULT,
    COL_TENTATIVE_DATE, COL_CLOSE_DATE, COL_STATUS, COL_CLOSE_REMARK,
    COL_SBI_SOL_BACKUP, COL_EMAIL_SOURCE, COL_MASTER_AMC_TYPE,
    AMC_SUFFIX_MAP, BANK_PREFIX_MAP,
)
from utils import norm_sol, norm_bank, add_working_days, strip_tz, get_complaint_effective_date

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ang.db")


# ── CONNECTION ─────────────────────────────────────────────────────────────────
def get_conn():
    conn = sqlite3.connect(DB_PATH, timeout=10)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


# ── MASTERDATA CACHE (from SQLite instead of Excel) ───────────────────────────
def init_master_cache(state: dict):
    """Load MasterData from SQLite into in-memory dicts."""
    try:
        conn = get_conn()
        rows = conn.execute(
            "SELECT id, sol_id, bank_name FROM masterdata"
        ).fetchall()
        conn.close()

        state["dict_sol_bank"] = {}
        state["dict_sol_only"] = {}
        state["dict_sol_to_bank"] = {}

        for row_id, sol_raw, bank_raw in rows:
            sol_key = norm_sol(sol_raw)
            bank_can = norm_bank(str(bank_raw)) if bank_raw else ""

            if sol_key:
                if sol_key not in state["dict_sol_only"]:
                    state["dict_sol_only"][sol_key] = row_id
                if bank_can:
                    combo = f"{sol_key}|{bank_can}"
                    if combo not in state["dict_sol_bank"]:
                        state["dict_sol_bank"][combo] = row_id
                    if sol_key not in state["dict_sol_to_bank"]:
                        state["dict_sol_to_bank"][sol_key] = bank_can

        state["cache_loaded"] = True
        state["master_wb_name"] = "ang.db"
        print(f"  MasterData (SQLite) Preloaded: SOLOnly={len(state['dict_sol_only'])} | SOLBank={len(state['dict_sol_bank'])}")
    except Exception as e:
        print(f"  Warning init_master_cache (SQLite): {e}")


# ── COMPLAINT NUMBER GENERATION ───────────────────────────────────────────────
def _get_last_serial(conn, bank_prefix: str, quarter: str) -> int:
    """Get highest serial number for a bank prefix in a quarter."""
    pattern = f"{bank_prefix.upper()}-%"
    row = conn.execute(
        "SELECT complaint_no FROM complaints "
        "WHERE complaint_no LIKE ? AND quarter = ? "
        "ORDER BY complaint_no DESC LIMIT 1",
        (pattern, quarter)
    ).fetchone()
    if not row:
        return 0
    parts = str(row[0]).split("-")
    if len(parts) < 3:
        return 0
    mid = parts[1]
    if len(mid) >= 7:
        try:
            return int(mid[6:])
        except ValueError:
            return 0
    return 0


def generate_complaint_number(bank_prefix: str, recv_dt, amc_type_raw: str, quarter: str) -> str:
    """Generate next complaint number for this bank/quarter."""
    prefix = bank_prefix.strip().upper().replace(".", "")

    # Use effective date: if received after 18:00, use next working day
    effective_dt = get_complaint_effective_date(recv_dt)
    ts = effective_dt.strftime("%m%d%H")

    conn = get_conn()
    last_serial = _get_last_serial(conn, prefix, quarter)
    conn.close()

    next_serial = last_serial + 1
    serial_str = str(next_serial).zfill(3)

    suffix = _resolve_suffix(amc_type_raw)
    return f"{prefix}-{ts}{serial_str}-{suffix}"


def _resolve_suffix(amc_type_raw: str) -> str:
    """Map MasterData TYPE OF AMC value to complaint number suffix."""
    amc_clean = str(amc_type_raw).strip().upper()
    suffix = AMC_SUFFIX_MAP.get(amc_clean, "")
    if not suffix:
        if "NON" in amc_clean and "COMPREHENSIVE" in amc_clean:
            suffix = "AMC"
        elif "CAMC/CMS" in amc_clean:
            suffix = "CAMC/CMS"
        elif "COMPREHENSIVE" in amc_clean:
            suffix = "CAMC"
        elif "RENTAL" in amc_clean:
            suffix = "CMS"
        elif "SERVICE" in amc_clean:
            suffix = "SERVICE"
        elif "INS" in amc_clean:
            suffix = "INS"
        else:
            suffix = "CMS"
    return suffix


# ── DUPLICATE CHECK ───────────────────────────────────────────────────────────
def is_duplicate(sol_key: str, check_date, nature: str, quarter: str) -> bool:
    """Check if complaint already exists with same SOL + date + fault."""
    try:
        conn = get_conn()
        if isinstance(check_date, (datetime, date)):
            check_str = check_date.strftime("%Y-%m-%d")
        else:
            check_str = str(check_date)[:10]

        row = conn.execute(
            "SELECT id FROM complaints "
            "WHERE sol_id = ? AND received_date LIKE ? AND nature_fault = ? AND quarter = ? "
            "LIMIT 1",
            (sol_key, f"{check_str}%", nature.upper().strip(), quarter)
        ).fetchone()
        conn.close()
        return row is not None
    except:
        return False


# ── WRITE COMPLAINT (mirrors excel_ops.write_complaint) ──────────────────────
def write_complaint(bank_from_email, sol_candidate, recv_date, subj, nature,
                    cache_state, email_body="", quarter="Q1", comp_no=None,
                    master_bank="", state="", city="", address="", manager=""):
    """Insert a complaint into SQLite. Called alongside Excel write_complaint."""
    try:
        conn = get_conn()
        recv_dt = strip_tz(recv_date)

        # Use effective date: if received after 18:00, use next working day
        effective_dt = get_complaint_effective_date(recv_dt)

        if isinstance(effective_dt, (datetime, date)):
            recv_str = effective_dt.strftime("%Y-%m-%d %H:%M:%S")
        else:
            recv_str = str(effective_dt)

        tentative = add_working_days(effective_dt, 3)
        if isinstance(tentative, (datetime, date)):
            tent_str = tentative.strftime("%Y-%m-%d %H:%M:%S")
        else:
            tent_str = str(tentative)

        conn.execute(
            "INSERT OR IGNORE INTO complaints "
            "(complaint_no, bank_name, sol_id, state, city, address, zonal_manager, "
            "received_date, nature_fault, tentative_date, status, email_source, quarter) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'OPEN', ?, ?)",
            (comp_no, master_bank, norm_sol(sol_candidate), state, city, address,
             manager, recv_str, nature, tent_str,
             "EMAIL" if not cache_state.get("cache_loaded") else None, quarter)
        )
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"  SQLite write_complaint error: {e}")
        return False


# ── WRITE COMPLAINT FROM EMAIL (mirrors excel_ops.write_complaint_from_email) ─
def write_complaint_from_email(bank_from_email, sol, recv_date, subj, nature,
                               city, state, address, quarter="Q1", comp_no=None,
                               manager=""):
    """Insert email-sourced complaint into SQLite."""
    try:
        conn = get_conn()
        recv_dt = strip_tz(recv_date)

        # Use effective date: if received after 18:00, use next working day
        effective_dt = get_complaint_effective_date(recv_dt)

        if isinstance(effective_dt, (datetime, date)):
            recv_str = effective_dt.strftime("%Y-%m-%d %H:%M:%S")
        else:
            recv_str = str(effective_dt)

        tentative = add_working_days(effective_dt, 3)
        if isinstance(tentative, (datetime, date)):
            tent_str = tentative.strftime("%Y-%m-%d %H:%M:%S")
        else:
            tent_str = str(tentative)

        conn.execute(
            "INSERT OR IGNORE INTO complaints "
            "(complaint_no, bank_name, sol_id, state, city, address, zonal_manager, "
            "received_date, nature_fault, tentative_date, status, email_source, quarter) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'OPEN', 'EMAIL', ?)",
            (comp_no, bank_from_email, norm_sol(sol), state, city, address,
             manager, recv_str, nature, tent_str, quarter)
        )
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"  SQLite write_complaint_from_email error: {e}")
        return False


# ── APPLY CLOSURE (mirrors excel_ops.apply_closure) ──────────────────────────
def apply_closure(comp_no: str, recv_date, remark: str):
    """Mark complaint as CLOSED in SQLite."""
    try:
        conn = get_conn()
        recv_dt = strip_tz(recv_date)
        if isinstance(recv_dt, (datetime, date)):
            recv_str = recv_dt.strftime("%Y-%m-%d %H:%M:%S")
        else:
            recv_str = str(recv_dt)

        # Try exact match first, then base match (before /)
        base = comp_no.upper().split("/")[0].strip()

        conn.execute(
            "UPDATE complaints SET status = 'CLOSED', close_date = ?, close_remark = ?, "
            "engineer_visit = ? "
            "WHERE UPPER(complaint_no) = ? OR UPPER(SUBSTR(complaint_no, 1, INSTR(complaint_no||'/', '/') - 1)) = ?",
            (recv_str, remark, recv_str, comp_no.upper(), base)
        )
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"  SQLite apply_closure error: {e}")
        return False


# ── APPLY QUOTATION CLOSURE (mirrors excel_ops.apply_quotation_closure) ───────
def apply_quotation_closure(comp_no: str, recv_date):
    """Mark complaint as closed with 'Quotation Received' in SQLite."""
    try:
        conn = get_conn()
        recv_dt = strip_tz(recv_date)
        if isinstance(recv_dt, (datetime, date)):
            recv_str = recv_dt.strftime("%Y-%m-%d %H:%M:%S")
        else:
            recv_str = str(recv_dt)

        base = comp_no.upper().split("/")[0].strip()

        conn.execute(
            "UPDATE complaints SET status = 'CLOSED', close_date = ?, close_remark = 'Quotation Received' "
            "WHERE UPPER(complaint_no) = ? OR UPPER(SUBSTR(complaint_no, 1, INSTR(complaint_no||'/', '/') - 1)) = ?",
            (recv_str, comp_no.upper(), base)
        )
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"  SQLite apply_quotation_closure error: {e}")
        return False


# ── GET EXCEL DATA (mirrors excel_ops.get_excel_data) ─────────────────────────
def get_complaint_data(sol_id: str, quarter: str = None):
    """Fetch most recent open complaint for a SOL ID from SQLite."""
    try:
        conn = get_conn()
        conn.row_factory = sqlite3.Row

        if quarter:
            row = conn.execute(
                "SELECT * FROM complaints "
                "WHERE sol_id = ? AND quarter = ? "
                "ORDER BY received_date DESC LIMIT 1",
                (sol_id, quarter)
            ).fetchone()
        else:
            row = conn.execute(
                "SELECT * FROM complaints "
                "WHERE sol_id = ? "
                "ORDER BY received_date DESC LIMIT 1",
                (sol_id,)
            ).fetchone()

        conn.close()
        if row:
            return dict(row)
        return None
    except Exception as e:
        print(f"  SQLite get_complaint_data error: {e}")
        return None


# ── CHECK COMPLAINT EXISTS ────────────────────────────────────────────────────
def complaint_exists(comp_no: str) -> bool:
    """Check if a complaint number exists in SQLite."""
    try:
        conn = get_conn()
        row = conn.execute(
            "SELECT id FROM complaints WHERE complaint_no = ? LIMIT 1",
            (comp_no,)
        ).fetchone()
        conn.close()
        return row is not None
    except:
        return False


# ── GET STATUS ────────────────────────────────────────────────────────────────
def get_complaint_status(comp_no: str) -> str:
    """Get status of a complaint from SQLite."""
    try:
        conn = get_conn()
        row = conn.execute(
            "SELECT status FROM complaints WHERE complaint_no = ? LIMIT 1",
            (comp_no,)
        ).fetchone()
        conn.close()
        return row[0] if row else None
    except:
        return None


# ── PROCESSED IDS (mirrors main.py file-based) ────────────────────────────────
def is_processed(entry_id: str) -> bool:
    """Check if email EntryID already processed."""
    try:
        conn = get_conn()
        row = conn.execute(
            "SELECT 1 FROM processed_ids WHERE entry_id = ? LIMIT 1",
            (entry_id,)
        ).fetchone()
        conn.close()
        return row is not None
    except:
        return False


def mark_processed(entry_id: str):
    """Mark email EntryID as processed."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT OR IGNORE INTO processed_ids (entry_id) VALUES (?)",
            (entry_id,)
        )
        conn.commit()
        conn.close()
    except:
        pass


# ── REMINDERS (mirrors main.py file-based) ────────────────────────────────────
def get_reminder_last_run():
    """Get last reminder run date."""
    try:
        conn = get_conn()
        row = conn.execute(
            "SELECT last_run_date FROM reminder_last_run WHERE id = 1"
        ).fetchone()
        conn.close()
        if row and row[0]:
            return datetime.strptime(row[0], "%Y-%m-%d").date()
        return None
    except:
        return None


def set_reminder_last_run(d: date):
    """Save last reminder run date."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT OR REPLACE INTO reminder_last_run (id, last_run_date) VALUES (1, ?)",
            (d.strftime("%Y-%m-%d"),)
        )
        conn.commit()
        conn.close()
    except:
        pass


def was_reminder_sent(comp_no: str, today) -> bool:
    """Check if reminder was already sent today (cooldown check)."""
    try:
        conn = get_conn()
        row = conn.execute(
            "SELECT last_sent_date FROM reminders_sent WHERE complaint_no = ?",
            (comp_no,)
        ).fetchone()
        conn.close()
        if row and row[0]:
            last = datetime.strptime(row[0], "%Y-%m-%d").date()
            return (today - last).days < 5
        return False
    except:
        return False


def mark_reminder_sent(comp_no: str, today: date):
    """Record that reminder was sent."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT OR REPLACE INTO reminders_sent (complaint_no, last_sent_date) VALUES (?, ?)",
            (comp_no, today.strftime("%Y-%m-%d"))
        )
        conn.commit()
        conn.close()
    except:
        pass


# ── LOGGING (mirrors write_to_log for audit/skip/closure/reminder) ────────────
def log_skip(reason: str, details: str):
    """Write to skip_log table."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT INTO skip_log (reason, details, logged_at) VALUES (?, ?, ?)",
            (reason, details[:500], datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        conn.commit()
        conn.close()
    except:
        pass


def log_closure(action: str, details: str):
    """Write to closure_log table."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT INTO closure_log (action, details, logged_at) VALUES (?, ?, ?)",
            (action, details[:500], datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        conn.commit()
        conn.close()
    except:
        pass


def log_reminder(action: str, details: str):
    """Write to reminder_log table."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT INTO reminder_log (action, details, logged_at) VALUES (?, ?, ?)",
            (action, details[:500], datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        conn.commit()
        conn.close()
    except:
        pass


def log_audit(entry_type: str, details: str):
    """Write to audit_log table."""
    try:
        conn = get_conn()
        conn.execute(
            "INSERT INTO audit_log (entry_type, details, logged_at) VALUES (?, ?, ?)",
            (entry_type, details[:500], datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        conn.commit()
        conn.close()
    except:
        pass


# ── QUARTERLY WORKBOOK CREATION (no-op for SQLite, quarters are just a column) ─
def check_and_create_new_quarter(current_wb_path: str):
    """No-op: SQLite uses quarter column, no file creation needed."""
    pass
