# ══════════════════════════════════════════════════════════════════════════════
# utils.py — Shared helper functions (logging, date math, string normalization)
# ══════════════════════════════════════════════════════════════════════════════
import re
import ctypes
from datetime import datetime, timedelta, date, timezone

from config import (
    BANK_HOLIDAYS_2026, BANK_PREFIX_MAP, BANK_SHEET_MAP,
    ALL_BANK_PREFIXES, JUNK_TOKENS
)

# ── FIX: Disable QuickEdit Mode (Prevents CMD Window Freezing) ────────────────
try:
    kernel32 = ctypes.windll.kernel32
    kernel32.SetConsoleMode(kernel32.GetStdHandle(-10), 0x0080)
except:
    pass


# ── LOGGING ───────────────────────────────────────────────────────────────────
def write_to_log(filepath: str, message: str):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(filepath, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] {message}\n")
    except:
        pass


# ── DATE / TIMEZONE HELPERS ───────────────────────────────────────────────────
def is_non_working_day(d: date) -> bool:
    """Returns True if date is Sunday, 2nd/4th Saturday, or a 2026 bank holiday."""
    if isinstance(d, datetime):
        d = d.date()
    if d in BANK_HOLIDAYS_2026:
        return True
    if d.weekday() == 6:   # Sunday
        return True
    if d.weekday() == 5:   # Saturday
        dom = d.day
        if (8 <= dom <= 14) or (22 <= dom <= 28):
            return True
    return False


def add_working_days(start: datetime, days: int) -> datetime:
    """Adds N working days, skipping Sundays, 2nd/4th Saturdays, and holidays."""
    if hasattr(start, 'tzinfo') and start.tzinfo:
        start = start.replace(tzinfo=None)
    current_date = start.date()
    added = 0
    while added < days:
        current_date += timedelta(days=1)
        if not is_non_working_day(current_date):
            added += 1
    return datetime(current_date.year, current_date.month, current_date.day)


def get_complaint_effective_date(recv_dt: datetime) -> datetime:
    """Return the effective date for complaint number generation.

    If the complaint is received AFTER 18:00 (6 PM), it is treated as
    the next working day (next day that is not Sunday, 2nd/4th Saturday,
    or bank holiday).

    Args:
        recv_dt: datetime when the complaint email was received

    Returns:
        datetime with the effective date for complaint number and tentative calculation
    """
    if recv_dt is None:
        return datetime.now()

    if hasattr(recv_dt, 'tzinfo') and recv_dt.tzinfo:
        recv_dt = recv_dt.replace(tzinfo=None)

    recv_date = recv_dt.date()

    # If received after 18:00, push to next working day
    if recv_dt.hour >= 18:
        next_day = recv_date + timedelta(days=1)
        while is_non_working_day(next_day):
            next_day += timedelta(days=1)
        return datetime(next_day.year, next_day.month, next_day.day, 0, 0, 0)

    # Even if before 18:00, if the day itself is a non-working day (Sunday,
    # 2nd/4th Saturday, bank holiday), shift to the next working day
    if is_non_working_day(recv_date):
        next_day = recv_date + timedelta(days=1)
        while is_non_working_day(next_day):
            next_day += timedelta(days=1)
        return datetime(next_day.year, next_day.month, next_day.day, 0, 0, 0)

    # Otherwise, use the same date
    return datetime(recv_dt.year, recv_dt.month, recv_dt.day, recv_dt.hour, recv_dt.minute, recv_dt.second)


def strip_tz(dt):
    """Convert Outlook COM datetime to naive local datetime.
    If offset=0 (UTC), convert to IST. If already has offset, just strip tzinfo."""
    if dt and hasattr(dt, 'tzinfo') and dt.tzinfo:
        utc_offset = dt.utcoffset()
        if utc_offset and utc_offset.total_seconds() == 0:
            ist = dt.astimezone(timezone(timedelta(hours=5, minutes=30)))
            return ist.replace(tzinfo=None)
        else:
            return dt.replace(tzinfo=None)
    return dt


def safe_cell_value(v):
    """Normalize values for win32com cell writes.
    Converts date → datetime (COM doesn't accept raw date objects)."""
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    return v


# ── STRING NORMALIZATION ──────────────────────────────────────────────────────
def norm_sol(val) -> str:
    if val is None:
        return ""
    s = str(val).strip().replace('.0', '')
    s = re.sub(r'^[_\-\s]+|[_\-\s]+$', '', s)
    return s.lstrip('0') if s.isdigit() else s.strip()


def clean_token(s: str) -> str:
    for ch in ['(', ')', '[', ']', '-', '_', '.']:
        s = s.replace(ch, '')
    return s.strip()


def clean_bank_string(s: str) -> str:
    if not s:
        return ""
    return s.replace(".", "").replace(",", "").replace("LTD", "").replace("LIMITED", "").replace("  ", " ").strip().upper()


def norm_bank(s: str) -> str:
    u = clean_bank_string(s)
    if not u:
        return ""
    if "MAHINDRA & MAHINDRA" in u or u == "M&M" or "MAHINDRA FINANCE" in u:
        return "MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED"
    if "STATE BANK OF INDIA" in u or "SBI" in u:
        return "STATE BANK OF INDIA"
    if "UJJIVAN" in u:
        return "UJJIVAN SMALL FINANCE BANK LIMITED"
    if "INDIAN BANK" in u:
        return "INDIAN BANK."
    if "YES BANK" in u or "YESBANK" in u:
        return "YES BANK"
    if "SHIVALIK" in u:
        return "SHIVALIK SMALL FINANCE BANK LTD."
    if "KOTAK" in u or ("MAHINDRA" in u and "& MAHINDRA" not in u):
        return "KOTAK MAHINDRA BANK"
    if "ICICI" in u:
        return "ICICI BANK LTD."
    if "INDUSIND" in u:
        return "INDUSIND BANK LTD."
    if "BANK OF MAHARASHTRA" in u or "BOM" in u:
        return "BANK OF MAHARASHTRA"
    if "AU SMALL" in u or "AU FINANCE" in u:
        return "AU SMALL FINANCE BANK LTD"
    if "IIFL" in u:
        return "IIFL FINANCE LIMITED"
    if "DCB" in u:
        return "DCB BANK"
    if "SURYODAY" in u or "SSFB" in u:
        return "SURYODAY SMALL FINANCE BANK LIMITED"
    if "JANA" in u:
        return "JANA SMALL FINANCE BANK"
    if "HDFC" in u:
        return "HDFC BANK LTD"
    if "UCO" in u:
        return "UCO BANK"
    if "YES" in u:
        return "YES BANK"
    if "UNITY" in u or "USFB" in u:
        return "UNITY SMALL FINANCE BANK LTD."
    if "EQUITAS" in u or "ESFB" in u:
        return "EQUITAS SMALL FINANCE BANK LIMITED"
    if "ITI GOLD" in u or "ITI" in u:
        return "ITI GOLD LOANS LTD"
    if "JCCB" in u or "JAMMU" in u:
        return "THE JAMMU CENTRAL CO-OP BANK LTD."
    if "RUPEEK" in u:
        return "RUPEEK FINTECH PVT LTD"
    if "OXYZO" in u:
        return "OXYZO FINANCIAL SERVICES"
    if "KFPL" in u:
        return "KFPL"
    if "BBB" in u:
        return "BBB"
    if "ABS" in u:
        return "ABS"
    if "LFPL" in u:
        return "LFPL"
    if "AFPL" in u:
        return "AFPL"
    if "MDFC" in u:
        return "MDFC"
    if "BFPL" in u or "BAJAJ FINANCE" in u:
        return "BAJAJ FINANCE PVT LTD"
    return u


def get_sheet(bank_canon: str) -> str:
    return BANK_SHEET_MAP.get(norm_bank(bank_canon), "Pvt")
