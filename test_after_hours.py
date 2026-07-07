# ══════════════════════════════════════════════════════════════════════════════
# test_after_hours.py — Test the 18:00+ next-day logic (self-contained)
# Run this anytime to verify complaint date logic works correctly
# ══════════════════════════════════════════════════════════════════════════════
from datetime import datetime, timedelta, date

# ── Inline copy of the functions to test ──────────────────────────────────────
BANK_HOLIDAYS_2026 = {
    date(2026, 1, 26),   # Republic Day
    date(2026, 3, 10),   # Holi
    date(2026, 3, 30),   # Eid
    date(2026, 4, 14),   # Ambedkar
    date(2026, 4, 21),   # Ram Navami
    date(2026, 5, 1),    # May Day
    date(2026, 6, 27),   # Eid ul-Adha
    date(2026, 8, 15),   # Independence
    date(2026, 8, 27),   # Janmashtami
    date(2026, 10, 2),   # Gandhi
    date(2026, 10, 20),  # Diwali
    date(2026, 11, 5),   # Guru Nanak
    date(2026, 12, 25),  # Christmas
}

def is_non_working_day(d):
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

def get_complaint_effective_date(recv_dt):
    if recv_dt is None:
        return datetime.now()
    if hasattr(recv_dt, 'tzinfo') and recv_dt.tzinfo:
        recv_dt = recv_dt.replace(tzinfo=None)
    if recv_dt.hour >= 18:
        next_day = recv_dt.date() + timedelta(days=1)
        while is_non_working_day(next_day):
            next_day += timedelta(days=1)
        return datetime(next_day.year, next_day.month, next_day.day, 0, 0, 0)
    return datetime(recv_dt.year, recv_dt.month, recv_dt.day, recv_dt.hour, recv_dt.minute, recv_dt.second)

def add_working_days(start, days):
    if hasattr(start, 'tzinfo') and start.tzinfo:
        start = start.replace(tzinfo=None)
    current_date = start.date()
    added = 0
    while added < days:
        current_date += timedelta(days=1)
        if not is_non_working_day(current_date):
            added += 1
    return datetime(current_date.year, current_date.month, current_date.day)

# ── Test Logic ────────────────────────────────────────────────────────────────
def test_case(description, recv_dt, expected_date):
    result = get_complaint_effective_date(recv_dt)
    result_date = result.strftime("%Y-%m-%d")
    status = "PASS" if result_date == expected_date else "FAIL"
    print(f"[{status}] {description}")
    print(f"       Input:    {recv_dt.strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"       Expected: {expected_date}")
    print(f"       Got:      {result_date}")
    print()
    return status == "PASS"

def main():
    print("=" * 60)
    print("Testing: Complaint Date Logic (18:00+ = Next Working Day)")
    print("=" * 60)
    print()

    passed = 0
    failed = 0

    # ── Before 18:00 → same date ──────────────────────────────────────
    if test_case(
        "Before 18:00 on Thursday — should use SAME date",
        datetime(2026, 7, 2, 17, 59, 0),
        "2026-07-02"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on Thursday → Friday ──────────────────────────────
    if test_case(
        "After 18:00 on Thursday (02-Jul) → should use Friday (03-Jul)",
        datetime(2026, 7, 2, 18, 0, 0),
        "2026-07-03"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on Friday → Saturday (1st Sat = working) ───────────
    if test_case(
        "After 18:00 on Friday (03-Jul) → should use Saturday (04-Jul) [1st Sat = working]",
        datetime(2026, 7, 3, 18, 0, 0),
        "2026-07-04"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on Friday → same logic ────────────────────────────
    if test_case(
        "After 18:00 on Friday (03-Jul) at 23:59 → should use Saturday (04-Jul)",
        datetime(2026, 7, 3, 23, 59, 0),
        "2026-07-04"
    ):
        passed += 1
    else:
        failed += 1

    # ── Before 18:00 on Friday → stay Friday ──────────────────────────
    if test_case(
        "Before 18:00 on Friday (03-Jul) → should stay Friday (03-Jul)",
        datetime(2026, 7, 3, 15, 0, 0),
        "2026-07-03"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on Saturday → Monday ──────────────────────────────
    if test_case(
        "After 18:00 on Saturday (04-Jul) → should use Monday (06-Jul)",
        datetime(2026, 7, 4, 18, 0, 0),
        "2026-07-06"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on Sunday → Monday ────────────────────────────────
    if test_case(
        "After 18:00 on Sunday (05-Jul) → should use Monday (06-Jul)",
        datetime(2026, 7, 5, 18, 0, 0),
        "2026-07-06"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on 2nd Saturday → Monday ──────────────────────────
    if test_case(
        "After 18:00 on 2nd Saturday (11-Jul) → should use Monday (13-Jul)",
        datetime(2026, 7, 11, 18, 0, 0),
        "2026-07-13"
    ):
        passed += 1
    else:
        failed += 1

    # ── After 18:00 on Thursday 09-Jul → Friday 10-Jul ────────────────
    if test_case(
        "After 18:00 on Thursday (09-Jul) → should use Friday (10-Jul)",
        datetime(2026, 7, 9, 18, 0, 0),
        "2026-07-10"
    ):
        passed += 1
    else:
        failed += 1

    # ── Before 18:00 on Saturday → stay Saturday ──────────────────────
    if test_case(
        "Before 18:00 on Saturday (04-Jul) → should stay Saturday (04-Jul)",
        datetime(2026, 7, 4, 12, 0, 0),
        "2026-07-04"
    ):
        passed += 1
    else:
        failed += 1

    # ── Complaint Number Format Tests ──────────────────────────────────
    print("=" * 60)
    print("Testing: Complaint Number Format")
    print("=" * 60)
    print()

    # Case 1: Friday 18:00 → Saturday 04-Jul (1st Sat = working)
    recv_dt = datetime(2026, 7, 3, 18, 0, 0)
    effective = get_complaint_effective_date(recv_dt)
    ts_date = effective.strftime("%m%d")  # MMDD part only
    tent = add_working_days(effective, 3)
    print(f"INPUT:       03-Jul-2026 18:00:00 (Friday)")
    print(f"EFFECTIVE:   {effective.strftime('%Y-%m-%d')} (Saturday)")
    print(f"DATE PART:   {ts_date}")
    print(f"COMPLAINT:   SSFB-{ts_date}XXXX-RENTAL")
    print(f"EXPECTED:    SSFB-0704XXXX-RENTAL")
    # Tentative: Sat 04 + 3 working days = Tue 07 (Sat, Mon, Tue)
    print(f"TENTATIVE:   {tent.strftime('%Y-%m-%d')} (Wednesday 08-Jul)")
    print(f"TENT EXPECT: 2026-07-08")
    match = ts_date == "0704" and tent.strftime("%Y-%m-%d") == "2026-07-08"
    print(f"STATUS:      {'PASS' if match else 'FAIL'}")
    print()

    # Case 2: Friday 17:00 → stay Friday 03-Jul
    recv_dt = datetime(2026, 7, 3, 17, 0, 0)
    effective = get_complaint_effective_date(recv_dt)
    ts_date = effective.strftime("%m%d")  # MMDD part only
    tent = add_working_days(effective, 3)
    print(f"INPUT:       03-Jul-2026 17:00:00 (Friday)")
    print(f"EFFECTIVE:   {effective.strftime('%Y-%m-%d')} (Friday)")
    print(f"DATE PART:   {ts_date}")
    print(f"COMPLAINT:   SSFB-{ts_date}XXXX-RENTAL")
    print(f"EXPECTED:    SSFB-0703XXXX-RENTAL")
    # Tentative: Fri 03 + 3 working days = Tue 07 (Sat, Sun(skip), Mon, Tue = 3 working)
    print(f"TENTATIVE:   {tent.strftime('%Y-%m-%d')} (Tuesday 07-Jul)")
    print(f"TENT EXPECT: 2026-07-07")
    match2 = ts_date == "0703" and tent.strftime("%Y-%m-%d") == "2026-07-07"
    print(f"STATUS:      {'PASS' if match2 else 'FAIL'}")
    print()

    # ── Summary ────────────────────────────────────────────────────────
    total = passed + failed
    print("=" * 60)
    print(f"RESULTS: {passed} passed, {failed} failed, {total} total")
    print("=" * 60)

if __name__ == "__main__":
    main()
