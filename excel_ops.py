# ══════════════════════════════════════════════════════════════════════════════
# excel_ops.py — All Excel interactions via win32com
# ══════════════════════════════════════════════════════════════════════════════
import re
import time
import win32com.client
from datetime import datetime, date

from config import (
    COMPLAINTS_WB, MASTERDATA_WB,
    COL_COMPLAINT_NO, COL_BANK_NAME, COL_SOL_ID, COL_STATE, COL_CITY,
    COL_ADDRESS, COL_ZONAL_MANAGER, COL_RECEIVED_DATE, COL_NATURE_FAULT,
    COL_TENTATIVE_DATE, COL_ENGINEER_VISIT, COL_CLOSE_DATE, COL_STATUS,
    COL_CLOSE_REMARK, COL_SBI_SOL_BACKUP, SKIP_LOG,
    COL_MASTER_AMC_TYPE, AMC_SUFFIX_MAP,
    COL_EMAIL_SOURCE, QUARTER_WB_NAMES, get_quarter_wb_name
)
from utils import (
    norm_sol, norm_bank, get_sheet, strip_tz, safe_cell_value,
    add_working_days, write_to_log, get_complaint_effective_date
)
import db_ops as db


# ── LOW-LEVEL EXCEL HELPERS ───────────────────────────────────────────────────
def get_excel():
    for _ in range(3):
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
            if xl:
                return xl
        except:
            pass
        time.sleep(1)
    return None


def find_wb(excel, name):
    for w in excel.Workbooks:
        if name.lower() in w.Name.lower():
            return w
    return None


def find_sheet(wb, name):
    for s in wb.Worksheets:
        if s.Name == name:
            return s
    return None


def find_or_create_sheet(wb, name):
    ws = find_sheet(wb, name)
    if ws is None:
        ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = name[:31]
        ws.Range("A1:J1").Value = [
            "Complaint No", "Client Name", "Sol id", "State", "City",
            "Address", "Zonal manager name", "Call receive date",
            "Nature of Fault", "Tentative date"
        ]
        ws.Range("A1:J1").Font.Bold = True
    return ws


# ── MASTER DATA CACHE ─────────────────────────────────────────────────────────
def init_master_cache(state: dict):
    """Load MasterData into in-memory dicts. state is a dict from ANGComplaintSystem."""
    try:
        excel = get_excel()
        wb = None
        for w in excel.Workbooks:
            if MASTERDATA_WB.lower() in w.Name.lower():
                wb = w
                break
        if wb is None:
            print("  MasterData workbook not found open.")
            return

        ws = wb.Sheets("Sheet1")
        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        state["dict_sol_bank"]    = {}
        state["dict_sol_only"]    = {}
        state["dict_sol_to_bank"] = {}

        sol_vals  = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, 1)).Value
        bank_vals = ws.Range(ws.Cells(1, 5), ws.Cells(last_row, 5)).Value

        for idx in range(1, last_row):
            raw_sol  = sol_vals[idx][0]
            raw_bank = bank_vals[idx][0]
            sol_key  = norm_sol(raw_sol)
            bank_can = norm_bank(str(raw_bank))

            if sol_key:
                if sol_key not in state["dict_sol_only"]:
                    state["dict_sol_only"][sol_key] = idx + 1
                if bank_can:
                    combo = f"{sol_key}|{bank_can}"
                    if combo not in state["dict_sol_bank"]:
                        state["dict_sol_bank"][combo] = idx + 1
                    if sol_key not in state["dict_sol_to_bank"]:
                        state["dict_sol_to_bank"][sol_key] = bank_can

        state["cache_loaded"]   = True
        state["master_wb_name"] = wb.Name
        print(f"  MasterData Preloaded: SOLOnly={len(state['dict_sol_only'])} | SOLBank={len(state['dict_sol_bank'])}")
    except Exception as e:
        print(f"  Warning init_master_cache: {e}")


# ── DUPLICATE CHECK ───────────────────────────────────────────────────────────
def is_duplicate(ws, sol_key, check_date, nature_in, bank_canon,
                 city_in="", manager_in="", address_in=""):
    """Multi-signal duplicate detection.

    Match logic (any path returns True = duplicate):
      0. OPEN complaint exists for same SOL — any new email is a duplicate
         until the old complaint is closed (all banks, not just SBI)
      1. SOL + Date + Fault  (exact re-log)
      2. City + Date + Fault + Manager  (same branch, different ATM ID)
      3. City + Date + Fault + Address substring  (manager differs)
      4. Branch ID overlap in SOL strings  (SBI multi-ATM emails)
    """
    try:
        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        if last_row < 2:
            return False
        sol_col  = COL_SBI_SOL_BACKUP if norm_bank(bank_canon) == "STATE BANK OF INDIA" else COL_SOL_ID
        nat_norm = nature_in.upper().strip()
        city_up  = city_in.upper().strip() if city_in else ""
        mgr_up   = manager_in.upper().strip() if manager_in else ""
        addr_up  = address_in.upper().strip() if address_in else ""

        if isinstance(check_date, (datetime, date)):
            check_str = check_date.strftime("%Y-%m-%d")
        else:
            check_str = str(check_date)

        sols    = ws.Range(ws.Cells(1, sol_col),           ws.Cells(last_row, sol_col)).Value
        dates   = ws.Range(ws.Cells(1, COL_RECEIVED_DATE), ws.Cells(last_row, COL_RECEIVED_DATE)).Value
        faults  = ws.Range(ws.Cells(1, COL_NATURE_FAULT),  ws.Cells(last_row, COL_NATURE_FAULT)).Value
        cities  = ws.Range(ws.Cells(1, COL_CITY),          ws.Cells(last_row, COL_CITY)).Value
        mgrs    = ws.Range(ws.Cells(1, COL_ZONAL_MANAGER), ws.Cells(last_row, COL_ZONAL_MANAGER)).Value
        addrs   = ws.Range(ws.Cells(1, COL_ADDRESS),       ws.Cells(last_row, COL_ADDRESS)).Value
        banks   = ws.Range(ws.Cells(1, COL_BANK_NAME),     ws.Cells(last_row, COL_BANK_NAME)).Value
        statuses  = ws.Range(ws.Cells(1, COL_STATUS),      ws.Cells(last_row, COL_STATUS)).Value
        close_vals = ws.Range(ws.Cells(1, COL_CLOSE_DATE), ws.Cells(last_row, COL_CLOSE_DATE)).Value

        for r in range(1, last_row):
            esol = norm_sol(sols[r][0])

            # ── Path 0: Same SOL has an OPEN complaint → block new one ────────
            if esol.upper() == sol_key.upper():
                eb = str(banks[r][0]).upper().strip()
                if eb and norm_bank(eb) != norm_bank(bank_canon):
                    pass  # different bank, not a duplicate
                else:
                    status_val = str(statuses[r][0] or "").strip().upper()
                    close_val  = close_vals[r][0]
                    is_closed  = (status_val == "CLOSED") or (
                        close_val and str(close_val).strip() not in ("", "None"))
                    if not is_closed:
                        return True

            ed = dates[r][0]
            if not (ed and hasattr(ed, 'strftime')):
                continue
            if ed.strftime("%Y-%m-%d") != check_str:
                continue
            en = str(faults[r][0]).upper().strip()
            if en != nat_norm:
                continue

            eb = str(banks[r][0]).upper().strip()
            if eb and norm_bank(eb) != norm_bank(bank_canon):
                continue

            # Path 1: exact SOL + date + fault
            if esol.upper() == sol_key.upper():
                return True

            # Path 2: city + date + fault + manager
            if city_up and mgr_up:
                erow_city = str(cities[r][0]).upper().strip()
                erow_mgr  = str(mgrs[r][0]).upper().strip()
                if city_up in erow_city and mgr_up in erow_mgr:
                    return True

            # Path 3: city + date + fault + address substring
            if city_up and addr_up:
                erow_addr = str(addrs[r][0]).upper().strip()
                if city_up in str(cities[r][0]).upper() and addr_up[:15] in erow_addr:
                    return True

            # Path 4: Branch ID overlap in SOL strings (SBI multi-ATM)
            sol_digits  = [int(d) for d in re.findall(r'\d{4,6}', sol_key)]
            erow_digits = [int(d) for d in re.findall(r'\d{4,6}', esol)]
            if sol_digits and erow_digits:
                if set(sol_digits) & set(erow_digits):
                    return True

        return False
    except:
        return False


# ── COMPLAINT NUMBER GENERATOR ───────────────────────────────────────────────
# Format: {PREFIX}-{MM}{DD}{HH}{SERIAL}-{SUFFIX}
#   PREFIX  = bank prefix  e.g. ICICI, SBI, AU
#   MM      = 2-digit month of received date
#   DD      = 2-digit day
#   HH      = 2-digit hour (24h)
#   SERIAL  = 3-digit running serial, continues from last complaint on that sheet
#   SUFFIX  = from MasterData Col I  e.g. CAMC, AMC, CMS, RENTAL
#
# Example: ICICI-042717767-CAMC  (Apr 27, 17:xx, serial 767)
# Next:    ICICI-052818768-CAMC  (May 28, 18:xx, serial 768 — never resets)

import re as _re

_COMP_PATTERN = _re.compile(
    r'^[A-Z0-9&]+-\d{6}(\d{3,})-[A-Z]+$',
    _re.IGNORECASE
)

def _get_last_serial(ws) -> int:
    """Scan Col A of a complaint sheet and return the highest serial found."""
    try:
        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        if last_row < 2:
            return 0
        vals = ws.Range(ws.Cells(2, 1), ws.Cells(last_row, 1)).Value
        if vals is None:
            return 0
        # vals is a tuple of tuples when multiple rows
        if not isinstance(vals, (list, tuple)):
            vals = [[vals]]
        elif vals and not isinstance(vals[0], (list, tuple)):
            vals = [[v] for v in vals]

        highest = 0
        for row in vals:
            cell = str(row[0] if row else "").strip()
            if not cell or cell in ("None", "0", ""):
                continue
            # Extract the middle numeric block: PREFIX-MMDDHHSSS-SUFFIX
            parts = cell.split("-")
            if len(parts) < 3:
                continue
            mid = parts[1]          # e.g. "042717767"
            if len(mid) >= 7:       # MM DD HH = 6 digits minimum + at least 1 serial
                serial_str = mid[6:]    # everything after MMDDH H
                try:
                    serial = int(serial_str)
                    if serial > highest:
                        highest = serial
                except ValueError:
                    continue
        return highest
    except Exception as e:
        print(f"  _get_last_serial error: {e}")
        return 0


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
            suffix = "CMS"   # safe default
    return suffix


def generate_complaint_number(bank_prefix: str, recv_dt, amc_type_raw: str, ws) -> str:
    """Generate next complaint number for this bank sheet.

    Args:
        bank_prefix   : e.g. "ICICI", "SBI", "AU"
        recv_dt       : datetime of email received
        amc_type_raw  : raw value from MasterData Col I
        ws            : the complaint sheet (win32com Worksheet) to scan for last serial
    """
    # Clean prefix
    prefix = bank_prefix.strip().upper().replace(".", "")

    # Use effective date: if received after 18:00, use next working day
    effective_dt = get_complaint_effective_date(recv_dt)

    # Timestamp: MMDDHH (using effective date)
    ts = effective_dt.strftime("%m%d%H")

    # Serial: last used + 1, zero-padded to 3 digits minimum
    last_serial = _get_last_serial(ws)
    next_serial  = last_serial + 1
    serial_str   = str(next_serial).zfill(3)   # 001, 002 ... 999, 1000, ...

    # Suffix
    suffix = _resolve_suffix(amc_type_raw)

    comp_no = f"{prefix}-{ts}{serial_str}-{suffix}"
    return comp_no


# ── WRITE COMPLAINT ROW ───────────────────────────────────────────────────────
def write_complaint(bank_from_email, sol_candidate, recv_date, subj, nature, cache_state):
    """Write a new complaint row to COMPLAINTSQ1.xlsm.

    cache_state: dict with keys dict_sol_bank, dict_sol_only, dict_sol_to_bank,
                 cache_loaded, master_wb_name  (populated by init_master_cache)

    Returns True on success, False on failure, "duplicate" if already logged.
    """
    try:
        excel    = get_excel()
        if not excel:
            print("  Excel process missing.")
            return False
        wb_compl  = find_wb(excel, get_quarter_wb_name()) or find_wb(excel, COMPLAINTS_WB)
        wb_master = find_wb(excel, cache_state.get("master_wb_name") or MASTERDATA_WB)
        if not wb_compl:
            print(f"  Workbook {COMPLAINTS_WB} is not open.")
            return False

        sol_key    = norm_sol(sol_candidate)
        email_bank = norm_bank(bank_from_email)

        found_row = 0
        if cache_state.get("cache_loaded"):
            if email_bank:
                combo = f"{sol_key}|{email_bank}"
                if combo in cache_state["dict_sol_bank"]:
                    found_row = cache_state["dict_sol_bank"][combo]
                else:
                    if sol_key in cache_state["dict_sol_only"]:
                        master_bank_for_sol = cache_state["dict_sol_to_bank"].get(sol_key, "")
                        if master_bank_for_sol and master_bank_for_sol != email_bank:
                            print(f"  BLOCKED: SOL={sol_key} belongs to '{master_bank_for_sol}' in MasterData, "
                                  f"not '{email_bank}' — bank mismatch, not logging.")
                            _append_missing_sol(wb_compl, sol_key, bank_from_email, subj, recv_date)
                            return False
                        found_row = cache_state["dict_sol_only"][sol_key]
                    else:
                        print(f"  BLOCKED: SOL={sol_key} not found in MasterData for bank={email_bank}")
                        _append_missing_sol(wb_compl, sol_key, bank_from_email, subj, recv_date)
                        return False
            else:
                if sol_key in cache_state["dict_sol_only"]:
                    found_row = cache_state["dict_sol_only"][sol_key]
                else:
                    print(f"  BLOCKED: SOL={sol_key} completely missing from MasterData sheet.")
                    _append_missing_sol(wb_compl, sol_key, bank_from_email, subj, recv_date)
                    return False

        # ── Cache miss fallback: scan MasterData live ──────────────────────────
        if found_row == 0 and wb_master:
            master_ws_scan = wb_master.Sheets("Sheet1")
            last_r = master_ws_scan.Cells(master_ws_scan.Rows.Count, 1).End(-4162).Row
            if last_r > 1:
                sols_m  = master_ws_scan.Range(master_ws_scan.Cells(1, 1), master_ws_scan.Cells(last_r, 1)).Value
                banks_m = master_ws_scan.Range(master_ws_scan.Cells(1, 5), master_ws_scan.Cells(last_r, 5)).Value
                for ri in range(1, last_r):
                    ms = norm_sol(sols_m[ri][0])
                    if ms == sol_key:
                        found_row = ri + 1
                        mb = norm_bank(str(banks_m[ri][0]))
                        # Update cache for next time
                        cache_state["dict_sol_only"][sol_key] = found_row
                        if mb:
                            cache_state["dict_sol_bank"][f"{sol_key}|{mb}"] = found_row
                            cache_state["dict_sol_to_bank"][sol_key] = mb
                        print(f"  LIVE LOOKUP: SOL={sol_key} found at row {found_row} (MasterData bank={mb})")
                        break

        if found_row == 0 or not wb_master:
            _append_missing_sol(wb_compl, sol_key, bank_from_email, subj, recv_date)
            return False

        master_ws   = wb_master.Sheets("Sheet1")
        master_bank = str(master_ws.Cells(found_row, 5).Value).strip()
        master_bc   = norm_bank(master_bank)

        # ── Validate row integrity: SOL at found_row must match what we searched for
        master_sol_at_row = norm_sol(master_ws.Cells(found_row, 1).Value)
        if master_sol_at_row != sol_key:
            print(f"  ROW MISMATCH: cached row {found_row} has SOL '{master_sol_at_row}', "
                  f"expected '{sol_key}'. Rebuilding cache...")
            _rebuild_cache_and_retry(cache_state, wb_master, sol_key, email_bank)
            # Re-check after rebuild
            if cache_state.get("cache_loaded"):
                combo2 = f"{sol_key}|{email_bank}"
                found_row = cache_state["dict_sol_bank"].get(combo2,
                           cache_state["dict_sol_only"].get(sol_key, 0))
                if found_row:
                    master_bank = str(master_ws.Cells(found_row, 5).Value).strip()
                    master_bc   = norm_bank(master_bank)
                    master_sol2 = norm_sol(master_ws.Cells(found_row, 1).Value)
                    if master_sol2 != sol_key:
                        print(f"  STILL MISMATCH after rebuild. Aborting.")
                        _append_missing_sol(wb_compl, sol_key, bank_from_email, subj, recv_date)
                        return False

        # ── Get sheet first (needed for serial scan) ──────────────────────────
        sheet_name = get_sheet(master_bc)
        ws = find_or_create_sheet(wb_compl, sheet_name)
        recv_dt = strip_tz(recv_date)

        # Read city/manager/address from MasterData for duplicate check
        dup_city   = str(master_ws.Cells(found_row, 3).Value or "").strip()
        dup_mgr    = str(master_ws.Cells(found_row, 6).Value or "").strip()
        dup_addr   = str(master_ws.Cells(found_row, 4).Value or "").strip()

        # Check duplicate in BOTH Q1 and Q2 — same complaint must not be logged twice
        excel_for_dup = get_excel()
        for qname_dup in QUARTER_WB_NAMES:
            wb_dup = find_wb(excel_for_dup, qname_dup)
            if not wb_dup:
                continue
            ws_dup = find_sheet(wb_dup, sheet_name)
            if ws_dup and is_duplicate(ws_dup, sol_key, recv_dt, nature, master_bc,
                                       city_in=dup_city, manager_in=dup_mgr,
                                       address_in=dup_addr):
                print(f"  DUPLICATE (found in {qname_dup}): SOL={sol_key}")
                _append_duplicate_log(wb_compl, sol_key, master_bank, sheet_name, nature, recv_dt, subj)
                wb_compl.Save()
                return "duplicate"

        # ── Generate complaint number (serial scanned from ws) ────────────────
        amc_type_raw = str(master_ws.Cells(found_row, COL_MASTER_AMC_TYPE).Value or "").strip()
        from config import BANK_PREFIX_MAP
        bank_prefix_for_comp = next(
            (k for k, v in BANK_PREFIX_MAP.items() if norm_bank(v) == master_bc),
            master_bank.strip().split()[0].upper().replace(".", "")
        )
        comp_no = generate_complaint_number(bank_prefix_for_comp, recv_dt, amc_type_raw, ws)

        # Use effective date: if received after 18:00, use next working day
        effective_dt = get_complaint_effective_date(recv_dt)

        nr = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1

        ws.Cells(nr, COL_COMPLAINT_NO).Value = comp_no

        ws.Cells(nr, COL_BANK_NAME).Value     = safe_cell_value(master_bank)
        ws.Cells(nr, COL_STATE).Value         = safe_cell_value(master_ws.Cells(found_row, 2).Value)
        ws.Cells(nr, COL_CITY).Value          = safe_cell_value(master_ws.Cells(found_row, 3).Value)
        ws.Cells(nr, COL_ADDRESS).Value       = safe_cell_value(master_ws.Cells(found_row, 4).Value)
        ws.Cells(nr, COL_ZONAL_MANAGER).Value = safe_cell_value(master_ws.Cells(found_row, 6).Value)

        if isinstance(effective_dt, (datetime, date)):
            ws.Cells(nr, COL_RECEIVED_DATE).Value = effective_dt.strftime("%Y-%m-%d %H:%M:%S")
        else:
            ws.Cells(nr, COL_RECEIVED_DATE).Value = safe_cell_value(effective_dt)
        ws.Cells(nr, COL_RECEIVED_DATE).NumberFormat = "dd-mmm-yyyy"

        ws.Cells(nr, COL_NATURE_FAULT).Value = safe_cell_value(nature)

        tentative = add_working_days(effective_dt, 3)
        if isinstance(tentative, (datetime, date)):
            ws.Cells(nr, COL_TENTATIVE_DATE).Value = tentative.strftime("%Y-%m-%d %H:%M:%S")
        else:
            ws.Cells(nr, COL_TENTATIVE_DATE).Value = safe_cell_value(tentative)
        ws.Cells(nr, COL_TENTATIVE_DATE).NumberFormat = "dd-mmm-yyyy"

        ws.Cells(nr, COL_SOL_ID).Value = sol_key

        if master_bc == "STATE BANK OF INDIA":
            excel.Calculate()
            atm_id = str(master_ws.Cells(found_row, 7).Value).strip()
            if atm_id and atm_id not in ('', 'None'):
                ws.Cells(nr, COL_SOL_ID).Value = atm_id
            ws.Cells(nr, COL_SBI_SOL_BACKUP).Value = sol_key

        wb_compl.Save()

        # Mirror to SQLite
        quarter = get_quarter_wb_name().replace("COMPLAINTS", "").replace(".xlsm", "")
        db.write_complaint(
            bank_from_email=bank_from_email, sol_candidate=sol_key,
            recv_date=recv_date, subj=subj, nature=nature,
            cache_state=cache_state, quarter=quarter, comp_no=comp_no,
            master_bank=master_bank,
            state=str(master_ws.Cells(found_row, 2).Value or ""),
            city=str(master_ws.Cells(found_row, 3).Value or ""),
            address=str(master_ws.Cells(found_row, 4).Value or ""),
            manager=str(master_ws.Cells(found_row, 6).Value or ""),
        )

        return True
    except Exception as e:
        print(f"  write_complaint error: {e}")
        return False


# ── CLOSURE WRITE ─────────────────────────────────────────────────────────────
def apply_closure(ws, matched_row, recv, remark):
    """Write closure fields to the matched complaint row."""
    if isinstance(recv, (datetime, date)):
        recv_val = recv.strftime("%Y-%m-%d %H:%M:%S")
    else:
        recv_val = recv

    ws.Cells(matched_row, COL_ENGINEER_VISIT).Value = recv_val
    ws.Cells(matched_row, COL_CLOSE_DATE).Value     = recv_val
    ws.Cells(matched_row, COL_STATUS).Value         = "CLOSED"
    ws.Cells(matched_row, COL_CLOSE_REMARK).Value   = remark
    ws.Cells(matched_row, COL_ENGINEER_VISIT).NumberFormat = "dd-mmm-yyyy"
    ws.Cells(matched_row, COL_CLOSE_DATE).NumberFormat     = "dd-mmm-yyyy"

    # Mirror to SQLite
    comp_no_val = str(ws.Cells(matched_row, COL_COMPLAINT_NO).Value or "").strip()
    if comp_no_val:
        db.apply_closure(comp_no_val, recv, remark)


# ── GET EXCEL DATA (for dispatch) ─────────────────────────────────────────────
def get_excel_data(bank_prefix, sol_id, dispatch_sheet_map, backlog_hours):
    """Fetch the most recent matching complaint row for dispatch email building."""
    from datetime import datetime
    from config import (COL_COMPLAINT_NO, COL_BANK_NAME, COL_SOL_ID,
                        COL_STATE, COL_CITY, COL_ADDRESS, COL_ZONAL_MANAGER,
                        COL_RECEIVED_DATE, COL_NATURE_FAULT, COL_TENTATIVE_DATE)
    try:
        excel      = win32com.client.GetActiveObject("Excel.Application")
        sheet_name = dispatch_sheet_map.get(bank_prefix.upper())
        if not sheet_name:
            return None

        is_sbi     = bank_prefix.upper() == "SBI"
        search_col = COL_SBI_SOL_BACKUP if is_sbi else COL_SOL_ID
        search_sol = norm_sol(sol_id)

        # Dispatch ONLY from current quarter — old quarters are for closures only
        qname = get_quarter_wb_name()
        wb = find_wb(excel, qname)
        if not wb:
            return None
        ws = find_sheet(wb, sheet_name)
        if not ws:
            return None

        last_row = ws.Cells(ws.Rows.Count, search_col).End(-4162).Row
        if last_row < 2:
            return None

        sols  = ws.Range(ws.Cells(1, search_col),        ws.Cells(last_row, search_col)).Value
        dates = ws.Range(ws.Cells(1, COL_RECEIVED_DATE), ws.Cells(last_row, COL_RECEIVED_DATE)).Value
        comps = ws.Range(ws.Cells(1, COL_COMPLAINT_NO),  ws.Cells(last_row, COL_COMPLAINT_NO)).Value

        for i in range(last_row - 1, 0, -1):
            if norm_sol(sols[i][0]) != search_sol:
                continue
            try:
                rd = strip_tz(dates[i][0])
                if rd is None:
                    continue
                if (datetime.now() - rd).total_seconds() / 3600 > backlog_hours:
                    continue
            except:
                continue

            cv = str(comps[i][0]).strip()
            if not cv or cv in ('', 'None', '0', 'nan'):
                return {"status": "incomplete"}

            return {
                "comp_no":       ws.Cells(i + 1, COL_COMPLAINT_NO).Value,
                "bank":          ws.Cells(i + 1, COL_BANK_NAME).Value,
                "sol":           ws.Cells(i + 1, COL_SOL_ID).Value,
                "state":         str(ws.Cells(i + 1, COL_STATE).Value).strip().upper(),
                "city":          ws.Cells(i + 1, COL_CITY).Value,
                "address":       ws.Cells(i + 1, COL_ADDRESS).Value,
                "manager":       str(ws.Cells(i + 1, COL_ZONAL_MANAGER).Value).strip().upper(),
                "received_date": ws.Cells(i + 1, COL_RECEIVED_DATE).Value,
                "fault":         ws.Cells(i + 1, COL_NATURE_FAULT).Value,
                "tentative":     ws.Cells(i + 1, COL_TENTATIVE_DATE).Value,
            }
        return None
    except Exception as e:
        print(f"  Excel lookup operation exception: {e}")
        return None


# ── UTILITY SHEET WRITES ──────────────────────────────────────────────────────
def _rebuild_cache_and_retry(cache_state, wb_master, sol_key, email_bank):
    """Force-rebuild the masterdata cache when row indices are stale."""
    try:
        print("  Rebuilding masterdata cache from live Excel data...")
        ws = wb_master.Sheets("Sheet1")
        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row

        cache_state["dict_sol_bank"]    = {}
        cache_state["dict_sol_only"]    = {}
        cache_state["dict_sol_to_bank"] = {}

        sol_vals  = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, 1)).Value
        bank_vals = ws.Range(ws.Cells(1, 5), ws.Cells(last_row, 5)).Value

        for idx in range(1, last_row):
            raw_sol  = sol_vals[idx][0]
            raw_bank = bank_vals[idx][0]
            sk = norm_sol(raw_sol)
            bk = norm_bank(str(raw_bank))
            if sk:
                if sk not in cache_state["dict_sol_only"]:
                    cache_state["dict_sol_only"][sk] = idx + 1
                if bk:
                    combo = f"{sk}|{bk}"
                    if combo not in cache_state["dict_sol_bank"]:
                        cache_state["dict_sol_bank"][combo] = idx + 1
                    if sk not in cache_state["dict_sol_to_bank"]:
                        cache_state["dict_sol_to_bank"][sk] = bk

        cache_state["cache_loaded"] = True
        print(f"  Cache rebuilt: {len(cache_state['dict_sol_only'])} sols, "
              f"{len(cache_state['dict_sol_bank'])} combos")
    except Exception as e:
        print(f"  Cache rebuild error: {e}")


def _append_missing_sol(wb, sol, bank, subj, recv):
    try:
        ws = find_sheet(wb, "MissingSOLs")
        if ws is None:
            ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
            ws.Name = "MissingSOLs"
            ws.Range("A1:E1").Value = ["SOL ID", "Bank", "Subject", "Received", "Logged At"]
            ws.Range("A1:E1").Font.Bold = True
        nr = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
        recv_val = recv.strftime("%Y-%m-%d %H:%M:%S") if isinstance(recv, (datetime, date)) else recv
        ws.Cells(nr, 1).Value = sol
        ws.Cells(nr, 2).Value = bank
        ws.Cells(nr, 3).Value = subj[:200]
        ws.Cells(nr, 4).Value = recv_val
        ws.Cells(nr, 5).Value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    except Exception as e:
        print(f"  MissingSOLs error: {e}")


def _append_duplicate_log(wb, sol, bank, sheet, nature, recv, subj):
    try:
        ws = find_sheet(wb, "DuplicatesLog")
        if ws is None:
            ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
            ws.Name = "DuplicatesLog"
            ws.Range("A1:G1").Value = ["SOL ID", "Bank", "Sheet", "Nature", "Date", "Subject", "Logged"]
            ws.Range("A1:G1").Font.Bold = True
        nr = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
        recv_val = recv.strftime("%Y-%m-%d %H:%M:%S") if isinstance(recv, (datetime, date)) else recv
        ws.Cells(nr, 1).Value = sol
        ws.Cells(nr, 2).Value = bank
        ws.Cells(nr, 3).Value = sheet
        ws.Cells(nr, 4).Value = nature
        ws.Cells(nr, 5).Value = recv_val
        ws.Cells(nr, 6).Value = subj[:200]
        ws.Cells(nr, 7).Value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    except Exception as e:
        print(f"  DuplicatesLog error: {e}")


# ══════════════════════════════════════════════════════════════════════════════
# FUNCTION 1 — Write complaint from EMAIL data (SOL not in MasterData)
# ══════════════════════════════════════════════════════════════════════════════
def write_complaint_from_email(bank_from_email, sol, recv_date, subj, nature,
                                city, state, address, amc_type_raw="CMS"):
    """Log a complaint using data extracted from email body (no MasterData match).

    Fills what it can from email. Zonal manager is looked up from existing
    complaint rows with same city. Source flagged in COL_EMAIL_SOURCE = 'EMAIL'.
    """
    try:
        excel    = get_excel()
        if not excel:
            return False
        wb_compl = find_wb(excel, get_quarter_wb_name()) or find_wb(excel, COMPLAINTS_WB)
        if not wb_compl:
            return False

        master_bc  = norm_bank(bank_from_email)
        sheet_name = get_sheet(master_bc)
        ws         = find_or_create_sheet(wb_compl, sheet_name)
        recv_dt    = strip_tz(recv_date)
        sol_key    = norm_sol(sol)

        # ── Lookup zonal manager from same city in existing rows ──────────────
        manager = _lookup_manager_by_city(ws, city)

        if is_duplicate(ws, sol_key, recv_dt, nature, master_bc,
                        city_in=city, manager_in=manager, address_in=address):
            print(f"  DUPLICATE (email-source): SOL={sol_key}")
            return "duplicate"

        # ── Generate complaint number ─────────────────────────────────────────
        from config import BANK_PREFIX_MAP
        bank_prefix_for_comp = next(
            (k for k, v in BANK_PREFIX_MAP.items() if norm_bank(v) == master_bc),
            bank_from_email.strip().split()[0].upper().replace(".", "")
        )
        comp_no = generate_complaint_number(bank_prefix_for_comp, recv_dt, amc_type_raw, ws)

        # Use effective date: if received after 18:00, use next working day
        effective_dt = get_complaint_effective_date(recv_dt)

        nr = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1

        ws.Cells(nr, COL_COMPLAINT_NO).Value  = comp_no
        ws.Cells(nr, COL_BANK_NAME).Value     = safe_cell_value(bank_from_email)
        ws.Cells(nr, COL_SOL_ID).Value        = sol_key
        ws.Cells(nr, COL_STATE).Value         = safe_cell_value(state)
        ws.Cells(nr, COL_CITY).Value          = safe_cell_value(city)
        ws.Cells(nr, COL_ADDRESS).Value       = safe_cell_value(address)
        ws.Cells(nr, COL_ZONAL_MANAGER).Value = safe_cell_value(manager)
        ws.Cells(nr, COL_NATURE_FAULT).Value  = safe_cell_value(nature)
        ws.Cells(nr, COL_EMAIL_SOURCE).Value  = "EMAIL"   # flag: came from email not MasterData

        if isinstance(effective_dt, (datetime, date)):
            ws.Cells(nr, COL_RECEIVED_DATE).Value = effective_dt.strftime("%Y-%m-%d %H:%M:%S")
        ws.Cells(nr, COL_RECEIVED_DATE).NumberFormat = "dd-mmm-yyyy"

        tentative = add_working_days(effective_dt, 3)
        if isinstance(tentative, (datetime, date)):
            ws.Cells(nr, COL_TENTATIVE_DATE).Value = tentative.strftime("%Y-%m-%d %H:%M:%S")
        ws.Cells(nr, COL_TENTATIVE_DATE).NumberFormat = "dd-mmm-yyyy"

        try:
            excel.DisplayAlerts = False   # suppress VBA validation popups
            wb_compl.Save()
            excel.DisplayAlerts = True
        except:
            wb_compl.Save()
        print(f"  LOGGED (email-source): {comp_no} sol={sol_key} manager={manager}")

        # Mirror to SQLite
        quarter = get_quarter_wb_name().replace("COMPLAINTS", "").replace(".xlsm", "")
        db.write_complaint_from_email(
            bank_from_email=bank_from_email, sol=sol_key,
            recv_date=recv_date, subj=subj, nature=nature,
            city=city, state=state, address=address,
            quarter=quarter, comp_no=comp_no, manager=manager,
        )

        return True

    except Exception as e:
        print(f"  write_complaint_from_email error: {e}")
        return False


def _lookup_manager_by_city(ws, city: str) -> str:
    """Scan ALL open quarter complaint sheets for matching city → manager name.

    Checks Q2 first (current), then Q1 (previous) so older data fills new quarters.
    """
    if not city:
        return ""
    city_up = city.strip().upper()

    # Collect all sheets with same name across all open quarter workbooks
    sheets_to_check = [ws]  # start with provided sheet
    try:
        excel = get_excel()
        if excel:
            for qname in QUARTER_WB_NAMES:
                wb_q = find_wb(excel, qname)
                if not wb_q:
                    continue
                ws_q = find_sheet(wb_q, ws.Name)
                if ws_q and ws_q != ws:
                    sheets_to_check.append(ws_q)
    except:
        pass

    for ws_check in sheets_to_check:
        try:
            last_row = ws_check.Cells(ws_check.Rows.Count, 1).End(-4162).Row
            if last_row < 2:
                continue
            cities   = ws_check.Range(ws_check.Cells(2, COL_CITY),          ws_check.Cells(last_row, COL_CITY)).Value
            managers = ws_check.Range(ws_check.Cells(2, COL_ZONAL_MANAGER), ws_check.Cells(last_row, COL_ZONAL_MANAGER)).Value
            for i in range(last_row - 2):
                ec = str(cities[i][0] if cities else "").strip().upper()
                em = str(managers[i][0] if managers else "").strip()
                if ec == city_up and em and em not in ("None", "NONE", ""):
                    return em
        except:
            continue
    return ""


# ══════════════════════════════════════════════════════════════════════════════
# FUNCTION 2 — Create new quarterly workbook
# ══════════════════════════════════════════════════════════════════════════════
def create_quarterly_wb(prev_wb_path: str, new_wb_name: str) -> bool:
    """Create a new quarterly complaints workbook by copying sheet structure from previous.

    Copies all sheets (empty — no data rows) with headers intact.
    Serial number will start from 001 automatically (empty sheet).
    """
    import os, shutil
    try:
        folder   = os.path.dirname(prev_wb_path)
        new_path = os.path.join(folder, new_wb_name)

        if os.path.exists(new_path):
            print(f"  {new_wb_name} already exists.")
            return True

        excel = get_excel()
        if not excel:
            return False

        # Find previous quarter wb
        prev_wb = None
        for w in excel.Workbooks:
            if w.FullName == prev_wb_path:
                prev_wb = w
                break
        if not prev_wb:
            print(f"  Previous workbook not found open: {prev_wb_path}")
            return False

        # Create new workbook
        new_wb = excel.Workbooks.Add()

        # Copy each sheet structure (headers only, no data)
        for sh_idx in range(1, prev_wb.Sheets.Count + 1):
            try:
                src_ws   = prev_wb.Sheets(sh_idx)
                sh_name  = src_ws.Name
                if sh_name in ("MissingSOLs", "DuplicatesLog"):
                    continue

                # Add sheet to new wb
                if sh_idx == 1:
                    dest_ws = new_wb.Sheets(1)
                    dest_ws.Name = sh_name[:31]
                else:
                    dest_ws = new_wb.Worksheets.Add(After=new_wb.Worksheets(new_wb.Worksheets.Count))
                    dest_ws.Name = sh_name[:31]

                # Copy header row only
                src_ws.Rows(1).Copy(dest_ws.Rows(1))

            except Exception as e:
                print(f"  Sheet copy error ({sh_name}): {e}")
                continue

        new_wb.SaveAs(new_path, FileFormat=52)  # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
        print(f"  Created {new_wb_name} at {new_path}")
        return True

    except Exception as e:
        print(f"  create_quarterly_wb error: {e}")
        return False


def check_and_create_new_quarter(current_wb_path: str):
    """Called on startup — if today is July/Oct/Jan 1st, create next quarter file."""
    from datetime import datetime
    today = datetime.now()
    # Quarter transition dates: Jul 1, Oct 1, Jan 1
    if today.day == 1 and today.month in (7, 10, 1):
        new_name = get_quarter_wb_name()
        print(f"  Quarter transition detected → creating {new_name}")
        create_quarterly_wb(current_wb_path, new_name)


# ══════════════════════════════════════════════════════════════════════════════
# FUNCTION 4 — Apply quotation closure to complaint row
# ══════════════════════════════════════════════════════════════════════════════
def apply_quotation_closure(comp_no: str, recv_date) -> bool:
    """Mark a complaint as closed with 'Quotation Received' remark."""
    from config import CLOSURE_PREFIX_SHEET_MAP
    try:
        prefix = comp_no.split('-')[0].upper()
        sheet_name = CLOSURE_PREFIX_SHEET_MAP.get(prefix)
        if not sheet_name:
            return False

        excel    = get_excel()
        if not excel:
            return False

        # Search both current and previous quarter workbooks
        wb_compl = None
        for qname in QUARTER_WB_NAMES:
            wb_compl = find_wb(excel, qname)
            if wb_compl:
                ws = find_sheet(wb_compl, sheet_name)
                if ws:
                    # Search for complaint number
                    last_row  = ws.Cells(ws.Rows.Count, COL_COMPLAINT_NO).End(-4162).Row
                    comp_vals = ws.Range(ws.Cells(1, COL_COMPLAINT_NO),
                                        ws.Cells(last_row, COL_COMPLAINT_NO)).Value
                    for r in range(1, last_row):
                        cv = str(comp_vals[r][0]).strip()
                        if cv.upper().split('/')[0] == comp_no.upper().split('/')[0]:
                            existing = str(ws.Cells(r + 1, COL_STATUS).Value).strip().upper()
                            if existing == "CLOSED":
                                return True
                            recv_dt = strip_tz(recv_date)
                            ws.Cells(r + 1, COL_CLOSE_DATE).Value   = recv_dt.strftime("%Y-%m-%d %H:%M:%S") if isinstance(recv_dt, (datetime, date)) else recv_dt
                            ws.Cells(r + 1, COL_STATUS).Value       = "CLOSED"
                            ws.Cells(r + 1, COL_CLOSE_REMARK).Value = "Quotation Received"
                            ws.Cells(r + 1, COL_CLOSE_DATE).NumberFormat = "dd-mmm-yyyy"
                            wb_compl.Save()
                            print(f"  QUOTATION CLOSURE: {comp_no} row={r+1}")
                            # Mirror to SQLite
                            db.apply_quotation_closure(comp_no, recv_date)
                            return True
        return False
    except Exception as e:
        print(f"  apply_quotation_closure error: {e}")
        return False


# ── FIND OPEN COMPLAINT BY SOL ────────────────────────────────────────────────
def find_open_complaint(sol_key, bank_canon):
    """Find an existing OPEN complaint row for the same SOL + bank across all quarters.

    Returns dict with complaint details if found, None if no open complaint exists.
    """
    try:
        excel = get_excel()
        if not excel:
            return None

        sol_col = COL_SBI_SOL_BACKUP if norm_bank(bank_canon) == "STATE BANK OF INDIA" else COL_SOL_ID

        for qname in QUARTER_WB_NAMES:
            wb = find_wb(excel, qname)
            if not wb:
                continue
            for sh_idx in range(1, wb.Sheets.Count + 1):
                ws = wb.Sheets(sh_idx)
                sh_name = ws.Name
                if sh_name in ("MissingSOLs", "DuplicatesLog", "ClosureLog"):
                    continue
                last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
                if last_row < 2:
                    continue

                sols   = ws.Range(ws.Cells(1, sol_col), ws.Cells(last_row, sol_col)).Value
                banks  = ws.Range(ws.Cells(1, COL_BANK_NAME), ws.Cells(last_row, COL_BANK_NAME)).Value
                statuses = ws.Range(ws.Cells(1, COL_STATUS), ws.Cells(last_row, COL_STATUS)).Value
                close_vals = ws.Range(ws.Cells(1, COL_CLOSE_DATE), ws.Cells(last_row, COL_CLOSE_DATE)).Value

                for r in range(1, last_row):
                    esol = norm_sol(sols[r][0])
                    if esol.upper() != sol_key.upper():
                        continue
                    eb = str(banks[r][0]).upper().strip()
                    if eb and norm_bank(eb) != norm_bank(bank_canon):
                        continue
                    status_val = str(statuses[r][0] or "").strip().upper()
                    close_val  = close_vals[r][0]
                    is_closed  = (status_val == "CLOSED") or (
                        close_val and str(close_val).strip() not in ("", "None"))
                    if is_closed:
                        continue

                    row = r + 1
                    return {
                        "comp_no":       str(ws.Cells(row, COL_COMPLAINT_NO).Value or "").strip(),
                        "bank":          str(ws.Cells(row, COL_BANK_NAME).Value or "").strip(),
                        "sol":           str(ws.Cells(row, COL_SOL_ID).Value or "").strip(),
                        "state":         str(ws.Cells(row, COL_STATE).Value or "").strip(),
                        "city":          str(ws.Cells(row, COL_CITY).Value or "").strip(),
                        "address":       str(ws.Cells(row, COL_ADDRESS).Value or "").strip(),
                        "manager":       str(ws.Cells(row, COL_ZONAL_MANAGER).Value or "").strip(),
                        "received_date": ws.Cells(row, COL_RECEIVED_DATE).Value,
                        "fault":         str(ws.Cells(row, COL_NATURE_FAULT).Value or "").strip(),
                        "tentative":     ws.Cells(row, COL_TENTATIVE_DATE).Value,
                        "sheet":         sh_name,
                        "quarter":       qname,
                    }
        return None
    except Exception as e:
        print(f"  find_open_complaint error: {e}")
        return None
