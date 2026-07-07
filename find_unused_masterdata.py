"""Find MasterData entries with no complaints logged — safe to delete."""
import win32com.client
import time

MASTERDATA_WB = "MASTERDATA.xlsx"
QUARTER_WB_NAMES = ["COMPLAINTSQ1.xlsm", "COMPLAINTSQ2.xlsm",
                    "COMPLAINTSQ3.xlsm", "COMPLAINTSQ4.xlsm"]

COL_SOL_ID = 1        # Col A in MasterData
COL_BANK = 5          # Col E in MasterData
COL_AMC_TYPE = 9      # Col I in MasterData

COL_COMP_NO = 1       # Col A in complaints
COL_COMP_SOL = 3      # Col C in complaints
COL_COMP_BANK = 2     # Col B in complaints

def norm_sol(sol):
    if sol is None:
        return ""
    s = str(sol).strip().replace(".0", "")
    return s.upper()

def main():
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
    except:
        print("ERROR: Excel must be running.")
        return

    # ── Load MasterData ──
    wb_master = None
    for w in excel.Workbooks:
        if MASTERDATA_WB.lower() in w.Name.lower():
            wb_master = w
            break
    if not wb_master:
        print("ERROR: MasterData.xlsx not open.")
        return

    ws_master = wb_master.Sheets("Sheet1")
    last_row = ws_master.Cells(ws_master.Rows.Count, 1).End(-4162).Row
    print(f"  MasterData: {last_row - 1} entries")

    master_sols = {}
    master_banks = {}
    for r in range(2, last_row + 1):
        sol = norm_sol(ws_master.Cells(r, COL_SOL_ID).Value)
        bank = str(ws_master.Cells(r, COL_BANK).Value or "").strip()
        amc = str(ws_master.Cells(r, COL_AMC_TYPE).Value or "").strip()
        if sol:
            master_sols[sol] = r
            master_banks[sol] = bank

    # ── Collect all SOLs used in complaint sheets ──
    used_sols = set()
    total_complaints = 0

    for qname in QUARTER_WB_NAMES:
        wb = None
        for w in excel.Workbooks:
            if qname.lower() in w.Name.lower():
                wb = w
                break
        if not wb:
            continue

        for sh_idx in range(1, wb.Sheets.Count + 1):
            ws = wb.Sheets(sh_idx)
            sh_name = ws.Name
            if sh_name in ("MissingSOLs", "DuplicatesLog", "ClosureLog"):
                continue

            last_r = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
            if last_r < 2:
                continue

            total_complaints += last_r - 1

            sols = ws.Range(ws.Cells(2, COL_COMP_SOL),
                           ws.Cells(last_r, COL_COMP_SOL)).Value
            if sols:
                if isinstance(sols[0], tuple):
                    for row in sols:
                        s = norm_sol(row[0])
                        if s:
                            used_sols.add(s)
                else:
                    s = norm_sol(sols)
                    if s:
                        used_sols.add(s)

    # ── Find unused SOLs ──
    unused = []
    used_count = 0
    for sol, row in master_sols.items():
        if sol in used_sols:
            used_count += 1
        else:
            unused.append((sol, master_banks[sol], row))

    print(f"  Complaint sheets: {total_complaints} total rows, {len(used_sols)} unique SOLs")
    print(f"  MasterData: {used_count} used, {len(unused)} UNUSED\n")

    if not unused:
        print("  All MasterData entries have complaints. Nothing to delete.")
        return

    # Group unused by bank
    from collections import defaultdict
    bank_groups = defaultdict(list)
    for sol, bank, row in unused:
        bank_groups[bank].append((sol, row))

    print("=" * 70)
    print(f"  UNUSED ENTRIES BY BANK ({len(unused)} total):")
    print("=" * 70)

    for bank in sorted(bank_groups.keys()):
        entries = bank_groups[bank]
        print(f"\n  {bank} ({len(entries)} rows)")
        print(f"  {'-' * 50}")
        for sol, row in sorted(entries, key=lambda x: x[1]):
            print(f"    Row {row:>4}: SOL={sol}")

    # Write to file for easy reference
    with open("unused_masterdata_entries.txt", "w", encoding="utf-8") as f:
        f.write(f"UNUSED MasterData entries ({len(unused)} total)\n")
        f.write(f"Generated: {__import__('datetime').datetime.now().strftime('%Y-%m-%d %H:%M')}\n\n")
        for bank in sorted(bank_groups.keys()):
            entries = bank_groups[bank]
            f.write(f"\n{bank} ({len(entries)} rows)\n")
            f.write("-" * 50 + "\n")
            for sol, row in sorted(entries, key=lambda x: x[1]):
                f.write(f"  Row {row:>4}: SOL={sol}\n")

    print(f"\n  Saved to unused_masterdata_entries.txt")

if __name__ == "__main__":
    main()
