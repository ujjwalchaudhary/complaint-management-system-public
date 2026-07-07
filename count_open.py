import win32com.client

xl = win32com.client.GetActiveObject("Excel.Application")
wb = None
for w in xl.Workbooks:
    if "COMPLAINTS" in w.Name.upper():
        wb = w
        break

if not wb:
    print("COMPLAINTS workbook not found")
else:
    print(f"Workbook: {wb.Name}\n")
    print(f"{'Sheet':<30} {'Total':>8} {'Closed':>8} {'Open':>8}")
    print("-" * 58)
    grand_total = 0
    grand_closed = 0
    grand_open = 0
    for s in wb.Worksheets:
        sh_name = s.Name
        if sh_name in ("MissingSOLs", "DuplicatesLog"):
            continue
        last_row = s.Cells(s.Rows.Count, 1).End(-4162).Row
        if last_row < 2:
            print(f"{sh_name:<30} {'0':>8} {'0':>8} {'0':>8}")
            continue
        total = 0
        closed = 0
        for r in range(2, last_row + 1):
            comp = str(s.Cells(r, 1).Value or "").strip()
            if not comp or comp in ("None", "0", ""):
                continue
            total += 1
            status = str(s.Cells(r, 15).Value or "").strip().upper()
            close_date = s.Cells(r, 14).Value
            if status == "CLOSED" or (close_date and str(close_date).strip() not in ("", "None")):
                closed += 1
        open_count = total - closed
        grand_total += total
        grand_closed += closed
        grand_open += open_count
        print(f"{sh_name:<30} {total:>8} {closed:>8} {open_count:>8}")
    print("-" * 58)
    print(f"{'TOTAL':<30} {grand_total:>8} {grand_closed:>8} {grand_open:>8}")
