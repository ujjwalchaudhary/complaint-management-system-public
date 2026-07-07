import win32com.client

xl = win32com.client.GetActiveObject("Excel.Application")
wb = None
for w in xl.Workbooks:
    if "MASTERDATA" in w.Name.upper():
        wb = w
        break

if not wb:
    print("MASTERDATA workbook not found")
else:
    ws = wb.Sheets("Sheet1")
    last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    print(f"Total rows: {last_row}")
    count = 0
    for r in range(2, last_row + 1):
        bank = str(ws.Cells(r, 5).Value or "").strip().upper()
        if "IDFC" in bank:
            sol = ws.Cells(r, 1).Value
            bank_name = ws.Cells(r, 5).Value
            state = ws.Cells(r, 2).Value
            city = ws.Cells(r, 3).Value
            addr = ws.Cells(r, 4).Value
            manager = ws.Cells(r, 6).Value
            print(f"Row {r}: SOL={sol} | Bank={bank_name} | State={state} | City={city} | Addr={addr} | Manager={manager}")
            count += 1
            if count >= 5:
                break
    print(f"\nIDFC entries found: {count}+")
