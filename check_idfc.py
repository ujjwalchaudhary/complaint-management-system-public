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
    ws = None
    for s in wb.Worksheets:
        if s.Name == "IDFC":
            ws = s
            break
    if not ws:
        print("IDFC sheet not found")
    else:
        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        print(f"IDFC sheet last row: {last_row}")
        # Check last 3 rows
        for r in range(max(2, last_row - 2), last_row + 1):
            comp = ws.Cells(r, 1).Value
            bank = ws.Cells(r, 2).Value
            sol = ws.Cells(r, 3).Value
            state = ws.Cells(r, 4).Value
            city = ws.Cells(r, 5).Value
            fault = ws.Cells(r, 9).Value
            status = ws.Cells(r, 15).Value
            print(f"Row {r}: comp={comp} | bank={bank} | sol={sol} | state={state} | city={city} | fault={fault} | status={status}")
