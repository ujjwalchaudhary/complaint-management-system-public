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
    print(f"Workbook: {wb.Name}")
    ws = None
    for s in wb.Worksheets:
        if s.Name == "DuplicatesLog":
            ws = s
            break
    if not ws:
        print("DuplicatesLog sheet not found")
    else:
        last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        print(f"Total rows (incl header): {last_row}")
        print()
        for r in range(1, min(last_row + 1, 101)):
            row_data = []
            for c in range(1, 8):
                v = ws.Cells(r, c).Value
                row_data.append(str(v) if v else "")
            print(" | ".join(row_data))
