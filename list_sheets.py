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
    print("Sheets:")
    for s in wb.Worksheets:
        print(f"  - {s.Name}")
