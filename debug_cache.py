import sys; sys.path.insert(0, r'C:\mimo')
import win32com.client
from utils import norm_sol, norm_bank

xl = win32com.client.GetActiveObject("Excel.Application")
wb = None
for w in xl.Workbooks:
    if "MASTERDATA" in w.Name.upper():
        wb = w
        break

ws = wb.Sheets("Sheet1")
last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row

# Check row 6222 specifically
r = 6222
sol_val = ws.Cells(r, 1).Value
bank_val = ws.Cells(r, 5).Value
sol_key = norm_sol(sol_val)
bank_can = norm_bank(str(bank_val))
combo = f"{sol_key}|{bank_can}"
print(f"Row {r}: raw_sol={sol_val} raw_bank={bank_val}")
print(f"Normalized: sol={sol_key} bank={bank_can}")
print(f"Combo key: {combo}")

# Now scan for this SOL in the cache range
print(f"\nSearching for SOL 42161 in cache range...")
sol_vals = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, 1)).Value
bank_vals = ws.Range(ws.Cells(1, 5), ws.Cells(last_row, 5)).Value

found = False
for idx in range(1, last_row):
    raw_sol = sol_vals[idx][0]
    raw_bank = bank_vals[idx][0]
    sk = norm_sol(raw_sol)
    if sk == "42161":
        bc = norm_bank(str(raw_bank))
        print(f"  Cache hit at idx={idx}: sol={sk} bank={bc} combo={sk}|{bc} excel_row={idx+1}")
        found = True
if not found:
    print("  SOL 42161 NOT found in cache scan!")
