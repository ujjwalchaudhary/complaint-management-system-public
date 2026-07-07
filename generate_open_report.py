# ══════════════════════════════════════════════════════════════════════════════
# generate_open_report.py — Generate Excel report of unclosed complaints
# ══════════════════════════════════════════════════════════════════════════════
import win32com.client
from datetime import datetime
import os

OUTPUT_DIR = r"C:\mimo\reports"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def main():
    # ── Connect to Excel ──────────────────────────────────────────────────────
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
    except:
        print("ERROR: Excel not running.")
        return

    wb = None
    for w in excel.Workbooks:
        if "COMPLAINTSQ1" in w.Name.upper():
            wb = w
            break
    if not wb:
        print("ERROR: COMPLAINTSQ1 not found.")
        return

    print(f"Workbook: {wb.Name}")

    # ── Collect unclosed complaints ───────────────────────────────────────────
    all_complaints = []

    for ws in wb.Worksheets:
        name = ws.Name
        if name in ("MissingSOLs", "DuplicatesLog", "ClosureLog"):
            continue

        last_row = ws.UsedRange.Rows.Count
        if last_row < 2:
            continue

        print(f"Scanning: {name} ({last_row} rows)")

        for r in range(2, last_row + 1):
            comp = str(ws.Cells(r, 1).Text or "").strip()
            bank = str(ws.Cells(r, 2).Text or "").strip()
            sol = str(ws.Cells(r, 3).Text or "").strip()
            state = str(ws.Cells(r, 4).Text or "").strip()
            city = str(ws.Cells(r, 5).Text or "").strip()
            address = str(ws.Cells(r, 6).Text or "").strip()
            manager = str(ws.Cells(r, 7).Text or "").strip()
            recv_date = str(ws.Cells(r, 8).Text or "").strip()
            nature = str(ws.Cells(r, 9).Text or "").strip()
            tent_date = str(ws.Cells(r, 10).Text or "").strip()
            status = str(ws.Cells(r, 15).Text or "").strip()

            if status.upper() != "CLOSED" and comp and comp != "None":
                all_complaints.append({
                    "complaint_no": comp,
                    "bank": bank,
                    "sol_id": sol,
                    "state": state,
                    "city": city,
                    "address": address,
                    "manager": manager,
                    "received_date": recv_date,
                    "nature": nature,
                    "tentative_date": tent_date,
                    "sheet": name,
                    "row": r
                })

    print(f"\nTotal unclosed complaints: {len(all_complaints)}")

    if not all_complaints:
        print("No unclosed complaints found.")
        return

    # ── Create new workbook for report ────────────────────────────────────────
    new_wb = excel.Workbooks.Add()
    ws_report = new_wb.Sheets(1)
    ws_report.Name = "Unclosed Complaints"

    # ── Title ─────────────────────────────────────────────────────────────────
    ws_report.Range("A1:L1").Merge()
    ws_report.Range("A1").Value = f"UNCLOSED COMPLAINTS REPORT — {datetime.now().strftime('%d-%b-%Y %H:%M')}"
    ws_report.Range("A1").Font.Size = 14
    ws_report.Range("A1").Font.Bold = True
    ws_report.Range("A1").HorizontalAlignment = -4108  # xlCenter

    ws_report.Range("A2:L2").Merge()
    ws_report.Range("A2").Value = f"Total: {len(all_complaints)} complaints need closure update"
    ws_report.Range("A2").Font.Size = 11
    ws_report.Range("A2").Font.Color = 255  # Red
    ws_report.Range("A2").HorizontalAlignment = -4108

    # ── Headers ───────────────────────────────────────────────────────────────
    headers = [
        "S.No", "Complaint No", "Bank", "Sol ID", "State", "City",
        "Manager", "Received Date", "Nature of Fault", "Tentative Date",
        "Sheet", "Days Pending"
    ]

    header_range = ws_report.Range("A4:L4")
    header_range.Font.Bold = True
    header_range.Interior.Color = 4472943  # Blue
    header_range.Font.Color = 16777215  # White
    header_range.HorizontalAlignment = -4108

    for i, h in enumerate(headers, 1):
        ws_report.Cells(4, i).Value = h

    # ── Data rows ─────────────────────────────────────────────────────────────
    row_num = 5
    today = datetime.now()

    for idx, c in enumerate(all_complaints, 1):
        # Calculate days pending
        days_pending = ""
        try:
            tent_str = c["tentative_date"]
            if tent_str:
                for fmt in ("%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y"):
                    try:
                        tent_dt = datetime.strptime(tent_str.split()[0], fmt)
                        days_pending = (today - tent_dt).days
                        break
                    except:
                        continue
        except:
            pass

        ws_report.Cells(row_num, 1).Value = idx
        ws_report.Cells(row_num, 2).Value = c["complaint_no"]
        ws_report.Cells(row_num, 3).Value = c["bank"]
        ws_report.Cells(row_num, 4).Value = c["sol_id"]
        ws_report.Cells(row_num, 5).Value = c["state"]
        ws_report.Cells(row_num, 6).Value = c["city"]
        ws_report.Cells(row_num, 7).Value = c["manager"]
        ws_report.Cells(row_num, 8).Value = c["received_date"]
        ws_report.Cells(row_num, 9).Value = c["nature"]
        ws_report.Cells(row_num, 10).Value = c["tentative_date"]
        ws_report.Cells(row_num, 11).Value = c["sheet"]
        ws_report.Cells(row_num, 12).Value = days_pending

        # Color overdue rows red
        if isinstance(days_pending, int) and days_pending > 0:
            ws_report.Range(ws_report.Cells(row_num, 1), ws_report.Cells(row_num, 12)).Interior.Color = 8421631  # Light red

        row_num += 1

    # ── Column widths ─────────────────────────────────────────────────────────
    col_widths = [6, 28, 30, 12, 18, 18, 20, 16, 35, 16, 12, 14]
    for i, w in enumerate(col_widths, 1):
        ws_report.Columns(i).ColumnWidth = w

    # ── Freeze panes ──────────────────────────────────────────────────────────
    ws_report.Range("A5").Select()
    excel.ActiveWindow.FreezePanes = True

    # ── Auto filter ───────────────────────────────────────────────────────────
    ws_report.Range(f"A4:L{row_num - 1}").AutoFilter(1)

    # ── Save ──────────────────────────────────────────────────────────────────
    report_name = f"Unclosed_Complaints_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    report_path = os.path.join(OUTPUT_DIR, report_name)
    new_wb.SaveAs(report_path, FileFormat=51)
    print(f"\nReport saved: {report_path}")
    print(f"Total rows: {len(all_complaints)}")

if __name__ == "__main__":
    main()
