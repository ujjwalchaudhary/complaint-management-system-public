import win32com.client
from datetime import datetime
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT_DIR = r"C:\mimo\reports"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def main():
    # ── Connect to Excel and read data ────────────────────────────────────────
    excel = win32com.client.GetActiveObject("Excel.Application")
    wb = None
    for w in excel.Workbooks:
        if "COMPLAINTSQ1" in w.Name.upper():
            wb = w
            break
    if not wb:
        print("ERROR: COMPLAINTSQ1 not found")
        return

    unclosed = []
    for ws in wb.Worksheets:
        name = ws.Name
        if name in ("MissingSOLs", "DuplicatesLog", "ClosureLog"):
            continue
        last_row = ws.UsedRange.Rows.Count
        if last_row < 2:
            continue
        for r in range(2, last_row + 1):
            comp = str(ws.Cells(r, 1).Text or "").strip()
            status = str(ws.Cells(r, 15).Text or "").strip()
            if status.upper() != "CLOSED" and comp and comp != "None":
                unclosed.append({
                    "comp": comp,
                    "bank": str(ws.Cells(r, 2).Text or "").strip(),
                    "sol": str(ws.Cells(r, 3).Text or "").strip(),
                    "state": str(ws.Cells(r, 4).Text or "").strip(),
                    "city": str(ws.Cells(r, 5).Text or "").strip(),
                    "mgr": str(ws.Cells(r, 7).Text or "").strip(),
                    "recv": str(ws.Cells(r, 8).Text or "").strip(),
                    "nature": str(ws.Cells(r, 9).Text or "").strip(),
                    "tent": str(ws.Cells(r, 10).Text or "").strip(),
                    "sheet": name
                })

    print(f"Unclosed complaints: {len(unclosed)}")

    # ── Create workbook with openpyxl ─────────────────────────────────────────
    new_wb = Workbook()

    # Styles
    title_font = Font(name='Calibri', size=16, bold=True)
    subtitle_font = Font(name='Calibri', size=11, bold=True, color="FF0000")
    header_font = Font(name='Calibri', size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # ══════════════════════════════════════════════════════════════════════════
    # SUMMARY SHEET
    # ══════════════════════════════════════════════════════════════════════════
    ws_sum = new_wb.active
    ws_sum.title = "Summary"

    # Title
    ws_sum.merge_cells("A1:G1")
    ws_sum["A1"] = "UNCLOSED COMPLAINTS SUMMARY REPORT"
    ws_sum["A1"].font = title_font
    ws_sum["A1"].alignment = Alignment(horizontal='center')

    ws_sum.merge_cells("A2:G2")
    ws_sum["A2"] = f"Generated: {datetime.now().strftime('%d-%b-%Y %H:%M')}"
    ws_sum["A2"].font = Font(size=10, color="808080")
    ws_sum["A2"].alignment = Alignment(horizontal='center')

    # Overall stats
    ws_sum["A4"] = "OVERALL STATISTICS"
    ws_sum["A4"].font = Font(size=12, bold=True)
    ws_sum["A5"] = "Total Unclosed Complaints:"
    ws_sum["B5"] = len(unclosed)
    ws_sum["B5"].font = Font(bold=True, color="FF0000")

    # Bank-wise breakdown
    ws_sum["A7"] = "BANK-WISE BREAKDOWN"
    ws_sum["A7"].font = Font(size=12, bold=True)

    headers = ["S.No", "Bank / Sheet", "Unclosed Count", "% of Total"]
    for i, h in enumerate(headers, 1):
        cell = ws_sum.cell(row=8, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')

    # Group by sheet
    from collections import Counter
    sheet_counts = Counter(c["sheet"] for c in unclosed)
    sorted_sheets = sorted(sheet_counts.items(), key=lambda x: x[1], reverse=True)

    row = 9
    for idx, (sheet, count) in enumerate(sorted_sheets, 1):
        pct = round((count / len(unclosed)) * 100, 1)
        ws_sum.cell(row=row, column=1, value=idx).border = thin_border
        ws_sum.cell(row=row, column=2, value=sheet).border = thin_border
        ws_sum.cell(row=row, column=3, value=count).border = thin_border
        ws_sum.cell(row=row, column=4, value=f"{pct}%").border = thin_border
        row += 1

    # Total row
    ws_sum.cell(row=row, column=2, value="TOTAL").font = Font(bold=True)
    ws_sum.cell(row=row, column=2).fill = gray_fill
    ws_sum.cell(row=row, column=3, value=len(unclosed)).font = Font(bold=True)
    ws_sum.cell(row=row, column=3).fill = gray_fill
    ws_sum.cell(row=row, column=4, value="100%").fill = gray_fill
    for c in range(1, 5):
        ws_sum.cell(row=row, column=c).border = thin_border

    # Tentative date breakdown
    row += 2
    ws_sum.cell(row=row, column=1, value="TENTATIVE DATE BREAKDOWN").font = Font(size=12, bold=True)
    row += 1

    today = datetime.now()
    overdue = due_today = this_week = later = 0
    for c in unclosed:
        tent_str = c["tent"]
        if tent_str:
            try:
                tent_dt = datetime.strptime(tent_str.split()[0], "%d-%b-%Y")
                days_diff = (tent_dt - today).days
                if days_diff < 0: overdue += 1
                elif days_diff == 0: due_today += 1
                elif days_diff <= 7: this_week += 1
                else: later += 1
            except:
                try:
                    tent_dt = datetime.strptime(tent_str.split()[0], "%d-%b-%y")
                    days_diff = (tent_dt - today).days
                    if days_diff < 0: overdue += 1
                    elif days_diff == 0: due_today += 1
                    elif days_diff <= 7: this_week += 1
                    else: later += 1
                except:
                    later += 1
        else:
            later += 1

    categories = [
        ("OVERDUE (past tentative)", overdue, red_fill),
        ("Due TODAY", due_today, yellow_fill),
        ("Due THIS WEEK (1-7 days)", this_week, green_fill),
        ("Due LATER (8+ days)", later, None),
    ]

    for i, h in enumerate(["Category", "Count", "%"], 1):
        cell = ws_sum.cell(row=row, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    row += 1

    for cat_name, cat_count, fill in categories:
        pct = round((cat_count / len(unclosed)) * 100, 1) if len(unclosed) > 0 else 0
        ws_sum.cell(row=row, column=1, value=cat_name).border = thin_border
        ws_sum.cell(row=row, column=2, value=cat_count).border = thin_border
        ws_sum.cell(row=row, column=3, value=f"{pct}%").border = thin_border
        if fill:
            for c in range(1, 4):
                ws_sum.cell(row=row, column=c).fill = fill
        row += 1

    # Top 10 overdue
    row += 1
    ws_sum.cell(row=row, column=1, value="TOP 10 OVERDUE COMPLAINTS").font = Font(size=12, bold=True)
    row += 1

    overdue_list = []
    for c in unclosed:
        tent_str = c["tent"]
        if tent_str:
            try:
                tent_dt = datetime.strptime(tent_str.split()[0], "%d-%b-%Y")
            except:
                try:
                    tent_dt = datetime.strptime(tent_str.split()[0], "%d-%b-%y")
                except:
                    continue
            if tent_dt < today:
                days_over = (today - tent_dt).days
                overdue_list.append({**c, "days_over": days_over})

    overdue_list.sort(key=lambda x: x["days_over"], reverse=True)

    for i, h in enumerate(["Complaint No", "Bank", "Tentative Date", "Days Overdue", "Manager"], 1):
        cell = ws_sum.cell(row=row, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
    row += 1

    for c in overdue_list[:10]:
        ws_sum.cell(row=row, column=1, value=c["comp"]).border = thin_border
        ws_sum.cell(row=row, column=2, value=c["bank"]).border = thin_border
        ws_sum.cell(row=row, column=3, value=c["tent"]).border = thin_border
        ws_sum.cell(row=row, column=4, value=c["days_over"]).border = thin_border
        ws_sum.cell(row=row, column=5, value=c["mgr"]).border = thin_border
        for col in range(1, 6):
            ws_sum.cell(row=row, column=col).fill = red_fill
        row += 1

    # Column widths for Summary
    ws_sum.column_dimensions['A'].width = 32
    ws_sum.column_dimensions['B'].width = 30
    ws_sum.column_dimensions['C'].width = 18
    ws_sum.column_dimensions['D'].width = 14
    ws_sum.column_dimensions['E'].width = 25

    # ══════════════════════════════════════════════════════════════════════════
    # DATA SHEET
    # ══════════════════════════════════════════════════════════════════════════
    ws_data = new_wb.create_sheet("Unclosed Complaints")

    data_headers = ["S.No", "Complaint No", "Bank", "Sol ID", "State", "City",
                    "Manager", "Received Date", "Nature of Fault", "Tentative Date", "Sheet"]
    for i, h in enumerate(data_headers, 1):
        cell = ws_data.cell(row=1, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border

    for idx, c in enumerate(unclosed, 1):
        row = idx + 1
        ws_data.cell(row=row, column=1, value=idx)
        ws_data.cell(row=row, column=2, value=c["comp"])
        ws_data.cell(row=row, column=3, value=c["bank"])
        ws_data.cell(row=row, column=4, value=c["sol"])
        ws_data.cell(row=row, column=5, value=c["state"])
        ws_data.cell(row=row, column=6, value=c["city"])
        ws_data.cell(row=row, column=7, value=c["mgr"])
        ws_data.cell(row=row, column=8, value=c["recv"])
        ws_data.cell(row=row, column=9, value=c["nature"])
        ws_data.cell(row=row, column=10, value=c["tent"])
        ws_data.cell(row=row, column=11, value=c["sheet"])

    # Column widths for Data
    col_widths = [6, 28, 30, 12, 18, 18, 20, 16, 35, 16, 12]
    for i, w in enumerate(col_widths, 1):
        ws_data.column_dimensions[get_column_letter(i)].width = w

    # Freeze panes
    ws_data.freeze_panes = "A2"

    # Auto filter
    ws_data.auto_filter.ref = f"A1:K{len(unclosed) + 1}"

    # ── Save ──────────────────────────────────────────────────────────────────
    report_name = f"Unclosed_Complaints_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    report_path = os.path.join(OUTPUT_DIR, report_name)
    new_wb.save(report_path)

    print(f"\n{'='*60}")
    print(f"REPORT SAVED: {report_path}")
    print(f"{'='*60}")
    print(f"Sheets: Summary + Unclosed Complaints")
    print(f"Total unclosed: {len(unclosed)}")
    print(f"Overdue: {overdue} | Due Today: {due_today} | This Week: {this_week} | Later: {later}")
    print(f"{'='*60}")

if __name__ == "__main__":
    main()
