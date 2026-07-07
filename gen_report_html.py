import win32com.client
from datetime import datetime, timedelta
import os
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT_DIR = r"C:\mimo\reports"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def parse_date(date_str):
    if not date_str:
        return None
    for fmt in ("%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(date_str.split()[0], fmt)
        except:
            continue
    return None

def main():
    # ── Read data from Excel ──────────────────────────────────────────────────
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
                    "mgr": str(ws.Cells(r, 7).Text or "").strip() or "UNASSIGNED",
                    "recv": str(ws.Cells(r, 8).Text or "").strip(),
                    "nature": str(ws.Cells(r, 9).Text or "").strip(),
                    "tent": str(ws.Cells(r, 10).Text or "").strip(),
                    "sheet": name
                })

    print(f"Unclosed: {len(unclosed)}")

    today = datetime.now()

    # ── Group by manager ──────────────────────────────────────────────────────
    mgr_groups = defaultdict(list)
    for c in unclosed:
        mgr_groups[c["mgr"]].append(c)

    # Calculate stats per manager
    mgr_stats = []
    for mgr, complaints in mgr_groups.items():
        overdue_count = 0
        oldest_days = 0
        for c in complaints:
            dt = parse_date(c["tent"])
            if dt:
                days = (today - dt).days
                if days > 0:
                    overdue_count += 1
                if days > oldest_days:
                    oldest_days = days
        mgr_stats.append({
            "mgr": mgr,
            "open": len(complaints),
            "overdue": overdue_count,
            "oldest": oldest_days,
            "complaints": complaints
        })

    mgr_stats.sort(key=lambda x: x["open"], reverse=True)

    total_open = len(unclosed)
    total_overdue = sum(m["overdue"] for m in mgr_stats)
    total_mgrs = len(mgr_stats)

    # ══════════════════════════════════════════════════════════════════════════
    # CREATE WORKBOOK
    # ══════════════════════════════════════════════════════════════════════════
    new_wb = Workbook()

    # Styles
    title_font = Font(name='Calibri', size=16, bold=True, color="1A237E")
    header_font = Font(name='Calibri', size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1A237E", end_color="1A237E", fill_type="solid")
    sub_header_fill = PatternFill(start_color="5C6BC0", end_color="5C6BC0", fill_type="solid")
    red_font = Font(name='Calibri', size=11, bold=True, color="C62828")
    orange_font = Font(name='Calibri', size=11, bold=True, color="E65100")
    green_font = Font(name='Calibri', size=11, bold=True, color="2E7D32")
    white_font = Font(name='Calibri', size=11, bold=True, color="FFFFFF")
    total_fill = PatternFill(start_color="1A237E", end_color="1A237E", fill_type="solid")
    light_blue_fill = PatternFill(start_color="E8EAF6", end_color="E8EAF6", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    # ══════════════════════════════════════════════════════════════════════════
    # SUMMARY SHEET
    # ══════════════════════════════════════════════════════════════════════════
    ws = new_wb.active
    ws.title = "Summary"

    # Title
    ws.merge_cells("A1:H1")
    ws["A1"] = "ANG India - Weekly Complaint Summary"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal='center')

    ws.merge_cells("A2:H2")
    ws["A2"] = f"Generated: {today.strftime('%d-%b-%Y %H:%M')}"
    ws["A2"].font = Font(size=10, color="888888")
    ws["A2"].alignment = Alignment(horizontal='center')

    # ── Summary Cards (as table) ──────────────────────────────────────────────
    ws["A4"] = "Total Open"
    ws["A4"].font = Font(size=10, color="888888")
    ws["A5"] = total_open
    ws["A5"].font = Font(size=28, bold=True, color="E65100")

    ws["B4"] = "Overdue (past tentative)"
    ws["B4"].font = Font(size=10, color="888888")
    ws["B5"] = total_overdue
    ws["B5"].font = Font(size=28, bold=True, color="C62828")

    ws["C4"] = "Zonal Managers"
    ws["C4"].font = Font(size=10, color="888888")
    ws["C5"] = total_mgrs
    ws["C5"].font = Font(size=28, bold=True, color="2E7D32")

    # ── Manager Summary Table ─────────────────────────────────────────────────
    ws["A7"] = "All Managers Summary"
    ws["A7"].font = Font(size=13, bold=True, color="1A237E")

    mgr_headers = ["#", "Manager", "Open", "Overdue", "Oldest"]
    for i, h in enumerate(mgr_headers, 1):
        cell = ws.cell(row=8, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')

    row = 9
    for idx, m in enumerate(mgr_stats, 1):
        ws.cell(row=row, column=1, value=idx).border = thin_border

        cell_mgr = ws.cell(row=row, column=2, value=m["mgr"])
        cell_mgr.font = Font(bold=True)
        cell_mgr.border = thin_border

        ws.cell(row=row, column=3, value=m["open"]).border = thin_border

        cell_overdue = ws.cell(row=row, column=4, value=m["overdue"])
        cell_overdue.border = thin_border
        if m["overdue"] > 0:
            cell_overdue.font = red_font

        oldest_str = f"{m['oldest']}d" if m["oldest"] > 0 else "-"
        cell_oldest = ws.cell(row=row, column=5, value=oldest_str)
        cell_oldest.border = thin_border
        if m["oldest"] >= 14:
            cell_oldest.font = red_font
        elif m["oldest"] >= 7:
            cell_oldest.font = orange_font

        row += 1

    # Total row
    for c in range(1, 6):
        ws.cell(row=row, column=c).fill = total_fill
        ws.cell(row=row, column=c).font = white_font
        ws.cell(row=row, column=c).border = thin_border
    ws.cell(row=row, column=2, value="TOTAL")
    ws.cell(row=row, column=3, value=total_open)
    ws.cell(row=row, column=4, value=total_overdue)

    # Column widths
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 12

    # ══════════════════════════════════════════════════════════════════════════
    # MANAGER DETAIL SHEETS
    # ══════════════════════════════════════════════════════════════════════════
    detail_headers = ["#", "Comp No", "Bank", "SOL", "City", "Fault", "Recvd", "Days"]

    for idx, m in enumerate(mgr_stats, 1):
        sheet_name = f"{idx}. {m['mgr']}"[:31]  # Excel sheet name max 31 chars
        ws_detail = new_wb.create_sheet(sheet_name)

        # Manager header
        ws_detail.merge_cells("A1:H1")
        ws_detail["A1"] = f"{m['mgr']} - {m['open']} Open, {m['overdue']} Overdue"
        ws_detail["A1"].font = Font(size=14, bold=True, color="1A237E")

        # Column headers
        for i, h in enumerate(detail_headers, 1):
            cell = ws_detail.cell(row=3, column=i, value=h)
            cell.font = header_font
            cell.fill = sub_header_fill
            cell.border = thin_border

        # Sort complaints by days overdue (oldest first)
        sorted_complaints = sorted(m["complaints"], key=lambda x: parse_date(x["tent"]) or today, reverse=False)

        data_row = 4
        for ci, c in enumerate(sorted_complaints, 1):
            dt = parse_date(c["tent"])
            days = (today - dt).days if dt else 0

            ws_detail.cell(row=data_row, column=1, value=ci).border = thin_border

            cell_comp = ws_detail.cell(row=data_row, column=2, value=c["comp"])
            cell_comp.font = Font(bold=True)
            cell_comp.border = thin_border

            ws_detail.cell(row=data_row, column=3, value=c["bank"][:15]).border = thin_border
            ws_detail.cell(row=data_row, column=4, value=c["sol"]).border = thin_border
            ws_detail.cell(row=data_row, column=5, value=c["city"][:20]).border = thin_border
            ws_detail.cell(row=data_row, column=6, value=c["nature"][:50]).border = thin_border
            ws_detail.cell(row=data_row, column=7, value=c["recv"]).border = thin_border

            cell_days = ws_detail.cell(row=data_row, column=8, value=days)
            cell_days.border = thin_border
            if days >= 14:
                cell_days.font = red_font
                cell_days.fill = red_fill
            elif days >= 7:
                cell_days.font = orange_font
                cell_days.fill = yellow_fill
            else:
                cell_days.font = green_font
                cell_days.fill = green_fill

            data_row += 1

        # Column widths for detail
        col_widths = [5, 28, 16, 14, 20, 40, 14, 8]
        for i, w in enumerate(col_widths, 1):
            ws_detail.column_dimensions[get_column_letter(i)].width = w

        ws_detail.freeze_panes = "A4"

    # ══════════════════════════════════════════════════════════════════════════
    # ALL DATA SHEET
    # ══════════════════════════════════════════════════════════════════════════
    ws_all = new_wb.create_sheet("All Complaints")

    all_headers = ["#", "Comp No", "Bank", "SOL", "State", "City", "Manager", "Recvd", "Nature", "Tentative", "Days", "Sheet"]
    for i, h in enumerate(all_headers, 1):
        cell = ws_all.cell(row=1, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border

    sorted_all = sorted(unclosed, key=lambda x: parse_date(x["tent"]) or today)

    for idx, c in enumerate(sorted_all, 1):
        row = idx + 1
        dt = parse_date(c["tent"])
        days = (today - dt).days if dt else 0

        ws_all.cell(row=row, column=1, value=idx)
        ws_all.cell(row=row, column=2, value=c["comp"]).font = Font(bold=True)
        ws_all.cell(row=row, column=3, value=c["bank"])
        ws_all.cell(row=row, column=4, value=c["sol"])
        ws_all.cell(row=row, column=5, value=c["state"])
        ws_all.cell(row=row, column=6, value=c["city"])
        ws_all.cell(row=row, column=7, value=c["mgr"])
        ws_all.cell(row=row, column=8, value=c["recv"])
        ws_all.cell(row=row, column=9, value=c["nature"])
        ws_all.cell(row=row, column=10, value=c["tent"])

        cell_days = ws_all.cell(row=row, column=11, value=days)
        if days >= 14:
            cell_days.font = red_font
        elif days >= 7:
            cell_days.font = orange_font

        ws_all.cell(row=row, column=12, value=c["sheet"])

    all_widths = [5, 28, 20, 14, 18, 18, 22, 14, 40, 14, 8, 12]
    for i, w in enumerate(all_widths, 1):
        ws_all.column_dimensions[get_column_letter(i)].width = w

    ws_all.freeze_panes = "A2"
    ws_all.auto_filter.ref = f"A1:L{len(unclosed) + 1}"

    # ── Save ──────────────────────────────────────────────────────────────────
    report_name = f"Weekly_Complaint_Report_{today.strftime('%Y%m%d_%H%M')}.xlsx"
    report_path = os.path.join(OUTPUT_DIR, report_name)
    new_wb.save(report_path)

    print(f"\n{'='*60}")
    print(f"REPORT SAVED: {report_path}")
    print(f"{'='*60}")
    print(f"Sheets: Summary + {len(mgr_stats)} Manager Details + All Complaints")
    print(f"Total Open: {total_open} | Overdue: {total_overdue} | Managers: {total_mgrs}")
    print(f"{'='*60}")

if __name__ == "__main__":
    main()
