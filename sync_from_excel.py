#!/usr/bin/env python3
"""
sync_from_excel.py
Synchronizes calculated semester dates and weekly Apply items from an Excel workbook
(Semester_Schedule_Builder.xlsx) into all matching *_term.json syllabus files.

Usage:
    python sync_from_excel.py --init-template   # Generates a starter .xlsx template from existing *_term.json files
    python sync_from_excel.py                   # Syncs Semester_Schedule_Builder.xlsx -> *_term.json files
"""

import argparse
import datetime
import glob
import json
import os
import sys
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("Error: openpyxl is required. Install it with: pip install openpyxl")
    sys.exit(1)


DEFAULT_XLSX = "Semester_Schedule_Builder.xlsx"


def format_iso(val):
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%Y-%m-%d")
    return str(val).strip() if val is not None else ""


def init_template(xlsx_path: str):
    """Generates a pre-formatted Excel workbook seeded from existing *_term.json files."""
    wb = openpyxl.Workbook()

    # --- Sheet 1: Semester_Dates (Master 16-week date calculator) ---
    ws_dates = wb.active
    ws_dates.title = "Semester_Dates"

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    accent_fill = PatternFill(start_color="B83227", end_color="B83227", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    ws_dates["A1"] = "Term Name:"
    ws_dates["A1"].font = bold_font
    ws_dates["B1"] = "Spring 2027"

    ws_dates["A2"] = "Semester First Monday:"
    ws_dates["A2"].font = bold_font
    ws_dates["B2"] = datetime.date(2027, 1, 11)
    ws_dates["B2"].number_format = "yyyy-mm-dd"

    headers = ["Week", "Start Date (Mon)", "End Date (Sun)", "Display Label (Monâ€“Fri)"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws_dates.cell(row=4, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for wk in range(1, 17):
        r = 4 + wk
        c_wk = ws_dates.cell(row=r, column=1, value=wk)
        c_wk.alignment = Alignment(horizontal="center")

        c_start = ws_dates.cell(row=r, column=2)
        c_start.value = "=B2" if wk == 1 else f"=B{r-1}+7"
        c_start.number_format = "yyyy-mm-dd"

        c_end = ws_dates.cell(row=r, column=3)
        c_end.value = f"=B{r}+6"
        c_end.number_format = "yyyy-mm-dd"

        c_label = ws_dates.cell(row=r, column=4)
        c_label.value = f'=TEXT(B{r},"mm/dd")&" â€“ "&TEXT(B{r}+4,"mm/dd")'

        for c in (c_wk, c_start, c_end, c_label):
            c.border = thin_border
            if wk % 2 == 0:
                c.fill = zebra_fill

    ws_dates.column_dimensions["A"].width = 24
    ws_dates.column_dimensions["B"].width = 20
    ws_dates.column_dimensions["C"].width = 20
    ws_dates.column_dimensions["D"].width = 26

    # --- Sheet 2: Course_Apply_Items (Per-course weekly graded items) ---
    ws_apply = wb.create_sheet(title="Course_Apply_Items")
    apply_headers = [
        "Course_ID",
        "Week",
        "Display_Dates",
        "Start_Date",
        "End_Date",
        "Apply_Items (Separate multiple items with | )",
    ]
    for col_idx, h in enumerate(apply_headers, start=1):
        cell = ws_apply.cell(row=1, column=col_idx, value=h)
        cell.fill = accent_fill if col_idx == 6 else header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = thin_border

    row_cursor = 2
    term_files = sorted(glob.glob("*_term.json"))
    if not term_files:
        # Seed sample rows for kins4503 if no JSON files exist yet
        sample_weeks = [1, 2, 3, 8, 9, 15, 16]
        for wk in sample_weeks:
            date_row = 4 + wk
            ws_apply.cell(row=row_cursor, column=1, value="kins4503")
            ws_apply.cell(row=row_cursor, column=2, value=wk)
            ws_apply.cell(row=row_cursor, column=3, value=f"=Semester_Dates!D{date_row}")
            ws_apply.cell(row=row_cursor, column=4, value=f"=Semester_Dates!B{date_row}").number_format = "yyyy-mm-dd"
            ws_apply.cell(row=row_cursor, column=5, value=f"=Semester_Dates!C{date_row}").number_format = "yyyy-mm-dd"
            ws_apply.cell(row=row_cursor, column=6, value=f'="OLM Chp {wk} (Due: "&TEXT(Semester_Dates!C{date_row},"mm/dd")&")"')
            row_cursor += 1
    else:
        for tf in term_files:
            course_id = Path(tf).stem.replace("_term", "")
            with open(tf, "r", encoding="utf-8") as f:
                data = json.load(f)
            for mod in data.get("modulesTerm", []):
                wk = int(mod.get("week", 1))
                date_row = 4 + wk if 1 <= wk <= 16 else 5
                apply_str = " | ".join(mod.get("apply", []))

                c1 = ws_apply.cell(row=row_cursor, column=1, value=course_id)
                c2 = ws_apply.cell(row=row_cursor, column=2, value=wk)
                c3 = ws_apply.cell(row=row_cursor, column=3, value=f"=Semester_Dates!D{date_row}")
                c4 = ws_apply.cell(row=row_cursor, column=4, value=f"=Semester_Dates!B{date_row}")
                c4.number_format = "yyyy-mm-dd"
                c5 = ws_apply.cell(row=row_cursor, column=5, value=f"=Semester_Dates!C{date_row}")
                c5.number_format = "yyyy-mm-dd"
                c6 = ws_apply.cell(row=row_cursor, column=6, value=apply_str)

                for c in (c1, c2, c3, c4, c5, c6):
                    c.border = thin_border
                row_cursor += 1

    ws_apply.column_dimensions["A"].width = 14
    ws_apply.column_dimensions["B"].width = 8
    ws_apply.column_dimensions["C"].width = 18
    ws_apply.column_dimensions["D"].width = 14
    ws_apply.column_dimensions["E"].width = 14
    ws_apply.column_dimensions["F"].width = 75
    ws_apply.freeze_panes = "A2"

    wb.save(xlsx_path)
    print(f"Created starter workbook: {xlsx_path}")


def sync_excel_to_json(xlsx_path: str):
    """Reads evaluated Excel formulas/values and updates all matching *_term.json files."""
    if not os.path.exists(xlsx_path):
        print(f"File not found: {xlsx_path}")
        print("Tip: Run `python sync_from_excel.py --init-template` first to generate it.")
        sys.exit(1)

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws_dates = wb["Semester_Dates"]
    ws_apply = wb["Course_Apply_Items"]

    term_name = str(ws_dates["B1"].value or "Spring 2027").strip()
    today_str = datetime.date.today().strftime("%Y-%m-%d")

    # Build master week lookup from Semester_Dates (rows 5..20)
    master_weeks = {}
    for r in range(5, 21):
        wk_val = ws_dates.cell(row=r, column=1).value
        if wk_val is None:
            continue
        wk = int(wk_val)
        master_weeks[wk] = {
            "startDate": format_iso(ws_dates.cell(row=r, column=2).value),
            "endDate": format_iso(ws_dates.cell(row=r, column=3).value),
            "dates": str(ws_dates.cell(row=r, column=4).value or "").strip(),
        }

    # Group course rows from Course_Apply_Items
    course_updates = {}
    for r in range(2, ws_apply.max_row + 1):
        cid_raw = ws_apply.cell(row=r, column=1).value
        wk_raw = ws_apply.cell(row=r, column=2).value
        if not cid_raw or wk_raw is None:
            continue

        cid = str(cid_raw).strip().lower()
        wk = int(wk_raw)

        disp_dates = str(ws_apply.cell(row=r, column=3).value or "").strip()
        s_date = format_iso(ws_apply.cell(row=r, column=4).value)
        e_date = format_iso(ws_apply.cell(row=r, column=5).value)
        apply_raw = str(ws_apply.cell(row=r, column=6).value or "").strip()

        # Fallback to master_weeks if formula cells were not cached by Excel yet
        if wk in master_weeks:
            disp_dates = disp_dates or master_weeks[wk]["dates"]
            s_date = s_date or master_weeks[wk]["startDate"]
            e_date = e_date or master_weeks[wk]["endDate"]

        apply_items = [item.strip() for item in apply_raw.split("|") if item.strip()]

        course_updates.setdefault(cid, []).append({
            "week": wk,
            "dates": disp_dates,
            "startDate": s_date,
            "endDate": e_date,
            "apply": apply_items,
        })

    updated_count = 0
    for cid, new_modules in sorted(course_updates.items()):
        json_path = f"{cid}_term.json"
        if not os.path.exists(json_path):
            print(f"Skipping {cid}: {json_path} not found in current folder.")
            continue

        with open(json_path, "r", encoding="utf-8") as f:
            term_data = json.load(f)

        term_data["term"] = term_name
        term_data["lastUpdated"] = today_str
        term_data["modulesTerm"] = sorted(new_modules, key=lambda x: x["week"])

        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(term_data, f, indent=2, ensure_ascii=False)
            f.write("\n")

        updated_count += 1
        print(f"Updated {json_path} ({len(new_modules)} weeks synced)")

    print(f"\nDone! Synced {updated_count} course term file(s) for '{term_name}'.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Sync semester dates and Apply items from Excel to *_term.json")
    parser.add_argument("--file", default=DEFAULT_XLSX, help="Path to Excel workbook (default: Semester_Schedule_Builder.xlsx)")
    parser.add_argument("--init-template", action="store_true", help="Generate starter Excel template from existing *_term.json files")
    args = parser.parse_args()

    if args.init_template:
        init_template(args.file)
    else:
        sync_excel_to_json(args.file)


