import csv
import json
import re
from datetime import datetime
from copy import copy, deepcopy

from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Border, Side
import os

import sys
import subprocess

import tkinter as tk
from tkinter import filedialog, messagebox


def resource_path(relative_path):
    """
    Get absolute path to resource, works for dev and PyInstaller
    """
    try:
        base_path = sys._MEIPASS  # PyInstaller temp folder
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

# ---------- APPLY BORDERS HELPER ----------
def apply_thin_borders(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    """Apply a thin border (all four sides) to every cell in the given range."""
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border
def process_csv(csv_path, output_dir):
    # ---------- FILE PATHS ----------
    CSV_PATH = csv_path
    TEMPLATE_PATH = resource_path("assets/sample receipt log.xlsx")
    # Monthly output workbook will be auto-selected based on received date
    OUTPUT_PATH = None
    LOGO = resource_path("assets/Logo1.png")

    TEMPLATE_SHEET = "12"
    HEADER_ROW = 3
    START_ROW = 4

    # ---------- READ CSV FIRST (COLLECT DATA) ----------
    records = []
    received_times = []

    with open(CSV_PATH, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for r in reader:
            raw_received = (r["received"] or "").strip()
            # CSV timestamps are already US Central; parse directly
            raw_received = raw_received.replace("Z", "")
            received_dt = datetime.fromisoformat(raw_received)

            received_times.append(received_dt)

            records.append({
                "caseNumber": r["caseNumber"],
                "patientName": r["patientName"],
                "received": received_dt,
                "specimens": json.loads(r["specimens"])
            })

    # ---------- GROUP RECORDS BY DAY ----------
    by_day = {}
    for r in records:
        day_key = r["received"].strftime("%m-%d-%Y")
        by_day.setdefault(day_key, []).append(r)

    # ---------- LOAD OR CREATE MONTHLY WORKBOOK ----------
    # Assume all records fall within the same month
    any_record = records[0]
    year = any_record["received"].strftime("%Y")
    month = any_record["received"].strftime("%m")

    monthly_path = os.path.join(output_dir, f"Receipt_Log_{year}_{month}.xlsx")

    if os.path.exists(monthly_path):
        wb = load_workbook(monthly_path)

        # If template sheet is missing, load it from the template file
        if TEMPLATE_SHEET not in wb.sheetnames:
            template_wb = load_workbook(TEMPLATE_PATH)
            template_ws = template_wb[TEMPLATE_SHEET]
        else:
            template_ws = wb[TEMPLATE_SHEET]
    else:
        # First run for the month — start from template
        wb = load_workbook(TEMPLATE_PATH)
        template_ws = wb[TEMPLATE_SHEET]

    OUTPUT_PATH = monthly_path

    # ---------- PROCESS EACH DAY ----------
    for day, day_records in by_day.items():

        # Create or load day sheet
        if day in wb.sheetnames:
            ws = wb[day]
            # Day already exists in monthly workbook; skip to avoid duplication
            print(f"Skipping existing sheet for {day}")
            continue
        else:
            ws = wb.create_sheet(day)

            # Copy template cell values + styles
            for row in template_ws:
                for cell in row:
                    new_cell = ws.cell(row=cell.row, column=cell.column)
                    new_cell.value = cell.value

                    if cell.has_style:
                        new_cell._style = copy(cell._style)

            # Copy sheet-level settings
            ws.sheet_format = copy(template_ws.sheet_format)
            ws.sheet_properties = copy(template_ws.sheet_properties)

            # Copy merged cells
            for merged in template_ws.merged_cells.ranges:
                ws.merge_cells(str(merged))

            # Copy conditional formatting rules
            for cf_range, rules in template_ws.conditional_formatting._cf_rules.items():
                # cf_range may be a string, MultiCellRange, or expose .sqref depending on openpyxl version
                if hasattr(cf_range, "sqref"):
                    sqref = str(cf_range.sqref)
                else:
                    sqref = str(cf_range)

                for rule in rules:
                    ws.conditional_formatting.add(sqref, deepcopy(rule))

        # ---------- INSERT HEADER ----------
        # Keep Row 1 as-is (template title is in merged A1:E1)
        # ---------- SET ROW HEIGHT ----------
        ws.row_dimensions[1].height = 60
        
        # ---------- INSERT LOGO ----------
        if os.path.exists(LOGO):
            logo = Image(LOGO)

            # Size in pixels (tweak as needed)
            logo.width = 108
            logo.height = 72
            # Anchor at D1 (merged D1:E1 recommended)
            ws.add_image(logo, "D1")
            
        # Set DATE in merged A2:B2 (match the template style: "DATE:  mm/dd/yyyy")
        day_dt = datetime.strptime(day, "%m-%d-%Y")
        ws["A2"] = f"DATE:  {day_dt.strftime('%m/%d/%Y')}"

        # Compute per-day received range (already in US Central)
        day_times = [rec["received"] for rec in day_records]
        day_earliest = min(day_times)
        day_latest = max(day_times)

        received_range_text = (
            "Received from: "
            f"{day_earliest.strftime('%m-%d-%Y %I:%M %p')} "
            f"to {day_latest.strftime('%m-%d-%Y %I:%M %p')}"
        )

        # Put the received range in C2 and merge across C2:E2 for readability
        # IMPORTANT: Always write to the top-left cell of a merged range
        # Unmerge row 2 completely, then re-merge exactly what you want
        ws.unmerge_cells("B2:E2")
        ws.merge_cells("B2:E2")
        ws["B2"] = received_range_text
        
        # ---------- INSERT HEADER ----------
        # Keep Row 1 as-is (template title is in merged A1:E1)
        # ---------- SET ROW HEIGHT ----------
        ws.row_dimensions[1].height = 60
        
        # ---------- INSERT LOGO ----------
        if os.path.exists(LOGO):
            logo = Image(LOGO)

            # Size in pixels (tweak as needed)
            logo.width = 108
            logo.height = 72
            # Anchor at D1 (merged D1:E1 recommended)
            ws.add_image(logo, "D1")

        # Column headers
        ws.cell(row=HEADER_ROW, column=1, value="ACCESSION #")
        ws.cell(row=HEADER_ROW, column=2, value="SPECIMEN")
        ws.cell(row=HEADER_ROW, column=3, value="FIRST NAME  LAST NAME")
        
        # ---------- SET COLUMN WIDTHS ----------
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 60
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions["D"].width = 9
        ws.column_dimensions["E"].width = 9

        # ---------- CLEAR OLD DATA ----------
        for row in ws.iter_rows(min_row=START_ROW, max_row=ws.max_row, max_col=3):
            for cell in row:
                cell.value = None

        current_row = START_ROW

        # ---------- WRITE DATA ----------
        for record in day_records:
            for i, specimen in enumerate(record["specimens"]):
                if i == 0:
                    ws.cell(row=current_row, column=1, value=record["caseNumber"])
                    ws.cell(row=current_row, column=3, value=record["patientName"])

                ws.cell(row=current_row, column=2, value=specimen)
                current_row += 1

        # ---------- EXPAND CONDITIONAL FORMATTING (SPECIMEN COLUMN) ----------
        last_data_row = current_row - 1

        # ---------- APPLY BORDERS (HEADER + DATA) ----------
        # Apply borders across A–E from the header row through the last populated data row
        grid_last_row = max(HEADER_ROW, last_data_row)
        apply_thin_borders(ws, min_row=HEADER_ROW, max_row=grid_last_row, min_col=1, max_col=5)

        # Re-apply/expand template specimen conditional formatting ranges to cover all rows we wrote.
        # The template uses ranges like B4:B14 and B16:B453; we expand their end row as needed.
        for cf_range, rules in template_ws.conditional_formatting._cf_rules.items():
            # Resolve sqref safely across openpyxl versions
            if hasattr(cf_range, "sqref"):
                base_sqref = str(cf_range.sqref)
            else:
                base_sqref = str(cf_range)

            sqref = base_sqref

            # Expand only single-column B ranges (specimen column)
            m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", sqref)
            if m:
                c1, r1, c2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
                if c1 == c2 == "B":
                    new_end = max(r2, last_data_row)
                    sqref = f"B{r1}:B{new_end}"

            for rule in rules:
                ws.conditional_formatting.add(sqref, deepcopy(rule))


    # ---------- HIDE TEMPLATE SHEET (KEEP FOR FUTURE RUNS) ----------
    if TEMPLATE_SHEET in wb.sheetnames:
        ws_template = wb[TEMPLATE_SHEET]
        ws_template.sheet_state = "hidden"
    # ---------- SAVE ----------
    wb.save(OUTPUT_PATH)
    print("Excel receipt log created:", OUTPUT_PATH)
    return OUTPUT_PATH

# ---------- SIMPLE FILE PICKER UI ----------
def run_ui():
    root = tk.Tk()
    root.title("Receipt Log Converter")
    root.geometry("420x400")
    root.resizable(True, True)

    csv_path = tk.StringVar()
    out_dir = tk.StringVar()
    

    def update_run_state(*args):
        if csv_path.get() and out_dir.get():
            run_btn.config(state="normal")
        else:
            run_btn.config(state="disabled")
        
    def choose_csv():
        path = filedialog.askopenfilename(
            title="Select CSV Report",
            filetypes=[("CSV Files", "*.csv")]
        )
        if path:
            csv_path.set(path)

    def choose_output():
        path = filedialog.askdirectory(title="Select Output Folder")
        if path:
            out_dir.set(path)

    csv_path.trace_add("write", update_run_state)
    out_dir.trace_add("write", update_run_state)
    
    def run_conversion():
        if not csv_path.get() or not out_dir.get():
            messagebox.showerror("Missing Information", "Please select a CSV file and output folder.")
            return
        try:
            output_path = process_csv(csv_path.get(), out_dir.get())
            messagebox.showinfo("Success", "Receipt log created successfully. Opening file…")

            # Open the Excel file using the OS default application
            if sys.platform.startswith("darwin"):
                subprocess.call(["open", output_path])
            elif os.name == "nt":
                os.startfile(output_path)
            else:
                subprocess.call(["xdg-open", output_path])

            # Close the UI after opening the file
            root.destroy()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    tk.Label(root, text="CSV Report:").pack(anchor="w", padx=20, pady=(15, 0))
    tk.Entry(root, textvariable=csv_path, width=55).pack(padx=20)
    tk.Button(root, text="Browse…", command=choose_csv).pack(pady=5)

    tk.Label(root, text="Output Folder:").pack(anchor="w", padx=20, pady=(10, 0))
    tk.Entry(root, textvariable=out_dir, width=55).pack(padx=20)
    tk.Button(root, text="Browse…", command=choose_output).pack(pady=5)

    run_btn = tk.Button(root, text="Run Conversion", command=run_conversion, height=2)
    run_btn.pack(pady=15)
    run_btn.config(state="disabled")

    root.mainloop()


if __name__ == "__main__":
    run_ui()