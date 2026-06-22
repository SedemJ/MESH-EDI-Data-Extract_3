import os
import glob
import re
import io
import xml.etree.ElementTree as ET
import shutil
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# BATCH DATE OVERRIDES                                                #
# Files whose stem starts with a key are treated as if they belong   #
# to the value date instead. Add more entries here as needed.        #
# Format: "YYYYMMDD" (raw date prefix) → "YYYYMMDD" (batch date)    #
#
# ------------------------------------------------------------------ #
BATCH_DATE_OVERRIDES = {
    "20260508": "20260507",
}

def get_batch_date(ctl_stem):
    if len(ctl_stem) < 8:
        return None
    raw_date = ctl_stem[:8]
    return BATCH_DATE_OVERRIDES.get(raw_date, raw_date)

def batch_date_to_folders(batch_date):
    month = f"{batch_date[:4]}_{batch_date[4:6]}"
    day   = f"{batch_date[:4]}_{batch_date[4:6]}_{batch_date[6:8]}"
    return month, day

def is_new_row(line, header_fields):
    first_field = line.split(",")[0].strip()
    return first_field == header_fields[0] or re.match(r"^\d+$", first_field)

def unwrap_dat_to_logical_rows(src_path):
    """
    Reads a .dat file, rejoins wrapped physical lines into logical rows,
    and returns a list of lists (parsed CSV rows).
    """
    with open(src_path, "r", encoding="utf-8", errors="replace") as fh:
        raw_lines = [line.rstrip("\r\n") for line in fh]

    if not raw_lines:
        return []

    header_fields = raw_lines[0].split(",")
    logical_lines = []
    current = None

    for line in raw_lines:
        if is_new_row(line, header_fields):
            if current is not None:
                logical_lines.append(current)
            current = line
        else:
            if current is not None:
                current += line
            else:
                current = line

    if current is not None:
        logical_lines.append(current)

    reader = csv.reader(io.StringIO("\n".join(logical_lines)))
    rows = list(reader)
    return rows

def write_xlsx(rows, dst_path):
    """
    Writes a list of rows (list of lists) to an .xlsx file.
    The first row is treated as the header and styled accordingly.
    Returns the number of data rows written (excluding header).
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    header_font   = Font(name="Arial", bold=True, color="000000")
    header_fill   = PatternFill(fill_type=None)
    header_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_font     = Font(name="Arial", size=10)
    cell_align    = Alignment(vertical="top", wrap_text=False)

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            if r_idx == 1:
                cell.font      = header_font
                cell.fill      = header_fill
                cell.alignment = header_align
            else:
                cell.font      = cell_font
                cell.alignment = cell_align

    # Auto-fit column widths (capped at 60)
    if rows:
        for c_idx in range(1, len(rows[0]) + 1):
            col_letter = get_column_letter(c_idx)
            max_len = max(
                len(str(rows[r][c_idx - 1])) if c_idx - 1 < len(rows[r]) else 0
                for r in range(min(len(rows), 200))
            )
            ws.column_dimensions[col_letter].width = min(max_len + 2, 60)

    ws.freeze_panes = "A2"
    wb.save(dst_path)
    return max(0, len(rows) - 1)

def rename_dat_ctl_pairs(folder_path):
   
    # 1. SET UP OUTPUT FOLDER — wipe clean before each run               
   
    output_folder = os.path.join(folder_path, "output")
    if os.path.exists(output_folder):
        shutil.rmtree(output_folder)
        print("Output folder cleared.\n")
    os.makedirs(output_folder)

   
    # 2. DISCOVER FILES                                                   
   
    ctl_files = [
        f for f in glob.glob(os.path.join(folder_path, "**", "*.ctl"), recursive=True)
        if "output" not in f.split(os.sep)
    ]
    dat_files = [
        f for f in glob.glob(os.path.join(folder_path, "**", "*.dat"), recursive=True)
        if "output" not in f.split(os.sep)
    ]

    print(f"Found {len(ctl_files)} .ctl file(s)")
    print(f"Found {len(dat_files)} .dat file(s)\n")

   
    # 3. BUILD LOOKUP DICTIONARIES                                        
   
    dat_lookup = {os.path.splitext(os.path.basename(f))[0].lower(): f for f in dat_files}
    ctl_lookup = {os.path.splitext(os.path.basename(f))[0].lower(): f for f in ctl_files}

   
    # 4. FIRST PASS — parse every .ctl, extract LocalId + resolve dates  
   
    ctl_metadata  = []
    unmatched_ctl = []
    unmatched_dat = []

    for ctl_path in ctl_files:
        ctl_stem   = os.path.splitext(os.path.basename(ctl_path))[0]
        batch_date = get_batch_date(ctl_stem)

        if batch_date:
            month_sub, day_sub = batch_date_to_folders(batch_date)
            subfolder = os.path.join(month_sub, day_sub)
        else:
            batch_date = "00000000"
            month_sub = day_sub = "unknown_date"
            subfolder = os.path.join("unknown_date", "unknown_date")

        raw_date = ctl_stem[:8] if len(ctl_stem) >= 8 else ""
        if raw_date in BATCH_DATE_OVERRIDES:
            print(f"  [OVERRIDE]   {raw_date} → {BATCH_DATE_OVERRIDES[raw_date]} "
                  f"(subfolder: {month_sub}/{day_sub})")

        dat_path = dat_lookup.get(ctl_stem.lower())
        if not dat_path:
            unmatched_ctl.append(ctl_path)
            ctl_metadata.append((ctl_path, ctl_stem, None, None,
                                  batch_date, month_sub, day_sub, subfolder))
            continue

        try:
            tree     = ET.parse(ctl_path)
            root     = tree.getroot()
            local_id = root.findtext(".//LocalId")
        except ET.ParseError as e:
            print(f"  [PARSE ERR]  {os.path.basename(ctl_path)}: {e}")
            ctl_metadata.append((ctl_path, ctl_stem, None, dat_path,
                                  batch_date, month_sub, day_sub, subfolder))
            continue

        if not local_id:
            ctl_metadata.append((ctl_path, ctl_stem, None, dat_path,
                                  batch_date, month_sub, day_sub, subfolder))
            continue

        local_base = os.path.splitext(local_id.strip())[0]
        ctl_metadata.append((ctl_path, ctl_stem, local_base, dat_path,
                              batch_date, month_sub, day_sub, subfolder))

    for dat_path in dat_files:
        dat_stem = os.path.splitext(os.path.basename(dat_path))[0].lower()
        if dat_stem not in ctl_lookup:
            unmatched_dat.append(dat_path)

   
    # 5. DEDUPLICATION — keep only latest batch date per LocalId/month   #
   
    winner_map = {}
    for (ctl_path, ctl_stem, local_base, dat_path,
         batch_date, month_sub, day_sub, subfolder) in ctl_metadata:
        if not local_base or not dat_path:
            continue
        key = (month_sub, local_base)
        if key not in winner_map or batch_date > winner_map[key]:
            winner_map[key] = batch_date

   
    # 6. SECOND PASS — write .xlsx; skip superseded entries              
   
    stats = {"ok": 0, "superseded": 0, "no_dat": 0, "no_local_id": 0}
    files_by_subfolder = {}
    all_day_folders    = set()

    for (ctl_path, ctl_stem, local_base, dat_path,
         batch_date, month_sub, day_sub, subfolder) in ctl_metadata:

        all_day_folders.add(subfolder)

        if not dat_path:
            stats["no_dat"] += 1
            continue

        if not local_base:
            stats["no_local_id"] += 1
            continue

        key = (month_sub, local_base)
        winning_date = winner_map.get(key)

        if batch_date < winning_date:
            winning_day = (f"{winning_date[:4]}_{winning_date[4:6]}"
                           f"_{winning_date[6:8]}")
            print(f"  [SUPERSEDED] {os.path.basename(ctl_path)}")
            print(f"               → {local_base} superseded by batch {winning_day}")
            stats["superseded"] += 1
            continue

        day_folder = os.path.join(output_folder, subfolder)
        os.makedirs(day_folder, exist_ok=True)

        new_xlsx_name = f"{local_base}.xlsx"
        new_ctl_name  = f"{local_base}.xml"
        new_xlsx_path = os.path.join(day_folder, new_xlsx_name)
        new_ctl_path  = os.path.join(day_folder, new_ctl_name)

        rows      = unwrap_dat_to_logical_rows(dat_path)
        row_count = write_xlsx(rows, new_xlsx_path)

        shutil.copy2(ctl_path, new_ctl_path)

        print(f"  [OK]         {os.path.basename(ctl_path)}")
        print(f"               → {subfolder}/{new_xlsx_name}  ({row_count} data rows)")
        print(f"               → {subfolder}/{new_ctl_name}")
        stats["ok"] += 1
        files_by_subfolder[subfolder] = files_by_subfolder.get(subfolder, 0) + 1

    for subfolder in all_day_folders:
        os.makedirs(os.path.join(output_folder, subfolder), exist_ok=True)

   
    # 7. UNPAIRED FILE REPORT                                             
   
    print("\n" + "=" * 50)
    print(f"UNPAIRED .ctl FILES (no matching .dat) — {len(unmatched_ctl)}:")
    if unmatched_ctl:
        for f in unmatched_ctl:
            print(f"  x {os.path.basename(f)}")
    else:
        print("  None — all .ctl files have a matching .dat")

    print()
    print(f"UNPAIRED .dat FILES (no matching .ctl) — {len(unmatched_dat)}:")
    if unmatched_dat:
        for f in unmatched_dat:
            print(f"  x {os.path.basename(f)}")
    else:
        print("  None — all .dat files have a matching .ctl")

   
    # 8. SUMMARY                                                          
   
    print(f"""
========== SUMMARY ==========
  Converted:        {stats['ok']}
  Superseded:       {stats['superseded']}
  No matching .dat: {stats['no_dat']}
  No <LocalId>:     {stats['no_local_id']}
  Total .ctl:       {len(ctl_files)}
  Total .dat:       {len(dat_files)}
  Output files:     {stats['ok'] * 2}

  Files written by day:""")

    for subfolder in sorted(files_by_subfolder):
        count = files_by_subfolder[subfolder]
        print(f"    {subfolder}:  {count} pair(s)  →  {count * 2} output files")

    skipped_folders = sorted(all_day_folders - set(files_by_subfolder))
    if skipped_folders:
        print("\n  Day folders created but empty (all LocalIds superseded):")
        for subfolder in skipped_folders:
            print(f"    {subfolder}  (folder exists, no files written)")

    print(f"""==============================
Output folder: {output_folder}
    """)


# --- Entry point ---
folder = r"C:\Users\lpmx004\Downloads\EDI 10-JUN-2026"  # <-- UPDATE PATH
rename_dat_ctl_pairs(folder)