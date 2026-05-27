"""
 BOQ 

 BOQ  sheet
-  combine.xlsx  B101-B105A_Prelims  sheet
-  --match  sheet
-  +  +  +  +  +  +  +  + 
-  FHDI  #REF! 
-  openpyxl 

:
  python split_inquiry_boq.py \
      --template "combine.xlsx" \
      --source "WTCC.xlsx" --label WTCC \
      --source "FHDI.xlsx" --label FHDI --fix-ref \
      --match "E_Quay" \
      --output "output.xlsx"
"""

import argparse
import os
import re
import sys
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell


# ── FHDI  #REF!  ──────────────────────────────

FHDI_HEADER_FIX = {
    (1, 1): "Project:",
    (1, 2): "LALDIA CONTAINER TERMINAL",
    (3, 1): "Contract:",
    (3, 2): "MAIN CONSTRUCTION WORKS",
    (4, 1): "Subject:",
    (4, 2): "Part II - Volume B - Schedules",
    (5, 2): "Item B105 - Schedule of Prices & Unit Rate Breakdowns",
}


# ──  ──────────────────────────────────────────────

def copy_sheet(src_ws, dst_wb, new_name):
    """ worksheet +  +  + """
    dst_ws = dst_wb.create_sheet(title=new_name)

    # 
    for mc in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(mc))

    # 
    for col_letter, col_dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col_letter].width = col_dim.width
        dst_ws.column_dimensions[col_letter].hidden = col_dim.hidden

    # 
    for row_num, row_dim in src_ws.row_dimensions.items():
        dst_ws.row_dimensions[row_num].height = row_dim.height
        dst_ws.row_dimensions[row_num].hidden = row_dim.hidden

    #  + 
    for row in src_ws.iter_rows():
        for src_cell in row:
            if isinstance(src_cell, MergedCell):
                continue
            dst_cell = dst_ws.cell(row=src_cell.row, column=src_cell.column)
            dst_cell.value = src_cell.value
            if src_cell.has_style:
                dst_cell.font = copy(src_cell.font)
                dst_cell.border = copy(src_cell.border)
                dst_cell.fill = copy(src_cell.fill)
                dst_cell.number_format = src_cell.number_format
                dst_cell.alignment = copy(src_cell.alignment)
                dst_cell.protection = copy(src_cell.protection)

    dst_ws.sheet_properties.tabColor = src_ws.sheet_properties.tabColor
    return dst_ws


def fix_fhdi_header(ws, fix_map=None):
    """ FHDI  #REF! """
    if fix_map is None:
        fix_map = FHDI_HEADER_FIX
    fixed = 0
    for (row, col), val in fix_map.items():
        cell = ws.cell(row=row, column=col)
        if cell.value is not None and "#REF!" in str(cell.value):
            cell.value = val
            fixed += 1
    return fixed


def count_ref_errors(wb):
    """ #REF! """
    total = 0
    for name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                if cell.value is not None and isinstance(cell.value, str) and "#REF!" in cell.value:
                    total += 1
    return total


def extract_option(src_sheet_name, match_pattern):
    """ sheet 

    WTCC: "E_Quay(OPT. 1 - STEEL PILES)" → "OPT1"
    FHDI: "FHDI_E_Quay" → ""
    """
    name = src_sheet_name.strip()
    # Remove common institute prefixes if present
    for prefix in ["FHDI_", "SHCC_", "WTCC_"]:
        if name.startswith(prefix):
            name = name[len(prefix):]

    # Remove the class part (match_pattern)
    if name.startswith(match_pattern):
        name = name[len(match_pattern):]

    # Clean up separators
    name = name.strip("() -_ ")

    # Shorten long descriptions
    if "STEEL" in name.upper() and "PILE" in name.upper():
        name = "OPT1"
    elif "PHC" in name.upper():
        name = "OPT2"

    return name if name else "F1"


def find_matched_sheets(wb, pattern):
    """ workbook  pattern  sheet"""
    matched = [s for s in wb.sheetnames if pattern in s]
    return sorted(matched)


def remove_blank_sheet(wb):
    """ openpyxl  Sheet"""
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]


# ──  ──────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description=" BOQ  — "
    )
    parser.add_argument("--template", required=True, help=" xlsx B101-B105, A_Prelims  sheet")
    parser.add_argument("--source", action="append", default=[], dest="sources",
                        help=" BOQ ")
    parser.add_argument("--label", action="append", default=[], dest="labels",
                        help=" --source  WTCC/FHDI/SHCC")
    parser.add_argument("--fix-ref", action="append", default=[], dest="fix_refs",
                        help=" --source  #REF!  0-based index")
    parser.add_argument("--match", required=True, help="sheet  E_Quay")
    parser.add_argument("--output", required=True, help=" xlsx ")
    parser.add_argument("--header-fix", type=int, default=1,
                        help=": 0=, 1= FHDI  ()")
    args = parser.parse_args()

    #  --source  --label 
    if len(args.sources) != len(args.labels):
        print("Error: --source  --label ", file=sys.stderr)
        sys.exit(1)

    #  --fix-ref:  "0,1"  "0"
    fix_ref_indices = set()
    if args.fix_refs:
        for item in args.fix_refs:
            for part in item.split(","):
                fix_ref_indices.add(int(part.strip()))

    print("=== BOQ Inquiry Package Split ===")
    print()

    # 
    print(f"Loading template: {args.template}")
    wb = openpyxl.load_workbook(args.template)
    print(f"  Template sheets: {wb.sheetnames}")

    # 
    seq_counter = 0  #  sheet 

    for idx, (src_path, label) in enumerate(zip(args.sources, args.labels)):
        print(f"\n--- Processing {label} ({src_path}) ---")
        wb_src = openpyxl.load_workbook(src_path)
        matched = find_matched_sheets(wb_src, args.match)
        print(f"  Matched sheets: {matched}")

        if not matched:
            print(f"  WARNING: No sheets matching '{args.match}' found in {label}")

        for name in matched:
            seq_counter += 1
            src_ws = wb_src[name]
            option = extract_option(name, args.match)
            new_name = f"{args.match}({seq_counter}.{label}-{option})"
            copy_sheet(src_ws, wb, new_name)

            #  FHDI  #REF!
            if idx in fix_ref_indices:
                n = fix_fhdi_header(wb[new_name])
                if n:
                    print(f"    Fixed {n} #REF! in header")

        wb_src.close()

    remove_blank_sheet(wb)

    ref_count = count_ref_errors(wb)
    print(f"\n#REF! errors in output: {ref_count}")
    print(f"Final sheets: {wb.sheetnames}")

    os.makedirs(os.path.dirname(args.output), exist_ok=True)
    wb.save(args.output)
    print(f"\nSaved: {args.output}")
    print("Done!")


if __name__ == "__main__":
    main()
