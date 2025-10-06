#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import pandas as pd

MASTER_PATH = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
SHEET_MASTER = "Functions"
OUTPUT_DIR = "/workspaces/create_fg_mstr/UpdMstr/Ops"
OUTPUT_FILE = "mstr_data.xlsx"

# Set your suffix here (matches your example)
SUFFIX = "SUP_USR_0509_1654"

def main():
    # Read master
    x_ms = pd.ExcelFile(MASTER_PATH)
    if SHEET_MASTER not in x_ms.sheet_names:
        raise SystemExit(f"❌ Master missing sheet: {SHEET_MASTER}")
    m = pd.read_excel(x_ms, SHEET_MASTER, dtype=str)

    # Resolve Include column from master (prefer "Include In Update", else "Include_In_Update")
    include_master_col = None
    if "Include In Update" in m.columns:
        include_master_col = "Include In Update"
    elif "Include_In_Update" in m.columns:
        include_master_col = "Include_In_Update"

    # Build output columns
    out_cols = []
    for c in ["Parent Menu", "Function Name"]:
        if c not in m.columns:
            m[c] = ""
        out_cols.append(c)

    if "JM_Lvl_num" in m.columns:
        out_cols.append("JM_Lvl_num")
    else:
        m["JM_Lvl_num"] = ""
        out_cols.append("JM_Lvl_num")

    # Create the suffix-styled include column using master values (as-is)
    include_suffix_col = f"Include In Updates_{SUFFIX}"
    if include_master_col:
        m[include_suffix_col] = m[include_master_col]
    else:
        # If master has no include column, create empty
        m[include_suffix_col] = ""

    out_cols.append(include_suffix_col)

    # Add Suffix column
    m["Suffix"] = SUFFIX
    out_cols.append("Suffix")

    # Final frame
    out = m[out_cols].copy()

    # Write
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out_path = os.path.join(OUTPUT_DIR, OUTPUT_FILE)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xlw:
        out.to_excel(xlw, sheet_name="FunctionsMaster", index=False)

    print(f"✅ Written: {out_path}")

if __name__ == "__main__":
    main()
