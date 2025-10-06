#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import pandas as pd
import json5
import os
from datetime import datetime

def main():
    # Config + file paths
    config_path = "/workspaces/create_fg_mstr/src/conf_func.json5"
    input_path  = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
    output_dir  = "/workspaces/create_fg_mstr/UpdMstr/Ops"
    sheet_name  = "Comp_Functions"

    # Load suffix from config
    with open(config_path, "r", encoding="utf-8") as f:
        config = json5.load(f)
    suffix = config["suffix"]

    # Build column names
    col_include = f"Include In Updates_{suffix}"
    col_level   = f"Security Level_{suffix}"

    # Read file
    print(f"🔄 Reading {sheet_name} from {input_path} ...")
    df = pd.read_excel(input_path, sheet_name=sheet_name, dtype=str)

    # Check columns
    required_cols = ["Parent Menu_Mstr", "Function Name", col_include, col_level]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise SystemExit(f"❌ Missing columns: {missing}")

    # Select and trim
    df_out = df[required_cols].copy()
    df_out = df_out.rename(columns={
        col_include: "Include In Updates",
        col_level: "Security Level"
    })

    # Timestamp
    hhmm = datetime.now().strftime("%H%M")
    output_file = os.path.join(output_dir, f"OPS_FunctionsTab_{hhmm}.xlsx")

    # Write
    os.makedirs(output_dir, exist_ok=True)
    with pd.ExcelWriter(output_file, engine="openpyxl") as xlw:
        df_out.to_excel(xlw, sheet_name="FunctionsTab", index=False)

    print(f"✅ Done. Output written to:\n{output_file}")

if __name__ == "__main__":
    main()
