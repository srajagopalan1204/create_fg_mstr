#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import pandas as pd
import os
from datetime import datetime

def main():
    consolidated_path = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
    output_dir = "/workspaces/create_fg_mstr/UpdMstr/Ops"
    sheet_name = "Comp_Functions"

    # Timestamp
    hhmm = datetime.now().strftime("%H%M")
    output_file = os.path.join(output_dir, f"OPS_FunctionsTab_{hhmm}.xlsx")

    # Read
    print(f"🔄 Reading {sheet_name} from {consolidated_path} ...")
    df = pd.read_excel(consolidated_path, sheet_name=sheet_name, dtype=str)

    # Select columns
    keep_cols = ["Parent Menu_Mstr", "Function Name"]
    update_cols = [col for col in df.columns if col.startswith("Include In Updates_") or col.startswith("Security Level_")]
    final_cols = keep_cols + update_cols
    df_out = df[final_cols]

    # Write
    os.makedirs(output_dir, exist_ok=True)
    with pd.ExcelWriter(output_file, engine="openpyxl") as xlw:
        df_out.to_excel(xlw, sheet_name="FunctionsTab", index=False)

    print(f"✅ Done. Output written to:\n{output_file}")

if __name__ == "__main__":
    main()
