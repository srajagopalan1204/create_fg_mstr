#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
from datetime import datetime
import pandas as pd
import json5

CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
SHEET_MASTER = "Functions"
SHEET_FG = "Comp_Functions"
OUTPUT_DIR = "/workspaces/create_fg_mstr/UpdMstr/Ops"

def norm_keyframe(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c in out.columns:
            out[c] = out[c].astype(str).str.strip().str.upper()
        else:
            out[c] = ""
    return out

def main():
    # Load config
    cfg_path = "/workspaces/create_fg_mstr/src/conf_func.json5"
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json5.load(f)
    suffix = cfg["suffix"]
    master_path = cfg["master"]

    # Build consolidated column names (AS-IS with suffix)
    col_inc_fg = f"Include In Updates_{suffix}"
    col_upd_fg = f"Update Value_{suffix}"

    # Read workbooks
    x_ms = pd.ExcelFile(master_path)
    x_fg = pd.ExcelFile(CONSOLIDATED_PATH)

    if SHEET_MASTER not in x_ms.sheet_names:
        raise SystemExit(f"❌ Master missing sheet: {SHEET_MASTER}")
    if SHEET_FG not in x_fg.sheet_names:
        raise SystemExit(f"❌ Consolidated missing sheet: {SHEET_FG}")

    m = pd.read_excel(x_ms, SHEET_MASTER, dtype=str)
    f = pd.read_excel(x_fg, SHEET_FG, dtype=str)

    # Verify required FG columns
    req_fg_cols = ["Parent Menu_Mstr", "Function Name", col_inc_fg]
    # Update Value_<suffix> may not always exist; include if present
    if col_upd_fg in f.columns:
        req_fg_cols.append(col_upd_fg)
    missing = [c for c in req_fg_cols if c not in f.columns]
    if missing:
        raise SystemExit(f"❌ Missing columns in {SHEET_FG}: {missing}")

    # Prepare keys for join (normalize for join only; values remain AS-IS)
    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})
    key_cols = ["Parent Menu", "Function Name"]
    m_key_n = norm_keyframe(m, key_cols)
    f_key_n = norm_keyframe(f, key_cols)
    m["_KEY"] = m_key_n[key_cols].agg("||".join, axis=1)
    f["_KEY"] = f_key_n[key_cols].agg("||".join, axis=1)

    # Overlay from consolidated (keep AS-IS names with suffix)
    keep_fg_cols = ["_KEY", col_inc_fg]
    if col_upd_fg in f.columns:
        keep_fg_cols.append(col_upd_fg)
    overlay = f[keep_fg_cols].copy()

    # Merge into master (master as base)
    out = m.merge(overlay, on="_KEY", how="left")

    # Choose master include/update columns exactly as named (no renaming)
    # If "Include In Update" not present but "Include_In_Update" is, include that column instead.
    master_include_col = "Include In Update" if "Include In Update" in m.columns else (
        "Include_In_Update" if "Include_In_Update" in m.columns else None
    )
    master_update_col = "Update Value" if "Update Value" in m.columns else None  # keep AS-IS if present

    # Build final column list
    final_cols = []
    for c in ["Parent Menu", "Function Name"]:
        if c in out.columns: final_cols.append(c)
    if "JM_Lvl_num" in out.columns: final_cols.append("JM_Lvl_num")
    if master_include_col and master_include_col in out.columns: final_cols.append(master_include_col)
    if master_update_col and master_update_col in out.columns: final_cols.append(master_update_col)
    # Consolidated columns (AS-IS with suffix)
    final_cols.append(col_inc_fg)
    if col_upd_fg in out.columns: final_cols.append(col_upd_fg)
    # Suffix
    out["Suffix"] = suffix
    final_cols.append("Suffix")

    out_final = out[final_cols].copy()

    # Write output
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    hhmm = datetime.now().strftime("%H%M")
    out_path = os.path.join(OUTPUT_DIR, f"OPS_FunctionsTab_{hhmm}.xlsx")
    with pd.ExcelWriter(out_path, engine="openpyxl") as xlw:
        out_final.to_excel(xlw, sheet_name="FunctionsTab", index=False)

    print(f"✅ Written: {out_path}")

if __name__ == "__main__":
    main()

