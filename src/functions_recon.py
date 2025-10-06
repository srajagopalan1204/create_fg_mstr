#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import pandas as pd
from datetime import datetime

# --- Hard-coded inputs / outputs ---
MASTER_PATH        = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH  = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
SHEET_MASTER       = "Functions"
SHEET_FG           = "Comp_Functions"
SUFFIX             = "SUP_USR_0509_1654"
OUTPUT_DIR         = "/workspaces/create_fg_mstr/UpdMstr/Ops"
OUTFILE            = os.path.join(OUTPUT_DIR, f"OPS_FunctionsRecon_{datetime.now().strftime('%H%M')}.xlsx")

def norm_keys(df: pd.DataFrame, cols: list) -> pd.Series:
    s = []
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    # trim + uppercase for join stability
    return (df[cols[0]].astype(str).str.strip().str.upper() + "||" +
            df[cols[1]].astype(str).str.strip().str.upper())

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Load
    x_ms = pd.ExcelFile(MASTER_PATH)
    x_fg = pd.ExcelFile(CONSOLIDATED_PATH)
    if SHEET_MASTER not in x_ms.sheet_names:
        raise SystemExit(f"Master missing sheet: {SHEET_MASTER}")
    if SHEET_FG not in x_fg.sheet_names:
        raise SystemExit(f"Consolidated missing sheet: {SHEET_FG}")

    m = pd.read_excel(x_ms, SHEET_MASTER, dtype=str)
    f = pd.read_excel(x_fg, SHEET_FG, dtype=str)

    # Resolve Master include/update columns
    m_inc_col = "Include In Update" if "Include In Update" in m.columns else (
        "Include_In_Update" if "Include_In_Update" in m.columns else None
    )
    m_upd_col = "Update Value" if "Update Value" in m.columns else None

    # Required FG columns for suffix
    fg_inc = f"Include In Updates_{SUFFIX}"
    fg_lvl = f"Security Level_{SUFFIX}"  # might not exist; we’ll include if present
    required_fg = ["Parent Menu_Mstr", "Function Name", fg_inc]
    missing = [c for c in required_fg if c not in f.columns]
    if missing:
        raise SystemExit(f"Consolidated missing required columns: {missing}")

    # Build keys (normalize for join only)
    m["_KEY"] = norm_keys(m, ["Parent Menu", "Function Name"])
    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})  # align header for key build only
    f["_KEY"] = norm_keys(f, ["Parent Menu", "Function Name"])

    # Prepare overlay from Consolidated (keep AS-IS column names with suffix)
    keep_cols = ["_KEY", fg_inc]
    if fg_lvl in f.columns:
        keep_cols.append(fg_lvl)
    f_ov = f[keep_cols].drop_duplicates("_KEY")

    # Merge onto Master (left join)
    out = m.merge(f_ov, on="_KEY", how="left", indicator=True)

    # Compose final columns
    final = pd.DataFrame()
    # From Master
    for c in ["Parent Menu", "Function Name"]:
        final[c] = out.get(c, "")
    final["JM_Lvl_num"] = out.get("JM_Lvl_num", "")
    final["Master_Include"] = out.get(m_inc_col, "") if m_inc_col else ""
    final["Master_Update"]  = out.get(m_upd_col, "") if m_upd_col else ""
    # From Consolidated (AS-IS)
    final[fg_inc] = out.get(fg_inc, "")
    if fg_lvl in out.columns:
        final[fg_lvl] = out.get(fg_lvl, "")
    # Suffix + match flag
    final["Suffix"] = SUFFIX
    final["Match_Flag"] = out["_merge"].map({"both": "MATCH", "left_only": "NO_MATCH", "right_only": "NO_MATCH"})

    # Diagnostics: unmatched sets
    m_keys = set(out["_KEY"].dropna().unique())
    f_keys = set(f["_KEY"].dropna().unique())
    only_in_m = sorted(m_keys - f_keys)
    only_in_f = sorted(f_keys - m_keys)

    um = pd.DataFrame({"_KEY": only_in_m})
    if not um.empty:
        um[["Parent Menu","Function Name"]] = um["_KEY"].str.split(r"\|\|", n=1, expand=True)

    uf = pd.DataFrame({"_KEY": only_in_f})
    if not uf.empty:
        uf[["Parent Menu","Function Name"]] = uf["_KEY"].str.split(r"\|\|", n=1, expand=True)

    # Write workbook
    with pd.ExcelWriter(OUTFILE, engine="openpyxl") as xlw:
        final.to_excel(xlw, sheet_name="Functions_Recon", index=False)
        um.to_excel(xlw, sheet_name="Unmatched_in_Master", index=False)
        uf.to_excel(xlw, sheet_name="Unmatched_in_Consolidated", index=False)

    print(f"✅ Recon written: {OUTFILE}")

if __name__ == "__main__":
    main()
