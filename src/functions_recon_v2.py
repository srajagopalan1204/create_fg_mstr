#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import sys
import pandas as pd
from datetime import datetime

# ---- Inputs (edit here if needed) ----
MASTER_PATH       = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
SHEET_MASTER      = "Functions"
SHEET_FG          = "Comp_Functions"
SUFFIX            = "SUP_USR_0509_1654"
OUTPUT_DIR        = "/workspaces/create_fg_mstr/UpdMstr/Ops"

def must_read_excel(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    except ValueError as e:
        raise SystemExit(f"❌ Failed reading sheet '{sheet}' from {path}: {e}")
    print(f"✅ Loaded: {os.path.basename(path)} | sheet '{sheet}' | rows={len(df)} | cols={len(df.columns)}")
    return df

def norm_keyframe(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
        out[c] = out[c].astype(str).str.strip().str.upper()
    return out

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out_file = os.path.join(OUTPUT_DIR, f"OPS_FunctionsRecon_{datetime.now().strftime('%H%M')}.xlsx")

    # ---- READ MASTER (this is the bit that ensures we really load it) ----
    m = must_read_excel(MASTER_PATH, SHEET_MASTER)

    # Master include / update columns (optional)
    m_inc_col = "Include In Update" if "Include In Update" in m.columns else (
        "Include_In_Update" if "Include_In_Update" in m.columns else None
    )
    m_upd_col = "Update Value" if "Update Value" in m.columns else None

    # ---- READ CONSOLIDATED ----
    f = must_read_excel(CONSOLIDATED_PATH, SHEET_FG)

    # Required Consolidated columns (with suffix)
    fg_inc = f"Include In Updates_{SUFFIX}"
    fg_lvl = f"Security Level_{SUFFIX}"  # may or may not exist
    required_fg = ["Parent Menu_Mstr", "Function Name", fg_inc]
    missing = [c for c in required_fg if c not in f.columns]
    if missing:
        raise SystemExit(f"❌ Consolidated missing required columns: {missing}")

    # ---- BUILD KEYS (normalize for join only) ----
    m["_KEY"] = norm_keyframe(m, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)
    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})  # align header for key
    f["_KEY"] = norm_keyframe(f, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)

    # ---- PREP OVERLAY (keep suffix columns AS-IS) ----
    keep_cols = ["_KEY", fg_inc]
    if fg_lvl in f.columns:
        keep_cols.append(fg_lvl)
    f_ov = f[keep_cols].drop_duplicates("_KEY")

    # ---- MERGE onto MASTER (left join) ----
    out = m.merge(f_ov, on="_KEY", how="left", indicator=True)

    # ---- Compose final table ----
    final_cols = [c for c in ["Parent Menu", "Function Name"] if c in out.columns]
    if "JM_Lvl_num" in out.columns: final_cols.append("JM_Lvl_num")
    if m_inc_col and m_inc_col in out.columns: final_cols.append(m_inc_col)
    if m_upd_col and m_upd_col in out.columns: final_cols.append(m_upd_col)
    final_cols.append(fg_inc)
    if fg_lvl in out.columns: final_cols.append(fg_lvl)

    out["Suffix"] = SUFFIX
    out["Match_Flag"] = out["_merge"].map({"both":"MATCH","left_only":"NO_MATCH","right_only":"NO_MATCH"})
    final_cols += ["Suffix","Match_Flag"]

    final = out[final_cols].copy()

    # ---- Unmatched diagnostics (optional) ----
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

    # ---- WRITE ----
    with pd.ExcelWriter(out_file, engine="openpyxl") as xlw:
        final.to_excel(xlw, sheet_name="Functions_Recon", index=False)
        if not um.empty:
            um.to_excel(xlw, sheet_name="Unmatched_in_Master", index=False)
        if not uf.empty:
            uf.to_excel(xlw, sheet_name="Unmatched_in_Consolidated", index=False)

    print(f"✅ Written: {out_file}")

if __name__ == "__main__":
    main()
