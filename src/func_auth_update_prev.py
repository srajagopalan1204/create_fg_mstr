#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import pandas as pd
from datetime import datetime

# --- Paths / Settings ---
MASTER_PATH       = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
OUTPUT_DIR        = "/workspaces/create_fg_mstr/UpdMstr/Ops"
OUTFILE           = os.path.join(OUTPUT_DIR, f"OPS_FuncAuthUpdate_{datetime.now().strftime('%H%M')}.xlsx")

# Sheets
SHEET_FUNCTIONS_M = "Functions"
SHEET_FUNCTIONS_F = "Comp_Functions"
SHEET_AUTHP_M     = "Auth_Pts"
SHEET_AUTHP_F     = "Comp_Auth_Pts"

# Suffix for consolidated columns
SUFFIX = "SUP_USR_0509_1654"

def must_read(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    except ValueError as e:
        raise SystemExit(f"❌ Failed reading sheet '{sheet}' from {path}: {e}")
    print(f"✅ Loaded: {os.path.basename(path)} | sheet '{sheet}' | rows={len(df)} | cols={len(df.columns)}")
    return df

def norm_keyframe(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
        out[c] = out[c].astype(str).str.strip().str.upper()
    return out

def build_functions_update(m: pd.DataFrame, f: pd.DataFrame, suffix: str) -> pd.DataFrame:
    """
    Master base: keep ALL master columns. Add only:
      Include In Updates_<suffix>, Security Level_<suffix>
    Key: (Parent Menu, Function Name). FG has Parent Menu_Mstr -> map to Parent Menu for join.
    """
    # consolidated columns we need
    col_inc = f"Include In Updates_{suffix}"
    col_lvl = f"Security Level_{suffix}"
    for c in [col_inc, col_lvl]:
        if c not in f.columns:
            raise SystemExit(f"❌ Consolidated Functions missing required column: {c}")

    # Build keys (normalize)
    m["_KEY"] = norm_keyframe(m, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)

    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})  # align header for key build only
    f["_KEY"] = norm_keyframe(f, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)

    # Overlay (only the two columns + key)
    overlay = f[["_KEY", col_inc, col_lvl]].drop_duplicates("_KEY")

    # Left-join overlay into master
    merged = m.merge(overlay, on="_KEY", how="left")

    # Final frame: ALL master columns (in original order) + the two suffix cols at the end
    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + [col_inc, col_lvl]
    result = merged.reindex(columns=out_cols)

    return result

def build_auth_pts_update(m: pd.DataFrame, f: pd.DataFrame, suffix: str) -> pd.DataFrame:
    """
    Master base: keep ALL master columns. Add only:
      Include In Updates_<suffix>, Security Level_<suffix>
    Key: (Function, Key 1, Key 2, Mode) in both master and consolidated.
    """
    col_inc = f"Include In Updates_{suffix}"
    col_lvl = f"Security Level_{suffix}"
    for c in [col_inc, col_lvl]:
        if c not in f.columns:
            raise SystemExit(f"❌ Consolidated Auth_Pts missing required column: {c}")

    key_cols = ["Function", "Key 1", "Key 2", "Mode"]
    m["_KEY"] = norm_keyframe(m, key_cols)[key_cols].agg("||".join, axis=1)
    f["_KEY"] = norm_keyframe(f, key_cols)[key_cols].agg("||".join, axis=1)

    overlay = f[["_KEY", col_inc, col_lvl]].drop_duplicates("_KEY")
    merged = m.merge(overlay, on="_KEY", how="left")

    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + [col_inc, col_lvl]
    result = merged.reindex(columns=out_cols)

    return result

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Load
    m_funcs = must_read(MASTER_PATH, SHEET_FUNCTIONS_M)
    f_funcs = must_read(CONSOLIDATED_PATH, SHEET_FUNCTIONS_F)

    m_auth  = must_read(MASTER_PATH, SHEET_AUTHP_M)
    f_auth  = must_read(CONSOLIDATED_PATH, SHEET_AUTHP_F)

    # Build updates
    funcs_out = build_functions_update(m_funcs, f_funcs, SUFFIX)
    auth_out  = build_auth_pts_update(m_auth, f_auth, SUFFIX)

    # Write one workbook with two sheets
    with pd.ExcelWriter(OUTFILE, engine="openpyxl") as xlw:
        funcs_out.to_excel(xlw, sheet_name="Functions_Update", index=False)
        auth_out.to_excel(xlw, sheet_name="Auth_Pts_Update", index=False)

    print(f"✅ Written: {OUTFILE}")

if __name__ == "__main__":
    main()
