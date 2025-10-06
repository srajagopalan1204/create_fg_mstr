#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import pandas as pd
from datetime import datetime

MASTER_PATH       = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
OUTPUT_DIR        = "/workspaces/create_fg_mstr/UpdMstr/Ops"
SUFFIX            = "SUP_USR_0509_1654"

OUTFILE = os.path.join(OUTPUT_DIR, f"OPS_FuncAuthUpdate_{datetime.now().strftime('%H%M')}.xlsx")

# Master columns to exclude from output
EXCLUDE_COLS = [
    "Include In Update", "Include In Updates", "Include_In_Update", "Security Level"
]

def must_read(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        return pd.read_excel(path, sheet_name=sheet, dtype=str)
    except ValueError as e:
        raise SystemExit(f"❌ Failed reading sheet '{sheet}' from {path}: {e}")

def norm_keyframe(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    out = df.copy()
    for col in cols:
        if col not in out.columns:
            out[col] = ""
        out[col] = out[col].astype(str).str.strip().str.upper()
    return out

def drop_excluded_master_cols(df: pd.DataFrame) -> pd.DataFrame:
    # normalize name for comparison (spaces vs underscores, case)
    norm = lambda s: s.strip().lower().replace("_", " ")
    exclude_norm = {norm(c) for c in EXCLUDE_COLS}
    to_drop = [c for c in df.columns if norm(c) in exclude_norm]
    return df.drop(columns=to_drop, errors="ignore")

def add_unsuffixed_copies(df: pd.DataFrame, col_inc_sfx: str, col_lvl_sfx: str) -> pd.DataFrame:
    # Create unsuffixed copies; if suffix column missing, fill blank
    df = df.copy()
    if col_inc_sfx in df.columns:
        df["Include In Updates"] = df[col_inc_sfx]
    else:
        df["Include In Updates"] = ""
    if col_lvl_sfx in df.columns:
        df["Security Level"] = df[col_lvl_sfx]
    else:
        df["Security Level"] = ""
    return df

def build_functions_update(m: pd.DataFrame, f: pd.DataFrame, suffix: str) -> pd.DataFrame:
    col_inc_sfx = f"Include In Updates_{suffix}"
    col_lvl_sfx = f"Security Level_{suffix}"
    if col_inc_sfx not in f.columns:
        raise SystemExit(f"❌ Consolidated Functions missing: {col_inc_sfx}")

    # Drop master include/security columns
    m = drop_excluded_master_cols(m)

    # Keys: Master (Parent Menu, Function Name) vs Consolidated (Parent Menu_Mstr, Function Name)
    m["_KEY"] = norm_keyframe(m, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)
    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})  # align for join
    f["_KEY"] = norm_keyframe(f, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)

    overlay_cols = ["_KEY", col_inc_sfx] + ([col_lvl_sfx] if col_lvl_sfx in f.columns else [])
    overlay = f[overlay_cols].drop_duplicates("_KEY")

    merged = m.merge(overlay, on="_KEY", how="left")

    # Add unsuffixed copies
    merged = add_unsuffixed_copies(merged, col_inc_sfx, col_lvl_sfx)

    # Order: all master cols (original order) + unsuffixed copies + suffixed originals
    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + ["Include In Updates", "Security Level"]
    out_cols += [c for c in [col_inc_sfx, col_lvl_sfx] if c in merged.columns]

    return merged.reindex(columns=out_cols)

def build_auth_pts_update(m: pd.DataFrame, f: pd.DataFrame, suffix: str) -> pd.DataFrame:
    col_inc_sfx = f"Include In Updates_{suffix}"
    col_lvl_sfx = f"Security Level_{suffix}"
    if col_inc_sfx not in f.columns:
        raise SystemExit(f"❌ Consolidated Auth_Pts missing: {col_inc_sfx}")

    # Drop master include/security columns
    m = drop_excluded_master_cols(m)

    key_cols = ["Function", "Key 1", "Key 2", "Mode"]
    m["_KEY"] = norm_keyframe(m, key_cols)[key_cols].agg("||".join, axis=1)
    f["_KEY"] = norm_keyframe(f, key_cols)[key_cols].agg("||".join, axis=1)

    overlay_cols = ["_KEY", col_inc_sfx] + ([col_lvl_sfx] if col_lvl_sfx in f.columns else [])
    overlay = f[overlay_cols].drop_duplicates("_KEY")

    merged = m.merge(overlay, on="_KEY", how="left")

    # Add unsuffixed copies
    merged = add_unsuffixed_copies(merged, col_inc_sfx, col_lvl_sfx)

    # Order: all master cols + unsuffixed copies + suffixed originals
    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + ["Include In Updates", "Security Level"]
    out_cols += [c for c in [col_inc_sfx, col_lvl_sfx] if c in merged.columns]

    return merged.reindex(columns=out_cols)

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    m_funcs = must_read(MASTER_PATH, "Functions")
    f_funcs = must_read(CONSOLIDATED_PATH, "Comp_Functions")
    m_auth  = must_read(MASTER_PATH, "Auth_Pts")
    f_auth  = must_read(CONSOLIDATED_PATH, "Comp_Auth_Pts")

    funcs_out = build_functions_update(m_funcs, f_funcs, SUFFIX)
    auth_out  = build_auth_pts_update(m_auth, f_auth, SUFFIX)

    with pd.ExcelWriter(OUTFILE, engine="openpyxl") as xlw:
        funcs_out.to_excel(xlw, sheet_name="Functions_Update", index=False)
        auth_out.to_excel(xlw, sheet_name="Auth_Pts_Update", index=False)

    print(f"✅ Final file written: {OUTFILE}")

if __name__ == "__main__":
    main()
