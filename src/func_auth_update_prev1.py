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

# Master columns to exclude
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
    to_exclude = [col for col in df.columns if col.strip().lower().replace("_", " ") in
                  [c.lower().replace("_", " ") for c in EXCLUDE_COLS]]
    return df.drop(columns=to_exclude, errors="ignore")

def build_functions_update(m: pd.DataFrame, f: pd.DataFrame, suffix: str) -> pd.DataFrame:
    col_inc = f"Include In Updates_{suffix}"
    col_lvl = f"Security Level_{suffix}"
    if col_inc not in f.columns:
        raise SystemExit(f"❌ Consolidated Functions missing: {col_inc}")

    m = drop_excluded_master_cols(m)
    m["_KEY"] = norm_keyframe(m, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)
    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})  # align for join
    f["_KEY"] = norm_keyframe(f, ["Parent Menu", "Function Name"])[["Parent Menu", "Function Name"]].agg("||".join, axis=1)

    overlay = f[["_KEY", col_inc] + ([col_lvl] if col_lvl in f.columns else [])].drop_duplicates("_KEY")
    merged = m.merge(overlay, on="_KEY", how="left")
    master_cols = [c for c in m.columns if c != "_KEY"]
    return merged.reindex(columns=master_cols + [col_inc] + ([col_lvl] if col_lvl in f.columns else []))

def build_auth_pts_update(m: pd.DataFrame, f: pd.DataFrame, suffix: str) -> pd.DataFrame:
    col_inc = f"Include In Updates_{suffix}"
    col_lvl = f"Security Level_{suffix}"
    if col_inc not in f.columns:
        raise SystemExit(f"❌ Consolidated Auth_Pts missing: {col_inc}")

    m = drop_excluded_master_cols(m)
    key_cols = ["Function", "Key 1", "Key 2", "Mode"]
    m["_KEY"] = norm_keyframe(m, key_cols)[key_cols].agg("||".join, axis=1)
    f["_KEY"] = norm_keyframe(f, key_cols)[key_cols].agg("||".join, axis=1)

    overlay = f[["_KEY", col_inc] + ([col_lvl] if col_lvl in f.columns else [])].drop_duplicates("_KEY")
    merged = m.merge(overlay, on="_KEY", how="left")
    master_cols = [c for c in m.columns if c != "_KEY"]
    return merged.reindex(columns=master_cols + [col_inc] + ([col_lvl] if col_lvl in f.columns else []))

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
