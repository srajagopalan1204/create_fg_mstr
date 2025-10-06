#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
sec_func_auth_update.py
Version: 1.3.0  (adds self-hash banner + hard verbose logging)
"""

import os
import sys
import hashlib
from datetime import datetime
import pandas as pd

# ---------- CONFIG (defaults) ----------
MASTER_PATH       = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
OUTPUT_DIR        = "/workspaces/create_fg_mstr/UpdMstr/Ops"
SUFFIX            = "SUP_USR_0509_1654"

# Master columns to drop (space/underscore/case-insensitive)
EXCLUDE_MASTER_COLS = [
    "Include In Update", "Include In Updates", "Include_In_Update",
    "Security Level",
    "Update Value"  # (mostly Security tab; safe to exclude consistently)
]

# ---------- UTILITIES ----------
def banner():
    path = os.path.abspath(__file__)
    with open(path, "rb") as f:
        data = f.read()
    sha = hashlib.sha256(data).hexdigest()
    line_count = data.count(b"\n") + 1
    print("=" * 72)
    print("sec_func_auth_update.py  |  Version 1.3.0")
    print(f"Python: {sys.version.split()[0]}   PID: {os.getpid()}")
    print(f"Script: {path}")
    print(f"Lines : {line_count}")
    print(f"SHA256: {sha}")
    print("=" * 72)

def ts_outpath(prefix="OPS_NUP", outdir=OUTPUT_DIR):
    ts = datetime.now().strftime("%m%d%Y_%H%M")
    return os.path.join(outdir, f"{prefix}_{ts}.xlsx")

def must_read(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
        print(f"✅ Loaded {os.path.basename(path)} :: '{sheet}' rows={len(df)} cols={len(df.columns)}")
        return df
    except ValueError as e:
        raise SystemExit(f"❌ Missing sheet '{sheet}' in {path}: {e}")

def try_read(path: str, sheet: str):
    try:
        return must_read(path, sheet)
    except SystemExit as e:
        print(f"⚠️ Skipping '{sheet}': {e}")
        return None

def norm_keyframe(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
        out[c] = out[c].astype(str).str.strip().str.upper()
    return out

def drop_excluded_master_cols(df: pd.DataFrame) -> pd.DataFrame:
    def norm(s: str) -> str:
        return s.strip().lower().replace("_", " ")
    target = {norm(c) for c in EXCLUDE_MASTER_COLS}
    to_drop = [c for c in df.columns if norm(c) in target]
    if to_drop:
        print(f"• Dropping master cols: {to_drop}")
    return df.drop(columns=to_drop, errors="ignore")

def add_unsuffixed_copies(df: pd.DataFrame, mapping: dict[str, str]) -> pd.DataFrame:
    df = df.copy()
    for plain, suffixed in mapping.items():
        df[plain] = df[suffixed] if (suffixed in df.columns) else ""
    return df

def log_cols(df: pd.DataFrame, label: str, max_cols: int = 20):
    cols = list(df.columns)
    head = cols[:max_cols]
    more = "" if len(cols) <= max_cols else f" ... (+{len(cols)-max_cols} more)"
    print(f"• {label} columns ({len(cols)}): {head}{more}")

# ---------- BUILDERS ----------
def build_functions(master_df: pd.DataFrame, cons_df: pd.DataFrame, suffix: str) -> pd.DataFrame:
    print("\n=== Building sheet: Functions ===")
    col_inc = f"Include In Updates_{suffix}"
    col_lvl = f"Security Level_{suffix}"
    if col_inc not in cons_df.columns:
        raise SystemExit(f"❌ Comp_Functions missing required column: {col_inc}")

    m = drop_excluded_master_cols(master_df)
    log_cols(m, "Master(Functions) after drop")

    # key: Master(Parent Menu, Function Name) vs Consolidated(Parent Menu_Mstr -> Parent Menu)
    m["_KEY"] = norm_keyframe(m, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)
    f = cons_df.rename(columns={"Parent Menu_Mstr": "Parent Menu"}).copy()
    f["_KEY"] = norm_keyframe(f, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)

    overlay_cols = ["_KEY", col_inc] + ([col_lvl] if col_lvl in f.columns else [])
    merged = m.merge(f[overlay_cols].drop_duplicates("_KEY"), on="_KEY", how="left")

    # unsuffixed copies
    merged = add_unsuffixed_copies(merged, {
        "Include In Updates": col_inc,
        "Security Level":     col_lvl
    })

    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + ["Include In Updates", "Security Level"]
    if col_inc in merged.columns: out_cols.append(col_inc)
    if col_lvl in merged.columns: out_cols.append(col_lvl)

    result = merged.reindex(columns=out_cols)
    print(f"• Functions rows: {len(result)}  cols: {len(result.columns)}")
    return result

def build_auth_pts(master_df: pd.DataFrame, cons_df: pd.DataFrame, suffix: str) -> pd.DataFrame:
    print("\n=== Building sheet: Auth_pts ===")
    col_inc = f"Include In Updates_{suffix}"
    col_lvl = f"Security Level_{suffix}"
    if col_inc not in cons_df.columns:
        raise SystemExit(f"❌ Comp_Auth_Pts missing required column: {col_inc}")

    m = drop_excluded_master_cols(master_df)
    log_cols(m, "Master(Auth_Pts) after drop")

    key_cols = ["Function", "Key 1", "Key 2", "Mode"]
    m["_KEY"] = norm_keyframe(m, key_cols)[key_cols].agg("||".join, axis=1)
    f = cons_df.copy()
    f["_KEY"] = norm_keyframe(f, key_cols)[key_cols].agg("||".join, axis=1)

    overlay_cols = ["_KEY", col_inc] + ([col_lvl] if col_lvl in f.columns else [])
    merged = m.merge(f[overlay_cols].drop_duplicates("_KEY"), on="_KEY", how="left")

    merged = add_unsuffixed_copies(merged, {
        "Include In Updates": col_inc,
        "Security Level":     col_lvl
    })

    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + ["Include In Updates", "Security Level"]
    if col_inc in merged.columns: out_cols.append(col_inc)
    if col_lvl in merged.columns: out_cols.append(col_lvl)

    result = merged.reindex(columns=out_cols)
    print(f"• Auth_pts rows: {len(result)}  cols: {len(result.columns)}")
    return result

def build_security(master_df: pd.DataFrame, cons_df: pd.DataFrame, suffix: str) -> pd.DataFrame:
    print("\n=== Building sheet: Security ===")
    col_inc = f"Include In Updates_{suffix}"
    col_upd = f"Update Value_{suffix}"
    if col_inc not in cons_df.columns:
        raise SystemExit(f"❌ Comp_Security missing required column: {col_inc}")

    m = drop_excluded_master_cols(master_df)
    log_cols(m, "Master(Security) after drop")

    key_cols = ["Table Name", "Column Name"]
    m["_KEY"] = norm_keyframe(m, key_cols)[key_cols].agg("||".join, axis=1)
    f = cons_df.copy()
    f["_KEY"] = norm_keyframe(f, key_cols)[key_cols].agg("||".join, axis=1)

    overlay_cols = ["_KEY", col_inc] + ([col_upd] if col_upd in f.columns else [])
    merged = m.merge(f[overlay_cols].drop_duplicates("_KEY"), on="_KEY", how="left")

    merged = add_unsuffixed_copies(merged, {
        "Include In Updates": col_inc,
        "Update Value":       col_upd
    })

    master_cols = [c for c in m.columns if c != "_KEY"]
    out_cols = master_cols + ["Include In Updates", "Update Value"]
    if col_inc in merged.columns: out_cols.append(col_inc)
    if col_upd in merged.columns: out_cols.append(col_upd)

    result = merged.reindex(columns=out_cols)
    print(f"• Security rows: {len(result)}  cols: {len(result.columns)}")
    return result

# ---------- MAIN ----------
def main():
    banner()

    print("Inputs:")
    print(f"  MASTER       : {MASTER_PATH}")
    print(f"  CONSOLIDATED : {CONSOLIDATED_PATH}")
    print(f"  OUTPUT_DIR   : {OUTPUT_DIR}")
    print(f"  SUFFIX       : {SUFFIX}")

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # Required tabs
    m_funcs = must_read(MASTER_PATH, "Functions")
    f_funcs = must_read(CONSOLIDATED_PATH, "Comp_Functions")

    m_auth  = must_read(MASTER_PATH, "Auth_Pts")
    f_auth  = must_read(CONSOLIDATED_PATH, "Comp_Auth_Pts")

    # Security optional
    m_sec = try_read(MASTER_PATH, "Security")
    f_sec = try_read(CONSOLIDATED_PATH, "Comp_Security")

    # Build
    df_functions = build_functions(m_funcs, f_funcs, SUFFIX)
    df_auth_pts  = build_auth_pts(m_auth, f_auth, SUFFIX)
    df_security  = None
    if (m_sec is not None) and (f_sec is not None):
        try:
            df_security = build_security(m_sec, f_sec, SUFFIX)
        except Exception as e:
            print(f"⚠️ Skipping Security build: {e}")

    # Write with EXACT sheet names
    outfile = ts_outpath()
    with pd.ExcelWriter(outfile, engine="openpyxl") as xlw:
        df_functions.to_excel(xlw, sheet_name="Functions", index=False)
        df_auth_pts.to_excel(xlw, sheet_name="Auth_pts", index=False)
        if df_security is not None:
            df_security.to_excel(xlw, sheet_name="Security", index=False)

    print(f"\n✅ Final file written: {outfile}")

if __name__ == "__main__":
    main()
