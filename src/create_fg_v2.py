#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
create_fg_v2.py — Build NUP workbook by copying Master tabs and overlaying "updated" fields from Consolidated.

Tabs:
  Security  (Master: Security, FG: Comp_Security)
  Functions (Master: Functions, FG: Comp_Functions; FG key uses Parent Menu_ Mstr → Master Parent Menu)
  Auth_Pts  (Master: Auth_Pts, FG: Comp_Auth_Pts)

Rules:
  • Base rows/columns come from Master (near 1:1 copy).
  • Updated columns come from Consolidated (suffix-based), normalized (“YES/TRUE/1/1.0/X”).
  • JM_* columns copy values from Master.
  • Blanks are kept. No orphan dropping by default.
  • Exact output column order per user spec (below).
  • Output filename: <FGCODE>_NUP_<MMDDYY>_<HHMM>.xlsx (America/New_York).

Run example:
  python /workspaces/create_fg_mstr/src/create_fg_v2.py \
    --fgcode Ops \
    --consolidated "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx" \
    --master "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx" \
    --suffix "SUP_USR_0509_1654" \
    --outdir "/workspaces/create_fg_mstr/UpdMstr/Ops"
"""

import argparse
import logging
import os
from typing import List, Tuple, Dict

import numpy as np
import pandas as pd
from zoneinfo import ZoneInfo

NY_TZ = ZoneInfo("America/New_York")

# --------- Keys ---------
SECURITY_KEY = ["Table Name", "Column Name"]
FUNCTIONS_KEY_MASTER = ["Parent Menu", "Function Name"]
FUNCTIONS_KEY_FG = ["Parent Menu_ Mstr", "Function Name"]
AUTH_PTS_KEY = ["Function", "Key 1", "Key 2", "Mode"]

# --------- Output Column Orders (EXACTLY AS SPECIFIED) ---------
SECURITY_OUTPUT_COLS = [
    "AR","AP","GL","SLS","Pco","PRC","OPS","MGMT","SYS",
    "Include In Updates (updated)",
    "JM_INclude_IN_update",
    "Table Name","Column Name",
    "Update Value (Updated)",
    "JM_UPdate_Value",
    "Allowed Values","Label","Data Type","Format","Created Date","Screen","Mgrs",
    "Inside A","Inside B","Inside C","Outside","Counter","Differentiator","Notes","Help",
    "uniq_key",
]

FUNCTIONS_OUTPUT_COLS = [
    "SYS ONLY","AR","AP","GL","SLS","Pco","PRC","OPS","MGMT","SYS",
    "Include In Updates (updatedFrom Consolidated Column)",
    "Function Name","Minimum Security Level","Parent Menu","Button Position","Created Date","Subs",
    "Function Security","Record Type","Window Title",
    "Security Level (updatedFrom Consolidated Column)",
    "JM_Lvl_num",
    "JM_Include_In_Update",
    "SubLevel1","SubLevel2","SubLevel3","SubLevel4","SubLevel5","SubLevel6","SubLevel7","SubLevel8","SubLevel9",
    "uniq_key",
]

AUTH_PTS_OUTPUT_COLS = [
    "AR","AP","GL","SLS","Pco","PRI","OPS","MGMT","SYS",
    "Include In Updates (updatedFrom Consolidated Column)",
    "JM_Include_In_updates",
    "Function","Key 1","Key 2","Mode","Transaction Type",
    "Security Level (updatedFrom Consolidated Column)",
    "JM_Lvl_num",
    "Description","Auth",
]

# --------- Helpers ---------
def now_ny():
    import datetime as dt
    return dt.datetime.now(NY_TZ)

def fmt_out(ts) -> Tuple[str, str]:
    return ts.strftime("%m%d%y"), ts.strftime("%H%M")

def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)

def setup_logging(outdir: str) -> str:
    ensure_dir(outdir)
    stamp = now_ny().strftime("%Y%m%d_%H%M%S")
    logfile = os.path.join(outdir, f"create_fg_v2_{stamp}.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(logfile, encoding="utf-8"), logging.StreamHandler()],
    )
    logging.info("Log file: %s", logfile)
    return logfile

def get_col_ci(df: pd.DataFrame, name: str) -> str:
    """Case-insensitive exact column resolver; returns actual column name if present, else None."""
    want = name.strip()
    for c in df.columns:
        if c.strip().lower() == want.lower():
            return c
    return None

def trueish(series: pd.Series) -> pd.Series:
    if series.dtype == bool:
        return series
    sv = series.astype(str).str.strip().str.upper()
    num = pd.to_numeric(sv, errors="coerce")
    num_is_one = num.notna() & (np.isclose(num, 1.0))
    str_is_true = sv.isin({"TRUE","T","YES","Y","X","1","1.0"})
    return num_is_one | str_is_true

def normalize_keys(df: pd.DataFrame, keys: List[str]) -> pd.DataFrame:
    df = df.copy()
    for k in keys:
        if k in df.columns:
            df[k] = df[k].astype(str).str.strip()
    return df

def upper_keys(df: pd.DataFrame, keys: List[str]) -> pd.DataFrame:
    df = df.copy()
    for k in keys:
        if k in df.columns:
            df[k] = df[k].str.upper()
    return df

def best_update_series(df: pd.DataFrame, suffix: str, candidates: List[str]) -> pd.Series:
    for base in candidates:
        col = base.replace("<SUFFIX>", suffix)
        real = get_col_ci(df, col)
        if real:
            return df[real]
    return pd.Series([""]*len(df), index=df.index)

def coalesce_series(*series_list: pd.Series) -> pd.Series:
    out = None
    for s in series_list:
        if s is None:
            continue
        if out is None:
            out = s
        else:
            out = out.where(out.astype(str).str.len()>0, s.fillna(""))
    if out is None:
        return pd.Series([], dtype=object)
    return out.fillna("")

# --------- Build per tab ---------
def build_security(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    # Keys normalized for join lookups
    m = normalize_keys(master, SECURITY_KEY)
    f = normalize_keys(fg, SECURITY_KEY).rename(columns={})

    # Build a key column to merge on reliably
    m["_KEY"] = m[SECURITY_KEY].astype(str).agg("||".join, axis=1)
    f["_KEY"] = f[SECURITY_KEY].astype(str).agg("||".join, axis=1)

    # Bring in updated flag & update value from FG (suffix-based)
    inc_col_name = f"Include In Updates_{suffix}"
    inc_col_real = get_col_ci(f, inc_col_name)
    inc_updated = trueish(f[inc_col_real]) if inc_col_real in f else pd.Series(index=f.index, dtype=bool)

    upd_series = best_update_series(
        f, suffix,
        ["Update Value_<SUFFIX>", "Update Value", "Target_Security_Level", "Update_To"]
    )

    # Left-join FG signals onto Master by key
    overlay = f[["_KEY"]].copy()
    overlay["__inc_upd"] = inc_updated.astype(object).map({True:"YES", False:""})
    overlay["__upd_val"] = upd_series.fillna("").astype(str)

    out = m.merge(overlay, on="_KEY", how="left")

    # Compose JM fields from Master (case-insensitive lookup)
    inc_master_col = get_col_ci(m, "Include In Update") or get_col_ci(m, "Include_In_Update") or get_col_ci(m, "Include In Updates")
    jm_inc = m[inc_master_col] if inc_master_col in m else ""

    # For JM_UPdate_Value pick a reasonable Master value source:
    master_value_col_candidates = [
        "Update Value", "Target_Security_Level", "Update_To", "Security Level", "Value"
    ]
    mv_name = None
    for cand in master_value_col_candidates:
        nm = get_col_ci(m, cand)
        if nm:
            mv_name = nm; break
    jm_val = m[mv_name] if mv_name else ""

    # Start from Master, then insert/rename columns to match exact output order
    # Ensure all requested columns exist
    out_cols = set(out.columns)
    for col in SECURITY_OUTPUT_COLS:
        if col not in out_cols:
            out[col] = ""

    # Fill specified columns
    out["Include In Updates (updated)"] = out["__inc_upd"].fillna("")
    out["JM_INclude_IN_update"] = jm_inc if isinstance(jm_inc, pd.Series) else ""
    out["Update Value (Updated)"] = out["__upd_val"].fillna("")
    out["JM_UPdate_Value"] = jm_val if isinstance(jm_val, pd.Series) else ""

    # Final order
    final = out.reindex(columns=SECURITY_OUTPUT_COLS)
    return final

def build_functions(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    # Normalize keys
    m = normalize_keys(master, FUNCTIONS_KEY_MASTER)
    f = normalize_keys(fg.rename(columns={"Parent Menu_ Mstr":"Parent Menu"}), FUNCTIONS_KEY_MASTER)

    # Build key
    m["_KEY"] = m[FUNCTIONS_KEY_MASTER].astype(str).agg("||".join, axis=1)
    f["_KEY"] = f[FUNCTIONS_KEY_MASTER].astype(str).agg("||".join, axis=1)

    # Updated flag and updated security level from FG
    inc_col_real = get_col_ci(f, f"Include In Updates_{suffix}")
    inc_updated = trueish(f[inc_col_real]) if inc_col_real in f else pd.Series(index=f.index, dtype=bool)

    updated_level = best_update_series(
        f, suffix,
        ["Update Value_<SUFFIX>", "Update Value", "Security Level", "Target_Security_Level", "Update_To"]
    )

    overlay = f[["_KEY"]].copy()
    overlay["__inc_upd"] = inc_updated.astype(object).map({True:"YES", False:""})
    overlay["__upd_lvl"] = updated_level.fillna("").astype(str)

    out = m.merge(overlay, on="_KEY", how="left")

    # JM from Master
    jm_lvl_num_col = get_col_ci(m, "JM_Lvl_num")
    jm_lvl_num = m[jm_lvl_num_col] if jm_lvl_num_col else ""

    inc_master_col = get_col_ci(m, "Include In Update") or get_col_ci(m, "Include_In_Update") or get_col_ci(m, "Include In Updates")
    jm_inc = m[inc_master_col] if inc_master_col else ""

    # Ensure all requested columns exist
    for col in FUNCTIONS_OUTPUT_COLS:
        if col not in out.columns:
            out[col] = ""

    # Fill updated/JM fields
    out["Include In Updates (updatedFrom Consolidated Column)"] = out["__inc_upd"].fillna("")
    out["Security Level (updatedFrom Consolidated Column)"] = out["__upd_lvl"].fillna("")
    out["JM_Lvl_num"] = jm_lvl_num if isinstance(jm_lvl_num, pd.Series) else ""
    out["JM_Include_In_Update"] = jm_inc if isinstance(jm_inc, pd.Series) else ""

    final = out.reindex(columns=FUNCTIONS_OUTPUT_COLS)
    return final

def build_auth_pts(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    m = normalize_keys(master, AUTH_PTS_KEY)
    f = normalize_keys(fg, AUTH_PTS_KEY)

    m["_KEY"] = m[AUTH_PTS_KEY].astype(str).agg("||".join, axis=1)
    f["_KEY"] = f[AUTH_PTS_KEY].astype(str).agg("||".join, axis=1)

    inc_col_real = get_col_ci(f, f"Include In Updates_{suffix}")
    inc_updated = trueish(f[inc_col_real]) if inc_col_real in f else pd.Series(index=f.index, dtype=bool)

    updated_level = best_update_series(
        f, suffix,
        ["Update Value_<SUFFIX>", "Update Value", "Security Level", "Target_Security_Level", "Update_To"]
    )

    overlay = f[["_KEY"]].copy()
    overlay["__inc_upd"] = inc_updated.astype(object).map({True:"YES", False:""})
    overlay["__upd_lvl"] = updated_level.fillna("").astype(str)

    out = m.merge(overlay, on="_KEY", how="left")

    # JM from Master
    inc_master_col = get_col_ci(m, "Include In Update") or get_col_ci(m, "Include_In_Update") or get_col_ci(m, "Include In Updates")
    jm_inc = m[inc_master_col] if inc_master_col else ""

    jm_lvl_num_col = get_col_ci(m, "JM_Lvl_num")
    jm_lvl_num = m[jm_lvl_num_col] if jm_lvl_num_col else ""

    for col in AUTH_PTS_OUTPUT_COLS:
        if col not in out.columns:
            out[col] = ""

    out["Include In Updates (updatedFrom Consolidated Column)"] = out["__inc_upd"].fillna("")
    out["JM_Include_In_updates"] = jm_inc if isinstance(jm_inc, pd.Series) else ""
    out["Security Level (updatedFrom Consolidated Column)"] = out["__upd_lvl"].fillna("")
    out["JM_Lvl_num"] = jm_lvl_num if isinstance(jm_lvl_num, pd.Series) else ""

    final = out.reindex(columns=AUTH_PTS_OUTPUT_COLS)
    return final

# --------- Main ---------
def main():
    ap = argparse.ArgumentParser(description="Create NUP workbook from Master + Consolidated overlays.")
    ap.add_argument("--fgcode", required=True)
    ap.add_argument("--consolidated", required=True)
    ap.add_argument("--master", required=True)
    ap.add_argument("--suffix", required=True)
    ap.add_argument("--outdir", required=True)
    args = ap.parse_args()

    ensure_dir(args.outdir)
    logfile = setup_logging(args.outdir)

    # Load source books
    logging.info("Loading Consolidated: %s", args.consolidated)
    x_fg = pd.ExcelFile(args.consolidated)
    logging.info("Loading Master: %s", args.master)
    x_ms = pd.ExcelFile(args.master)

    # Required sheets
    req_fg = {"Comp_Security", "Comp_Functions", "Comp_Auth_Pts"}
    req_ms = {"Security", "Functions", "Auth_Pts"}
    for s in req_fg:
        if s not in x_fg.sheet_names:
            logging.error("Missing consolidated sheet: %s", s)
            raise SystemExit(1)
    for s in req_ms:
        if s not in x_ms.sheet_names:
            logging.error("Missing master sheet: %s", s)
            raise SystemExit(1)

    # Read
    ms_sec = pd.read_excel(x_ms, "Security", dtype=str)
    ms_fun = pd.read_excel(x_ms, "Functions", dtype=str)
    ms_ap  = pd.read_excel(x_ms, "Auth_Pts", dtype=str)

    fg_sec = pd.read_excel(x_fg, "Comp_Security", dtype=str)
    fg_fun = pd.read_excel(x_fg, "Comp_Functions", dtype=str)
    fg_ap  = pd.read_excel(x_fg, "Comp_Auth_Pts", dtype=str)

    # Build outputs (Master near-1:1 with FG overlays)
    logging.info("=== Building: Security ===")
    out_sec = build_security(ms_sec, fg_sec, args.suffix)

    logging.info("=== Building: Functions ===")
    out_fun = build_functions(ms_fun, fg_fun, args.suffix)

    logging.info("=== Building: Auth_Pts ===")
    out_ap = build_auth_pts(ms_ap, fg_ap, args.suffix)

    # Write
    mmddyy, hhmm = fmt_out(now_ny())
    out_path = os.path.join(args.outdir, f"{args.fgcode}_NUP_{mmddyy}_{hhmm}.xlsx")
    logging.info("Writing NUP workbook: %s", out_path)

    with pd.ExcelWriter(out_path, engine="openpyxl") as xlw:
        out_sec.to_excel(xlw, sheet_name="Security", index=False)
        out_fun.to_excel(xlw, sheet_name="Functions", index=False)
        out_ap.to_excel(xlw, sheet_name="Auth_Pts", index=False)

        # Log tab
        log_rows = [
            ("Script", "create_fg_v2.py"),
            ("Run_Time_NY", now_ny().strftime("%Y-%m-%d %H:%M:%S %Z")),
            ("FGCode", args.fgcode),
            ("Suffix", args.suffix),
            ("Consolidated", args.consolidated),
            ("Master", args.master),
            ("Log_File", logfile),
            ("Security_Output_Cols", ", ".join(SECURITY_OUTPUT_COLS)),
            ("Functions_Output_Cols", ", ".join(FUNCTIONS_OUTPUT_COLS)),
            ("Auth_Pts_Output_Cols", ", ".join(AUTH_PTS_OUTPUT_COLS)),
            ("Security_Rows", str(len(out_sec))),
            ("Functions_Rows", str(len(out_fun))),
            ("Auth_Pts_Rows", str(len(out_ap))),
        ]
        pd.DataFrame(log_rows, columns=["Field","Value"]).to_excel(xlw, sheet_name="Log", index=False)

    logging.info("Done. NUP written: %s", out_path)
    print(out_path)

if __name__ == "__main__":
    main()
