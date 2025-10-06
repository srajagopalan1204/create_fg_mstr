#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
create_fg_v2.2.py — NUP builder with --areas targeting

Unchanged behavior from v2:
  • Master is base (near 1:1); Consolidated overlays updated fields
  • Keys:
      Security  : ["Table Name","Column Name"]
      Functions : FG ["Parent Menu_ Mstr","Function Name"] → Master ["Parent Menu","Function Name"]
      Auth_Pts  : ["Function","Key 1","Key 2","Mode"]
  • Updated fields from Consolidated (by suffix), JM_* from Master
  • Keep blanks; keep orphans
  • Exact output column orders as specified by user

New:
  • --areas flag allows selecting which tabs to build (Security, Functions, Auth_Pts)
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
FUNCTIONS_KEY_FG = ["Parent Menu_ Mstr", "Function Name"]  # normalization handles variants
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
    logfile = os.path.join(outdir, f"create_fg_v2_2_{stamp}.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(logfile, encoding="utf-8"), logging.StreamHandler()],
    )
    logging.info("Log file: %s", logfile)
    return logfile

def get_col_ci(df: pd.DataFrame, name: str) -> str | None:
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

def best_update_series(df: pd.DataFrame, suffix: str, candidates: List[str]) -> pd.Series:
    for base in candidates:
        col = base.replace("<SUFFIX>", suffix)
        real = get_col_ci(df, col)
        if real:
            return df[real]
    return pd.Series([""]*len(df), index=df.index)

# --------- Builders ---------
def build_security(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    m = normalize_keys(master, SECURITY_KEY)
    f = normalize_keys(fg, SECURITY_KEY)

    m["_KEY"] = m[SECURITY_KEY].astype(str).agg("||".join, axis=1)
    f["_KEY"] = f[SECURITY_KEY].astype(str).agg("||".join, axis=1)

    inc_col = get_col_ci(f, f"Include In Updates_{suffix}")
    inc_updated = trueish(f[inc_col]) if inc_col else pd.Series(index=f.index, dtype=bool)
    upd_series = best_update_series(
        f, suffix, ["Update Value_<SUFFIX>", "Update Value", "Target_Security_Level", "Update_To"]
    )

    overlay = f[["_KEY"]].copy()
    overlay["__inc_upd"] = inc_updated.astype(object).map({True:"YES", False:""})
    overlay["__upd_val"] = upd_series.fillna("").astype(str)

    out = m.merge(overlay, on="_KEY", how="left")

    # JM fields from Master
    inc_master_col = (
        get_col_ci(m, "Include In Update")
        or get_col_ci(m, "Include_In_Update")
        or get_col_ci(m, "Include In Updates")
    )
    jm_inc = m[inc_master_col] if inc_master_col else ""

    mv_candidates = ["Update Value", "Target_Security_Level", "Update_To", "Security Level", "Value"]
    mv_name = next((c for c in mv_candidates if get_col_ci(m, c)), None)
    jm_val = m[get_col_ci(m, mv_name)] if mv_name else "" if mv_name else ""

    # Ensure & fill columns
    for col in SECURITY_OUTPUT_COLS:
        if col not in out.columns:
            out[col] = ""
    out["Include In Updates (updated)"] = out["__inc_upd"].fillna("")
    out["JM_INclude_IN_update"] = jm_inc if isinstance(jm_inc, pd.Series) else ""
    out["Update Value (Updated)"] = out["__upd_val"].fillna("")
    out["JM_UPdate_Value"] = jm_val if isinstance(jm_val, pd.Series) else ""

    return out.reindex(columns=SECURITY_OUTPUT_COLS)

def build_functions(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    m = normalize_keys(master, FUNCTIONS_KEY_MASTER)

    # Robustly normalize FG header for Parent Menu
    fn_fg = fg.copy()
    candidates = ["Parent Menu_ Mstr", "Parent Menu", "Parent Menu_Mstr", "Parent Menu - Mstr"]
    found = None
    for cand in candidates:
        real = get_col_ci(fn_fg, cand)
        if real:
            found = real
            break
    if not found:
        like = [c for c in fn_fg.columns if "parent" in c.lower() or "menu" in c.lower()]
        raise ValueError(
            "Comp_Functions missing a 'Parent Menu' column (tried: "
            + ", ".join(candidates) + "). Found: " + ", ".join(like)
        )
    if found != "Parent Menu":
        fn_fg = fn_fg.rename(columns={found: "Parent Menu"})

    f = normalize_keys(fn_fg, FUNCTIONS_KEY_MASTER)

    m["_KEY"] = m[FUNCTIONS_KEY_MASTER].astype(str).agg("||".join, axis=1)
    f["_KEY"] = f[FUNCTIONS_KEY_MASTER].astype(str).agg("||".join, axis=1)

    inc_col = get_col_ci(f, f"Include In Updates_{suffix}")
    inc_updated = trueish(f[inc_col]) if inc_col else pd.Series(index=f.index, dtype=bool)
    updated_level = best_update_series(
        f, suffix, ["Update Value_<SUFFIX>", "Update Value", "Security Level", "Target_Security_Level", "Update_To"]
    )

    overlay = f[["_KEY"]].copy()
    overlay["__inc_upd"] = inc_updated.astype(object).map({True:"YES", False:""})
    overlay["__upd_lvl"] = updated_level.fillna("").astype(str)

    out = m.merge(overlay, on="_KEY", how="left")

    jm_lvl_num_col = get_col_ci(m, "JM_Lvl_num")
    jm_lvl_num = m[jm_lvl_num_col] if jm_lvl_num_col else ""
    inc_master_col = (
        get_col_ci(m, "Include In Update")
        or get_col_ci(m, "Include_In_Update")
        or get_col_ci(m, "Include In Updates")
    )
    jm_inc = m[inc_master_col] if inc_master_col else ""

    for col in FUNCTIONS_OUTPUT_COLS:
        if col not in out.columns:
            out[col] = ""
    out["Include In Updates (updatedFrom Consolidated Column)"] = out["__inc_upd"].fillna("")
    out["Security Level (updatedFrom Consolidated Column)"] = out["__upd_lvl"].fillna("")
    out["JM_Lvl_num"] = jm_lvl_num if isinstance(jm_lvl_num, pd.Series) else ""
    out["JM_Include_In_Update"] = jm_inc if isinstance(jm_inc, pd.Series) else ""

    return out.reindex(columns=FUNCTIONS_OUTPUT_COLS)

def build_auth_pts(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    m = normalize_keys(master, AUTH_PTS_KEY)
    f = normalize_keys(fg, AUTH_PTS_KEY)

    m["_KEY"] = m[AUTH_PTS_KEY].astype(str).agg("||".join, axis=1)
    f["_KEY"] = f[AUTH_PTS_KEY].astype(str).agg("||".join, axis=1)

    inc_col = get_col_ci(f, f"Include In Updates_{suffix}")
    inc_updated = trueish(f[inc_col]) if inc_col else pd.Series(index=f.index, dtype=bool)
    updated_level = best_update_series(
        f, suffix, ["Update Value_<SUFFIX>", "Update Value", "Security Level", "Target_Security_Level", "Update_To"]
    )

    overlay = f[["_KEY"]].copy()
    overlay["__inc_upd"] = inc_updated.astype(object).map({True:"YES", False:""})
    overlay["__upd_lvl"] = updated_level.fillna("").astype(str)

    out = m.merge(overlay, on="_KEY", how="left")

    inc_master_col = (
        get_col_ci(m, "Include In Update")
        or get_col_ci(m, "Include_In_Update")
        or get_col_ci(m, "Include In Updates")
    )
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

    return out.reindex(columns=AUTH_PTS_OUTPUT_COLS)

# --------- Main ---------
def main():
    ap = argparse.ArgumentParser(description="Create NUP workbook from Master + Consolidated overlays.")
    ap.add_argument("--fgcode", required=True)
    ap.add_argument("--consolidated", required=True)
    ap.add_argument("--master", required=True)
    ap.add_argument("--suffix", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--areas", nargs="*", help="Subset of areas to build: Security Functions Auth_Pts (default: all)")
    args = ap.parse_args()

    ensure_dir(args.outdir)
    logfile = setup_logging(args.outdir)

    # Normalize areas (default: all)
    all_areas = ["Security", "Functions", "Auth_Pts"]
    if args.areas:
        want = [a.strip().lower() for a in args.areas]
        areas = [a for a in all_areas if a.lower() in want]
        if not areas:
            logging.error("No valid areas provided. Choose from: %s", ", ".join(all_areas))
            raise SystemExit(2)
    else:
        areas = all_areas
    logging.info("Building areas: %s", ", ".join(areas))

    # Load source books
    logging.info("Loading Consolidated: %s", args.consolidated)
    x_fg = pd.ExcelFile(args.consolidated)
    logging.info("Loading Master: %s", args.master)
    x_ms = pd.ExcelFile(args.master)

    # Read sheets we might need
    ms = {}
    fg = {}

    if "Security" in areas:
        ms["Security"] = pd.read_excel(x_ms, "Security", dtype=str)
        fg["Security"] = pd.read_excel(x_fg, "Comp_Security", dtype=str)

    if "Functions" in areas:
        ms["Functions"] = pd.read_excel(x_ms, "Functions", dtype=str)
        fg["Functions"] = pd.read_excel(x_fg, "Comp_Functions", dtype=str)

    if "Auth_Pts" in areas:
        ms["Auth_Pts"] = pd.read_excel(x_ms, "Auth_Pts", dtype=str)
        fg["Auth_Pts"] = pd.read_excel(x_fg, "Comp_Auth_Pts", dtype=str)

    # Build
    outputs: Dict[str, pd.DataFrame] = {}
    if "Security" in areas:
        logging.info("=== Building: Security ===")
        outputs["Security"] = build_security(ms["Security"], fg["Security"], args.suffix)
    if "Functions" in areas:
        logging.info("=== Building: Functions ===")
        outputs["Functions"] = build_functions(ms["Functions"], fg["Functions"], args.suffix)
    if "Auth_Pts" in areas:
        logging.info("=== Building: Auth_Pts ===")
        outputs["Auth_Pts"] = build_auth_pts(ms["Auth_Pts"], fg["Auth_Pts"], args.suffix)

    # Write
    mmddyy, hhmm = fmt_out(now_ny())
    out_path = os.path.join(args.outdir, f"{args.fgcode}_NUP_{mmddyy}_{hhmm}.xlsx")
    logging.info("Writing NUP workbook: %s", out_path)

    with pd.ExcelWriter(out_path, engine="openpyxl") as xlw:
        for area in areas:
            if area in outputs:
                outputs[area].to_excel(xlw, sheet_name=area, index=False)

        # Log tab
        log_rows = [
            ("Script", "create_fg_v2.2.py"),
            ("Run_Time_NY", now_ny().strftime("%Y-%m-%d %H:%M:%S %Z")),
            ("FGCode", args.fgcode),
            ("Suffix", args.suffix),
            ("Consolidated", args.consolidated),
            ("Master", args.master),
            ("Areas", " ".join(areas)),
            ("Log_File", logfile),
        ]
        for area in areas:
            if area in outputs:
                log_rows.append((f"{area}_Rows", str(len(outputs[area]))))
        pd.DataFrame(log_rows, columns=["Field","Value"]).to_excel(xlw, sheet_name="Log", index=False)

    logging.info("Done. NUP written: %s", out_path)
    print(out_path)

if __name__ == "__main__":
    main()
