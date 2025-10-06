#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
create_fg_v2.5.py — Master-as-base NUP builder with strict overlays and key-overlap diagnostics.

Strict rules (unchanged):
  • Keys
      Security  : ["Table Name","Column Name"]
      Functions : FG ["Parent Menu_Mstr","Function Name"] → Master ["Parent Menu","Function Name"]
      Auth_Pts  : ["Function","Key 1","Key 2","Mode"]
  • Consolidated columns (STRICT — must exist)
      Security  : Include In Updates_<SUFFIX>, Update Value_<SUFFIX>
      Functions : Include In Updates_<SUFFIX>, Security Level_<SUFFIX>
      Auth_Pts  : Include In Updates_<SUFFIX>, Security Level_<SUFFIX>
  • Output headers (PLAIN)
      Security  : Include In Updates, Update Value
      Functions : Include In Updates, Security Level
      Auth_Pts  : Include In Updates, Security Level
  • Master is base; blanks kept; orphans kept.
  • --areas supports: Security Functions Auth_Pts
  • Diagnostics: logs key overlap and writes a 'Diagnostics' sheet with missed keys.
"""

import argparse, logging, os
from typing import List, Tuple, Dict, Optional

import numpy as np
import pandas as pd
from zoneinfo import ZoneInfo

NY_TZ = ZoneInfo("America/New_York")

SECURITY_KEY = ["Table Name", "Column Name"]
FUNCTIONS_KEY_MASTER = ["Parent Menu", "Function Name"]
AUTH_PTS_KEY = ["Function", "Key 1", "Key 2", "Mode"]

SECURITY_OUTPUT_COLS = [
    "AR","AP","GL","SLS","Pco","PRC","OPS","MGMT","SYS",
    "Include In Updates","JM_INclude_IN_update",
    "Table Name","Column Name",
    "Update Value","JM_UPdate_Value",
    "Allowed Values","Label","Data Type","Format","Created Date","Screen","Mgrs",
    "Inside A","Inside B","Inside C","Outside","Counter","Differentiator","Notes","Help",
    "uniq_key",
]
FUNCTIONS_OUTPUT_COLS = [
    "SYS ONLY","AR","AP","GL","SLS","Pco","PRC","OPS","MGMT","SYS",
    "Include In Updates",
    "Function Name","Minimum Security Level","Parent Menu","Button Position","Created Date","Subs",
    "Function Security","Record Type","Window Title",
    "Security Level",
    "JM_Lvl_num","JM_Include_In_Update",
    "SubLevel1","SubLevel2","SubLevel3","SubLevel4","SubLevel5","SubLevel6","SubLevel7","SubLevel8","SubLevel9",
    "uniq_key",
]
AUTH_PTS_OUTPUT_COLS = [
    "AR","AP","GL","SLS","Pco","PRI","OPS","MGMT","SYS",
    "Include In Updates","JM_Include_In_updates",
    "Function","Key 1","Key 2","Mode","Transaction Type",
    "Security Level","JM_Lvl_num",
    "Description","Auth",
]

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
    logfile = os.path.join(outdir, f"create_fg_v2_5_{stamp}.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(logfile, encoding="utf-8"), logging.StreamHandler()],
    )
    logging.info("Log file: %s", logfile)
    return logfile

def trueish(series: pd.Series) -> pd.Series:
    if series.dtype == bool:
        return series
    sv = series.astype(str).str.strip().str.upper()
    num = pd.to_numeric(sv, errors="coerce")
    num_is_one = num.notna() & (np.isclose(num, 1.0))
    str_is_true = sv.isin({"TRUE","T","YES","Y","X","1","1.0"})
    return num_is_one | str_is_true

def norm_keyframe(df: pd.DataFrame, key_cols: List[str]) -> pd.DataFrame:
    out = df.copy()
    for k in key_cols:
        if k in out.columns:
            out[k] = out[k].astype(str).str.strip().str.upper()
        else:
            out[k] = ""
    return out

def ensure_columns(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
    return out

def get_master_include_col(m: pd.DataFrame) -> Optional[str]:
    for name in ["Include In Update", "Include_In_Update", "Include In Updates"]:
        if name in m.columns:
            return name
    return None

def get_master_value_col(m: pd.DataFrame) -> Optional[str]:
    for name in ["Update Value", "Target_Security_Level", "Update_To", "Security Level", "Value"]:
        if name in m.columns:
            return name
    return None

# ---------- Builders ----------
def build_security(master: pd.DataFrame, fg: pd.DataFrame, suffix: str) -> pd.DataFrame:
    m, f = master.copy(), fg.copy()
    inc_col = f"Include In Updates_{suffix}"
    upd_col = f"Update Value_{suffix}"
    if inc_col not in f.columns: raise ValueError(f"[Security] Missing consolidated column: {inc_col}")
    if upd_col not in f.columns: raise ValueError(f"[Security] Missing consolidated column: {upd_col}")

    m_key = norm_keyframe(m, SECURITY_KEY); f_key = norm_keyframe(f, SECURITY_KEY)
    m["_KEY"] = m_key[SECURITY_KEY].agg("||".join, axis=1)
    f["_KEY"] = f_key[SECURITY_KEY].agg("||".join, axis=1)

    overlay = pd.DataFrame({"_KEY": f["_KEY"]})
    overlay["__inc_upd"] = trueish(f[inc_col]).map({True:"YES", False:""})
    overlay["__upd_val"] = f[upd_col].fillna("").astype(str)
    out = m.merge(overlay, on="_KEY", how="left")

    inc_master_col = get_master_include_col(m)
    jm_inc = m[inc_master_col] if inc_master_col else ""
    mv_col = get_master_value_col(m)
    jm_val = m[mv_col] if mv_col else ""

    out = ensure_columns(out, SECURITY_OUTPUT_COLS)
    out["Include In Updates"] = out["__inc_upd"].fillna("")
    out["JM_INclude_IN_update"] = jm_inc if isinstance(jm_inc, pd.Series) else ""
    out["Update Value"] = out["__upd_val"].fillna("")
    out["JM_UPdate_Value"] = jm_val if isinstance(jm_val, pd.Series) else ""
    return out.reindex(columns=SECURITY_OUTPUT_COLS)

def build_functions(master: pd.DataFrame, fg: pd.DataFrame, suffix: str, diag: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    m, fn_fg = master.copy(), fg.copy()
    inc_col = f"Include In Updates_{suffix}"
    lvl_col = f"Security Level_{suffix}"
    if inc_col not in fn_fg.columns: raise ValueError(f"[Functions] Missing consolidated column: {inc_col}")
    if lvl_col not in fn_fg.columns: raise ValueError(f"[Functions] Missing consolidated column: {lvl_col}")
    if "Parent Menu_Mstr" not in fn_fg.columns: 
        similar = [c for c in fn_fg.columns if "parent" in c.lower() or "menu" in c.lower()]
        raise ValueError("[Functions] Missing FG key column 'Parent Menu_Mstr'. Found: " + ", ".join(similar))
    if "Function Name" not in fn_fg.columns:
        raise ValueError("[Functions] Missing FG key column 'Function Name'.")
    fn_fg = fn_fg.rename(columns={"Parent Menu_Mstr": "Parent Menu"})

    m_key = norm_keyframe(m, FUNCTIONS_KEY_MASTER)
    f_key = norm_keyframe(fn_fg, FUNCTIONS_KEY_MASTER)
    m["_KEY"] = m_key[FUNCTIONS_KEY_MASTER].agg("||".join, axis=1)
    fn_fg["_KEY"] = f_key[FUNCTIONS_KEY_MASTER].agg("||".join, axis=1)

    # Diagnostics: key overlap
    m_keys = set(m["_KEY"].dropna().unique())
    f_keys = set(fn_fg["_KEY"].dropna().unique())
    overlap = len(m_keys & f_keys)
    logging.info("[Functions] Master keys: %d | FG keys: %d | Overlap: %d", len(m_keys), len(f_keys), overlap)
    missed = sorted(f_keys - m_keys)
    if missed:
        diag["Functions_missed_keys"] = pd.DataFrame({"_KEY": missed}).assign(
            **{"Parent Menu": [k.split("||")[0] for k in missed],
               "Function Name": [k.split("||")[1] if "||" in k else "" for k in missed]}
        ).head(200)

    tmp = fn_fg[["_KEY", inc_col, lvl_col]].copy()
    tmp["__inc_upd"] = trueish(tmp[inc_col]).map({True:"YES", False:""})
    tmp["__upd_lvl"] = tmp[lvl_col].fillna("").astype(str)
    # Aggregate just in case (shouldn’t change if unique)
    agg = tmp.groupby("_KEY", as_index=False).agg(
        __inc_upd=("__inc_upd", lambda s: "YES" if (s=="YES").any() else ""),
        __upd_lvl=("__upd_lvl", lambda s: next((x for x in s if isinstance(x,str) and x.strip()), "")),
    )

    out = m.merge(agg, on="_KEY", how="left")

    jm_lvl_num = m["JM_Lvl_num"] if "JM_Lvl_num" in m.columns else ""
    inc_master_col = get_master_include_col(m)
    jm_inc = m[inc_master_col] if inc_master_col else ""

    out = ensure_columns(out, FUNCTIONS_OUTPUT_COLS)
    out["Include In Updates"] = out["__inc_upd"].fillna("")
    out["Security Level"]     = out["__upd_lvl"].fillna("")
    out["JM_Lvl_num"]         = jm_lvl_num if isinstance(jm_lvl_num, pd.Series) else ""
    out["JM_Include_In_Update"]= jm_inc   if isinstance(jm_inc, pd.Series)   else ""
    return out.reindex(columns=FUNCTIONS_OUTPUT_COLS)

def build_auth_pts(master: pd.DataFrame, fg: pd.DataFrame, suffix: str, diag: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    m, f = master.copy(), fg.copy()
    inc_col = f"Include In Updates_{suffix}"
    lvl_col = f"Security Level_{suffix}"
    if inc_col not in f.columns: raise ValueError(f"[Auth_Pts] Missing consolidated column: {inc_col}")
    if lvl_col not in f.columns: raise ValueError(f"[Auth_Pts] Missing consolidated column: {lvl_col}")

    m_key = norm_keyframe(m, AUTH_PTS_KEY); f_key = norm_keyframe(f, AUTH_PTS_KEY)
    m["_KEY"] = m_key[AUTH_PTS_KEY].agg("||".join, axis=1)
    f["_KEY"] = f_key[AUTH_PTS_KEY].agg("||".join, axis=1)

    # Diagnostics: key overlap
    m_keys = set(m["_KEY"].dropna().unique())
    f_keys = set(f["_KEY"].dropna().unique())
    overlap = len(m_keys & f_keys)
    logging.info("[Auth_Pts] Master keys: %d | FG keys: %d | Overlap: %d", len(m_keys), len(f_keys), overlap)
    missed = sorted(f_keys - m_keys)
    if missed:
        def split4(k): 
            parts=k.split("||"); 
            return parts+[ ""]*(4-len(parts))
        a,b,c,d = [],[],[],[]
        for k in missed:
            p=split4(k); a.append(p[0]); b.append(p[1]); c.append(p[2]); d.append(p[3])
        diag["Auth_Pts_missed_keys"] = pd.DataFrame({
            "_KEY": missed, "Function": a, "Key 1": b, "Key 2": c, "Mode": d
        }).head(200)

    overlay = f[["_KEY", inc_col, lvl_col]].copy()
    overlay["__inc_upd"] = trueish(overlay[inc_col]).map({True:"YES", False:""})
    overlay["__upd_lvl"] = overlay[lvl_col].fillna("").astype(str)
    agg = overlay.groupby("_KEY", as_index=False).agg(
        __inc_upd=("__inc_upd", lambda s: "YES" if (s=="YES").any() else ""),
        __upd_lvl=("__upd_lvl", lambda s: next((x for x in s if isinstance(x,str) and x.strip()), "")),
    )
    out = m.merge(agg, on="_KEY", how="left")

    inc_master_col = get_master_include_col(m)
    jm_inc = m[inc_master_col] if inc_master_col else ""
    jm_lvl_num = m["JM_Lvl_num"] if "JM_Lvl_num" in m.columns else ""

    out = ensure_columns(out, AUTH_PTS_OUTPUT_COLS)
    out["Include In Updates"] = out["__inc_upd"].fillna("")
    out["JM_Include_In_updates"] = jm_inc if isinstance(jm_inc, pd.Series) else ""
    out["Security Level"] = out["__upd_lvl"].fillna("")
    out["JM_Lvl_num"] = jm_lvl_num if isinstance(jm_lvl_num, pd.Series) else ""
    return out.reindex(columns=AUTH_PTS_OUTPUT_COLS)

# ---------- Main ----------
def main():
    ap = argparse.ArgumentParser(description="Create NUP workbook from Master + strict Consolidated overlays.")
    ap.add_argument("--fgcode", required=True)
    ap.add_argument("--consolidated", required=True)
    ap.add_argument("--master", required=True)
    ap.add_argument("--suffix", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--areas", nargs="*", help="Subset to build: Security Functions Auth_Pts (default: all)")
    args = ap.parse_args()

    ensure_dir(args.outdir)
    logfile = setup_logging(args.outdir)

    all_areas = ["Security", "Functions", "Auth_Pts"]
    areas = all_areas if not args.areas else [a for a in all_areas if a.lower() in [x.lower() for x in args.areas]]
    if not areas:
        logging.error("No valid areas provided. Choose from: %s", ", ".join(all_areas))
        raise SystemExit(2)
    logging.info("Building areas: %s", ", ".join(areas))

    logging.info("Loading Consolidated: %s", args.consolidated)
    x_fg = pd.ExcelFile(args.consolidated)
    logging.info("Loading Master: %s", args.master)
    x_ms = pd.ExcelFile(args.master)

    outputs: Dict[str, pd.DataFrame] = {}
    diagnostics: Dict[str, pd.DataFrame] = {}

    if "Security" in areas:
        ms = pd.read_excel(x_ms, "Security", dtype=str)
        fg = pd.read_excel(x_fg, "Comp_Security", dtype=str)
        logging.info("=== Building: Security ===")
        outputs["Security"] = build_security(ms, fg, args.suffix)

    if "Functions" in areas:
        ms = pd.read_excel(x_ms, "Functions", dtype=str)
        fg = pd.read_excel(x_fg, "Comp_Functions", dtype=str)
        logging.info("=== Building: Functions ===")
        outputs["Functions"] = build_functions(ms, fg, args.suffix, diagnostics)

    if "Auth_Pts" in areas:
        ms = pd.read_excel(x_ms, "Auth_Pts", dtype=str)
        fg = pd.read_excel(x_fg, "Comp_Auth_Pts", dtype=str)
        logging.info("=== Building: Auth_Pts ===")
        outputs["Auth_Pts"] = build_auth_pts(ms, fg, args.suffix, diagnostics)

    mmddyy, hhmm = fmt_out(now_ny())
    out_path = os.path.join(args.outdir, f"{args.fgcode}_NUP_{mmddyy}_{hhmm}.xlsx")
    logging.info("Writing NUP workbook: %s", out_path)

    with pd.ExcelWriter(out_path, engine="openpyxl") as xlw:
        for area in areas:
            if area in outputs:
                outputs[area].to_excel(xlw, sheet_name=area, index=False)

        # Log
        log_rows = [
            ("Script", "create_fg_v2.5.py"),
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

        # Diagnostics sheet (if any)
        if diagnostics:
            # Write each diagnostics frame one below another with a label row
            start_row = 0
            for name, df in diagnostics.items():
                pd.DataFrame({"Diagnostics": [name]}).to_excel(xlw, sheet_name="Diagnostics", index=False, startrow=start_row)
                start_row += 1
                df.to_excel(xlw, sheet_name="Diagnostics", index=False, startrow=start_row)
                start_row += len(df) + 2

    logging.info("Done. NUP written: %s", out_path)
    print(out_path)

if __name__ == "__main__":
    main()
