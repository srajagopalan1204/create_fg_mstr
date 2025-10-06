#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
create_fg.py (stable)
- Builds NUP workbook for Security / Functions / Auth_Pts from Consolidated FG + Master.
- Safe against cartesian explosions and "all blank" outcomes.
- Defaults:
    * Security key = ["Table Name","Column Name"]
    * Keeps orphans (so you SEE rows even if Master lacks the key)
    * Accepts YES/TRUE/1/1.0/X (case/space-insensitive) in Include In Updates_<suffix>
    * --overwrite-blank keeps rows even if Update Value is blank
- Output name: <FGCODE>_NUP_<MMDDYY>_<HHMM>.xlsx (America/New_York)
"""

import argparse
import logging
import os
import re
import json
from typing import List, Dict, Optional, Tuple

import numpy as np
import pandas as pd
from zoneinfo import ZoneInfo


NY_TZ = ZoneInfo("America/New_York")

# ---------- tiny utils ----------

def now_ny():
    import datetime as dt
    return dt.datetime.now(NY_TZ)

def fmt_out(ts) -> Tuple[str, str]:
    return ts.strftime("%m%d%y"), ts.strftime("%H%M")

def ensure_dir(p: str):
    os.makedirs(p, exist_ok=True)

def strip_json_comments(text: str) -> str:
    text = re.sub(r"//.*?$", "", text, flags=re.MULTILINE)
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.DOTALL)
    return text

def load_config(path: Optional[str]) -> dict:
    if not path:
        return {}
    with open(path, "r", encoding="utf-8") as f:
        raw = f.read()
    return json.loads(strip_json_comments(raw))

def setup_logging(outdir: str) -> str:
    ensure_dir(outdir)
    ts = now_ny().strftime("%Y%m%d_%H%M%S")
    logfile = os.path.join(outdir, f"create_fg_{ts}.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(logfile, encoding="utf-8"), logging.StreamHandler()]
    )
    logging.info("Log file: %s", logfile)
    return logfile

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

def _clean_key(x):
    if pd.isna(x):
        return None
    s = str(x).strip().upper()
    return s if s else None

def normalize_keys(df: pd.DataFrame, key_cols: List[str]) -> pd.DataFrame:
    df = df.copy()
    for c in key_cols:
        if c in df.columns:
            df[c] = df[c].map(_clean_key)
    return df.dropna(subset=key_cols)

def is_trueish(series: pd.Series) -> pd.Series:
    """
    Treats the following as TRUE (case/space-insensitive):
      True, T, YES, Y, X, 1, 1.0
    Works for string/number/bool.
    """
    if series.dtype == bool:
        return series
    sv = series.astype(str).str.strip().str.upper()
    num = pd.to_numeric(sv, errors="ignore")
    num_is_one = pd.Series(False, index=series.index)
    if isinstance(num, pd.Series):
        # catches "1" and "1.0"
        num_is_one = (pd.to_numeric(num, errors="coerce").fillna(-9999) == 1.0)
    str_is_true = sv.isin({"TRUE", "T", "YES", "Y", "X", "1", "1.0"})
    return num_is_one | str_is_true


# ---------- defaults ----------

DEFAULT_ID_COLUMNS = {
    "Security":  ["Table Name", "Column Name"],  # per your correction
    "Functions": ["Company", "Function Code", "Program", "Field"],
    "Auth_Pts":  ["Company", "Authorization Point", "Table", "Field", "Action"],
}

# We’ll pick the first existing column from this list (suffix placeholder will be substituted)
DEFAULT_PREFERRED_UPD_COLS = [
    "Update Value_<SUFFIX>",
    "Update Value",
    "Target_Security_Level",
    "Update_To",
]


# ---------- core NUP builder ----------

def select_update_value_column(df: pd.DataFrame, suffix: str, preferred: List[str]) -> pd.Series:
    candidates = [c.replace("<SUFFIX>", suffix) for c in preferred]
    for col in candidates:
        if col in df.columns:
            return df[col]
    return pd.Series([""] * len(df), index=df.index)

def build_nup(
    fg_df: pd.DataFrame,
    master_df: pd.DataFrame,
    key_cols: List[str],
    suffix: str,
    preferred_update_cols: List[str],
    overwrite_blank: bool,
    drop_orphans: bool,
    area_name: str
) -> pd.DataFrame:

    inc_col = f"Include In Updates_{suffix}"
    if inc_col not in fg_df.columns:
        logging.warning("[%s] Missing column: %s (no rows will be selected)", area_name, inc_col)
        return pd.DataFrame(columns=key_cols + ["Include In Updates", "Update Value"])

    # Log top counts for visibility
    vc = fg_df[inc_col].astype(str).str.strip().str.upper().value_counts(dropna=False)
    logging.info("[%s] %s value_counts: %s", area_name, inc_col, dict(vc.to_dict()))

    # Filter rows flagged for update (YES/TRUE/1/1.0/X)
    need = fg_df.loc[is_trueish(fg_df[inc_col])].copy()
    logging.info("[%s] After true-ish filter: %d rows", area_name, len(need))

    if need.empty:
        return pd.DataFrame(columns=key_cols + ["Include In Updates", "Update Value"])

    # Normalize keys & de-dup on keys (prevents cartesian)
    need = normalize_keys(need, key_cols)
    master_df = normalize_keys(master_df, key_cols)

    before = len(need)
    need = need.drop_duplicates(subset=key_cols, keep="first")
    logging.info("[%s] De-dup on keys %s: %d -> %d", area_name, key_cols, before, len(need))

    # Prepare NUP columns
    need["Include In Updates"] = True
    upd = select_update_value_column(need, suffix, preferred_update_cols)
    need["Update Value"] = upd.fillna("")

    nup = need[key_cols + ["Include In Updates", "Update Value"]].copy()

    # Key overlap diagnostics
    a = nup[key_cols].drop_duplicates().assign(_A=1)
    b = master_df[key_cols].drop_duplicates().assign(_B=1)
    overlap = a.merge(b, on=key_cols, how="inner")
    logging.info("[%s] Unique NUP keys: %d | Master keys: %d | Overlap: %d",
                 area_name, len(a), len(b), len(overlap))

    # Orphan handling
    chk = nup.merge(master_df[key_cols], on=key_cols, how="left", indicator=True)
    orphan_count = (chk["_merge"] == "left_only").sum()
    logging.info("[%s] Orphans (missing in Master): %d", area_name, orphan_count)

    if drop_orphans and orphan_count:
        orphans = chk.loc[chk["_merge"] == "left_only", key_cols]
        nup = nup.merge(orphans.assign(_drop=1), on=key_cols, how="left")
        nup = nup[nup["_drop"].isna()].drop(columns=["_drop"])
        logging.info("[%s] After dropping orphans: %d rows", area_name, len(nup))
    else:
        if drop_orphans:
            logging.info("[%s] No orphans to drop", area_name)
        else:
            logging.info("[%s] drop_orphans=False -> keeping all NUP rows", area_name)

    # Respect overwrite_blank
    if not overwrite_blank:
        nb = len(nup)
        nup = nup[nup["Update Value"].astype(str).str.strip() != ""].copy()
        logging.info("[%s] overwrite_blank=False: %d -> %d rows", area_name, nb, len(nup))

    # Final uniqueness guard
    nup = nup.drop_duplicates(subset=key_cols, keep="first")
    logging.info("[%s] Final NUP rows: %d", area_name, len(nup))
    return nup


# ---------- main ----------

def main():
    ap = argparse.ArgumentParser(description="Create NUP workbook for FG areas.")
    ap.add_argument("--fgcode", default="Ops", help="FG code (used in output file name).")
    ap.add_argument("--consolidated", required=True, help="Path to Consolidated FG workbook (Comp_* tabs).")
    ap.add_argument("--master", required=True, help="Path to Master workbook (baseline).")
    ap.add_argument("--suffix", required=True, help="Suffix for Include In Updates_<suffix> & Update Value_<suffix>.")
    ap.add_argument("--outdir", required=True, help="Output directory for NUP workbook.")
    ap.add_argument("--config", help="Optional JSON/JSON5 config.")
    ap.add_argument("--overwrite-blank", action="store_true",
                    help="Keep rows even if Update Value is blank (default: drop blanks).")
    ap.add_argument("--drop-orphans", action="store_true",
                    help="Drop rows whose keys are not found in Master (default: keep).")
    args = ap.parse_args()

    ensure_dir(args.outdir)
    logfile = setup_logging(args.outdir)

    cfg = load_config(args.config)
    id_columns: Dict[str, List[str]] = cfg.get("id_columns", DEFAULT_ID_COLUMNS)
    for k, v in DEFAULT_ID_COLUMNS.items():
        id_columns.setdefault(k, v)

    preferred_update_cols = cfg.get("preferred_update_cols", DEFAULT_PREFERRED_UPD_COLS)

    # Load inputs
    logging.info("Loading consolidated: %s", args.consolidated)
    comp_sec = normalize_columns(pd.read_excel(args.consolidated, sheet_name="Comp_Security", dtype=str))
    comp_fun = normalize_columns(pd.read_excel(args.consolidated, sheet_name="Comp_Functions", dtype=str))
    comp_ap  = normalize_columns(pd.read_excel(args.consolidated, sheet_name="Comp_Auth_Pts",  dtype=str))

    logging.info("Loading master: %s", args.master)
    m_sec = normalize_columns(pd.read_excel(args.master, sheet_name="Security",  dtype=str))
    m_fun = normalize_columns(pd.read_excel(args.master, sheet_name="Functions", dtype=str))
    m_ap  = normalize_columns(pd.read_excel(args.master, sheet_name="Auth_Pts",  dtype=str))

    # Build
    logging.info("=== Building NUP: Security ===")
    nup_sec = build_nup(
        comp_sec, m_sec, id_columns["Security"], args.suffix,
        preferred_update_cols, overwrite_blank=args.overwrite_blank,
        drop_orphans=args.drop_orphans, area_name="Security"
    )

    logging.info("=== Building NUP: Functions ===")
    nup_fun = build_nup(
        comp_fun, m_fun, id_columns["Functions"], args.suffix,
        preferred_update_cols, overwrite_blank=args.overwrite_blank,
        drop_orphans=args.drop_orphans, area_name="Functions"
    )

    logging.info("=== Building NUP: Auth_Pts ===")
    nup_ap = build_nup(
        comp_ap, m_ap, id_columns["Auth_Pts"], args.suffix,
        preferred_update_cols, overwrite_blank=args.overwrite_blank,
        drop_orphans=args.drop_orphans, area_name="Auth_Pts"
    )

    # Output path
    mmddyy, hhmm = fmt_out(now_ny())
    out_name = f"{args.fgcode}_NUP_{mmddyy}_{hhmm}.xlsx"
    out_path = os.path.join(args.outdir, out_name)
    logging.info("Writing NUP workbook: %s", out_path)

    with pd.ExcelWriter(out_path, engine="openpyxl") as xlw:
        nup_sec.to_excel(xlw, sheet_name="Security", index=False)
        nup_fun.to_excel(xlw, sheet_name="Functions", index=False)
        nup_ap.to_excel(xlw, sheet_name="Auth_Pts", index=False)

        # Log sheet summary
        log_rows = [
            ("Script", "create_fg.py (stable)"),
            ("Run_Time_NY", now_ny().strftime("%Y-%m-%d %H:%M:%S %Z")),
            ("FGCode", args.fgcode),
            ("Suffix", args.suffix),
            ("Consolidated", args.consolidated),
            ("Master", args.master),
            ("Overwrite_Blank", str(args.overwrite_blank)),
            ("Drop_Orphans", str(args.drop_orphans)),
            ("Security_Key", ", ".join(id_columns["Security"])),
            ("Functions_Key", ", ".join(id_columns["Functions"])),
            ("Auth_Pts_Key", ", ".join(id_columns["Auth_Pts"])),
            ("NUP_Security_Rows", str(len(nup_sec))),
            ("NUP_Functions_Rows", str(len(nup_fun))),
            ("NUP_Auth_Pts_Rows", str(len(nup_ap))),
            ("Log_File", logfile),
        ]
        pd.DataFrame(log_rows, columns=["Field", "Value"]).to_excel(xlw, sheet_name="Log", index=False)

    logging.info("Done. NUP written: %s", out_path)
    print(out_path)


if __name__ == "__main__":
    main()
