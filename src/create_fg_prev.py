#!/usr/bin/env python3
# /workspaces/create_fg_mstr/src/create_fg.py
#
# Generates NUP workbooks by updating MASTER sheets in place using Consolidated FG inputs.
# Keys/behavior aligned with role_comp_all.py for stable results.

import argparse
import pathlib
import sys
import re
import unicodedata
from datetime import datetime
from zoneinfo import ZoneInfo

import json5
import pandas as pd

# -------------------------- Time & FS helpers --------------------------

def now_eastern():
    tz = ZoneInfo("America/New_York")
    dt = datetime.now(tz)
    return dt, dt.strftime("%m%d%Y"), dt.strftime("%H%M")

def ensure_dir(p: pathlib.Path):
    p.mkdir(parents=True, exist_ok=True)

def format_outname(pattern: str, code: str, dt_eastern: datetime) -> str:
    mmddyyyy = dt_eastern.strftime("%m%d%Y")
    hhmm = dt_eastern.strftime("%H%M")
    return pattern.format(code=code, mmddyyyy=mmddyyyy, hhmm=hhmm)

def list_sheets(xls_path: str) -> list:
    with pd.ExcelFile(xls_path) as xf:
        return xf.sheet_names

# -------------------------- Sheet name resolution --------------------------

def normalize_sheet(s: str) -> str:
    if s is None:
        return ""
    s = unicodedata.normalize("NFKC", s)
    s = s.strip().strip("\u00A0").strip()
    s = re.sub(r"[\s\u00A0]+", " ", s)
    s = s.replace("_", " ")
    return s.lower()

def resolve_sheet_name(xls_path: str, desired: str) -> str | None:
    try:
        names = list_sheets(xls_path)
    except Exception:
        return None
    desired_norm = normalize_sheet(desired)
    for n in names:
        if n == desired:
            return n
    for n in names:
        if n.lower() == desired.lower():
            return n
    for n in names:
        if normalize_sheet(n) == desired_norm:
            return n
    for n in names:
        if normalize_sheet(n).startswith(desired_norm):
            return n
    return None

def read_sheet(xls_path: str, sheet_req: str) -> pd.DataFrame:
    actual = resolve_sheet_name(xls_path, sheet_req)
    if actual is None:
        try:
            found = list_sheets(xls_path)
        except Exception as e:
            raise FileNotFoundError(f"Could not open workbook '{xls_path}': {e}")
        raise ValueError(f"Sheet '{sheet_req}' not found in '{xls_path}'. Available: {found}")
    return pd.read_excel(xls_path, sheet_name=actual, dtype=object)

# -------------------------- Normalization & keys --------------------------

def coerce_series_to_string(s: pd.Series) -> pd.Series:
    return s.astype("string")

def normalize_key_cols(df: pd.DataFrame, key_cols: list, cfg_norm: dict | None) -> pd.DataFrame:
    if not key_cols:
        return df
    df = df.copy()
    trim = bool(cfg_norm.get("trim_whitespace", False)) if cfg_norm else False
    upper = bool(cfg_norm.get("upper_keys", False)) if cfg_norm else False
    dtype = cfg_norm.get("coerce_key_dtype") if cfg_norm else None
    for k in key_cols:
        if k in df.columns:
            col = df[k]
            if dtype == "string":
                col = coerce_series_to_string(col)
            if trim:
                col = col.astype("string").str.strip()
            if upper:
                col = col.astype("string").str.upper()
            df[k] = col
        else:
            # ensure key exists (all NA) so merges don't fail
            df[k] = pd.Series([pd.NA] * len(df), dtype="string")
    return df

def pick_identifier_cols(master_df: pd.DataFrame,
                         fg_df: pd.DataFrame,
                         update_cols: list,
                         snapshot_col: str) -> list:
    # Fallback heuristic if id_columns not provided
    mcols = set(master_df.columns)
    fcols = set(fg_df.columns)
    common = [c for c in (mcols & fcols) if c not in update_cols and c != snapshot_col]
    ids = []
    for c in common:
        if not (master_df[c].isna().all() or fg_df[c].isna().all()):
            ids.append(c)
    if not ids:
        ids = [c for c in common]
    return ids

# -------------------------- FG helpers --------------------------

def adopt_fg_suffix_columns(fg_df: pd.DataFrame, update_cols: list, suffix: str) -> pd.DataFrame:
    """Map FG columns with a suffix back to base names if base is missing."""
    if not suffix:
        return fg_df
    df = fg_df.copy()
    for col in update_cols:
        if col not in df.columns:
            alt = f"{col}_{suffix}"
            if alt in df.columns:
                df[col] = df[alt]
    return df

def dedupe_fg_by_keys(fg_df: pd.DataFrame, id_cols: list, update_cols: list, strategy: str | None) -> pd.DataFrame:
    """Optional dedupe: keep last non-blank for each update col per key."""
    if not strategy or strategy != "last_nonblank":
        return fg_df
    df = fg_df.copy().reset_index(drop=True)

    def last_nonblank(series):
        for v in reversed(series.tolist()):
            if pd.notna(v) and str(v).strip() != "":
                return v
        return pd.NA

    # Ensure id columns exist
    for k in id_cols:
        if k not in df.columns:
            df[k] = pd.NA

    agg_map = {col: last_nonblank for col in update_cols}
    grouped = df.groupby(id_cols, dropna=False, as_index=False).agg(agg_map)
    return grouped

# -------------------------- Update core --------------------------

def apply_updates(master_df: pd.DataFrame,
                  fg_df: pd.DataFrame,
                  sheet_cfg: dict,
                  behavior: dict,
                  normalize_cfg: dict,
                  verbose_label: str) -> pd.DataFrame:
    """
    Steps:
      1) Snapshot col: 'Include In Updates JM' = Master's 'Include In Updates' (pre-update)
      2) Normalize ids on both sides
      3) (Optional) Dedupe FG by keys
      4) Left-merge FG onto Master by keys
      5) Update only specified columns; obey overwrite_blank
    """
    update_cols = sheet_cfg.get("update_columns", [])
    snap = sheet_cfg.get("preserve_snapshot_column", {})
    source_col = snap.get("source")
    dest_col = snap.get("dest", "Include In Updates JM")

    id_cols_cfg = sheet_cfg.get("id_columns", None)

    # 1) Snapshot before update
    if source_col and source_col in master_df.columns:
        master_df[dest_col] = master_df[source_col]
    else:
        master_df[dest_col] = None

    # 2) Keys
    if id_cols_cfg:
        id_cols = list(id_cols_cfg)
    else:
        id_cols = pick_identifier_cols(master_df, fg_df, update_cols, dest_col)
        print(f"    [INFO] {verbose_label}: inferred id_columns={id_cols}")

    mdf = normalize_key_cols(master_df, id_cols, normalize_cfg)
    fdf = normalize_key_cols(fg_df, id_cols, normalize_cfg)

    # 3) Dedupe FG if requested (per-sheet) or auto for Functions/Auth_Pts
    dedupe_cfg = sheet_cfg.get("dedupe_fg", {}) or {}
    dstrategy = dedupe_cfg.get("strategy") if isinstance(dedupe_cfg, dict) else None
    # AUTO: if not set and sheet is Functions or Auth_Pts, default to last_nonblank
    sheet_name = sheet_cfg.get("sheet_name", "")
    if not dstrategy and sheet_name in ("Functions", "Auth_Pts"):
        dstrategy = "last_nonblank"
        print(f"    [INFO] {verbose_label}: auto-enabling dedupe_fg.strategy='last_nonblank'")

    fdf = dedupe_fg_by_keys(fdf, id_cols, update_cols, dstrategy)

    # 4) Merge prep
    for c in id_cols + update_cols:
        if c not in fdf.columns:
            fdf[c] = pd.NA
        if c not in mdf.columns:
            mdf[c] = pd.NA

    fdf = fdf[list(dict.fromkeys(id_cols + update_cols))]
    merged = mdf.merge(fdf, how="left", on=id_cols, suffixes=("", "__fg"))

    # 5) Update logic
    overwrite_blank = bool(behavior.get("overwrite_blank", False))
    for col in update_cols:
        fg_col = f"{col}__fg"
        if fg_col not in merged.columns:
            continue
        if overwrite_blank:
            merged[col] = merged[fg_col]
        else:
            fg_series = merged[fg_col]
            cond = fg_series.notna() & (fg_series.astype("string").str.strip() != "")
            merged[col] = merged[col].where(~cond, fg_series)

    drop_cols = [f"{c}__fg" for c in update_cols if f"{c}__fg" in merged.columns]
    merged = merged.drop(columns=drop_cols, errors="ignore")

    return merged

# -------------------------- Main processing --------------------------

def process_fg(cfg: dict, fg_entry: dict):
    dt, *_ = now_eastern()

    master_file = cfg["paths"]["masterFile"]
    fg_file = fg_entry["fgFile"]
    out_dir = fg_entry["outputDir"]
    out_pat = fg_entry.get("output_name_pattern", "{code}_NUP_{mmddyyyy}_{hhmm}.xlsx")
    code = fg_entry["code"]
    name = fg_entry["name"]

    suffix = fg_entry.get("fg_update_suffix", cfg.get("fg_update_suffix", ""))

    behavior = cfg.get("behavior", {}) or {}
    normalize_cfg = cfg.get("normalize", {}) or {}
    safety_cfg = cfg.get("safety", {}) or {}

    print(f"\n=== FG: {name} ({code}) ===")
    print(f"Master : {master_file}")
    print(f"FG file: {fg_file}")
    print(f"Output : {out_dir}")

    # Diagnostics
    try:
        print(f"  MASTER sheets: {list_sheets(master_file)}")
    except Exception as e:
        print(f"  [ERROR] Could not open MASTER: {e}")
        return
    try:
        print(f"  FG sheets    : {list_sheets(fg_file)}")
    except Exception as e:
        print(f"  [ERROR] Could not open FG file: {e}")
        return

    result_sheets = {}
    for key, scfg in cfg["sheets"].items():
        m_req = scfg.get("sheet_name", key)
        f_req = scfg.get("fg_sheet_name", m_req)

        print(f"  - Requested MASTER sheet: {m_req}")
        print(f"    Requested   FG sheet : {f_req}")

        # Resolve & read
        try:
            mdf = read_sheet(master_file, m_req)
        except Exception as e:
            print(f"    [WARN] MASTER sheet '{m_req}' read failed: {e}")
            continue

        try:
            fdf = read_sheet(fg_file, f_req)
        except Exception as e:
            print(f"    [WARN] FG sheet '{f_req}' read failed: {e}")
            continue

        # Map suffix update columns
        fdf = adopt_fg_suffix_columns(fdf, scfg.get("update_columns", []), suffix)

        # Duplicate diagnostics on FG keys
        id_cols_cfg = scfg.get("id_columns") or []
        if id_cols_cfg:
            _fdf_norm = normalize_key_cols(fdf, id_cols_cfg, normalize_cfg)
            dup_counts_fg = (_fdf_norm
                             .assign(_one=1)
                             .groupby(id_cols_cfg, dropna=False, as_index=False)['_one']
                             .sum())
            multi_fg = dup_counts_fg[dup_counts_fg['_one'] > 1]
            if len(multi_fg):
                print(f"    [WARN] {name}:{m_req}: FG has {len(multi_fg)} duplicate key groups.")

            # Master duplicate diagnostics too
            _mdf_norm = normalize_key_cols(mdf, id_cols_cfg, normalize_cfg)
            dup_counts_master = (_mdf_norm
                                 .assign(_one=1)
                                 .groupby(id_cols_cfg, dropna=False, as_index=False)['_one']
                                 .sum())
            multi_master = dup_counts_master[dup_counts_master['_one'] > 1]
            if len(multi_master):
                print(f"    [WARN] {name}:{m_req}: MASTER has {len(multi_master)} duplicate key groups.")

        # Apply updates
        pre_rows = len(mdf)
        updated = apply_updates(mdf, fdf, scfg, behavior, normalize_cfg, f"{name}:{m_req}")
        post_rows = len(updated)
        result_sheets[m_req] = updated
        print(f"    [OK] Updated: {m_req} (rows: {post_rows}; master rows: {pre_rows})")

        # Optional strict guard
        if safety_cfg.get("assert_master_rowcount", False):
            if post_rows != pre_rows:
                print(f"    [ERROR] {name}:{m_req}: Post-merge rowcount {post_rows} != Master {pre_rows}. Aborting per safety.assert_master_rowcount.")
                raise RuntimeError(f"Rowcount mismatch on {m_req}: {post_rows} vs {pre_rows}")

    # Write output (split large sheets if needed)
    if result_sheets:
        ensure_dir(pathlib.Path(out_dir))
        out_path = pathlib.Path(out_dir) / format_outname(out_pat, code, dt)

        MAX_ROWS_TOTAL = 1_048_576   # Excel limit INCLUDING header
        CHUNK = MAX_ROWS_TOTAL - 1   # data rows per sheet, leaving 1 row for header

        with pd.ExcelWriter(str(out_path), engine="openpyxl") as w:
            for sname, df in result_sheets.items():
                n_rows = len(df)
                if n_rows <= CHUNK:
                    df.to_excel(w, index=False, sheet_name=sname)  # header fits
                else:
                    print(f"    [WARN] {sname}: {n_rows} rows > {CHUNK}. Splitting across multiple sheets.")
                    start = 0
                    part = 1
                    while start < n_rows:
                        end = min(start + CHUNK, n_rows)
                        chunk = df.iloc[start:end]
                        chunk_name = f"{sname}_part{part}"
                        chunk.to_excel(w, index=False, sheet_name=chunk_name)
                        print(f"      [OK] Wrote {chunk_name} rows {start}-{end-1}")
                        start = end
                        part += 1

        print(f"[DONE] Wrote: {out_path}")
    else:
        print("[SKIP] No sheets processed, nothing written.")

# -------------------------- CLI --------------------------

def main():
    ap = argparse.ArgumentParser(description="Create FG master updates (NUP) from Master + Consolidated FG inputs.")
    ap.add_argument("--config", required=True, help="Path to config_one_fg.json5")
    args = ap.parse_args()

    cfg = json5.load(open(args.config, "r", encoding="utf-8"))
    targets = cfg.get("run", {}).get("targets", [])
    if not targets:
        print("[ERR] No run.targets specified.")
        sys.exit(2)

    all_fgs = [fg for fg in cfg.get("fgs", []) if not fg.get("disabled", False)]
    if len(targets) == 1 and targets[0] == "ALL":
        run_list = all_fgs
    else:
        names = set(targets)
        run_list = [fg for fg in all_fgs if fg.get("name") in names]

    if not run_list:
        print("[WARN] No FGs selected to run.")
        sys.exit(0)

    for fg in run_list:
        try:
            process_fg(cfg, fg)
        except Exception as e:
            print(f"[ERROR] FG {fg.get('name')} failed: {e}")
            raise

if __name__ == "__main__":
    main()
