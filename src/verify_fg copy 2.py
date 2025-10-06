#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
verify_fg.py
Config-driven verifier for NUP vs Consolidated (FG) files.

- Reads JSON5 config (paths, sheets, keys, columns, suffix)
- Compares only the configured update columns
- Keys are normalized (trim + uppercase) on both sides
- FG side maps base update columns to suffixed columns (e.g., "Include In Updates_<suffix>")
- Tolerant column resolution (case/space/underscore-insensitive)
- FG key fallback: if a key column isn't found, will try "<name>_Mstr"
- Writes a workbook with one sheet per area (Functions, Auth_pts, Security) + Log
- Sheet names are sanitized (no ":" etc.) to satisfy Excel constraints
"""

import os
import sys
import re
import hashlib
import argparse
from datetime import datetime

import pandas as pd

# Prefer json5 if available, else strict JSON (no comments allowed)
try:
    import json5 as json
except Exception:
    import json  # fallback if file is strict JSON

# ========= Helpers =========

INVALID_CHARS = set(r'[]:*?/\\"')

def sanitize_sheet_name(name: str, used: set[str] | None = None) -> str:
    safe = ''.join('_' if ch in INVALID_CHARS else ch for ch in (name or '').strip())
    safe = safe[:31] or "Sheet"
    if used is not None:
        base, i = safe, 1
        while safe in used:
            suffix = f"_{i}"
            safe = (base[:31 - len(suffix)] + suffix) if len(base) + len(suffix) > 31 else base + suffix
            i += 1
        used.add(safe)
    return safe

def banner(script_path: str):
    try:
        with open(script_path, "rb") as f:
            data = f.read()
        sha = hashlib.sha256(data).hexdigest()
        lc = data.count(b"\n") + 1
    except Exception:
        sha, lc = "n/a", "n/a"
    print("=" * 72)
    print("verify_fg.py | Config-driven NUP verifier")
    print(f"Script: {script_path}")
    print(f"Lines : {lc}   SHA256: {sha}")
    print("=" * 72)

def norm_name(s: str) -> str:
    # normalize column names for matching (case/space/underscore-insensitive)
    return re.sub(r"\s+", " ", (s or "").strip().lower().replace("_", " "))

def resolve_one(df: pd.DataFrame, desired: str, *, try_mstr_fallback: bool = False) -> str | None:
    """
    Resolve a single desired column against df.columns.
    If try_mstr_fallback=True and exact not found, try "<desired>_Mstr".
    """
    cols = {norm_name(c): c for c in df.columns}
    key = norm_name(desired)
    if key in cols:
        return cols[key]
    if try_mstr_fallback:
        key2 = norm_name(desired + "_Mstr")
        if key2 in cols:
            return cols[key2]
    return None

def resolve_many(df: pd.DataFrame, desired_list: list[str], *, try_mstr_fallback: bool = False) -> list[str]:
    actual = []
    for d in desired_list:
        col = resolve_one(df, d, try_mstr_fallback=try_mstr_fallback) or d  # leave original if not found
        actual.append(col)
    return actual

def build_key_series(df: pd.DataFrame, cols: list[str]) -> pd.Series:
    tmp = df.copy()
    for c in cols:
        if c not in tmp.columns:
            tmp[c] = ""
        tmp[c] = tmp[c].astype(str).str.strip().str.upper()
    return tmp[cols].agg("||".join, axis=1)

def must_read_xl(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
        print(f"✅ Loaded {os.path.basename(path)} :: '{sheet}' rows={len(df)} cols={len(df.columns)}")
        return df
    except ValueError as e:
        raise SystemExit(f"❌ Missing sheet '{sheet}' in {path}: {e}")

def try_mkdir(path: str):
    os.makedirs(path, exist_ok=True)

def ts_now():
    return datetime.now().strftime("%m%d%Y_%H%M")

# ========= Verify Core =========

def verify_area(area_name: str,
                nup_df: pd.DataFrame,
                fg_df: pd.DataFrame,
                nup_sheet: str,
                fg_sheet: str,
                id_columns: list[str],
                update_columns: list[str],
                fg_suffix: str) -> tuple[str, pd.DataFrame, dict]:
    """
    Compare NUP vs FG for a single area.

    Returns:
      (sheet_name_for_output, dataframe_with_diffs, metrics_dict)
    """
    print(f"  - Sheet: NUP='{nup_sheet}' vs FG='{fg_sheet}' / cols={update_columns} / id={id_columns} / join=left")

    # Resolve key columns (NUP: exact names in id_columns; FG: allow _Mstr fallback)
    nup_key_cols = resolve_many(nup_df, id_columns, try_mstr_fallback=False)
    fg_key_cols  = resolve_many(fg_df,  id_columns, try_mstr_fallback=True)

    # Build normalized keys
    nup_df = nup_df.copy()
    fg_df  = fg_df.copy()
    nup_df["_KEY"] = build_key_series(nup_df, nup_key_cols)
    fg_df["_KEY"]  = build_key_series(fg_df,  fg_key_cols)

    # Prepare FG update columns by mapping base -> suffixed
    fg_cols_map = {}    # base -> actual column in FG
    for base in update_columns:
        suffixed = f"{base}_{fg_suffix}"
        actual = resolve_one(fg_df, suffixed, try_mstr_fallback=False)
        if not actual:
            # Create empty column if missing
            fg_df[suffixed] = ""
            actual = suffixed
            print(f"    ⚠️ FG column not found; using blank: {suffixed}")
        fg_cols_map[base] = actual

    # Prepare NUP update columns (base columns should exist)
    nup_cols_map = {}
    for base in update_columns:
        actual = resolve_one(nup_df, base, try_mstr_fallback=False)
        if not actual:
            # Create empty column if missing
            nup_df[base] = ""
            actual = base
            print(f"    ⚠️ NUP column not found; using blank: {base}")
        nup_cols_map[base] = actual

    # Merge FG update columns into NUP on _KEY (left join)
    keep_cols = ["_KEY"] + [fg_cols_map[b] for b in update_columns]
    fg_overlay = fg_df[keep_cols].drop_duplicates("_KEY")
    merged = nup_df.merge(fg_overlay, on="_KEY", how="left", suffixes=("", "_FG"))

    # Build output: id columns + NUP/FG values + DIFF flags
    out_cols = list(dict.fromkeys(id_columns))  # preserve order, unique
    out = merged.copy()

    # Make comparison columns and diff flags
    for base in update_columns:
        nup_col = nup_cols_map[base]
        fg_col  = fg_cols_map[base]
        col_nup = f"NUP_{base}"
        col_fg  = f"FG_{base}"
        diffcol = f"DIFF_{base}"

        # normalize for comparison: treat NaN as "", trim only (case-sensitive by default)
        left_vals  = out[nup_col].fillna("").astype(str).str.strip()
        right_vals = out[fg_col].fillna("").astype(str).str.strip()

        out[col_nup] = left_vals
        out[col_fg]  = right_vals
        out[diffcol] = (left_vals != right_vals)

        # keep the display columns in output
        out_cols += [col_nup, col_fg, diffcol]

    # Front-load the id columns (resolved actual cols in NUP)
    resolved_ids = [resolve_one(out, c, try_mstr_fallback=False) or c for c in id_columns]
    # Ensure presence
    for c in resolved_ids:
        if c not in out.columns:
            out[c] = ""
    # Final column order: ID columns (actual), then the comparison columns
    final_cols = resolved_ids + [c for c in out_cols if c not in id_columns]

    # Metrics
    left_only = 0
    right_only = 0
    # Compute coverage by doing an outer join of keys (for info only)
    key_df = pd.DataFrame({"_KEY": out["_KEY"].drop_duplicates()})
    fg_only = fg_df[["_KEY"]].drop_duplicates()
    merged_keys = key_df.merge(fg_only, on="_KEY", how="outer", indicator=True)
    left_only = int((merged_keys["_merge"] == "left_only").sum())
    right_only = int((merged_keys["_merge"] == "right_only").sum())

    metrics = {
        "area": area_name,
        "rows_compared": int(len(out)),
        "left_only": left_only,
        "right_only": right_only,
        "diff_counts": {base: int(out[f"DIFF_{base}"].sum()) for base in update_columns},
    }

    # Clean columns
    out = out.reindex(columns=final_cols)

    # Output sheet name (safe)
    sheet_name = sanitize_sheet_name(area_name, used=None)
    return sheet_name, out, metrics

# ========= Main =========

def main():
    ap = argparse.ArgumentParser(description="Verify NUP vs Consolidated using config")
    ap.add_argument("--config", required=True, help="Path to verify_one_fg.json5")
    args = ap.parse_args()

    banner(os.path.abspath(__file__))

    # Load config
    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    # Paths
    verify_root = cfg["paths"]["verifyRoot"]
    cons_root   = cfg["paths"].get("consRoot", "")

    # Sheets config
    sheets_cfg  = cfg["sheets"]  # dict of areas

    # FG targets
    targets = cfg["run"]["targets"]
    fgs_cfg = cfg["fgs"]

    # Build a lookup for FG entries by name/code
    fg_by_name = {fg["name"]: fg for fg in fgs_cfg}
    fg_by_code = {fg["code"]: fg for fg in fgs_cfg}

    for target in targets:
        fg_entry = fg_by_name.get(target) or fg_by_code.get(target)
        if not fg_entry:
            print(f"❌ FG target '{target}' not found in config 'fgs'. Skipping.")
            continue

        fg_name = fg_entry["name"]
        fg_code = fg_entry["code"]

        nup_file = fg_entry["nupFile"]
        fg_file  = fg_entry["fgFile"]
        suffix   = fg_entry["fg_update_suffix"]

        # Output folder for this FG
        out_dir = os.path.join(verify_root, fg_name)
        try_mkdir(out_dir)

        print(f"\n=== VERIFY FG: {fg_name} ({fg_code}) ===")
        print(f"NUP file : {nup_file}")
        print(f"Cons file: {fg_file}")
        print(f"Suffix   : {suffix}")

        # Open workbooks and list sheets
        try:
            nup_book = pd.ExcelFile(nup_file)
            fg_book  = pd.ExcelFile(fg_file)
        except Exception as e:
            raise SystemExit(f"❌ Failed to open Excel files: {e}")

        print(f"  NUP sheets : {nup_book.sheet_names}")
        print(f"  FG  sheets : {fg_book.sheet_names}")

        # Name output using FG code + suffix + NUP timestamp (if present) + run time
        nup_ts = ""
        m = re.search(r"(\d{6})_(\d{4})", os.path.basename(nup_file))
        if m:
            nup_ts = f"{m.group(1)}_{m.group(2)}"
        run_ts = ts_now()
        out_name = f"{fg_code}_{suffix}_NUP_{nup_ts or 'NA'}_run_{run_ts}.xlsx"
        verify_out = os.path.join(out_dir, out_name)
        print(f"Output   : {verify_out}")

        out_sheets: list[tuple[str, pd.DataFrame]] = []
        log_rows = []

        # Iterate configured sheets/areas
        for area_name, scfg in sheets_cfg.items():
            nup_sheet = scfg["nup_sheet_name"]
            fg_sheet  = scfg["fg_sheet_name"]
            id_cols   = scfg["id_columns"]
            upd_cols  = scfg["update_columns"]

            # Load the sheets (skip gracefully if missing)
            try:
                nup_df = pd.read_excel(nup_book, sheet_name=nup_sheet, dtype=str)
            except ValueError as e:
                print(f"  ⚠️ NUP sheet missing '{nup_sheet}': {e}")
                continue

            try:
                fg_df = pd.read_excel(fg_book, sheet_name=fg_sheet, dtype=str)
            except ValueError as e:
                print(f"  ⚠️ FG sheet missing '{fg_sheet}': {e}")
                continue

            sheet_name, df_out, metrics = verify_area(
                area_name=area_name,
                nup_df=nup_df,
                fg_df=fg_df,
                nup_sheet=nup_sheet,
                fg_sheet=fg_sheet,
                id_columns=id_cols,
                update_columns=upd_cols,
                fg_suffix=suffix,
            )

            out_sheets.append((sheet_name, df_out))
            diff_str = ", ".join([f"{k}={v}" for k, v in metrics["diff_counts"].items()])
            log_rows.append({
                "Area": metrics["area"],
                "Rows Compared": metrics["rows_compared"],
                "Left Only (NUP)": metrics["left_only"],
                "Right Only (FG)": metrics["right_only"],
                "Diffs": diff_str
            })
            print(f"    [OK] Compared rows: {metrics['rows_compared']} "
                  f"(left_only={metrics['left_only']}, right_only={metrics['right_only']})")

        # Append Log sheet
        if log_rows:
            log_df = pd.DataFrame(log_rows)
        else:
            log_df = pd.DataFrame([{"Info": "No sheets compared."}])
        out_sheets.append(("Log", log_df))

        # Write workbook with sanitized sheet names
        used = set()
        with pd.ExcelWriter(verify_out, engine="openpyxl") as w:
            for sname, df in out_sheets:
                safe = sanitize_sheet_name(sname, used)
                df.to_excel(w, index=False, sheet_name=safe)

        print(f"✅ Wrote verify workbook: {verify_out}")

if __name__ == "__main__":
    main()
