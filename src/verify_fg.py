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
- Adds highlighting (yellow where values differ; DIFF columns bold red)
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
        col = resolve_one(df, d, try_mstr_fallback=try_mstr_fallback) or d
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
                nup_df_in: pd.DataFrame,
                fg_df_in: pd.DataFrame,
                nup_sheet: str,
                fg_sheet: str,
                id_columns: list[str],
                update_columns: list[str],
                fg_suffix: str) -> tuple[str, pd.DataFrame, dict, list[str]]:
    """
    Compare NUP vs FG for a single area.

    Returns:
      (sheet_name_for_output, dataframe_with_diffs, metrics_dict, update_bases_list)
    """
    print(f"  - Sheet: NUP='{nup_sheet}' vs FG='{fg_sheet}' / cols={update_columns} / id={id_columns} / join=left")

    # Copy inputs to avoid side-effects
    nup_df = nup_df_in.copy()
    fg_df  = fg_df_in.copy()

    # Resolve key columns (NUP: exact; FG: allow _Mstr fallback)
    nup_key_cols = resolve_many(nup_df, id_columns, try_mstr_fallback=False)
    fg_key_cols  = resolve_many(fg_df,  id_columns, try_mstr_fallback=True)

    # Build normalized keys (these columns exist only temporarily for join/metrics)
    nup_df["_KEY"] = build_key_series(nup_df, nup_key_cols)
    fg_df["_KEY"]  = build_key_series(fg_df,  fg_key_cols)

    # ---- Prepare update columns ----
    # FG: map base -> suffixed actual col (create blank if missing)
    fg_cols_map = {}
    for base in update_columns:
        suffixed = f"{base}_{fg_suffix}"
        actual = resolve_one(fg_df, suffixed, try_mstr_fallback=False)
        if not actual:
            fg_df[suffixed] = ""
            actual = suffixed
            print(f"    ⚠️ FG column not found; using blank: {suffixed}")
        fg_cols_map[base] = actual

    # NUP: base columns should exist (create blank if missing)
    nup_cols_map = {}
    for base in update_columns:
        actual = resolve_one(nup_df, base, try_mstr_fallback=False)
        if not actual:
            nup_df[base] = ""
            actual = base
            print(f"    ⚠️ NUP column not found; using blank: {base}")
        nup_cols_map[base] = actual

    # ---- Join FG overlay into NUP ----
    keep_cols = ["_KEY"] + [fg_cols_map[b] for b in update_columns]
    fg_overlay = fg_df[keep_cols].drop_duplicates("_KEY")
    merged = nup_df.merge(fg_overlay, on="_KEY", how="left", suffixes=("", "_FG"))

    # ---- Build output columns ----
    out_cols = list(dict.fromkeys(id_columns))  # start with IDs (names, not resolved yet)
    out = merged.copy()

    for base in update_columns:
        nup_col = nup_cols_map[base]
        fg_col  = fg_cols_map[base]
        col_nup = f"NUP_{base}"
        col_fg  = f"FG_{base}"
        diffcol = f"DIFF_{base}"

        left_vals  = out[nup_col].fillna("").astype(str).str.strip()
        right_vals = out[fg_col].fillna("").astype(str).str.strip()

        out[col_nup] = left_vals
        out[col_fg]  = right_vals
        out[diffcol] = (left_vals != right_vals)

        out_cols += [col_nup, col_fg, diffcol]

    # Resolve and front-load the actual ID columns from NUP
    resolved_ids = [resolve_one(out, c, try_mstr_fallback=False) or c for c in id_columns]
    for c in resolved_ids:
        if c not in out.columns:
            out[c] = ""
    final_cols = resolved_ids + [c for c in out_cols if c not in id_columns]
    out = out.reindex(columns=final_cols)

    # ---- Metrics (compute from source key series, not from 'out') ----
    nup_keys = nup_df["_KEY"].drop_duplicates().to_frame("_KEY")
    fg_keys  = fg_df[ "_KEY"].drop_duplicates().to_frame("_KEY")
    merged_keys = nup_keys.merge(fg_keys, on="_KEY", how="outer", indicator=True)
    left_only  = int((merged_keys["_merge"] == "left_only").sum())
    right_only = int((merged_keys["_merge"] == "right_only").sum())

    metrics = {
        "area": area_name,
        "rows_compared": int(len(out)),
        "left_only": left_only,
        "right_only": right_only,
        "diff_counts": {base: int(out[f"DIFF_{base}"].sum()) for base in update_columns},
    }

    sheet_name = area_name
    return sheet_name, out, metrics, list(update_columns)

# ========= Writer with Highlighting =========

def write_verify_workbook(path: str, sheets: list[tuple[str, pd.DataFrame, list[str]]], log_df: pd.DataFrame):
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import PatternFill, Font
    from openpyxl.formatting.rule import FormulaRule, CellIsRule

    used = set()
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        # write data sheets
        for sname, df, bases in sheets:
            safe = sanitize_sheet_name(sname, used)
            df.to_excel(w, index=False, sheet_name=safe)
            ws = w.book[safe]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            headers = {str(ws.cell(row=1, column=c).value): c for c in range(1, ws.max_column + 1)}

            # auto-width (limit scan to 500 rows for speed)
            from itertools import islice
            for c in range(1, ws.max_column + 1):
                col_letter = get_column_letter(c)
                max_len = 10
                for r in range(1, min(ws.max_row, 500) + 1):
                    v = ws.cell(row=r, column=c).value
                    if v is not None:
                        max_len = max(max_len, len(str(v)) + 2)
                ws.column_dimensions[col_letter].width = min(max_len, 60)

            yellow = PatternFill(start_color="FFF8CB", end_color="FFF8CB", fill_type="solid")
            redfont = Font(color="9C0006", bold=True)

            # For each base, expect NUP_<base>, FG_<base>, DIFF_<base>
            for base in bases:
                h_n = f"NUP_{base}"
                h_f = f"FG_{base}"
                h_d = f"DIFF_{base}"
                if h_n in headers and h_f in headers and h_d in headers:
                    col_n = headers[h_n]
                    col_f = headers[h_f]
                    col_d = headers[h_d]
                    n_rows = ws.max_row
                    if n_rows >= 2:
                        # highlight where different (both sides)
                        ws.conditional_formatting.add(
                            f"{get_column_letter(col_n)}2:{get_column_letter(col_n)}{n_rows}",
                            FormulaRule(formula=[f"{get_column_letter(col_n)}2<>${get_column_letter(col_f)}2"], fill=yellow)
                        )
                        ws.conditional_formatting.add(
                            f"{get_column_letter(col_f)}2:{get_column_letter(col_f)}{n_rows}",
                            FormulaRule(formula=[f"{get_column_letter(col_f)}2<>${get_column_letter(col_n)}2"], fill=yellow)
                        )
                        # DIFF column highlight
                        ws.conditional_formatting.add(
                            f"{get_column_letter(col_d)}2:{get_column_letter(col_d)}{n_rows}",
                            CellIsRule(operator='equal', formula=['TRUE'], fill=yellow, stopIfTrue=False)
                        )
                        # Make DIFF TRUE cells bold red for immediate visibility
                        for r in range(2, n_rows + 1):
                            cell = ws.cell(row=r, column=col_d)
                            if str(cell.value).strip().lower() == "true":
                                cell.font = redfont

        # Log sheet
        safe_log = sanitize_sheet_name("Log", used)
        log_df.to_excel(w, index=False, sheet_name=safe_log)
        ws_log = w.book[safe_log]
        ws_log.freeze_panes = "A2"
        ws_log.auto_filter.ref = ws_log.dimensions

    print(f"✅ Wrote verify workbook: {path}")

# ========= Main =========

def main():
    ap = argparse.ArgumentParser(description="Verify NUP vs Consolidated using config")
    ap.add_argument("--config", required=True, help="Path to verify_one_fg.json5")
    args = ap.parse_args()

    banner(os.path.abspath(__file__))

    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    verify_root = cfg["paths"]["verifyRoot"]
    sheets_cfg  = cfg["sheets"]
    targets     = cfg["run"]["targets"]
    fgs_cfg     = cfg["fgs"]

    fg_by_name = {fg["name"]: fg for fg in fgs_cfg}
    fg_by_code = {fg["code"]: fg for fg in fgs_cfg}

    for target in targets:
        fg_entry = fg_by_name.get(target) or fg_by_code.get(target)
        if not fg_entry:
            print(f"❌ FG target '{target}' not found in config 'fgs'. Skipping.")
            continue

        fg_name = fg_entry["name"]; fg_code = fg_entry["code"]
        nup_file = fg_entry["nupFile"]; fg_file = fg_entry["fgFile"]
        suffix   = fg_entry["fg_update_suffix"]

        out_dir = os.path.join(verify_root, fg_name); try_mkdir(out_dir)

        print(f"\n=== VERIFY FG: {fg_name} ({fg_code}) ===")
        print(f"NUP file : {nup_file}")
        print(f"Cons file: {fg_file}")
        print(f"Suffix   : {suffix}")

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
        if m: nup_ts = f"{m.group(1)}_{m.group(2)}"
        
        from datetime import datetime
        import pytz
        tz = pytz.timezone("America/New_York")
        ny_time = datetime.now(tz)
        run_ts = ny_time.strftime("%m%d%Y_%H%M")
        out_name = f"{fg_code}_{suffix}_NUP_{nup_ts or 'NA'}_run_{run_ts}.xlsx"


        verify_out = os.path.join(out_dir, out_name)
        print(f"Output   : {verify_out}")

        out_sheets: list[tuple[str, pd.DataFrame, list[str]]] = []
        log_rows = []

        for area_name, scfg in sheets_cfg.items():
            nup_sheet = scfg["nup_sheet_name"]; fg_sheet = scfg["fg_sheet_name"]
            id_cols   = scfg["id_columns"];     upd_cols = scfg["update_columns"]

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

            sheet_name, df_out, metrics, bases = verify_area(
                area_name=area_name,
                nup_df_in=nup_df,
                fg_df_in=fg_df,
                nup_sheet=nup_sheet,
                fg_sheet=fg_sheet,
                id_columns=id_cols,
                update_columns=upd_cols,
                fg_suffix=suffix,
            )

            out_sheets.append((sheet_name, df_out, bases))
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

        log_df = pd.DataFrame(log_rows) if log_rows else pd.DataFrame([{"Info": "No sheets compared."}])
        write_verify_workbook(verify_out, out_sheets, log_df)

if __name__ == "__main__":
    main()
