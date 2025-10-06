#!/usr/bin/env python3
# /workspaces/create_fg_mstr/src/verify_fg.py
#
# Verifies NUP vs Consolidated (suffix-aware) using SAME id_columns & normalization as updater.
# - Default join_mode = "left" (NUP-driven) to avoid ballooning.
# - FG-only rows reported on a separate small sheet instead of inflating the main comparison.
# - Handles NUP split parts (e.g., Functions_part1/part2/...).
# - Highlights DIFF cells (and corresponding NUP/FG cells) when mismatch is TRUE.
# - Row-safe Excel writer with header-aware chunking.

import argparse
import pathlib
import re
import sys
import unicodedata
from datetime import datetime
from zoneinfo import ZoneInfo

import json5
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ---------------- time & names ----------------

def now_eastern():
    tz = ZoneInfo("America/New_York")
    dt = datetime.now(tz)
    return dt, dt.strftime("%m%d%y"), dt.strftime("%H%M")

def extract_nup_stamp(nup_path: str):
    name = pathlib.Path(nup_path).name
    m = re.search(r"_NUP_(\d{2})(\d{2})(\d{4})_(\d{2})(\d{2})", name)
    if not m:
        return None
    mm, dd, yyyy, hh, mi = m.groups()
    yy = yyyy[-2:]
    return f"{mm}{dd}{yy}", f"{hh}{mi}"

def fallback_stamp_from_mtime(path: str):
    try:
        ts = pathlib.Path(path).stat().st_mtime
        dt = datetime.fromtimestamp(ts, tz=ZoneInfo("America/New_York"))
        return dt.strftime("%m%d%y"), dt.strftime("%H%M")
    except Exception:
        return None

def build_verify_out(verify_root: str, fg_name: str, code: str, src_suffix: str, nup_stamp):
    ver_dt, ver_mmddyy, ver_hhmm = now_eastern()
    if not nup_stamp:
        nup_mmddyy, nup_hhmm = ver_mmddyy, ver_hhmm
    else:
        nup_mmddyy, nup_hhmm = nup_stamp
    out_dir = pathlib.Path(verify_root) / fg_name
    out_dir.mkdir(parents=True, exist_ok=True)
    out_name = f"{code}_{src_suffix}_NUP_{nup_mmddyy}_run_{nup_hhmm}_{ver_mmddyy}_{ver_hhmm}.xlsx"
    return str(out_dir / out_name)

# ---------------- sheet discovery ----------------

def list_sheets(xls_path: str) -> list:
    with pd.ExcelFile(xls_path) as xf:
        return xf.sheet_names

def normalize_text(s: str) -> str:
    if s is None:
        return ""
    s = unicodedata.normalize("NFKC", s)
    s = s.strip().strip("\u00A0").strip()
    s = re.sub(r"[\s\u00A0]+", " ", s)
    return s

def normalize_sheet(s: str) -> str:
    s = normalize_text(s)
    s = s.replace("_", " ")
    return s.lower()

def resolve_sheet_name(xls_path: str, desired: str) -> str | None:
    try:
        names = list_sheets(xls_path)
    except Exception:
        return None
    desired_norm = normalize_sheet(desired)
    for n in names:
        if n == desired or n.lower() == desired.lower():
            return n
    for n in names:
        if normalize_sheet(n) == desired_norm or normalize_sheet(n).startswith(desired_norm):
            return n
    return None

def read_sheet_or_parts(xls_path: str, sheet_req: str) -> pd.DataFrame:
    base = resolve_sheet_name(xls_path, sheet_req)
    if base:
        return pd.read_excel(xls_path, sheet_name=base, dtype=object)
    # find parts
    names = list_sheets(xls_path)
    desired_norm = normalize_sheet(sheet_req)
    parts = []
    for n in names:
        nn = normalize_sheet(n)
        m = re.match(rf"^{re.escape(desired_norm)}\s*part(\d+)$", nn)
        if m:
            parts.append((int(m.group(1)), n))
    if not parts:
        raise ValueError(f"Sheet '{sheet_req}' not found (nor parts) in '{xls_path}'. Available: {names}")
    parts.sort(key=lambda x: x[0])
    frames = [pd.read_excel(xls_path, sheet_name=actual, dtype=object) for _, actual in parts]
    return pd.concat(frames, ignore_index=True, sort=False)

# ---------------- normalization & suffix ----------------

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
            df[k] = pd.Series([pd.NA] * len(df), dtype="string")
    return df

def adopt_fg_suffix_columns(fg_df: pd.DataFrame, update_cols: list, suffix: str) -> pd.DataFrame:
    if not suffix:
        return fg_df
    df = fg_df.copy()
    for col in update_cols:
        if col not in df.columns:
            alt = f"{col}_{suffix}"
            if alt in df.columns:
                df[col] = df[alt]
    return df

def pick_identifier_cols(df_left: pd.DataFrame, df_right: pd.DataFrame, ignore_cols: list) -> list:
    lcols = set(df_left.columns)
    rcols = set(df_right.columns)
    common = [c for c in (lcols & rcols) if c not in ignore_cols]
    ids = []
    for c in common:
        if not (df_left[c].isna().all() or df_right[c].isna().all()):
            ids.append(c)
    if not ids:
        ids = [c for c in common]
    return ids

# ---------------- verify core ----------------

def anti_join_left_only(df_left: pd.DataFrame, df_right: pd.DataFrame, keys: list) -> pd.DataFrame:
    # rows in left that have no match in right by keys
    joined = df_left.merge(df_right[keys].drop_duplicates(), on=keys, how="left", indicator=True)
    return joined[joined["_merge"] == "left_only"].drop(columns=["_merge"])

def anti_join_right_only(df_left: pd.DataFrame, df_right: pd.DataFrame, keys: list) -> pd.DataFrame:
    # rows in right that have no match in left by keys
    joined = df_right.merge(df_left[keys].drop_duplicates(), on=keys, how="left", indicator=True)
    return joined[joined["_merge"] == "left_only"].drop(columns=["_merge"])

def verify_sheet(nup_df: pd.DataFrame,
                 fg_df: pd.DataFrame,
                 update_cols: list,
                 id_cols: list | None,
                 normalize_cfg: dict | None,
                 join_mode: str = "left") -> tuple[pd.DataFrame, dict, pd.DataFrame, pd.DataFrame]:
    # Normalize id columns if provided
    if id_cols:
        nup_df = normalize_key_cols(nup_df, id_cols, normalize_cfg)
        fg_df  = normalize_key_cols(fg_df, id_cols, normalize_cfg)
        keys = id_cols
    else:
        keys = pick_identifier_cols(nup_df, fg_df, update_cols)

    # optional anti-join diagnostics (small)
    left_only = anti_join_left_only(nup_df, fg_df, keys)
    right_only = anti_join_right_only(nup_df, fg_df, keys)

    if join_mode == "outer":
        how = "outer"
    else:
        how = "left"  # NUP-driven (default)

    nup_keep = list(dict.fromkeys(keys + update_cols))
    fg_keep  = list(dict.fromkeys(keys + update_cols))
    for c in nup_keep:
        if c not in nup_df.columns:
            nup_df[c] = pd.NA
    for c in fg_keep:
        if c not in fg_df.columns:
            fg_df[c] = pd.NA

    nup_trim = nup_df[nup_keep].copy()
    fg_trim  = fg_df[fg_keep].copy()

    merged = nup_trim.merge(fg_trim, on=keys, how=how, suffixes=("__nup", "__fg"))

    out_cols = list(keys)
    for col in update_cols:
        nup_col = f"{col}__nup"
        fg_col  = f"{col}__fg"
        diff_col = f"DIFF::{col}"
        merged[f"NUP::{col}"] = merged[nup_col]
        merged[f"FG::{col}"]  = merged[fg_col]
        merged[diff_col] = (merged[f"NUP::{col}"].fillna("__NA__") !=
                            merged[f"FG::{col}"].fillna("__NA__"))
        out_cols += [f"NUP::{col}", f"FG::{col}", diff_col]

    stats = {
        "rows_compared": len(merged),
        "left_only": len(left_only),
        "right_only": len(right_only),
        "keys": keys
    }
    return merged[out_cols], stats, left_only[keys], right_only[keys]

def summarize_sheet(df: pd.DataFrame, update_cols: list, sheet_name: str, stats: dict) -> dict:
    row = {"sheet": sheet_name, "rows_compared": stats["rows_compared"], "left_only": stats["left_only"], "right_only": stats["right_only"]}
    for col in update_cols:
        diff_col = f"DIFF::{col}"
        row[f"mismatch::{col}"] = int(df[diff_col].sum()) if diff_col in df.columns else 0
    return row

# ---------------- highlighting ----------------

def highlight_diffs(xlsx_path: str):
    wb = load_workbook(xlsx_path)
    yellow = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
    for ws in wb.worksheets:
        if ws.title == "Summary":
            continue
        header = {}
        for col_idx, cell in enumerate(ws[1], start=1):
            header[str(cell.value).strip() if cell.value is not None else ""] = col_idx
        diff_map = {}
        for h, cidx in header.items():
            if h.startswith("DIFF::"):
                base = h.replace("DIFF::", "", 1)
                nup_h = f"NUP::{base}"
                fg_h  = f"FG::{base}"
                nup_idx = header.get(nup_h)
                fg_idx  = header.get(fg_h)
                if nup_idx and fg_idx:
                    diff_map[h] = (nup_idx, fg_idx, cidx)
        if not diff_map:
            continue
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for h, (nup_idx, fg_idx, diff_idx) in diff_map.items():
                diff_cell = row[diff_idx - 1]
                val = diff_cell.value
                is_true = (val is True) or (str(val).strip().upper() == "TRUE") or (str(val).strip() == "1")
                if is_true:
                    diff_cell.fill = yellow
                    row[nup_idx - 1].fill = yellow
                    row[fg_idx - 1].fill  = yellow
    wb.save(xlsx_path)

# ---------------- safe writer ----------------

def write_safely_xlsx(path: str, sheets: dict[str, pd.DataFrame]):
    MAX_ROWS_TOTAL = 1_048_576
    CHUNK = MAX_ROWS_TOTAL - 1  # reserve 1 row for header
    outp = pathlib.Path(path)
    outp.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(str(outp), engine="openpyxl") as w:
        for sname, df in sheets.items():
            n = len(df)
            if n <= CHUNK:
                df.to_excel(w, index=False, sheet_name=sname)
            else:
                print(f"  [WARN] {sname}: {n} rows > {CHUNK}. Writing in parts.")
                start = 0
                part = 1
                while start < n:
                    end = min(start + CHUNK, n)
                    chunk = df.iloc[start:end]
                    chunk_name = f"{sname}_part{part}"
                    chunk.to_excel(w, index=False, sheet_name=chunk_name)
                    print(f"    [OK] {chunk_name}: rows {start}-{end-1}")
                    start = end
                    part += 1

# ---------------- runner ----------------

def main():
    ap = argparse.ArgumentParser(description="Verify NUP vs Consolidated (suffix-aware) with NUP-driven join.")
    ap.add_argument("--config", required=True, help="Path to verify_one_fg.json5")
    args = ap.parse_args()

    cfg = json5.load(open(args.config, "r", encoding="utf-8"))
    targets = cfg.get("run", {}).get("targets", [])
    if not targets:
        print("[ERR] No run.targets specified.")
        sys.exit(2)

    sheets_cfg = cfg["sheets"]
    fgs = [fg for fg in cfg["fgs"] if not fg.get("disabled", False)]
    verify_root = cfg.get("paths", {}).get("verifyRoot", "./verify")
    normalize_cfg = cfg.get("normalize", {}) or {}
    join_mode = cfg.get("join_mode", "left")  # "left" (default) or "outer"

    if len(targets) == 1 and targets[0] == "ALL":
        run_list = fgs
    else:
        names = set(targets)
        run_list = [fg for fg in fgs if fg.get("name") in names]

    if not run_list:
        print("[WARN] No FGs selected.")
        sys.exit(0)

    for fg in run_list:
        name = fg["name"]; code = fg["code"]
        nup_file = fg["nupFile"]; fg_file  = fg["fgFile"]
        suffix   = fg.get("fg_update_suffix", "")

        print(f"\n=== VERIFY FG: {name} ({code}) ===")
        print(f"NUP file : {nup_file}")
        print(f"Cons file: {fg_file}")
        print(f"Suffix   : {suffix}")

        try:
            print("  NUP sheets :", list_sheets(nup_file))
        except Exception as e:
            print(f"  [ERROR] Cannot open NUP: {e}"); continue
        try:
            print("  FG  sheets :", list_sheets(fg_file))
        except Exception as e:
            print(f"  [ERROR] Cannot open FG : {e}"); continue

        nup_stamp = extract_nup_stamp(nup_file) or fallback_stamp_from_mtime(nup_file)
        verify_out = build_verify_out(verify_root, name, code, suffix, nup_stamp)
        print(f"Output   : {verify_out}")

        out_sheets = {}
        summary_rows = []
        diag_left_only = {}   # per sheet
        diag_right_only = {}  # per sheet

        for key, scfg in sheets_cfg.items():
            nup_req = scfg.get("nup_sheet_name", key)
            fg_req  = scfg.get("fg_sheet_name", key)
            upd_cols = scfg.get("update_columns", [])
            id_cols  = scfg.get("id_columns", None)

            print(f"  - Sheet: NUP='{nup_req}' vs FG='{fg_req}' / cols={upd_cols} / id={id_cols or 'inferred'} / join={join_mode}")

            try:
                nup_df = read_sheet_or_parts(nup_file, nup_req)
            except Exception as e:
                print(f"    [WARN] NUP sheet '{nup_req}' read failed: {e}"); continue
            try:
                fg_df = read_sheet_or_parts(fg_file, fg_req)  # in case FG also ever splits
            except Exception:
                # fallback to single sheet read
                try:
                    fg_df = pd.read_excel(fg_file, sheet_name=resolve_sheet_name(fg_file, fg_req), dtype=object)
                except Exception as e:
                    print(f"    [WARN] FG sheet '{fg_req}' read failed: {e}"); continue

            fg_df = adopt_fg_suffix_columns(fg_df, upd_cols, suffix)

            vdf, stats, left_only_keys, right_only_keys = verify_sheet(
                nup_df, fg_df, upd_cols, id_cols, normalize_cfg, join_mode=join_mode
            )
            out_sheets[key] = vdf
            summary_rows.append(summarize_sheet(vdf, upd_cols, key, stats))

            # keep only a small sample (up to 50) for diagnostics tabs to keep files light
            if len(left_only_keys):
                diag_left_only[f"{key}::Unmatched_in_NUP"] = left_only_keys.head(50)
            if len(right_only_keys):
                diag_right_only[f"{key}::Unmatched_in_FG"] = right_only_keys.head(50)

            print(f"    [OK] Compared rows: {stats['rows_compared']} (left_only={stats['left_only']}, right_only={stats['right_only']})")

        if summary_rows:
            out_sheets["Summary"] = pd.DataFrame(summary_rows)

        # attach diagnostics (small)
        for s, df in diag_left_only.items():
            out_sheets[s] = df
        for s, df in diag_right_only.items():
            out_sheets[s] = df

        if out_sheets:
            write_safely_xlsx(verify_out, out_sheets)
            try:
                highlight_diffs(verify_out)
                print(f"[DONE] Wrote & highlighted verify workbook: {verify_out}")
            except Exception as e:
                print(f"[DONE] Wrote verify workbook (highlighting failed: {e}): {verify_out}")
        else:
            print("[SKIP] Nothing verified; no output written.")

if __name__ == "__main__":
    main()
