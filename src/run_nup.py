#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os, sys, argparse, re, hashlib
from datetime import datetime
import pandas as pd

# json5 is ideal; if not installed, basic JSON5 features (comments, trailing commas) will fail.
# Install with: pip install json5
try:
    import json5 as json
except Exception:
    import json  # fallback (works only if your file is strict JSON)

# ---------- helpers ----------
def norm_name(s: str) -> str:
    # normalize col header for tolerant matches
    return re.sub(r"\s+", " ", s.strip().lower().replace("_", " "))

def resolve_cols(df: pd.DataFrame, wanted: list[str]) -> dict:
    """
    Resolve a list of desired column names against df.columns, case/space/underscore-insensitive.
    Returns {wanted_name -> actual_df_col_or_None}
    """
    act = {norm_name(c): c for c in df.columns}
    out = {}
    for w in wanted:
        n = norm_name(w)
        out[w] = act.get(n, None)
    return out

def drop_excluded(df: pd.DataFrame, exclude: list[str]) -> pd.DataFrame:
    if not exclude:
        return df
    tgt = {norm_name(x) for x in exclude}
    to_drop = [c for c in df.columns if norm_name(c) in tgt]
    return df.drop(columns=to_drop, errors="ignore")

def key_series(df: pd.DataFrame, cols: list[str]) -> pd.Series:
    tmp = df.copy()
    for c in cols:
        if c not in tmp.columns:
            tmp[c] = ""
        tmp[c] = tmp[c].astype(str).str.strip().str.upper()
    return tmp[cols].agg("||".join, axis=1)

def sub_suffix(s: str, suffix: str) -> str:
    return s.replace("{{suffix}}", suffix)

def banner(script_path: str):
    try:
        with open(script_path, "rb") as f:
            data = f.read()
        sha = hashlib.sha256(data).hexdigest()
        lc = data.count(b"\n") + 1
    except Exception:
        sha, lc = "n/a", "n/a"
    print("="*72)
    print("run_nup.py | config-driven NUP builder")
    print(f"Script: {script_path}")
    print(f"Lines : {lc}   SHA256: {sha}")
    print("="*72)

def must_read_xl(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
        print(f"✅ Loaded {os.path.basename(path)} :: '{sheet}' rows={len(df)} cols={len(df.columns)}")
        return df
    except ValueError as e:
        raise SystemExit(f"❌ Missing sheet '{sheet}' in {path}: {e}")

def try_read_xl(path: str, sheet: str):
    try:
        return must_read_xl(path, sheet)
    except SystemExit as e:
        print(f"⚠️ Skipping '{sheet}': {e}")
        return None

def ts_outpath(outdir: str, fg_code: str) -> str:
    prefix = f"{fg_code.upper()}_NUP"
    ts = datetime.now().strftime("%m%d%Y_%H%M")
    return os.path.join(outdir, f"{prefix}_{ts}.xlsx")

# ---------- core ----------
def build_area(area_name: str, cfg_area: dict, master_path: str, cons_path: str, suffix: str, strict: bool) -> pd.DataFrame | None:
    """
    Build a single area (Functions / Auth_Pts / Security) per config.
    Returns a DataFrame or None if skipped.
    """
    sm = cfg_area["sheet_master"]
    sc = cfg_area["sheet_consolidated"]
    key_map = cfg_area["key_map"]           # {master_col_name -> cons_col_name}
    exclude_master_cols = cfg_area.get("exclude_master_cols", [])
    overlay_templates = cfg_area["overlay_columns"]        # e.g., ["Include In Updates_{{suffix}}", "Security Level_{{suffix}}"]
    unsuffixed_map_tmpl = cfg_area.get("unsuffixed_copies", {})  # {"Include In Updates": "...{{suffix}}", ...}

    # Read sheets
    m = must_read_xl(master_path, sm)
    c = try_read_xl(cons_path, sc)
    if c is None:
        if strict:
            raise SystemExit(f"❌ Consolidated sheet '{sc}' missing; strict mode on.")
        print(f"⚠️ Skipping area '{area_name}' (no consolidated sheet).")
        return None

    # Drop excluded master columns
    m = drop_excluded(m, exclude_master_cols)

    # Resolve key columns on both sides
    master_key_cols = list(key_map.keys())
    cons_key_cols   = [key_map[k] for k in master_key_cols]

    # Tolerant resolution
    m_res = resolve_cols(m, master_key_cols)
    c_res = resolve_cols(c, cons_key_cols)

    # Actual col lists (fallback to names if already exact)
    m_key_actual = [m_res.get(k) or k for k in master_key_cols]
    c_key_actual = [c_res.get(kc) or kc for kc in cons_key_cols]

    # Build keys
    m["_KEY"] = key_series(m, m_key_actual)
    c["_KEY"] = key_series(c, c_key_actual)

    # Resolve overlay columns from consolidated
    overlay_cols_actual = []
    for tmpl in overlay_templates:
        colname = sub_suffix(tmpl, suffix)
        # tolerant resolve in consolidated
        resolved = resolve_cols(c, [colname])[colname]
        if not resolved:
            msg = f"Required consolidated column not found: '{colname}'"
            if strict: raise SystemExit("❌ " + msg)
            print("⚠️ " + msg + " (column will be blank)")
            # keep placeholder name so we write blank later
            overlay_cols_actual.append(colname)
            c[colname] = ""
        else:
            overlay_cols_actual.append(resolved)

    # Make overlay frame: KEY + required consolidated columns
    keep = ["_KEY"] + overlay_cols_actual
    overlay = c[keep].drop_duplicates("_KEY")

    # Merge left onto master
    merged = m.merge(overlay, on="_KEY", how="left")

    # Add unsuffixed copies
    # Build mapping after suffix substitution and tolerant resolution
    if unsuffixed_map_tmpl:
        mapping = {}
        for plain, tmpl in unsuffixed_map_tmpl.items():
            suffixed = sub_suffix(tmpl, suffix)
            # figure out actual column name present in merged
            # It could be the resolved name (e.g., exact from consolidated),
            # or the placeholder we created above
            candidates = set(overlay_cols_actual)
            # also include columns already present under their original names
            for col in merged.columns:
                if norm_name(col) == norm_name(suffixed):
                    candidates.add(col)
            # pick the first matching candidate
            actual = None
            for col in candidates:
                if norm_name(col) == norm_name(suffixed):
                    actual = col; break
            mapping[plain] = actual if actual else suffixed
            if mapping[plain] not in merged.columns:
                merged[mapping[plain]] = ""  # ensure exists
        # Write unsuffixed copies
        for plain, source in mapping.items():
            merged[plain] = merged[source] if source in merged.columns else ""

    # Compose final columns:
    master_cols = [cname for cname in m.columns if cname != "_KEY"]
    # Put unsuffixed copies (if any) right after master cols, then the suffixed originals
    unsuff_plain = list(unsuffixed_map_tmpl.keys()) if unsuffixed_map_tmpl else []
    out_cols = master_cols + unsuff_plain
    # append suffixed originals (use their actual names as present in merged)
    for oc in overlay_cols_actual:
        if oc in merged.columns and oc not in out_cols:
            out_cols.append(oc)

    return merged.reindex(columns=out_cols)

def main():
    parser = argparse.ArgumentParser(description="Config-driven NUP builder")
    parser.add_argument("--config", required=True, help="Path to JSON5 config, e.g., ./configs/nup.json5")
    parser.add_argument("--fg", required=True, help="FG code in config, e.g., Ops")
    parser.add_argument("--areas", help="Comma-separated list to limit (e.g., Functions,Auth_Pts,Security)")
    parser.add_argument("--suffix", help="Override suffix from config")
    parser.add_argument("--outdir", help="Override output directory")
    parser.add_argument("--strict", action="store_true", help="Fail on missing sheets/columns")
    args = parser.parse_args()

    banner(os.path.abspath(__file__))

    # Load config
    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    if args.fg not in cfg:
        raise SystemExit(f"❌ FG '{args.fg}' not found in config.")
    fg_cfg = cfg[args.fg]

    fg_code = fg_cfg.get("fg_code", args.fg)
    master_path = fg_cfg["master_path"]
    consolidated_path = fg_cfg["consolidated_path"]
    suffix = args.suffix or fg_cfg["suffix"]
    outdir = args.outdir or os.path.join("/workspaces/create_fg_mstr/UpdMstr", fg_code)

    # areas to run
    areas_cfg = fg_cfg["areas"]
    if args.areas:
        requested = [a.strip() for a in args.areas.split(",") if a.strip()]
        # keep only requested
        areas_cfg = {k: v for (k, v) in areas_cfg.items() if k in requested}

    print("Inputs:")
    print(f"  FG           : {fg_code}")
    print(f"  Config       : {os.path.abspath(args.config)}")
    print(f"  Master       : {master_path}")
    print(f"  Consolidated : {consolidated_path}")
    print(f"  Suffix       : {suffix}")
    print(f"  Outdir       : {outdir}")
    os.makedirs(outdir, exist_ok=True)

    # Build each area
    results = []
    for area_name, area_cfg in areas_cfg.items():
        df = build_area(area_name, area_cfg, master_path, consolidated_path, suffix, args.strict)
        if df is None:
            continue
        # Sheet names per your preference: Auth_Pts -> Auth_pts, others unchanged
        sheet_name = "Auth_pts" if area_name == "Auth_Pts" else area_name
        results.append((sheet_name, df))

    if not results:
        raise SystemExit("❌ Nothing to write (no areas built).")

    # Write workbook
    outfile = ts_outpath(outdir, fg_code)
    with pd.ExcelWriter(outfile, engine="openpyxl") as xlw:
        for sheet_name, df in results:
            df.to_excel(xlw, sheet_name=sheet_name, index=False)

    print(f"\n✅ Written: {outfile}")

if __name__ == "__main__":
    main()
