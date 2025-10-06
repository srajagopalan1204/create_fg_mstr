#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse, logging, os, re, unicodedata
from typing import List, Dict
import json5
import pandas as pd
import numpy as np

def setup_logging():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")

# --- Robust normalizer for key fields ---
DASHES = dict.fromkeys(map(ord, "–—−‐‑‒―"), "-")
QUOTES = {
    ord("“"): '"', ord("”"): '"', ord("„"): '"', ord("″"): '"',
    ord("‘"): "'", ord("’"): "'", ord("‚"): "'", ord("′"): "'",
}
UNICODE_SPACES = re.compile(r"[\u00A0\u2000-\u200B\u202F\u205F\u3000]")  # NBSP + others
MULTI_SPACES = re.compile(r"\s+")

def norm_text(s: str) -> str:
    if s is None:
        return ""
    # stringify
    s = str(s)
    # Unicode compat -> ASCII‑like where possible
    s = unicodedata.normalize("NFKC", s)
    # map dashes and quotes
    s = s.translate(DASHES).translate(QUOTES)
    # replace all unicode spaces with regular space
    s = UNICODE_SPACES.sub(" ", s)
    # collapse whitespace
    s = MULTI_SPACES.sub(" ", s)
    # trim + upper for joining
    return s.strip().upper()

def norm_keyframe(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c in out.columns:
            out[c] = out[c].map(norm_text)
        else:
            out[c] = ""
    return out

def trueish(series: pd.Series) -> pd.Series:
    sv = series.astype(str).str.strip().str.upper()
    num = pd.to_numeric(sv, errors="coerce")
    return (sv.isin(["TRUE","T","YES","Y","X","1","1.0"])) | (num.notna() & (np.isclose(num, 1.0)))

def ensure_columns(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
    return out

def main():
    setup_logging()
    ap = argparse.ArgumentParser()
    ap.add_argument("--consolidated", required=True)
    ap.add_argument("--master", required=True)
    ap.add_argument("--suffix", required=True)
    ap.add_argument("--spec", required=True)  # functions_spec.json5
    ap.add_argument("--out", required=True)   # .xlsx or .csv
    ap.add_argument("--diag-out", default="") # optional CSV of missed keys
    args = ap.parse_args()

    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json5.load(f)

    sheet_master = spec.get("sheet_master", "Functions")
    sheet_fg = spec.get("sheet_fg", "Comp_Functions")
    keys_master: List[str] = spec["keys_master"]
    keys_fg: List[str] = spec["keys_fg"]
    output_cols: List[str] = spec["output_order"]
    include_template: str = spec["include_col_template"]
    level_template: str = spec["level_col_template"]
    include_out_header: str = spec.get("include_out_header", "Include In Updates")
    level_out_header: str = spec.get("level_out_header", "Security Level")
    jm_map: Dict[str, str] = spec.get("jm_from_master", {})

    logging.info("Loading Consolidated: %s", args.consolidated)
    x_fg = pd.ExcelFile(args.consolidated)
    logging.info("Loading Master: %s", args.master)
    x_ms = pd.ExcelFile(args.master)
    if sheet_master not in x_ms.sheet_names:
        raise SystemExit(f"Master missing sheet: {sheet_master}")
    if sheet_fg not in x_fg.sheet_names:
        raise SystemExit(f"Consolidated missing sheet: {sheet_fg}")

    m = pd.read_excel(x_ms, sheet_master, dtype=str)
    f = pd.read_excel(x_fg, sheet_fg, dtype=str)

    # Align FG key header to Master if needed (exact: Parent Menu_Mstr -> Parent Menu)
    rename_map = {}
    if keys_fg[0] != keys_master[0]:
        if keys_fg[0] not in f.columns:
            sim = [c for c in f.columns if "parent" in c.lower() or "menu" in c.lower()]
            raise SystemExit(f"FG missing key col {keys_fg[0]}; similar: {sim}")
        rename_map[keys_fg[0]] = keys_master[0]
    if rename_map:
        f = f.rename(columns=rename_map)

    # Strict consolidated columns
    inc_col = include_template.replace("<SUFFIX>", args.suffix)
    lvl_col = level_template.replace("<SUFFIX>", args.suffix)
    for col in (inc_col, lvl_col):
        if col not in f.columns:
            raise SystemExit(f"Expected column not found in {sheet_fg}: {col}")

    # Build normalized keys
    m_key = norm_keyframe(m, keys_master)
    f_key = norm_keyframe(f, keys_master)
    m["_KEY"] = m_key[keys_master].agg("||".join, axis=1)
    f["_KEY"] = f_key[keys_master].agg("||".join, axis=1)

    # Prepare overlay
    overlay = f[["_KEY", inc_col, lvl_col]].copy()
    overlay["__inc"] = trueish(overlay[inc_col]).map({True:"YES", False:""})
    overlay["__lvl"] = overlay[lvl_col].fillna("").astype(str)

    # Collapse duplicates safely (even if your diag showed none)
    def first_nonblank(s: pd.Series) -> str:
        for x in s:
            if isinstance(x, str) and x.strip():
                return x
        return ""
    overlay = overlay.groupby("_KEY", as_index=False).agg(
        __inc=("__inc", lambda s: "YES" if (s == "YES").any() else ""),
        __lvl=("__lvl", first_nonblank),
    )

    # Merge onto Master
    out = m.merge(overlay, on="_KEY", how="left")

    # Fill outputs
    out = ensure_columns(out, output_cols)
    out[include_out_header] = out["__inc"].fillna("")
    out[level_out_header]   = out["__lvl"].fillna("")
    # JM fields copied from Master
    for out_col, master_col in jm_map.items():
        if out_col not in out.columns:
            out[out_col] = ""
        if master_col in m.columns:
            out[out_col] = m[master_col]
        else:
            logging.warning("JM mapping: master column '%s' not found; leaving '%s' blank.", master_col, out_col)

    # Diagnostics: show overlap and optionally write missed keys
    m_keys = set(m["_KEY"].dropna().unique())
    f_keys = set(f["_KEY"].dropna().unique())
    overlap = len(m_keys & f_keys)
    logging.info("Master keys: %d | FG keys: %d | Overlap: %d", len(m_keys), len(f_keys), overlap)
    missed = sorted(f_keys - m_keys)
    logging.info("Missed FG keys (not found in Master) count: %d", len(missed))
    if args.diag_out:
        os.makedirs(os.path.dirname(args.diag_out), exist_ok=True)
        diag_df = pd.DataFrame({"_KEY": missed})
        if missed:
            # split for readability
            parts = diag_df["_KEY"].str.split(r"\|\|", n=1, expand=True)
            diag_df["Parent Menu"] = parts[0]
            diag_df["Function Name"] = parts[1].fillna("")
        diag_df.to_csv(args.diag_out, index=False, encoding="utf-8")
        logging.info("Diagnostics written: %s", args.diag_out)

    # Reorder and write
    out = out.reindex(columns=output_cols)
    os.makedirs(os.path.dirname(args.out), exist_ok=True)
    if args.out.lower().endswith(".csv"):
        out.to_csv(args.out, index=False, encoding="utf-8")
    else:
        with pd.ExcelWriter(args.out, engine="openpyxl") as xlw:
            out.to_excel(xlw, sheet_name="Functions", index=False)

    print(args.out)

if __name__ == "__main__":
    main()
