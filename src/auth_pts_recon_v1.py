#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import re
import pandas as pd
from datetime import datetime

MASTER_PATH       = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
SHEET_MASTER      = "Auth_Pts"
SHEET_FG          = "Comp_Auth_Pts"
SUFFIX            = "SUP_USR_0509_1654"
OUTPUT_DIR        = "/workspaces/create_fg_mstr/UpdMstr/Ops"

# Program columns commonly present in Auth_Pts master
PROGRAM_COLS = ["AR","AP","GL","SLS","Pco","PRI","OPS","MGMT","SYS"]

# Optional descriptive columns in master (copy if present)
OPTIONAL_MASTER_COLS = ["Transaction Type", "Description", "Auth"]

def must_read(path: str, sheet: str) -> pd.DataFrame:
    if not os.path.exists(path):
        raise SystemExit(f"❌ File not found: {path}")
    try:
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    except ValueError as e:
        raise SystemExit(f"❌ Failed reading sheet '{sheet}' from {path}: {e}")
    print(f"✅ Loaded: {os.path.basename(path)} | sheet '{sheet}' | rows={len(df)} | cols={len(df.columns)}")
    return df

def col_resolver(df: pd.DataFrame, wanted: list[str]) -> dict:
    """
    Map wanted logical names -> actual df columns, case-insensitive,
    treating spaces/underscores as equivalent. Returns dict[wanted] = actual_name (if found).
    """
    def norm(s: str) -> str:
        s = s.strip().lower()
        s = re.sub(r"[\s_]+", " ", s)
        return s
    actual_map = {norm(c): c for c in df.columns}
    out = {}
    for w in wanted:
        w_norm = norm(w)
        if w_norm in actual_map:
            out[w] = actual_map[w_norm]
        else:
            # relaxed: drop punctuation both sides
            w_rel = re.sub(r"[^\w ]", "", w_norm)
            for k, v in actual_map.items():
                k_rel = re.sub(r"[^\w ]", "", k)
                if k_rel == w_rel:
                    out[w] = v
                    break
    return out

def norm_keyframe(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
        out[c] = out[c].astype(str).str.strip().str.upper()
    return out

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out_file = os.path.join(OUTPUT_DIR, f"OPS_AuthPtsRecon_{datetime.now().strftime('%H%M')}.xlsx")

    # Read
    m = must_read(MASTER_PATH, SHEET_MASTER)
    f = must_read(CONSOLIDATED_PATH, SHEET_FG)

    # Resolve key columns (same names in both per your note)
    key_cols = ["Function", "Key 1", "Key 2", "Mode"]
    m_key_res = col_resolver(m, key_cols)
    f_key_res = col_resolver(f, key_cols)
    # Use resolved or fall back to canonical
    k_m = [m_key_res.get(k, k) for k in key_cols]
    k_f = [f_key_res.get(k, k) for k in key_cols]

    # Resolve Include / Update columns in Master (synonyms)
    master_include_candidates = ["Include In Update", "Include_In_Update", "Include In Updates"]
    master_update_candidates  = ["Update Value", "Security Level"]
    m_inc_res = col_resolver(m, master_include_candidates)
    m_upd_res = col_resolver(m, master_update_candidates)
    m_inc_col = next((m_inc_res[c] for c in master_include_candidates if c in m_inc_res), None)
    m_upd_col = next((m_upd_res[c] for c in master_update_candidates  if c in m_upd_res), None)

    # Resolve Program + Optional columns in Master
    prog_res = col_resolver(m, PROGRAM_COLS)
    opt_res  = col_resolver(m, OPTIONAL_MASTER_COLS)

    print("ℹ️ Master column resolution:")
    for i, k in enumerate(key_cols):
        print(f"   {k:<12} -> {k_m[i]}")
    print("   Include col  ->", m_inc_col or "(not found)")
    print("   Update  col  ->", m_upd_col or "(not found)")
    for canon in PROGRAM_COLS:
        print(f"   {canon:<12} -> {prog_res.get(canon, '(not found)')}")
    for canon in OPTIONAL_MASTER_COLS:
        if canon in opt_res:
            print(f"   {canon:<12} -> {opt_res[canon]}")

    # Build normalized keys
    m["_KEY"] = norm_keyframe(m, k_m)[k_m].agg("||".join, axis=1)
    f["_KEY"] = norm_keyframe(f, k_f)[k_f].agg("||".join, axis=1)

    # Suffix columns in consolidated
    fg_inc = f"Include In Updates_{SUFFIX}"
    fg_lvl = f"Security Level_{SUFFIX}"
    if fg_inc not in f.columns:
        raise SystemExit(f"❌ Consolidated missing required column: {fg_inc}")

    keep_cols = ["_KEY", fg_inc] + ([fg_lvl] if fg_lvl in f.columns else [])
    f_ov = f[keep_cols].drop_duplicates("_KEY")

    # Merge: Master base
    merged = m.merge(f_ov, on="_KEY", how="left", indicator=True)

    # Compose final table
    final_cols = []
    final = pd.DataFrame()

    # Keys first (use canonical headers in output)
    for i, k in enumerate(key_cols):
        actual = k_m[i]
        final[k] = merged[actual] if actual in merged.columns else ""
        final_cols.append(k)

    # JM level
    if "JM_Lvl_num" in merged.columns:
        final["JM_Lvl_num"] = merged["JM_Lvl_num"]
    else:
        final["JM_Lvl_num"] = ""
    final_cols.append("JM_Lvl_num")

    # Include/Update from Master
    final["Include In Update"] = merged[m_inc_col] if (m_inc_col and m_inc_col in merged.columns) else ""
    final_cols.append("Include In Update")

    # Use "Update Value" if present, else "Security Level" as the 'update' value from master
    if m_upd_col and m_upd_col in merged.columns:
        # Preserve canonical header choice: "Update Value"
        final["Update Value"] = merged[m_upd_col]
    else:
        final["Update Value"] = ""
    final_cols.append("Update Value")

    # Program columns (canonical headers) from Master
    for canon in PROGRAM_COLS:
        actual = prog_res.get(canon, None)
        final[canon] = merged[actual] if (actual and actual in merged.columns) else ""
        final_cols.append(canon)

    # Optional descriptive cols (copy if present)
    for canon in OPTIONAL_MASTER_COLS:
        actual = opt_res.get(canon, None)
        if actual and actual in merged.columns:
            final[canon] = merged[actual]
            final_cols.append(canon)

    # Consolidated suffix fields (as-is)
    final[fg_inc] = merged.get(fg_inc, "")
    final_cols.append(fg_inc)
    if fg_lvl in merged.columns:
        final[fg_lvl] = merged[fg_lvl]
        final_cols.append(fg_lvl)

    # Suffix + match flag
    final["Suffix"] = SUFFIX
    final["Match_Flag"] = merged["_merge"].map({"both":"MATCH","left_only":"NO_MATCH","right_only":"NO_MATCH"})
    final_cols += ["Suffix","Match_Flag"]

    # Reorder & write
    final = final.reindex(columns=final_cols)

    with pd.ExcelWriter(out_file, engine="openpyxl") as xlw:
        final.to_excel(xlw, sheet_name="Auth_Pts_Recon", index=False)

    print(f"✅ Written: {out_file}")

if __name__ == "__main__":
    main()
