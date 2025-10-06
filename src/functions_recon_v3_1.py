#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import re
import pandas as pd
from datetime import datetime

MASTER_PATH       = "/workspaces/create_fg_mstr/Mstr/SR_MSTR_08202025_1432.xlsx"
CONSOLIDATED_PATH = "/workspaces/create_fg_mstr/Mstr/Cons/Ops/OPS_Consolidated_090525_1710.xlsx"
SHEET_MASTER      = "Functions"
SHEET_FG          = "Comp_Functions"
SUFFIX            = "SUP_USR_0509_1654"
OUTPUT_DIR        = "/workspaces/create_fg_mstr/UpdMstr/Ops"

# Canonical program columns to copy from Master into output (use these exact headers in output)
PROGRAM_COLS = ["SYS ONLY", "AR", "AP", "GL", "SLS", "Pco", "PRC", "OPS", "MGMT", "SYS"]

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
    out_file = os.path.join(OUTPUT_DIR, f"OPS_FunctionsRecon_{datetime.now().strftime('%H%M')}.xlsx")

    # Read
    m = must_read(MASTER_PATH, SHEET_MASTER)
    f = must_read(CONSOLIDATED_PATH, SHEET_FG)

    # Resolve Master key columns
    m_key_res = col_resolver(m, ["Parent Menu", "Function Name"])
    pm_m = m_key_res.get("Parent Menu", "Parent Menu")
    fn_m = m_key_res.get("Function Name", "Function Name")

    # Resolve Master include/update with synonyms
    master_include_candidates = ["Include In Update", "Include_In_Update", "Include In Updates"]
    master_update_candidates  = ["Update Value", "Security Level"]

    m_inc_res = col_resolver(m, master_include_candidates)
    m_upd_res = col_resolver(m, master_update_candidates)

    m_inc_col = next((m_inc_res[c] for c in master_include_candidates if c in m_inc_res), None)
    m_upd_col = next((m_upd_res[c] for c in master_update_candidates if c in m_upd_res), None)

    # Resolve program columns (map canonical -> actual in master)
    prog_res = col_resolver(m, PROGRAM_COLS)

    print("ℹ️ Master column resolution:")
    print("   Parent Menu        ->", pm_m)
    print("   Function Name      ->", fn_m)
    print("   Include column     ->", m_inc_col or "(not found)")
    print("   Update column      ->", m_upd_col or "(not found)")
    for canon in PROGRAM_COLS:
        print(f"   {canon:<16} -> {prog_res.get(canon, '(not found)')}")

    # Build normalized keys for join
    m["_KEY"] = norm_keyframe(m, [pm_m, fn_m])[[pm_m, fn_m]].agg("||".join, axis=1)

    # Consolidated: align key header and build keys
    if "Parent Menu_Mstr" not in f.columns:
        raise SystemExit("❌ Consolidated missing 'Parent Menu_Mstr'")
    f = f.rename(columns={"Parent Menu_Mstr": "Parent Menu"})
    f["_KEY"] = norm_keyframe(f, ["Parent Menu", "Function Name"])[["Parent Menu","Function Name"]].agg("||".join, axis=1)

    # Suffix columns (AS-IS)
    fg_inc = f"Include In Updates_{SUFFIX}"
    fg_lvl = f"Security Level_{SUFFIX}"
    if fg_inc not in f.columns:
        raise SystemExit(f"❌ Consolidated missing required column: {fg_inc}")

    keep_cols = ["_KEY", fg_inc] + ([fg_lvl] if fg_lvl in f.columns else [])
    f_ov = f[keep_cols].drop_duplicates("_KEY")

    # Merge
    merged = m.merge(f_ov, on="_KEY", how="left", indicator=True)

    # Compose final table — use canonical headers in output
    final_cols = []
    final = pd.DataFrame()

    # Keys / basics
    final["Parent Menu"]   = merged[pm_m] if pm_m in merged.columns else ""
    final["Function Name"] = merged[fn_m] if fn_m in merged.columns else ""
    final_cols += ["Parent Menu", "Function Name"]

    # JM level
    if "JM_Lvl_num" in merged.columns:
        final["JM_Lvl_num"] = merged["JM_Lvl_num"]
    else:
        final["JM_Lvl_num"] = ""
    final_cols.append("JM_Lvl_num")

    # Include/Update from Master into canonical output names
    final["Include In Update"] = merged[m_inc_col] if (m_inc_col and m_inc_col in merged.columns) else ""
    final_cols.append("Include In Update")

    final["Update Value"] = merged[m_upd_col] if (m_upd_col and m_upd_col in merged.columns) else ""
    final_cols.append("Update Value")

    # Program columns (canonical headers) from Master
    for canon in PROGRAM_COLS:
        actual = prog_res.get(canon, None)
        final[canon] = merged[actual] if (actual and actual in merged.columns) else ""
        final_cols.append(canon)

    # Consolidated suffix fields (as-is)
    final[fg_inc] = merged.get(fg_inc, "")
    final_cols.append(fg_inc)
    if fg_lvl in merged.columns:
        final[fg_lvl] = merged[fg_lvl]
        final_cols.append(fg_lvl)

    # Suffix + flag
    final["Suffix"] = SUFFIX
    final["Match_Flag"] = merged["_merge"].map({"both":"MATCH","left_only":"NO_MATCH","right_only":"NO_MATCH"})
    final_cols += ["Suffix", "Match_Flag"]

    # Reorder and write
    final = final.reindex(columns=final_cols)

    with pd.ExcelWriter(out_file, engine="openpyxl") as xlw:
        final.to_excel(xlw, sheet_name="Functions_Recon", index=False)

    print(f"✅ Written: {out_file}")

if __name__ == "__main__":
    main()
