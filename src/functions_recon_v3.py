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
    Return a mapping {wanted_name -> actual_df_column} using
    case-insensitive match with spaces/underscores normalized.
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
            # try relaxed: collapse multiple spaces, remove punctuation
            w_rel = re.sub(r"[^\w ]", "", w_norm)
            found = None
            for k, v in actual_map.items():
                k_rel = re.sub(r"[^\w ]", "", k)
                if k_rel == w_rel:
                    found = v; break
            if found:
                out[w] = found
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

    # Resolve Master columns (tolerant)
    master_wanted = [
        "Parent Menu",
        "Function Name",
        "JM_Lvl_num",
        "Include In Update",   # may actually be "Include_In_Update"
        "Update Value"
    ]
    m_resolved = col_resolver(m, master_wanted)
    print("ℹ️ Master column resolution:", m_resolved)

    # Keys
    pm_m = m_resolved.get("Parent Menu", "Parent Menu")
    fn_m = m_resolved.get("Function Name", "Function Name")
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
    need_fg = [fg_inc]
    for c in need_fg:
        if c not in f.columns:
            raise SystemExit(f"❌ Consolidated missing required column: {c}")

    keep_cols = ["_KEY", fg_inc] + ([fg_lvl] if fg_lvl in f.columns else [])
    f_ov = f[keep_cols].drop_duplicates("_KEY")

    # Merge
    merged = m.merge(f_ov, on="_KEY", how="left", indicator=True)

    # Compose final table (copy master values from resolved columns)
    final = pd.DataFrame()
    # Master fields
    final["Parent Menu"]   = merged[m_resolved.get("Parent Menu", pm_m)] if pm_m in merged.columns else ""
    final["Function Name"] = merged[m_resolved.get("Function Name", fn_m)] if fn_m in merged.columns else ""
    if "JM_Lvl_num" in m_resolved and m_resolved["JM_Lvl_num"] in merged.columns:
        final["JM_Lvl_num"] = merged[m_resolved["JM_Lvl_num"]]
    else:
        final["JM_Lvl_num"] = ""
    if "Include In Update" in m_resolved and m_resolved["Include In Update"] in merged.columns:
        final["Include In Update"] = merged[m_resolved["Include In Update"]]
    elif "Include_In_Update" in m.columns:
        final["Include In Update"] = merged["Include_In_Update"]
    else:
        final["Include In Update"] = ""
    if "Update Value" in m_resolved and m_resolved["Update Value"] in merged.columns:
        final["Update Value"] = merged[m_resolved["Update Value"]]
    else:
        final["Update Value"] = ""

    # Consolidated suffix fields (as-is)
    final[fg_inc] = merged.get(fg_inc, "")
    if fg_lvl in merged.columns:
        final[fg_lvl] = merged[fg_lvl]

    # Suffix + flag
    final["Suffix"] = SUFFIX
    final["Match_Flag"] = merged["_merge"].map({"both":"MATCH","left_only":"NO_MATCH","right_only":"NO_MATCH"})

    # Write
    with pd.ExcelWriter(out_file, engine="openpyxl") as xlw:
        final.to_excel(xlw, sheet_name="Functions_Recon", index=False)

    print(f"✅ Written: {out_file}")

if __name__ == "__main__":
    main()
