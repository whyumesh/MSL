#!/usr/bin/env python3
"""
ABM vs DCR Coverage — Quarterly (Multiple DCR files)
"""

import pandas as pd
import numpy as np

# -------------------- USER CONFIG --------------------

# ✅ Division to report
TARGET_DIVISION = "33"

# ✅ List ALL DCR junction files for the quarter (order does not matter)
DCR_FILES = [
    r"Y:\2026\Umesh Pawar\MSL report\DCR\06 Apr 2026\DCR Report AIL Jan.csv",
    r"Y:\2026\Umesh Pawar\MSL report\DCR\06 Apr 2026\DCR Report AIL Feb.csv",
    r"Y:\2026\Umesh Pawar\MSL report\DCR\06 Apr 2026\DCR Report AIL Mar.csv",
]

# ABM input / output files
ABM_FILE = "Y:\2026\Umesh Pawar\MSL report\output\06 Apr 2026\ABM_MSL_report_with_CustomerCode.csv"
ABM_ALIAS_COL = "ABM MSL: Owner Alias"
ABM_CODE_COL = "Account: Customer Code"

DCR_ALIAS_COL = "User: Alias"
DCR_CODE_COL = "Account: Customer Code"
DCR_DIVISION_COL = "Division"

# -------------------- HELPERS --------------------
def read_csv_robust(path, usecols=None):
    encodings = ["utf-8-sig", "utf-8", "cp1252", "latin1"]
    for enc in encodings:
        try:
            return pd.read_csv(
                path,
                dtype=str,
                engine="python",
                encoding=enc,
                encoding_errors="replace",
                usecols=usecols,
            )
        except Exception:
            continue
    raise RuntimeError(f"❌ Cannot read file: {path}")


def clean_series(s: pd.Series) -> pd.Series:
    return (
        s.astype(str)
         .str.strip()
         .replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "<NA>": np.nan})
    )

# -------------------- MAIN --------------------
def main():
    print(f"📌 Division selected: {TARGET_DIVISION}")
    print("📄 DCR files used for quarter:")
    for f in DCR_FILES:
        print(f"   - {f}")

    # ---- Load ABM ----
    abm = read_csv_robust(ABM_FILE)
    abm[ABM_ALIAS_COL] = clean_series(abm[ABM_ALIAS_COL])
    abm[ABM_CODE_COL] = clean_series(abm[ABM_CODE_COL])

    # ---- Load and COMBINE all DCR files ----
    dcr_frames = []

    for path in DCR_FILES:
        dcr_month = read_csv_robust(
            path,
            usecols=[DCR_DIVISION_COL, DCR_ALIAS_COL, DCR_CODE_COL],
        )
        dcr_frames.append(dcr_month)

    dcr_all = pd.concat(dcr_frames, ignore_index=True)

    dcr_all[DCR_DIVISION_COL] = clean_series(dcr_all[DCR_DIVISION_COL])
    dcr_all[DCR_ALIAS_COL] = clean_series(dcr_all[DCR_ALIAS_COL])
    dcr_all[DCR_CODE_COL] = clean_series(dcr_all[DCR_CODE_COL])

    print(f"✅ Total DCR rows (all months): {len(dcr_all)}")

    # ✅ Filter by Division
    dcr_div = dcr_all[dcr_all[DCR_DIVISION_COL] == TARGET_DIVISION]

    print(f"✅ DCR rows after Division filter: {len(dcr_div)}")

    if dcr_div.empty:
        print("❌ No DCR data found for this division in the quarter.")
        return

    # ✅ Build unique DCR keys (prevents double counting across months)
    dcr_keys = (
        dcr_div[[DCR_ALIAS_COL, DCR_CODE_COL]]
        .dropna()
        .drop_duplicates()
    )

    print(f"🔑 Unique DCR keys (quarter): {len(dcr_keys)}")

    # ---- Match ABM vs DCR ----
    merged = abm.merge(
        dcr_keys.assign(_met_in_dcr=1),
        how="left",
        left_on=[ABM_ALIAS_COL, ABM_CODE_COL],
        right_on=[DCR_ALIAS_COL, DCR_CODE_COL],
    )

    merged["_met_in_dcr"] = merged["_met_in_dcr"].fillna(0).astype(int)

    # ---- Counts ----
    assigned_counts = (
        merged.dropna(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .drop_duplicates(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .groupby(ABM_ALIAS_COL)[ABM_CODE_COL]
        .nunique()
        .rename("ABM_Assigned_CustomerCode_Count")
    )

    met_counts = (
        merged[merged["_met_in_dcr"] == 1]
        .dropna(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .drop_duplicates(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .groupby(ABM_ALIAS_COL)[ABM_CODE_COL]
        .nunique()
        .rename("DCR_Met_Matched_ABM_CustomerCode_Count")
    )

    # ---- Final Output ----
    out = merged.merge(assigned_counts, left_on=ABM_ALIAS_COL, right_index=True, how="left")
    out = out.merge(met_counts, left_on=ABM_ALIAS_COL, right_index=True, how="left")

    out["ABM_Assigned_CustomerCode_Count"] = out["ABM_Assigned_CustomerCode_Count"].fillna(0).astype(int)
    out["DCR_Met_Matched_ABM_CustomerCode_Count"] = out["DCR_Met_Matched_ABM_CustomerCode_Count"].fillna(0).astype(int)

    out["Coverage %"] = np.where(
        out["ABM_Assigned_CustomerCode_Count"] > 0,
        (out["DCR_Met_Matched_ABM_CustomerCode_Count"]
         / out["ABM_Assigned_CustomerCode_Count"]) * 100,
        0.0
    ).round(2).clip(upper=100)

    out.to_csv(OUT_FILE, index=False, encoding="utf-8-sig")

    print(f"✅ Quarterly report generated: {OUT_FILE}")
    print(f"📊 Output rows: {len(out)}")

if __name__ == "__main__":
    main()