#!/usr/bin/env python3
"""
ABM vs DCR Coverage with Division-based filtering from DCR Junction.
"""

import pandas as pd
import numpy as np

# -------------------- USER CONFIG --------------------
# ✅ Set division number here (matches DCR 'Division' column)
TARGET_DIVISION = "33"

# ✅ Set path to NEW DCR Junction file
DCR_FILE_PATH = r"DCR Report AIL Mar.csv"

# ABM input / output files
ABM_FILE = "ABM_MSL_report_with_CustomerCode.csv"
OUT_FILE = "ABM_MSL_with_DCR_Division_Filtered_Coverage.csv"

# Column names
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
                usecols=usecols
            )
        except Exception:
            continue
    raise RuntimeError(f"Cannot read file: {path}")


def clean_series(s: pd.Series) -> pd.Series:
    return (
        s.astype(str)
         .str.strip()
         .replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "<NA>": np.nan})
    )

# -------------------- MAIN --------------------
def main():
    print(f"📌 Using Division: {TARGET_DIVISION}")
    print(f"📄 DCR source file: {DCR_FILE_PATH}")

    # ---- Load ABM ----
    abm = read_csv_robust(ABM_FILE)
    abm[ABM_ALIAS_COL] = clean_series(abm[ABM_ALIAS_COL])
    abm[ABM_CODE_COL] = clean_series(abm[ABM_CODE_COL])

    # ---- Load DCR (ONLY required columns) ----
    dcr = read_csv_robust(
        DCR_FILE_PATH,
        usecols=[DCR_DIVISION_COL, DCR_ALIAS_COL, DCR_CODE_COL]
    )

    dcr[DCR_DIVISION_COL] = clean_series(dcr[DCR_DIVISION_COL])
    dcr[DCR_ALIAS_COL] = clean_series(dcr[DCR_ALIAS_COL])
    dcr[DCR_CODE_COL] = clean_series(dcr[DCR_CODE_COL])

    # ✅ FILTER DCR BY DIVISION
    dcr_div = dcr[dcr[DCR_DIVISION_COL] == TARGET_DIVISION]

    print(f"✅ DCR rows after Division filter: {len(dcr_div)}")

    if dcr_div.empty:
        print("❌ No DCR data found for this division.")
        return

    # ---- Build DCR KEY SET ----
    dcr_keys = (
        dcr_div[[DCR_ALIAS_COL, DCR_CODE_COL]]
        .dropna()
        .drop_duplicates()
    )

    # ---- Match ABM against DCR ----
    merged = abm.merge(
        dcr_keys.assign(_met_in_dcr=1),
        how="left",
        left_on=[ABM_ALIAS_COL, ABM_CODE_COL],
        right_on=[DCR_ALIAS_COL, DCR_CODE_COL],
    )

    merged["_met_in_dcr"] = merged["_met_in_dcr"].fillna(0).astype(int)

    # ---- Assigned counts ----
    assigned_counts = (
        merged.dropna(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .drop_duplicates(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .groupby(ABM_ALIAS_COL)[ABM_CODE_COL]
        .nunique()
        .rename("ABM_Assigned_CustomerCode_Count")
    )

    # ---- Met counts ----
    met_counts = (
        merged[merged["_met_in_dcr"] == 1]
        .dropna(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .drop_duplicates(subset=[ABM_ALIAS_COL, ABM_CODE_COL])
        .groupby(ABM_ALIAS_COL)[ABM_CODE_COL]
        .nunique()
        .rename("DCR_Met_Matched_ABM_CustomerCode_Count")
    )

    # ---- Final output ----
    out = merged.merge(assigned_counts, left_on=ABM_ALIAS_COL, right_index=True, how="left")
    out = out.merge(met_counts, left_on=ABM_ALIAS_COL, right_index=True, how="left")

    out["ABM_Assigned_CustomerCode_Count"] = out["ABM_Assigned_CustomerCode_Count"].fillna(0).astype(int)
    out["DCR_Met_Matched_ABM_CustomerCode_Count"] = out["DCR_Met_Matched_ABM_CustomerCode_Count"].fillna(0).astype(int)

    out["Coverage %"] = np.where(
        out["ABM_Assigned_CustomerCode_Count"] > 0,
        (out["DCR_Met_Matched_ABM_CustomerCode_Count"] / out["ABM_Assigned_CustomerCode_Count"]) * 100,
        0.0
    ).round(2).clip(upper=100)

    out.to_csv(OUT_FILE, index=False, encoding="utf-8-sig")

    print(f"✅ Output created: {OUT_FILE}")
    print(f"📊 Rows: {len(out)}")

if __name__ == "__main__":
    main()