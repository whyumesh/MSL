# -*- coding: utf-8 -*-
"""
run_hierarchy_only_all_divisions.py

Build a hierarchy-only extract (ALL divisions, doctor-only) fast, returning exactly:
  ZBM code, ZBM name, ABM code, ABM name, Territory Code, Full Name,
  Division, User: Alias, Account Record Type, Assignment, Account ID_18,
  Account Name, Account: Customer Code, Status

Data sources:
  - Assignment__c (filters: Account_Type__c='Doctor', Today_Status__c=True)
  - Territory_States__c (for parent walk: Territory -> Area -> Zone + holder names)

Key points:
  - Minimal SOQL (only fields needed)
  - No inline SOQL comments
  - All divisions by default (no division IN clause). Optional --divisions filter.
  - CSV by default (faster, avoids Excel row limit). Optional XLSX with auto chunking.

Environment variables (.env or OS env):
  SF_USERNAME, SF_PASSWORD, optional SF_TOKEN, optional SF_DOMAIN ('test' for sandbox)

Examples:
  python run_hierarchy_only_all_divisions.py --out ./output
  python run_hierarchy_only_all_divisions.py --out ./output --xlsx
  python run_hierarchy_only_all_divisions.py --out ./output --divisions 28 30 35 42 --xlsx
"""

from __future__ import annotations

import argparse
import os
from typing import List, Optional

import numpy as np
import pandas as pd
from simple_salesforce import Salesforce


# -------------------------
# Env + Salesforce helpers
# -------------------------
def load_env_from_same_dir(env_filename: str = ".env") -> None:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    env_path = os.path.join(script_dir, env_filename)
    if not os.path.exists(env_path):
        return
    try:
        from dotenv import load_dotenv  # type: ignore
        load_dotenv(env_path, override=True)
    except Exception:
        # Minimal fallback parser
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                os.environ[k.strip()] = v.strip().strip('"').strip("'")


def sf_login() -> Salesforce:
    load_env_from_same_dir()  # allow .env in the script folder
    username = os.environ.get("SF_USERNAME")
    password = os.environ.get("SF_PASSWORD")
    token = os.environ.get("SF_TOKEN", "")
    domain = os.environ.get("SF_DOMAIN")  # e.g., 'test' for sandbox
    if not username or not password:
        raise RuntimeError("Missing SF credentials. Set SF_USERNAME and SF_PASSWORD in environment/.env")
    kw = {"username": username, "password": password, "security_token": token}
    if domain:
        kw["domain"] = domain
    return Salesforce(**kw)


def fetch_df(sf: Salesforce, soql: str) -> pd.DataFrame:
    res = sf.query_all(soql)
    df = pd.json_normalize(res.get("records", []))
    if df.empty:
        return df
    # Drop Salesforce meta fields
    df = df.loc[:, ~df.columns.str.contains("attributes.type", na=False)]
    df = df.loc[:, ~df.columns.str.contains("attributes.url", na=False)]
    return df.reset_index(drop=True)


# -------------------------
# Helpers
# -------------------------
def quote_list(values: List[str]) -> str:
    return "'" + "','".join(str(v) for v in values) + "'"


def standardize_code(series: pd.Series) -> pd.Series:
    return (
        series.astype(str)
        .str.strip()
        .str.upper()
        .str.replace(r"\s+", "", regex=True)
        .replace({"NAN": np.nan, "NONE": np.nan, "": np.nan})
    )


def write_large_df_to_excel(path: str, df: pd.DataFrame, sheet_base: str = "Hierarchy", chunk_size: int = 1_000_000):
    """
    Write df to XLSX. If rows exceed Excel's 1,048,576-row limit, split into multiple sheets.
    """
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        if len(df) <= 1_048_576:
            df.to_excel(writer, sheet_name=sheet_base, index=False)
            return
        n = len(df)
        start = 0
        part = 1
        while start < n:
            end = min(start + chunk_size, n)
            df.iloc[start:end].to_excel(writer, sheet_name=f"{sheet_base}_{part}", index=False)
            start = end
            part += 1


# -------------------------
# SOQL builders (division filter optional)
# -------------------------
def build_assignment_soql(divisions: Optional[List[str]] = None, recordtype_name: Optional[str] = None) -> str:
    """
    Minimal Assignment__c pull for the 14 columns.
    - Always filters Account_Type__c='Doctor' and Today_Status__c=True.
    - Optionally filters Account Record Type by name if recordtype_name is provided.
    - Division filter is optional; if omitted -> all divisions.
    """
    where_parts = [
        "Account_Type__c = 'Doctor'",
        "Today_Status__c = TRUE",
    ]
    if recordtype_name:
        where_parts.append(f"Account__r.RecordType.Name = '{recordtype_name}'")
    if divisions and len(divisions) > 0:
        div_x = quote_list(divisions)
        where_parts.append(f"Patch__r.Target__r.User__r.Division IN ({div_x})")
    where_clause = " WHERE " + " AND ".join(where_parts)

    # Only select fields needed for the final 14 columns
    soql = f"""
    SELECT
      Patch__r.Target__r.User__r.Division,
      Patch__r.Target__r.User__r.Alias,
      Patch__r.Target__r.User__r.Name,
      Territory_Code__c,
      Account__r.RecordType.Name,
      Name,
      Account__r.CASESAFEID_ID__c,
      Account__r.Name,
      Account__r.Customer_Code__c,
      Status__c
    FROM Assignment__c
    {where_clause}
    ORDER BY Territory_Code__c
    """.strip()
    return soql


def build_userdetails_soql_min() -> str:
    """
    Minimal Territory_States__c pull for ABM/ZBM derivation:
      - Name                 -> Territory code
      - Target__r.Parent_Territory__c -> Parent (Area or Zone)
      - Target__r.User__r.Name -> Territory holder name (TBM/ABM/ZBM depending on level)
    """
    return """
    SELECT
      Name,
      Target__r.Parent_Territory__c,
      Target__r.User__r.Name
    FROM Territory_States__c
    WHERE Target__r.User__r.IsActive = TRUE
    """.strip()


# -------------------------
# Hierarchy enrichment
# -------------------------
def normalize_userdetails_min(raw: pd.DataFrame) -> pd.DataFrame:
    """
    Keep and normalize only what's needed for ABM/ZBM parent walk.
    """
    df = raw.rename(columns={
        "Name": "Territory",
        "Target__r.Parent_Territory__c": "Parent Territory",
        "Target__r.User__r.Name": "Employee Name",
    }).copy()
    keep = [c for c in ["Territory", "Parent Territory", "Employee Name"] if c in df.columns]
    df = df.loc[:, keep].drop_duplicates().copy()

    if "Territory" in df.columns:
        df["_TerritoryKey"] = standardize_code(df["Territory"])
    if "Parent Territory" in df.columns:
        df["_ParentKey"] = standardize_code(df["Parent Territory"])
    return df


def enrich_hierarchy(base: pd.DataFrame, userDetails: pd.DataFrame) -> pd.DataFrame:
    """
    Derive ABM/ZBM codes & names via two-level parent walk:
      Territory (TBM) -> Area (parent) -> Zone (parent of area).
    Names for Area & Zone holders become ABM name / ZBM name respectively.
    """
    res = base.copy()
    if "Territory Code" in res.columns:
        res["Territory Code"] = (
            res["Territory Code"].astype(str).str.replace(";", "", regex=False).str.strip()
        )

    # Territory -> Area (parent)
    res = res.merge(
        userDetails[["Territory", "Parent Territory"]].drop_duplicates(),
        left_on="Territory Code", right_on="Territory", how="left"
    ).drop(columns="Territory", errors="ignore").rename(columns={"Parent Territory": "ABM code"})

    # Area -> ABM Name
    res = res.merge(
        userDetails[["Territory", "Employee Name"]].drop_duplicates(),
        left_on="ABM code", right_on="Territory", how="left"
    ).drop(columns="Territory", errors="ignore").rename(columns={"Employee Name": "ABM name"})

    # Area -> Zone (parent of area)
    res = res.merge(
        userDetails[["Territory", "Parent Territory"]].drop_duplicates(),
        left_on="ABM code", right_on="Territory", how="left"
    ).drop(columns="Territory", errors="ignore").rename(columns={"Parent Territory": "ZBM code"})

    # Zone -> ZBM Name
    res = res.merge(
        userDetails[["Territory", "Employee Name"]].drop_duplicates(),
        left_on="ZBM code", right_on="Territory", how="left"
    ).drop(columns="Territory", errors="ignore").rename(columns={"Employee Name": "ZBM name"})

    # Final column order (exactly the 14 fields required)
    final_cols = [
        "ZBM code", "ZBM name", "ABM code", "ABM name",
        "Territory Code", "Full Name", "Division", "User: Alias",
        "Account Record Type", "Assignment", "Account ID_18",
        "Account Name", "Account: Customer Code", "Status",
    ]
    # Make sure all required columns exist, even if empty (robustness)
    for c in final_cols:
        if c not in res.columns:
            res[c] = np.nan
    return res[final_cols].copy()


# -------------------------
# CLI
# -------------------------
def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Hierarchy-only export (ALL divisions, doctor-only)")
    p.add_argument("--out", required=False, default="./output", help="Output folder")
    p.add_argument("--divisions", nargs="+", required=False, default=None,
                   help="Optional division filter. Omit for ALL divisions.")
    p.add_argument("--recordtype-name", required=False, default=None,
                   help="Optional: Narrow by Account Record Type name (e.g., 'Doctor').")
    p.add_argument("--xlsx", action="store_true", help="Write Excel instead of CSV (auto multi-sheet)")
    p.add_argument("--xlsx-chunk-size", type=int, default=1_000_000, help="Rows per sheet when splitting XLSX")
    return p.parse_args(argv)


# -------------------------
# Main
# -------------------------
def main(argv=None) -> int:
    args = parse_args(argv)

    # Connect
    print("Connecting to Salesforce (.env / environment vars)...")
    sf = sf_login()

    # Fetch Assignment rows (doctor-only, Today_Status__c=TRUE, optional RecordType.Name, optional Division filter)
    print("Fetching Assignment__c (doctor-only; all divisions unless filtered)...")
    a_soql = build_assignment_soql(divisions=args.divisions, recordtype_name=args.recordtype_name)
    a_raw = fetch_df(sf, a_soql)
    print(f"Assignment rows fetched: {len(a_raw)}")

    if a_raw.empty:
        os.makedirs(args.out, exist_ok=True)
        empty_path = os.path.join(args.out, "Hierarchy_Assignment_Doctor_AllDivisions.csv" if not args.xlsx
                                  else "Hierarchy_Assignment_Doctor_AllDivisions.xlsx")
        if args.xlsx:
            with pd.ExcelWriter(empty_path, engine="openpyxl") as writer:
                pd.DataFrame().to_excel(writer, sheet_name="Hierarchy", index=False)
        else:
            pd.DataFrame().to_csv(empty_path, index=False, encoding="utf-8-sig")
        print("No data returned. Wrote:", empty_path)
        return 0

    # Rename Assignment fields to your final names
    rename_map = {
        "Patch__r.Target__r.User__r.Division": "Division",
        "Patch__r.Target__r.User__r.Alias": "User: Alias",
        "Patch__r.Target__r.User__r.Name": "Full Name",
        "Territory_Code__c": "Territory Code",
        "Account__r.RecordType.Name": "Account Record Type",
        "Name": "Assignment",
        "Account__r.CASESAFEID_ID__c": "Account ID_18",
        "Account__r.Name": "Account Name",
        "Account__r.Customer_Code__c": "Account: Customer Code",
        "Status__c": "Status",
    }
    base = a_raw.rename(columns=rename_map)[list(rename_map.values())].copy()

    # Fetch lean user details for hierarchy walk
    print("Fetching Territory_States__c (lean for hierarchy)...")
    u_soql = build_userdetails_soql_min()
    u_raw = fetch_df(sf, u_soql)
    print(f"userDetails rows fetched: {len(u_raw)}")
    userDetails = normalize_userdetails_min(u_raw)

    # Enrich hierarchy
    final_df = enrich_hierarchy(base, userDetails)

    # Output
    os.makedirs(args.out, exist_ok=True)
    if args.xlsx:
        out_path = os.path.join(args.out, "Hierarchy_Assignment_Doctor_AllDivisions.xlsx")
        write_large_df_to_excel(out_path, final_df, sheet_base="Hierarchy", chunk_size=args.xlsx_chunk_size)
        print("✅ Done:", out_path)
    else:
        out_csv = os.path.join(args.out, "Hierarchy_Assignment_Doctor_AllDivisions.csv")
        final_df.to_csv(out_csv, index=False, encoding="utf-8-sig")
        print("✅ Done:", out_csv)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())