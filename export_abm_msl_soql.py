# -*- coding: utf-8 -*-
"""
export_abm_msl_soql.py

--> python export_abm_msl_soql.py --out ./output

Exports the ABM MSL report from Assignment__c with:
  - "ABM MSL: Owner Alias" = ABM code  (derived via territory hierarchy)
  - "ABM MSL: Owner Name"  = ABM name  (derived via territory hierarchy)
  - "Target: Name"         = territory code (e.g., IT0xxxxx)
  - "Target: Owner Name"   = TBM name
  - "Account: Customer Code" included
  - "ABM MSL: Type"        = "ABM"
Filters: ABM_MSL__c = TRUE AND Today_Status__c = TRUE (default).
"""

from __future__ import annotations
import argparse
import os
from typing import Optional

import numpy as np
import pandas as pd
from simple_salesforce import Salesforce


# -------------------- ENV + LOGIN --------------------
def load_env_from_same_dir(env_filename: str = ".env") -> None:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    env_path = os.path.join(script_dir, env_filename)
    if not os.path.exists(env_path):
        return
    try:
        from dotenv import load_dotenv  # type: ignore
        load_dotenv(env_path, override=True)
    except Exception:
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                os.environ[k.strip()] = v.strip().strip('"').strip("'")


def sf_login() -> Salesforce:
    load_env_from_same_dir()
    username = os.environ.get("SF_USERNAME")
    password = os.environ.get("SF_PASSWORD")
    token = os.environ.get("SF_TOKEN", "")
    domain = os.environ.get("SF_DOMAIN")  # 'test' for sandbox, omit for prod
    if not username or not password:
        raise RuntimeError("Missing SF credentials. Set SF_USERNAME and SF_PASSWORD in .env or env.")
    kwargs = {"username": username, "password": password, "security_token": token}
    if domain:
        kwargs["domain"] = domain
    return Salesforce(**kwargs)


# -------------------- IO HELPERS --------------------
def fetch_df(sf: Salesforce, soql: str) -> pd.DataFrame:
    res = sf.query_all(soql)
    df = pd.json_normalize(res.get("records", []))
    if df.empty:
        return df
    df = df.loc[:, ~df.columns.str.contains("attributes.type", na=False)]
    df = df.loc[:, ~df.columns.str.contains("attributes.url", na=False)]
    return df.reset_index(drop=True)


def write_large_df_to_excel(path: str, df: pd.DataFrame, sheet_base: str = "ABM_MSL", chunk_size: int = 1_000_000):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        if len(df) <= 1_048_576:
            df.to_excel(writer, sheet_name=sheet_base, index=False)
            return
        n = len(df)
        start, part = 0, 1
        while start < n:
            end = min(start + chunk_size, n)
            df.iloc[start:end].to_excel(writer, sheet_name=f"{sheet_base}_{part}", index=False)
            start, part = end, part + 1


# -------------------- SOQL (clean; no inline comments) --------------------
def build_assignments_soql(created_from: Optional[str], created_to: Optional[str]) -> str:
    where_parts = ["ABM_MSL__c = TRUE", "Today_Status__c = TRUE"]
    if created_from:
        where_parts.append(f"CreatedDate >= {created_from}T00:00:00Z")
    if created_to:
        where_parts.append(f"CreatedDate <= {created_to}T23:59:59Z")
    where_clause = " WHERE " + " AND ".join(where_parts)

    return f"""
    SELECT
      Target__r.Name,
      Target__r.Owner.Name,
      Name,
      Account__r.Name,
      Account__r.Customer_Code__c,
      Status__c,
      ABM_MSL__c,
      CreatedDate,
      CreatedBy.Alias
    FROM Assignment__c
    {where_clause}
    ORDER BY CreatedDate DESC
    """.strip()


def build_userdetails_soql() -> str:
    # Build a lean hierarchy map from Territory_States__c:
    # - Name                        -> Territory code
    # - Target__r.Parent_Territory__c -> Parent (Area) territory code
    # - Target__r.User__r.Name        -> Holder name (TBM/ABM/ZBM depending on the level)
    # - Target__r.User__r.Alias       -> Holder alias (employee code)
    return """
    SELECT
      Name,
      Target__r.Parent_Territory__c,
      Target__r.User__r.Name,
      Target__r.User__r.Alias
    FROM Territory_States__c
    WHERE Target__r.User__r.IsActive = TRUE
    """.strip()


# -------------------- CLI --------------------
def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Export ABM MSL report WITH ABM Owner + Account Customer Code")
    p.add_argument("--out", default="./output", help="Output folder")
    p.add_argument("--xlsx", action="store_true", help="Write Excel instead of CSV (auto multi-sheet if large)")
    p.add_argument("--xlsx-chunk-size", type=int, default=1_000_000)
    p.add_argument("--created-from", default=None, help="Filter CreatedDate from (YYYY-MM-DD)")
    p.add_argument("--created-to", default=None, help="Filter CreatedDate to (YYYY-MM-DD)")
    return p.parse_args(argv)


# -------------------- MAIN --------------------
def main(argv=None) -> int:
    args = parse_args(argv)
    print("Connecting to Salesforce...")
    sf = sf_login()

    print("Running ABM MSL SOQL on Assignment__c...")
    a_soql = build_assignments_soql(args.created_from, args.created_to)
    a_raw = fetch_df(sf, a_soql)
    print(f"Assignment rows fetched: {len(a_raw)}")

    if a_raw.empty:
        os.makedirs(args.out, exist_ok=True)
        empty_cols = [
            "ABM MSL: Owner Alias","ABM MSL: Owner Name","Target: Name","Target: Owner Name",
            "Customer Plan: Assignment","Account","Account: Customer Code","Status",
            "ABM MSL: Type","ABM MSL: Status","ABM MSL","ABM MSL: Created Date","ABM MSL: Created Alias"
        ]
        out_df = pd.DataFrame(columns=empty_cols)
        out_path = os.path.join(args.out, "ABM_MSL_report_with_CustomerCode.xlsx" if args.xlsx else "ABM_MSL_report_with_CustomerCode.csv")
        if args.xlsx:
            write_large_df_to_excel(out_path, out_df, sheet_base="ABM_MSL", chunk_size=args.xlsx_chunk_size)
        else:
            out_df.to_csv(out_path, index=False, encoding="utf-8-sig")
        print("No data. Wrote:", out_path)
        return 0

    # Base (Assignment) → friendly captions (excluding ABM columns for now)
    base = a_raw.rename(columns={
        "Target__r.Name": "Target: Name",
        "Target__r.Owner.Name": "Target: Owner Name",
        "Name": "Customer Plan: Assignment",
        "Account__r.Name": "Account",
        "Account__r.Customer_Code__c": "Account: Customer Code",
        "Status__c": "Status",
        "ABM_MSL__c": "ABM MSL",
        "CreatedDate": "ABM MSL: Created Date",
        "CreatedBy.Alias": "ABM MSL: Created Alias",
    })

    # Fallback: if "Target: Owner Name" is missing, we'll fill it later from the hierarchy map.

    # Build hierarchy map from Territory_States__c
    print("Fetching Territory_States__c for hierarchy map...")
    u_raw = fetch_df(sf, build_userdetails_soql())
    if u_raw.empty:
        raise RuntimeError("Territory_States__c returned no rows; cannot derive ABM owner.")

    # Normalize map
    # Territory record (child)
    terr_map = u_raw.rename(columns={
        "Name": "Territory",
        "Target__r.Parent_Territory__c": "Parent Territory",
        "Target__r.User__r.Name": "Holder Name",
        "Target__r.User__r.Alias": "Holder Alias",
    }).drop_duplicates()

    # 1) Target territory -> Parent Area (ABM code)
    base = base.merge(
        terr_map[["Territory", "Parent Territory"]],
        left_on="Target: Name", right_on="Territory", how="left"
    ).drop(columns=["Territory"])

    base.rename(columns={"Parent Territory": "ABM code"}, inplace=True)

    # 2) Parent Area (ABM code) -> ABM Holder (alias + name)
    abm_lookup = terr_map[["Territory", "Holder Name", "Holder Alias"]].drop_duplicates()
    base = base.merge(
        abm_lookup,
        left_on="ABM code", right_on="Territory", how="left"
    ).drop(columns=["Territory"])

    base.rename(columns={
        "Holder Alias": "ABM MSL: Owner Alias",
        "Holder Name":  "ABM MSL: Owner Name",
    }, inplace=True)

    # Fill "Target: Owner Name" if blank using target territory holder (TBM) from the same map
    tbm_lookup = terr_map[["Territory", "Holder Name"]].drop_duplicates()
    base = base.merge(
        tbm_lookup.rename(columns={"Holder Name": "TBM Name Fallback"}),
        left_on="Target: Name", right_on="Territory", how="left"
    ).drop(columns=["Territory"])
    if "Target: Owner Name" in base.columns:
        base["Target: Owner Name"] = base["Target: Owner Name"].fillna(base["TBM Name Fallback"])
        base.drop(columns=["TBM Name Fallback"], inplace=True)
    else:
        base.rename(columns={"TBM Name Fallback": "Target: Owner Name"}, inplace=True)

    # “ABM MSL: Type” and “ABM MSL: Status”
    base["ABM MSL: Type"] = "ABM"
    if "ABM MSL: Status" not in base.columns:
        base["ABM MSL: Status"] = base["Status"]

    # Final column order
    final_cols = [
        "ABM MSL: Owner Alias",
        "ABM MSL: Owner Name",
        "Target: Name",
        "Target: Owner Name",
        "Customer Plan: Assignment",
        "Account",
        "Account: Customer Code",
        "Status",
        "ABM MSL: Type",
        "ABM MSL: Status",
        "ABM MSL",
        "ABM MSL: Created Date",
        "ABM MSL: Created Alias",
    ]
    for c in final_cols:
        if c not in base.columns:
            base[c] = np.nan
    out_df = base[final_cols].copy()

    # Write
    os.makedirs(args.out, exist_ok=True)
    if args.xlsx:
        out_path = os.path.join(args.out, "ABM_MSL_report_with_CustomerCode.xlsx")
        write_large_df_to_excel(out_path, out_df, sheet_base="ABM_MSL", chunk_size=args.xlsx_chunk_size)
    else:
        out_path = os.path.join(args.out, "ABM_MSL_report_with_CustomerCode.csv")
        out_df.to_csv(out_path, index=False, encoding="utf-8-sig")

    print("✅ Done:", out_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())