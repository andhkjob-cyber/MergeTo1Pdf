#!/usr/bin/env python3
"""Break Billing Form Tier Pricing Description

Reads an Excel file, extracts tier pricing information from the tierPricingDesc
column, and writes parsed data to an output Excel file.

Input:  C:/TLT SSIS/ExternalData/PricingUpdate/BillingPricingForm.xls
Output: C:/TLT SSIS/ExternalData/PricingUpdate/BillingPricingForm_tierPricing.xls
"""

import re
import pandas as pd
import pyexcel as pe

def read_xls_via_com(file_path: str) -> pd.DataFrame:
    """Read .xls file using Excel COM interop and return a pandas DataFrame of the first sheet."""
    try:
        import win32com.client as win32
    except Exception as e:
        raise RuntimeError("pywin32 is required for COM fallback: install pywin32") from e

    excel = win32.Dispatch("Excel.Application")
    wb = None
    try:
        wb = excel.Workbooks.Open(file_path)
        ws = wb.Worksheets(1)
        used = ws.UsedRange
        data = list(used.Value)
        if not data:
            return pd.DataFrame()
        # If only one row, used.Value may be a scalar
        if not isinstance(data[0], (list, tuple)) and len(data) == 1:
            # single-cell sheet
            return pd.DataFrame([[data[0]]])
        headers = [str(h) for h in data[0]]
        rows = [list(r) for r in data[1:]]
        # Create DataFrame with object dtype to avoid automatic datetime/tz conversions
        return pd.DataFrame(rows, columns=headers, dtype=object)
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass
from pathlib import Path


# Configuration
INPUT_FILE = r"C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm.xls"
OUTPUT_FILE = r"C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm_tierPricing.xls"

# Supported currencies
CURRENCIES = ["HKD", "THB", "MOP", "RMB", "VND", "INR", "USD"]


def read_xls_file(file_path: str) -> pd.DataFrame:
    """Read .xls file using pyexcel and convert to pandas DataFrame."""
    sheet = pe.get_sheet(file_name=file_path)
    # Convert to list of lists
    data = sheet.to_array()
    if not data:
        return pd.DataFrame()
    # First row as header
    headers = data[0]
    rows = data[1:]
    return pd.DataFrame(rows, columns=headers)


def parse_tier_pricing_desc(tier_pricing_desc: str) -> list[dict]:
    """
    Parse the `tierPricingDesc` string following the specification in
    `BIllingForm/requirement_V1.md`.

    Rules implemented:
    - `tierHead1` is the text before the first `.`; parsing applies to text after
      the first `.` only.
    - After the first `.`, split on `;` to produce `subString1` segments.
    - Each `subString1` is either a no-charge format (contains "no charge") or
      a colon-delimited format: `tierN : rangeExpr : currencyAmount`.

    Returns a list of dicts with keys: tier, rangeFrom, rangeTo, unit1,
    currency, amount, tierHead1.
    """
    if not tier_pricing_desc or pd.isna(tier_pricing_desc):
        return []

    s = str(tier_pricing_desc).strip()

    # Extract tierHead1 (everything before first '.')
    tier_head1 = ""
    body = s
    if "." in s:
        parts = s.split(".", 1)
        tier_head1 = parts[0].strip()
        body = parts[1].strip()

    results = []
    previous_currency = None

    # Split on ';' to get subString1 entries
    sub_strings = [seg.strip() for seg in re.split(r";", body) if seg and seg.strip()]

    for sub in sub_strings:
        # Handle no-charge patterns like "No shipments no charge" or "0 shipments no charge"
        if re.search(r"no\s*charge", sub, re.IGNORECASE):
            # Try to capture unit (word before 'no charge')
            m = re.search(r"(?:0|no)\s+([A-Za-z0-9_\-]+)\s+no\s*charge", sub, re.IGNORECASE)
            if m:
                unit1 = m.group(1)
            else:
                # fallback: take first word
                tokens = sub.split()
                unit1 = tokens[1] if len(tokens) > 1 else ""

            results.append({
                "tier": "",
                "rangeFrom": "0",
                "rangeTo": "0",
                "unit1": unit1,
                "currency": "",
                "amount": "0",
                "tierHead1": tier_head1
            })
            continue

        # Otherwise expect colon-delimited parts
        parts = [p.strip() for p in re.split(r":", sub) if p is not None]
        if len(parts) < 3:
            # If not enough parts, skip
            continue

        tier_part = parts[0]
        range_part = parts[1]
        currency_part = parts[2]

        # Tier
        tier_match = re.search(r"tier\s*(\d+)", tier_part, re.IGNORECASE)
        tier = tier_match.group(1) if tier_match else ""

        # Range parsing
        range_from = ""
        range_to = ""
        unit1 = ""

        # Pattern: <from> - <to> <unit>
        m = re.search(r"(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s+(.+)$", range_part)
        if m:
            range_from = m.group(1)
            range_to = m.group(2)
            unit1 = m.group(3).strip()
        else:
            # Pattern: >= <from> <unit>  or > <from> <unit>
            m2 = re.search(r"^>=?\s*(\d+(?:\.\d+)?)\s+(.+)$", range_part)
            if m2:
                range_from = m2.group(1)
                range_to = ""
                unit1 = m2.group(2).strip()
            else:
                # Pattern: maybe starts with a number and unit (e.g., '1 shipment')
                m3 = re.search(r"^(\d+(?:\.\d+)?)\s+(.+)$", range_part)
                if m3:
                    range_from = m3.group(1)
                    range_to = m3.group(1)
                    unit1 = m3.group(2).strip()

        # Currency and amount
        currency = ""
        amount = ""
        cp = currency_part.strip()
        # Remove any leading ':' or whitespace
        cp = re.sub(r"^:+", "", cp).strip()

        for curr in CURRENCIES:
            if cp.upper().startswith(curr):
                currency = curr
                amount_str = cp[len(curr):].strip()
                # remove any leading spaces and commas in number
                amount = amount_str.replace(",", "")
                # strip any non-number trailing chars
                amount = re.sub(r"[^0-9\.\-]", "", amount)
                previous_currency = currency
                break

        results.append({
            "tier": tier,
            "rangeFrom": range_from,
            "rangeTo": range_to,
            "unit1": unit1,
            "currency": currency,
            "amount": amount,
            "tierHead1": tier_head1
        })

    return results


def main():
    print(f"Reading input file: {INPUT_FILE}")
    
    # Read input Excel file
    df = None
    try:
        df = read_xls_file(INPUT_FILE)
        if df.empty:
            raise ValueError("empty dataframe from pyexcel")
    except Exception as e:
        print(f"pyexcel read failed: {e}")
        try:
            print("Trying COM fallback reader...")
            df = read_xls_via_com(INPUT_FILE)
        except Exception as e2:
            print(f"COM fallback failed: {e2}")
            return
    
    print(f"Input file shape: {df.shape}")
    print(f"Columns: {list(df.columns)}")
    
    # Check if tierPricingDesc column exists
    if "tierPricingDesc" not in df.columns:
        print("Error: 'tierPricingDesc' column not found in input file")
        print(f"Available columns: {list(df.columns)}")
        return
    
    # Get VendorCode (column D, index 3) and BuyerCode (column F, index 5)
    # Using iloc for positional access
    vendor_code_col = df.iloc[:, 3] if df.shape[1] > 3 else pd.Series([""] * len(df))
    buyer_code_col = df.iloc[:, 5] if df.shape[1] > 5 else pd.Series([""] * len(df))
    
    # Process each row
    output_rows = []
    
    for idx, row in df.iterrows():
        tier_pricing_desc = row["tierPricingDesc"]
        vendor_code = vendor_code_col.iloc[idx] if idx < len(vendor_code_col) else ""
        buyer_code = buyer_code_col.iloc[idx] if idx < len(buyer_code_col) else ""
        
        parsed_tiers = parse_tier_pricing_desc(str(tier_pricing_desc))
        
        for tier_data in parsed_tiers:
            output_rows.append({
                "VendorCode": vendor_code,
                "BuyerCode": buyer_code,
                "Tier": tier_data["tier"],
                "rangeFrom": tier_data["rangeFrom"],
                "rangeTo": tier_data["rangeTo"],
                "Unit": tier_data.get("unit1", ""),
                "currency": tier_data["currency"],
                "Amount": tier_data["amount"],
                "TierHeader": tier_data["tierHead1"]
            })
    
    # Create output DataFrame
    output_df = pd.DataFrame(output_rows, columns=[
        "VendorCode", "BuyerCode", "Tier", "rangeFrom", "rangeTo", 
        "Unit", "currency", "Amount", "TierHeader"
    ])
    
    print(f"Output rows: {len(output_df)}")
    
    # Write output file (overwrite). Prefer .xls per spec; if the xlwt writer
    # is not available, fall back to writing .xlsx and notify the user.
    try:
        if str(OUTPUT_FILE).lower().endswith('.xls'):
            try:
                output_df.to_excel(OUTPUT_FILE, index=False, engine='xlwt')
                print(f"Output written to: {OUTPUT_FILE}")
            except Exception as write_err:
                # Fall back to .xlsx if .xls writer isn't available
                fallback = str(OUTPUT_FILE).rsplit('.', 1)[0] + '.xlsx'
                try:
                    output_df.to_excel(fallback, index=False)
                    print(f"xlwt not available; wrote XLSX fallback to: {fallback}")
                except Exception as e2:
                    print(f"Error writing fallback output file: {e2}")
        else:
            output_df.to_excel(OUTPUT_FILE, index=False)
            print(f"Output written to: {OUTPUT_FILE}")
    except Exception as e:
        print(f"Error writing output file: {e}")


if __name__ == "__main__":
    main()