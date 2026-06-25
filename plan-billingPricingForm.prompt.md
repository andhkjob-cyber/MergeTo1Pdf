# Billing Pricing Form - Tier Pricing Extraction Requirements

## Overview
Develop a Python program named **`breakBillingFormTierPricingDesc.py`** in the **`BillingForm`** folder to read all columns from an input Excel file and extract tier pricing information from the `tierPricingDesc` column.

## Input File
- **Location**: `C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm.xls`
- **Target Column**: `tierPricingDesc`

## Processing Logic

### 1. Extract Tier Header
- All string **before** delimiter `::` → save to variable `tierHead1`
- Only interpret string value **after** `::`

### 2. Parse Tier Pricing Data
Split string after `::` using delimiter `;` → each part called `subString1`

For each `subString1`, further split using delimiter `,` → called `substring2`

**Expected 3 substring2 per subString1:**

| Position | Format | Variables |
|----------|--------|-----------|
| 1st | `tier<N>` (N = integer) | `tier` |
| 2nd | **Format 1**: `<from> - <to> <Unit>` | `rangeFrom` = `<from>`, `rangeTo` = `<to>` |
| | **Format 2**: `> <from> <unit>` | `rangeFrom` = `<from>`, `rangeTo` = blank |
| 3rd | `<currency><amount>` | `currency` = HKD/THB/MOP/RMB/VND/INR/USD, `amount` = float (4 decimal places, may have `,` if >1000) |

### Example Input
```
tier1,0 ASN,RMB0; tier2,1-5 ASN, RMB217.62; tier3, 6-10 ASN, RMB435.24; tier4, 11-15 ASN, RMB652.86; tier5, 16-20 ASNs, RMB870.48; tier6, >20 ASN, RMB1,088.10
```

## Output File
- **Location**: `C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm_tierPricing.xls`
- **Behavior**: Overwrite existing file on each run
- **Format**: First row = header

| Column | Header | Source |
|--------|--------|--------|
| A | VendorCode | Input file Column D |
| B | BuyerCode | Input file Column F |
| C | Tier | Variable `tier` |
| D | rangeFrom | Variable `rangeFrom` |
| E | rangeTo | Variable `rangeTo` |
| F | currency | Variable `currency` |
| G | Amount | Variable `amount` |
| H | TierHeader | Variable `tierHead1` |

## Supported Currencies
- HKD, THB, MOP, RMB, VND, INR, USD

## Notes
- Amount values may contain commas for thousands separator (e.g., `1,088.10`)
- Amount precision: 4 decimal places
- Unit field in range format is not saved