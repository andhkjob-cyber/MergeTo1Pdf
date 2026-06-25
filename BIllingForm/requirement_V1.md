# Billing Pricing Form Requirement (V1)

## Overview
- Develop a Python program to read all columns in the input Excel file
  `C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm.xls`.
- For the `tierPricingDesc` column, if the value is not blank, interpret and
  extract structured values and write them to an output Excel file.
- Python script: `BillingForm/breakBillingFormTierPricingDesc.py`.

## Parsing `tierPricingDesc`

### `tierHead`
- All text before the first occurrence of `.` is called `tierHead`; save it to
  the variable `tierHead1`. Only interpret the string after the first `.`.

### Split into `subString1`
- After the first `.`, split the remaining string on the delimiter `;`. Each
  segment is called `subString1`.

### `subString1` formats
For each `subString1` there are two possible formats:

- **Format 1**: `0 <unit> no charge`
  - Interpret as `rangeFrom = 0`, `rangeTo = 0`, `amount = 0`.
  - `unit` → `unit1`.

- **Format 2**: Split `subString1` on the delimiter `:` into `substring2` parts.
  Each `subString1` of this format is expected to have 3 `substring2` items:

  1. `tier<N>` — where `N` is an integer. Save to `tier`.
  2. Range expression — one of:
     - `<from> - <to> <Unit>`
       - `rangeFrom = <from>`
       - `rangeTo = <to>`
       - `unit1 = <Unit>`
     - `> <from> <unit>`
       - `rangeFrom = <from>`
       - `rangeTo = ""` (blank)
       - `unit1 = <unit>`
  3. Currency + amount: `<currency><amount>`
     - `currency` values: `HKD`, `THB`, `MOP`, `RMB`, `VND`, `INR`, `USD`
     - `amount` is a float; may include thousands separators (`,`) and up
       to 4 decimal places. Save to `amount` and `currency`.

### Example
```text
Based on number of shipments in the month. tier1:1 - 3 shipments:VND969,000.00 ; tier2:4 - 6 shipments:VND1,734,000.00 ; tier3:>= 7 shipments:VND2,499,000.00 ; No shipments no charge
```

## Output file behavior
- Each run overwrites the existing output file.
- Output path:
  `C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm_tierPricing.xls`.

### Output file format
- The first row is a header row. Columns mapping:

| Column | Header      | Source / Variable                      |
|--------|-------------|----------------------------------------|
| A      | VendorCode  | input column D                         |
| B      | BuyerCode   | input column F                         |
| C      | Tier        | `tier`                                 |
| D      | rangeFrom   | `rangeFrom`                            |
| E      | rangeTo     | `rangeTo`                              |
| F      | Unit        | `unit1`                                |
| G      | currency    | `currency`                             |
| H      | Amount      | `amount`                               |
| I      | TierHeader  | `tierHead1`                            |

## Notes / Assumptions
- Preserve original wording where helpful, but the parser must follow the
  rules above precisely.
- Whitespace around delimiters (`.`, `;`, `:`) should be trimmed when parsing.
