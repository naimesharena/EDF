# Automated EDF Form Generator (`generate_edf.py`)

Automatically populates the RBI **Export Declaration Form (`EDF.docx`)** using **Section 2B** directly from a Tally / Excel Sales Register (`.xls` / `.xlsx`), with **zero external Python package dependencies** (uses Python's built-in library only).

## Quick Usage

### 1. Generate with an exact Total INR value
```bash
python3 generate_edf.py --excel ewpl.xls --total-inr 4284812.89
```

### 2. Generate using a USD-to-INR exchange rate
```bash
python3 generate_edf.py --excel ewpl.xls --exchange-rate 95.17
```

### 3. Custom output path, SAC code, or AD code
```bash
python3 generate_edf.py \
  --excel next_month_sales.xlsx \
  --output EDF_Nov_2026.docx \
  --total-inr 5120450.00 \
  --sac 998313 \
  --ad-code 6390009
```

## What It Automates
- Reads company name, address, and CIN from the top of the Tally Sales Register.
- Parses every export invoice row (`Date`, `Particulars`, `Buyer Address`, `Voucher No.`, `Export Amount`), skipping the `Grand Total` line.
- Infers destination countries (`USA`, `Canada`, `UK`, etc.) from buyer addresses.
- Converts the INR total into Indian numbering format (`42,84,812.89`) and words (*Rupees Forty-Two Lakh... Only*).
- Dynamically expands **Section 2B** of `EDF.docx` to fit any number of invoices plus a `Total` row, while keeping unconfirmed and non-applicable fields blank.
