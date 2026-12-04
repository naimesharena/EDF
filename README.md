# Automated EDF Form Generator (`generate_edf.py`)

Generates a populated RBI **Export Declaration Form (`EDF_Filled.docx`)** directly from your Excel sheet (`ewpl.xlsx` / `ewpl.xls`), with a **desktop file-picker window** so it never opens and shuts immediately when double-clicked.

---

## 1. How to Run (GUI File Selection Menu)

* **On Windows:** Double-click **`Run_EDF_Generator.bat`** (or double-click **`generate_edf.py`**).
* A window (**EDF Word Form Generator**) will open where you can:
  1. Click **Browse...** to select your Excel file (`.xlsx` or `.xls`).
  2. Confirm or change `EDF.docx` template and the output Word filename.
  3. Click **Generate EDF Word File** — a confirmation popup shows the invoice count and total INR in words!
* *(If run on a server/terminal without a GUI display, it automatically shows an interactive numbered menu and waits for `Enter` before closing.)*

---

## 2. Excel Sheet Structure (`ewpl.xlsx` / `ewpl.xls`)

Your Excel workbook now contains **all required fields mapped to `EDF.docx`** across two tabs:

1. **`Sales Register` Tab (Mapped to Section 2B Table):**
   * Standard Tally columns (`A` to `I`): `Date`, `Particulars`, `Buyer Address`, `Voucher Type`, `Voucher No.`, `Voucher Ref. No.`, `GSTIN/UIN`, `Gross Total`, `Programing Income- Export`
   * **Added EDF Section 2B columns (`J` to `P`)**:
     * `J`: **Country** (`USA`, `Canada`, `UK`, etc. — also auto-detected if left blank)
     * `K`: **Currency** (`USD`)
     * `L`: **Net Realisable Value**
     * `M`: **Contract No. & Date** *(leave blank to keep blank in Word)*
     * `N`: **Description of Services** (`Programming Services`)
     * `O`: **SAC Code** (`998313`)
     * `P`: **Remarks** *(leave blank to keep blank in Word)*

2. **`EDF Details` Tab (Mapped to Section 1 & Section 4):**
   * Contains Company GSTIN (`24AAECE6208R1ZB`), IE Code, PAN, ICICI Bank Vapi details, `SAC Code`, `Total INR Value` (`4284812.89`), `AD Code`, `Form No`, `Realisation Due Date`, and `Declaration Signing Date`.
   * Any field left blank in Column B stays cleanly blank in the generated Word form.

---

## 3. Optional Command-Line Mode (Non-Interactive)

```bash
python3 generate_edf.py --cli --excel ewpl.xlsx --output EDF_Filled.docx
```
