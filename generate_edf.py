#!/usr/bin/env python3
"""
Automated EDF Word Form Generator from Tally/Excel Sales Register.

Reads a Tally Sales Register Excel file (such as `ewpl.xls` / `.xlsx`),
extracts company header info and all export invoices, converts total INR
into Indian words, and populates the RBI Export Declaration Form (`EDF.docx`)
using Section 2B — without requiring any third-party Python libraries!

Usage examples:
  python3 generate_edf.py --excel ewpl.xls --total-inr 4284812.89
  python3 generate_edf.py --excel ewpl.xls --exchange-rate 95.17 --sac 998313 --ad-code 6390009
"""

import argparse
import copy
import datetime
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal, ROUND_HALF_UP

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# Register common WordprocessingML namespaces so output XML stays clean
WORD_NAMESPACES = {
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "w10": "urn:schemas-microsoft-com:office:word",
    "w": W_NS,
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
}
for prefix, uri in WORD_NAMESPACES.items():
    ET.register_namespace(prefix, uri)


# ---------------------------------------------------------------------------
# 1. Country & Address Helpers
# ---------------------------------------------------------------------------

US_STATES = {
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA",
    "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD",
    "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ",
    "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC",
    "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY", "DC",
}

US_KEYWORDS = [
    "california", "san jose", "boston", "new york", "alpharetta",
    "baltimore", "irving", "texas", "florida", "illinois", "chicago",
    "seattle", "austin", "atlanta", "usa", "united states", "ste ", "suite",
]

CA_KEYWORDS = [
    "ontario", "waterloo", "toronto", "vancouver", "quebec", "montreal",
    "alberta", "calgary", "british columbia", "canada",
]

UK_KEYWORDS = [
    "london", "united kingdom", "england", "scotland", "wales", "manchester",
    "birmingham", "wc1", "ec1", "sw1",
]


def clean_address(addr: str) -> str:
    """Clean duplicate commas and trailing punctuation from Tally addresses."""
    s = re.sub(r",\s*,+", ",", addr or "")
    s = re.sub(r"\s+", " ", s).strip()
    s = s.rstrip(",").strip()
    return s


def infer_country(address: str, buyer_name: str = "") -> str:
    """Infer destination country from buyer address / entity suffix."""
    text = f"{address} {buyer_name}".strip()
    lower = text.lower()

    if any(k in lower for k in UK_KEYWORDS) or re.search(r"\b[A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2}\b", text):
        return "UK"
    if any(k in lower for k in CA_KEYWORDS) or re.search(r"\b[A-Z]\d[A-Z]\s*\d[A-Z]\d\b", text):
        return "Canada"
    if "australia" in lower or "sydney" in lower or "melbourne" in lower:
        return "Australia"
    if "singapore" in lower:
        return "Singapore"
    if "uae" in lower or "dubai" in lower or "abu dhabi" in lower:
        return "UAE"
    if "germany" in lower or "gmbh" in lower:
        return "Germany"

    # Check US 2-letter state codes or keywords or LLC/Inc
    tokens = re.findall(r"\b[A-Z]{2}\b", address or "")
    if any(tok in US_STATES for tok in tokens) or any(k in lower for k in US_KEYWORDS):
        return "USA"
    if re.search(r"\b(inc\.?|llc)\b", lower):
        return "USA"
    return ""


# ---------------------------------------------------------------------------
# 2. Indian Currency Formatting & Number-to-Words
# ---------------------------------------------------------------------------

ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen",
]
TENS = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety",
]


def _two_digits_words(n: int) -> str:
    if n == 0:
        return ""
    if n < 20:
        return ONES[n]
    t, o = divmod(n, 10)
    return f"{TENS[t]}-{ONES[o]}" if o else TENS[t]


def _int_to_indian_words(n: int) -> str:
    if n == 0:
        return "Zero"
    parts = []
    crore, rem = divmod(n, 10_000_000)
    if crore:
        parts.append(f"{_int_to_indian_words(crore)} Crore")
    lakh, rem = divmod(rem, 100_000)
    if lakh:
        parts.append(f"{_two_digits_words(lakh)} Lakh")
    thousand, rem = divmod(rem, 1_000)
    if thousand:
        parts.append(f"{_two_digits_words(thousand)} Thousand")
    hundred, rem = divmod(rem, 100)
    if hundred:
        parts.append(f"{ONES[hundred]} Hundred")
    if rem:
        parts.append(_two_digits_words(rem))
    return " ".join(parts)


def inr_to_words(amount: Decimal) -> str:
    amt = amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rupees = int(amt)
    paise = int((amt - Decimal(rupees)) * 100)
    words = f"Rupees {_int_to_indian_words(rupees)}"
    if paise > 0:
        words += f" and Paise {_two_digits_words(paise)}"
    return words + " Only"


def format_indian_number(amount: Decimal) -> str:
    amt = amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    int_part, dec_part = f"{amt:.2f}".split(".")
    if len(int_part) <= 3:
        return f"{int_part}.{dec_part}"
    last3 = int_part[-3:]
    rest = int_part[:-3]
    groups = []
    while len(rest) > 2:
        groups.insert(0, rest[-2:])
        rest = rest[:-2]
    if rest:
        groups.insert(0, rest)
    return ",".join(groups + [last3]) + f".{dec_part}"


def format_standard_number(amount: Decimal) -> str:
    amt = amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{amt:,.2f}"


# ---------------------------------------------------------------------------
# 3. Excel Reader (Supports OOXML .xlsx / Tally .xls saved as OOXML, plus xlrd fallback)
# ---------------------------------------------------------------------------

def excel_serial_to_date_str(val: str) -> str:
    """Convert Excel date serial (e.g. 46296) or date string to DD-MMM-YYYY."""
    try:
        serial = int(float(val))
        if 20000 < serial < 80000:
            dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=serial)
            return dt.strftime("%d-%b-%Y")
    except (ValueError, TypeError):
        pass
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%y", "%d-%b-%Y"):
        try:
            return datetime.datetime.strptime(str(val).strip(), fmt).strftime("%d-%b-%Y")
        except ValueError:
            continue
    return str(val).strip()


def read_excel_rows(excel_path: str):
    """Return list of rows (each row is a dict of col_letter -> string value) and detected currency."""
    with open(excel_path, "rb") as f:
        magic = f.read(4)

    # Case 1: OOXML Zip format (.xlsx or Tally .xls saved as OOXML zip, like ewpl.xls)
    if magic == b"PK\x03\x04":
        ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        with zipfile.ZipFile(excel_path, "r") as z:
            shared = []
            if "xl/sharedStrings.xml" in z.namelist():
                sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
                for si in sst.findall("main:si", ns):
                    shared.append("".join(t.text or "" for t in si.findall(".//main:t", ns)))

            detected_currency = "USD"
            if "xl/styles.xml" in z.namelist():
                styles_xml = z.read("xl/styles.xml").decode("utf-8", errors="ignore")
                if "£" in styles_xml or "GBP" in styles_xml:
                    detected_currency = "GBP"
                elif "€" in styles_xml or "EUR" in styles_xml:
                    detected_currency = "EUR"
                elif "$" in styles_xml or "USD" in styles_xml:
                    detected_currency = "USD"

            sheet_files = sorted(
                n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            )
            ws = ET.fromstring(z.read(sheet_files[0]))
            rows = []
            for row_el in ws.findall(".//main:row", ns):
                row_dict = {}
                for c in row_el.findall("main:c", ns):
                    ref = c.attrib.get("r", "")
                    col_letters = "".join(ch for ch in ref if ch.isalpha())
                    ctype = c.attrib.get("t")
                    v_el = c.find("main:v", ns)
                    is_el = c.find("main:is", ns)
                    val = ""
                    if ctype == "s" and v_el is not None and v_el.text is not None:
                        val = shared[int(v_el.text)]
                    elif ctype == "inlineStr" and is_el is not None:
                        val = "".join(t.text or "" for t in is_el.findall(".//main:t", ns))
                    elif v_el is not None and v_el.text is not None:
                        val = v_el.text
                    if val != "":
                        row_dict[col_letters] = val.strip()
                if row_dict:
                    rows.append(row_dict)
            return rows, detected_currency

    # Case 2: Legacy BIFF .xls (requires xlrd if ever encountered)
    try:
        import xlrd  # type: ignore
    except ImportError:
        raise RuntimeError(
            f"{excel_path} is a legacy binary .xls file. Install 'xlrd' (`pip install xlrd`) or save as .xlsx."
        )
    wb = xlrd.open_workbook(excel_path)
    sh = wb.sheet_by_index(0)
    rows = []
    for r in range(sh.nrows):
        row_dict = {}
        for c in range(sh.ncols):
            v = sh.cell_value(r, c)
            if v != "" and v is not None:
                col_letter = chr(ord("A") + c) if c < 26 else f"A{chr(ord('A') + c - 26)}"
                row_dict[col_letter] = str(v).strip()
        if row_dict:
            rows.append(row_dict)
    return rows, "USD"


def parse_sales_register(excel_path: str):
    """Parse Tally Sales Register into exporter info + list of invoice dicts."""
    rows, detected_currency = read_excel_rows(excel_path)

    header_lines = []
    col_map = {}
    header_idx = None

    for idx, r in enumerate(rows):
        vals_lower = {k: v.lower() for k, v in r.items()}
        if "date" in vals_lower.values() and "particulars" in vals_lower.values():
            header_idx = idx
            for col, text in r.items():
                tl = text.lower()
                if tl == "date":
                    col_map["date"] = col
                elif tl == "particulars":
                    col_map["buyer"] = col
                elif "address" in tl:
                    col_map["address"] = col
                elif tl in ("voucher no.", "voucher no", "invoice no.", "invoice no"):
                    col_map["inv_no"] = col
                elif "gross total" in tl:
                    col_map["gross_total"] = col
                elif "export" in tl or "income" in tl:
                    col_map["export_val"] = col
            break
        elif "A" in r:
            header_lines.append(r["A"])

    if header_idx is None:
        raise ValueError("Could not locate Tally Sales Register table header ('Date', 'Particulars', ...).")

    # Extract company name, address, CIN from top lines
    exporter_name = header_lines[0] if header_lines else "Erudite Works Private Limited"
    exporter_cin = ""
    addr_parts = []
    for line in header_lines[1:]:
        low = line.lower()
        if "sales register" in low or re.search(r"\d{1,2}-[a-z]{3}-\d{2,4}\s+to\s+", low):
            continue
        if low.startswith("cin:") or low.startswith("cin "):
            exporter_cin = line
        else:
            addr_parts.append(line)
    exporter_address = ", ".join(p.strip().rstrip(",") for p in addr_parts if p.strip())

    invoices = []
    amt_col = col_map.get("export_val") or col_map.get("gross_total")

    for r in rows[header_idx + 1 :]:
        buyer = r.get(col_map.get("buyer", "B"), "").strip()
        if not buyer or buyer.lower() == "grand total":
            continue
        raw_date = r.get(col_map.get("date", "A"), "")
        raw_addr = r.get(col_map.get("address", "C"), "")
        inv_no = r.get(col_map.get("inv_no", "E"), "")
        if inv_no.endswith(".0"):
            inv_no = inv_no[:-2]
        raw_amt = r.get(amt_col, "0").replace(",", "")
        amt = Decimal(raw_amt)
        cleaned_addr = clean_address(raw_addr)
        country = infer_country(cleaned_addr, buyer)

        invoices.append(
            {
                "buyer": buyer,
                "address": cleaned_addr,
                "country": country,
                "inv_no": inv_no,
                "inv_date": excel_serial_to_date_str(raw_date),
                "currency": detected_currency,
                "amount": amt,
            }
        )

    return {
        "exporter_name": exporter_name,
        "exporter_address": exporter_address,
        "exporter_cin": exporter_cin,
        "currency": detected_currency,
        "invoices": invoices,
    }


# ---------------------------------------------------------------------------
# 4. WordprocessingML XML Helpers (Zero External Dependencies)
# ---------------------------------------------------------------------------

def make_run(text, bold=False, strike=False, italic=False, sz="18", font="Arial"):
    r = ET.Element(f"{W}r")
    rPr = ET.SubElement(r, f"{W}rPr")
    rFonts = ET.SubElement(rPr, f"{W}rFonts")
    rFonts.set(f"{W}ascii", font)
    rFonts.set(f"{W}hAnsi", font)
    rFonts.set(f"{W}cs", font)
    if bold:
        ET.SubElement(rPr, f"{W}b")
    if italic:
        ET.SubElement(rPr, f"{W}i")
    if strike:
        ET.SubElement(rPr, f"{W}strike")
    sz_el = ET.SubElement(rPr, f"{W}sz")
    sz_el.set(f"{W}val", str(sz))
    szCs = ET.SubElement(rPr, f"{W}szCs")
    szCs.set(f"{W}val", str(sz))
    t = ET.SubElement(r, f"{W}t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def make_p(runs_spec, left="80", right="60", align=None, space_before="30", space_after="30"):
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    pStyle = ET.SubElement(pPr, f"{W}pStyle")
    pStyle.set(f"{W}val", "TableParagraph")
    spacing = ET.SubElement(pPr, f"{W}spacing")
    if space_before is not None:
        spacing.set(f"{W}before", str(space_before))
    if space_after is not None:
        spacing.set(f"{W}after", str(space_after))
    if left is not None or right is not None:
        ind = ET.SubElement(pPr, f"{W}ind")
        if left is not None:
            ind.set(f"{W}left", str(left))
        if right is not None:
            ind.set(f"{W}right", str(right))
    if align:
        jc = ET.SubElement(pPr, f"{W}jc")
        jc.set(f"{W}val", align)
    for spec in runs_spec:
        if isinstance(spec, str):
            p.append(make_run(spec))
        else:
            p.append(make_run(**spec))
    return p


def set_cell_paragraphs(tc, paragraphs, valign=None):
    tcPr = tc.find(f"{W}tcPr")
    if valign and tcPr is not None:
        old_va = tcPr.find(f"{W}vAlign")
        if old_va is not None:
            tcPr.remove(old_va)
        va = ET.SubElement(tcPr, f"{W}vAlign")
        va.set(f"{W}val", valign)
    for p in list(tc.findall(f"{W}p")):
        tc.remove(p)
    for p in paragraphs:
        tc.append(p)


def set_row_min_height(tr, height_twips):
    trPr = tr.find(f"{W}trPr")
    if trPr is None:
        trPr = ET.Element(f"{W}trPr")
        tr.insert(0, trPr)
    trH = trPr.find(f"{W}trHeight")
    if trH is None:
        trH = ET.SubElement(trPr, f"{W}trHeight")
    trH.set(f"{W}val", str(height_twips))
    trH.set(f"{W}hRule", "atLeast")


def update_row_widths(tr, grid):
    col_pos = 0
    for tc in tr.findall(f"{W}tc"):
        tcPr = tc.find(f"{W}tcPr")
        gs = tcPr.find(f"{W}gridSpan") if tcPr is not None else None
        span = int(gs.get(f"{W}val")) if gs is not None else 1
        w_sum = sum(grid[col_pos : col_pos + span])
        tcW = tcPr.find(f"{W}tcW") if tcPr is not None else None
        if tcW is not None:
            tcW.set(f"{W}w", str(w_sum))
        col_pos += span


# ---------------------------------------------------------------------------
# 5. Populate EDF.docx Template
# ---------------------------------------------------------------------------

def generate_edf_docx(
    template_path: str,
    output_path: str,
    data: dict,
    gstin: str,
    pan: str,
    iec: str,
    bank_name: str,
    bank_branch: str,
    account_no: str,
    ifsc: str,
    ad_code: str,
    sac_code: str,
    service_desc: str,
    row_service_desc: str,
    total_inr: Decimal = None,
    form_no: str = "",
    sign_date: str = "",
    realisation_date: str = "",
):
    invoices = data["invoices"]
    if not invoices:
        raise ValueError("No export invoices found in the Excel file.")

    currency = data["currency"]
    total_fc = sum((inv["amount"] for inv in invoices), Decimal("0.00"))

    # Deduplicate destination countries preserving order
    countries = []
    for inv in invoices:
        if inv["country"] and inv["country"] not in countries:
            countries.append(inv["country"])
    countries_str = (
        ", ".join(countries[:-1]) + f" & {countries[-1]}"
        if len(countries) > 1
        else (countries[0] if countries else "")
    )
    if countries_str:
        countries_str += " (Refer Section 2B)"

    with zipfile.ZipFile(template_path, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        all_files = {name: zin.read(name) for name in zin.namelist()}

    root = ET.fromstring(doc_xml)
    tables = root.findall(f".//{W}tbl")
    t0, t1 = tables[0], tables[1]

    # --- TABLE 0: Section 1 ---
    t0_rows = t0.findall(f"{W}tr")

    # Row 1: Type of export | Form No
    r1_c = t0_rows[1].findall(f"{W}tc")
    set_cell_paragraphs(
        r1_c[0],
        [
            make_p(
                [
                    {"text": "Type of export : ", "bold": True, "sz": "19"},
                    {"text": "Goods", "strike": True, "sz": "19"},
                    {"text": " / ", "sz": "19"},
                    {"text": "Service", "bold": True, "sz": "19"},
                ],
                left="107",
            )
        ],
    )
    form_runs = [{"text": "Form No:", "bold": True, "sz": "19"}]
    if form_no:
        form_runs.append({"text": f" {form_no}", "sz": "19"})
    set_cell_paragraphs(r1_c[1], [make_p(form_runs, left="105")])

    # Row 2: Shipping Bill (blank) | Mode of Transport ([✓] Internet)
    r2_c = t0_rows[2].findall(f"{W}tc")
    set_cell_paragraphs(
        r2_c[0], [make_p([{"text": "Shipping Bill No. & Date:", "bold": True, "sz": "18"}], left="107")]
    )
    set_cell_paragraphs(
        r2_c[1],
        [
            make_p(
                [
                    {"text": "Mode of Transport/Delivery: ", "bold": True, "sz": "18"},
                    {"text": "[ ] Air  [ ] Land  [ ] Sea  [ ] Post/Couriers  ", "sz": "18"},
                    {"text": "[✓] Internet", "bold": True, "sz": "18"},
                    {"text": "  [ ] others", "sz": "18"},
                ],
                left="105",
            )
        ],
    )

    # Row 3: Category of Exporter | AD Code
    r3_c = t0_rows[3].findall(f"{W}tc")
    set_cell_paragraphs(
        r3_c[0],
        [
            make_p(
                [
                    {"text": "Category of Exporter: ", "bold": True, "sz": "18"},
                    {"text": "[ ] Custom (DTA units)  [ ] SEZ  [ ] 100% EOU  [ ] Warehouse export  ", "sz": "18"},
                    {"text": "[✓] others (Specify): ", "bold": True, "sz": "18"},
                    {"text": "DTA Unit (Service Exporter)", "bold": True, "sz": "18"},
                ],
                left="107",
            )
        ],
    )
    ad_runs = [{"text": "AD code:", "bold": True, "sz": "18"}]
    if ad_code:
        ad_runs.append({"text": f" {ad_code}", "sz": "18"})
    set_cell_paragraphs(r3_c[1], [make_p(ad_runs, left="105")])

    # Row 4: IEC, GSTIN, PAN | AD Name & Address
    r4_c = t0_rows[4].findall(f"{W}tc")
    set_cell_paragraphs(
        r4_c[0],
        [
            make_p([{"text": "IE Code: ", "bold": True, "sz": "18"}, {"text": iec, "sz": "18"}], left="107"),
            make_p([{"text": "GSTIN: ", "bold": True, "sz": "18"}, {"text": gstin, "sz": "18"}], left="107"),
            make_p([{"text": "PAN: ", "bold": True, "sz": "18"}, {"text": pan, "sz": "18"}], left="107"),
        ],
    )
    ad_lines = [
        make_p([{"text": "AD Name & Address:", "bold": True, "sz": "18"}], left="105"),
        make_p([{"text": f"{bank_name}, {bank_branch}", "sz": "18"}], left="105"),
    ]
    if account_no or ifsc:
        parts = []
        if account_no:
            parts.append(f"A/c No.: {account_no}")
        if ifsc:
            parts.append(f"IFSC: {ifsc}")
        ad_lines.append(make_p([{"text": "  |  ".join(parts), "sz": "18"}], left="105"))
    set_cell_paragraphs(r4_c[1], ad_lines)

    # Row 5: Exporters Name & Address | Mode of Realisation
    r5_c = t0_rows[5].findall(f"{W}tc")
    exp_lines = [
        make_p([{"text": "Exporters Name & Address:", "bold": True, "sz": "18"}], left="107"),
        make_p([{"text": data["exporter_name"], "bold": True, "sz": "18"}], left="107"),
    ]
    if data["exporter_address"]:
        exp_lines.append(make_p([{"text": data["exporter_address"], "sz": "17"}], left="107"))
    if data["exporter_cin"]:
        exp_lines.append(make_p([{"text": data["exporter_cin"], "sz": "17"}], left="107"))
    set_cell_paragraphs(r5_c[0], exp_lines)

    set_cell_paragraphs(
        r5_c[1],
        [
            make_p(
                [
                    {"text": "Mode of Realisation: ", "bold": True, "sz": "18"},
                    {"text": "[ ] L/C   [ ] BG", "sz": "18"},
                ],
                left="105",
            ),
            make_p(
                [
                    {"text": "[✓] Others", "bold": True, "sz": "18"},
                    {
                        "text": " (advance payment, etc. including transfer/remittance to bank a/c maintained overseas)",
                        "sz": "17",
                    },
                ],
                left="105",
            ),
        ],
    )

    # Row 6: Consignee | Port of Loading (blank)
    r6_c = t0_rows[6].findall(f"{W}tc")
    consignee_text = (
        f"{invoices[0]['buyer']}, {invoices[0]['address']}"
        if len(invoices) == 1
        else "Multiple Recipients (Refer Section 2B)"
    )
    set_cell_paragraphs(
        r6_c[0],
        [
            make_p([{"text": "Consignee Name & Address:", "bold": True, "sz": "18"}], left="107"),
            make_p([{"text": consignee_text, "sz": "18"}], left="107"),
        ],
    )
    set_cell_paragraphs(
        r6_c[1],
        [make_p([{"text": "Port of Loading / Source Port in case of SEZ :", "bold": True, "sz": "18"}], left="105")],
    )

    # Row 7: Third Party (blank) | Country | Port of Discharge (blank)
    r7_c = t0_rows[7].findall(f"{W}tc")
    set_cell_paragraphs(
        r7_c[0],
        [
            make_p(
                [{"text": "Third Party name & Address (In case of third Party Payments for Exports)", "bold": True, "sz": "17"}],
                left="107",
            ),
            make_p([{"text": "Relationship between Exporter & Third Party:", "bold": True, "sz": "17"}], left="107"),
        ],
    )
    set_cell_paragraphs(
        r7_c[1],
        [
            make_p([{"text": "Country of Final Destination:", "bold": True, "sz": "18"}], left="105"),
            make_p([{"text": countries_str, "sz": "17"}], left="105"),
        ],
    )
    set_cell_paragraphs(r7_c[2], [make_p([{"text": "Port of Discharge:", "bold": True, "sz": "18"}], left="105")])

    # Row 8: Name of AD (LC/BG) | LEO (both blank)
    r8_c = t0_rows[8].findall(f"{W}tc")
    set_cell_paragraphs(
        r8_c[0], [make_p([{"text": "Name of the AD and AD code, in case of LC/BG", "bold": True, "sz": "18"}], left="107")]
    )
    set_cell_paragraphs(
        r8_c[1], [make_p([{"text": "Date of Let Export order (LEO):", "bold": True, "sz": "18"}], left="105")]
    )

    # Row 9: Description of Goods/Services
    r9_c = t0_rows[9].findall(f"{W}tc")
    set_cell_paragraphs(
        r9_c[0], [make_p([{"text": "Description of Goods/Services:", "bold": True, "sz": "18"}], left="107")]
    )
    set_cell_paragraphs(
        r9_c[1],
        [make_p([{"text": f"{service_desc} (SAC: {sac_code})", "bold": True, "sz": "18"}], left="105")],
    )

    # Row 10: Total FOB/Services value in words (INR)
    r10_c = t0_rows[10].findall(f"{W}tc")
    left_val_ps = [make_p([{"text": "Total FOB/Services value in words (INR):", "bold": True, "sz": "18"}], left="107")]
    if total_inr is not None:
        left_val_ps.append(
            make_p(
                [{"text": f"INR {format_indian_number(total_inr)}  ({currency} {format_standard_number(total_fc)})", "sz": "17"}],
                left="107",
            )
        )
        set_cell_paragraphs(
            r10_c[1], [make_p([{"text": inr_to_words(total_inr), "bold": True, "sz": "18"}], left="105")]
        )
    else:
        left_val_ps.append(
            make_p([{"text": f"({currency} {format_standard_number(total_fc)})", "sz": "17"}], left="107")
        )
        set_cell_paragraphs(r10_c[1], [make_p([{"text": "", "sz": "18"}], left="105")])
    set_cell_paragraphs(r10_c[0], left_val_ps)

    for r_idx in range(1, 11):
        set_row_min_height(t0_rows[r_idx], 420)

    # --- TABLE 1: Section 2B, 3, 4, 5 ---
    new_grid = [420, 2050, 680, 520, 820, 620, 840, 80, 980, 820, 1064, 620, 680]
    tblGrid1 = t1.find(f"{W}tblGrid")
    for idx, gcol in enumerate(tblGrid1.findall(f"{W}gridCol")):
        gcol.set(f"{W}w", str(new_grid[idx]))

    t1_rows = t1.findall(f"{W}tr")

    # Clean up Table 2B headers
    r2_t1 = t1_rows[2].findall(f"{W}tc")
    for ci, htxt in [
        (0, "S. No."),
        (1, "Service Recipient Name & Address"),
        (2, "Country"),
        (3, "Details of Invoice"),
        (4, "Net Realisable Value"),
        (5, "Contract No., if any, & Date"),
        (6, "Description of Services"),
        (7, "SAC Code"),
        (8, "Remarks"),
    ]:
        set_cell_paragraphs(
            r2_t1[ci], [make_p([{"text": htxt, "bold": True, "sz": "16"}], left="30", right="30", align="center")], valign="center"
        )
    set_row_min_height(t1_rows[2], 320)

    r3_t1 = t1_rows[3].findall(f"{W}tc")
    for ci, htxt in [(3, "No."), (4, "Date"), (5, "Currency"), (6, "Amount")]:
        set_cell_paragraphs(
            r3_t1[ci], [make_p([{"text": htxt, "bold": True, "sz": "16"}], left="20", right="20", align="center")], valign="center"
        )
    set_row_min_height(t1_rows[3], 360)

    template_tr = copy.deepcopy(t1_rows[4])
    insert_pos = list(t1).index(t1_rows[4])
    for r_old in (t1_rows[4], t1_rows[5], t1_rows[6]):
        t1.remove(r_old)

    for idx, inv in enumerate(invoices, start=1):
        tr_new = copy.deepcopy(template_tr)
        set_row_min_height(tr_new, 420)
        cells = tr_new.findall(f"{W}tc")
        amt_str = format_standard_number(inv["amount"])

        set_cell_paragraphs(cells[0], [make_p([{"text": str(idx), "sz": "16"}], left="20", right="20", align="center")], valign="center")
        buyer_ps = [make_p([{"text": inv["buyer"], "bold": True, "sz": "16"}], left="40", right="30", space_before="20", space_after="10")]
        if inv["address"]:
            buyer_ps.append(make_p([{"text": inv["address"], "sz": "15"}], left="40", right="30", space_before="0", space_after="20"))
        set_cell_paragraphs(cells[1], buyer_ps, valign="center")
        set_cell_paragraphs(cells[2], [make_p([{"text": inv["country"], "sz": "16"}], left="20", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[3], [make_p([{"text": inv["inv_no"], "sz": "16"}], left="20", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[4], [make_p([{"text": inv["inv_date"], "sz": "15"}], left="20", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[5], [make_p([{"text": inv["currency"], "sz": "16"}], left="20", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[6], [make_p([{"text": amt_str, "sz": "16"}], left="20", right="30", align="right")], valign="center")
        set_cell_paragraphs(cells[7], [make_p([{"text": f"{inv['currency']} {amt_str}", "sz": "16"}], left="20", right="30", align="right")], valign="center")
        set_cell_paragraphs(cells[8], [make_p([{"text": "", "sz": "15"}], left="30", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[9], [make_p([{"text": row_service_desc, "sz": "15"}], left="30", right="20")], valign="center")
        set_cell_paragraphs(cells[10], [make_p([{"text": sac_code, "sz": "16"}], left="20", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[11], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
        t1.insert(insert_pos + idx - 1, tr_new)

    # Total row
    tr_tot = copy.deepcopy(template_tr)
    set_row_min_height(tr_tot, 420)
    tot_c = tr_tot.findall(f"{W}tc")
    tot_fc_str = format_standard_number(total_fc)
    inr_summary = f"INR {format_indian_number(total_inr)}" if total_inr is not None else ""

    set_cell_paragraphs(tot_c[0], [make_p([{"text": "", "sz": "16"}], left="20", right="20")], valign="center")
    set_cell_paragraphs(tot_c[1], [make_p([{"text": "Total", "bold": True, "sz": "16"}], left="40", right="30")], valign="center")
    set_cell_paragraphs(tot_c[2], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[3], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[4], [make_p([{"text": "", "sz": "15"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[5], [make_p([{"text": currency, "bold": True, "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[6], [make_p([{"text": tot_fc_str, "bold": True, "sz": "16"}], left="20", right="30", align="right")], valign="center")
    set_cell_paragraphs(tot_c[7], [make_p([{"text": f"{currency} {tot_fc_str}", "bold": True, "sz": "16"}], left="20", right="30", align="right")], valign="center")
    set_cell_paragraphs(tot_c[8], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[9], [make_p([{"text": inr_summary, "bold": True, "sz": "15"}], left="30", right="20")], valign="center")
    set_cell_paragraphs(tot_c[10], [make_p([{"text": sac_code, "bold": True, "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[11], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    t1.insert(insert_pos + len(invoices), tr_tot)

    t1_rows = t1.findall(f"{W}tr")
    for tr in t1_rows:
        update_row_widths(tr, new_grid)

    # Section 4: Exporter's Declaration
    realisation_display = realisation_date if realisation_date else "........................"
    date_line = (
        f"Date: {sign_date}" + (" " * 85) + "(Signature of Exporter)"
        if sign_date
        else "Date:                                                                                                     (Signature of Exporter)"
    )

    for tr in t1_rows:
        row_txt = "".join(t.text or "" for t in tr.iter(f"{W}t"))
        if "hereby declare that" in row_txt:
            c_s4 = tr.findall(f"{W}tc")
            set_cell_paragraphs(
                c_s4[0],
                [
                    make_p(
                        [
                            {"text": "I", "strike": True, "sz": "18"},
                            {"text": " / ", "sz": "18"},
                            {"text": "We", "bold": True, "sz": "18"},
                            {"text": " hereby declare that ", "sz": "18"},
                            {"text": "I", "strike": True, "sz": "18"},
                            {"text": "/", "sz": "18"},
                            {"text": "we", "bold": True, "sz": "18"},
                            {"text": " @", "sz": "18"},
                            {"text": "am", "strike": True, "sz": "18"},
                            {"text": "/", "sz": "18"},
                            {"text": "are", "bold": True, "sz": "18"},
                            {"text": " the ", "sz": "18"},
                            {"text": "seller/consignor of the goods/", "strike": True, "sz": "18"},
                            {"text": " ", "sz": "18"},
                            {"text": "provider of services", "bold": True, "sz": "18"},
                            {
                                "text": " in respect of which this declaration is made and that the particulars given above are true and that the value to be received from the buyer/third party represents the export value^ contracted and declared above. ",
                                "sz": "18",
                            },
                            {"text": "I", "strike": True, "sz": "18"},
                            {"text": "/", "sz": "18"},
                            {"text": "We", "bold": True, "sz": "18"},
                            {"text": " undertake that ", "sz": "18"},
                            {"text": "I", "strike": True, "sz": "18"},
                            {"text": "/", "sz": "18"},
                            {"text": "we", "bold": True, "sz": "18"},
                            {
                                "text": " have delivered/ will deliver to the authorised dealer named above the foreign exchange / Indian Rupees representing the full value of the ",
                                "sz": "18",
                            },
                            {"text": "goods/", "strike": True, "sz": "18"},
                            {"text": "services", "bold": True, "sz": "18"},
                            {
                                "text": f" exported as above on or before {realisation_display} (i.e. within the period of realisation stipulated by RBI from time to time) in the manner specified in the Regulations made under the Foreign Exchange Management Act, 1999.",
                                "sz": "18",
                            },
                        ],
                        left="120",
                        right="90",
                        align="both",
                        space_before="60",
                        space_after="60",
                    ),
                    make_p(
                        [
                            {"text": "I", "strike": True, "sz": "18"},
                            {"text": "/", "sz": "18"},
                            {"text": "We", "bold": True, "sz": "18"},
                            {
                                "text": " also undertake to submit the documents pertaining to exports declared in this form, to the Authorised Dealer named above, as may be required under the Act.",
                                "sz": "18",
                            },
                        ],
                        left="120",
                        right="90",
                        align="both",
                        space_before="40",
                        space_after="160",
                    ),
                    make_p(
                        [{"text": f"For {data['exporter_name']}", "bold": True, "sz": "18"}],
                        left="120",
                        right="120",
                        align="right",
                        space_before="120",
                        space_after="240",
                    ),
                    make_p(
                        [{"text": date_line, "bold": True, "sz": "18"}],
                        left="120",
                        right="90",
                        space_before="120",
                        space_after="60",
                    ),
                ],
            )

    all_files["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, content in all_files.items():
            zout.writestr(name, content)

    return len(invoices), total_fc


# ---------------------------------------------------------------------------
# 6. CLI Entrypoint
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Generate filled RBI Export Declaration Form (.docx) directly from Tally Sales Register Excel."
    )
    parser.add_argument("--excel", "-e", default="ewpl.xls", help="Input Tally Sales Register Excel file (default: ewpl.xls)")
    parser.add_argument("--template", "-t", default="EDF.docx", help="Blank EDF Word template (default: EDF.docx)")
    parser.add_argument("--output", "-o", default="EDF_Filled.docx", help="Output filled EDF Word file (default: EDF_Filled.docx)")
    parser.add_argument("--total-inr", type=Decimal, default=None, help="Total INR export value (e.g. 4284812.89)")
    parser.add_argument("--exchange-rate", type=Decimal, default=None, help="Optional FX rate to compute Total INR = Total FC * rate")
    parser.add_argument("--sac", default="998313", help="SAC code for services (default: 998313)")
    parser.add_argument(
        "--service-desc",
        default="Information Technology (IT) Consulting & Programming Services",
        help="General service description in Section 1",
    )
    parser.add_argument(
        "--row-desc",
        default="Programming Services",
        help="Short service description per row in Section 2B",
    )
    parser.add_argument("--gstin", default="24AAECE6208R1ZB", help="Company GSTIN (default: 24AAECE6208R1ZB)")
    parser.add_argument("--pan", default=None, help="Company PAN (default: derived from GSTIN)")
    parser.add_argument("--iec", default=None, help="Company IE Code (default: same as PAN)")
    parser.add_argument("--bank-name", default="ICICI Bank Limited", help="Authorised Dealer Bank Name")
    parser.add_argument("--bank-branch", default="Vapi Branch, Gujarat", help="AD Bank Branch & City/State")
    parser.add_argument("--account-no", default="341805000082", help="Bank Account Number")
    parser.add_argument("--ifsc", default="ICIC0000179", help="Bank IFSC Code")
    parser.add_argument("--ad-code", default="", help="7-digit AD Code (kept blank if omitted)")
    parser.add_argument("--form-no", default="", help="EDF Form Number (kept blank if omitted)")
    parser.add_argument("--sign-date", default="", help="Declaration signing date (kept blank if omitted)")
    parser.add_argument("--realisation-date", default="", help="Realisation due date in Section 4 (kept blank if omitted)")

    args = parser.parse_args()

    if not os.path.exists(args.excel):
        sys.exit(f"Error: Excel file not found: {args.excel}")
    if not os.path.exists(args.template):
        sys.exit(f"Error: Template Word file not found: {args.template}")

    pan = args.pan or (args.gstin[2:12] if len(args.gstin) >= 12 else "")
    iec = args.iec or pan

    data = parse_sales_register(args.excel)
    total_fc = sum((inv["amount"] for inv in data["invoices"]), Decimal("0.00"))

    total_inr = args.total_inr
    if total_inr is None and args.exchange_rate is not None:
        total_inr = (total_fc * args.exchange_rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    count, total_fc = generate_edf_docx(
        template_path=args.template,
        output_path=args.output,
        data=data,
        gstin=args.gstin,
        pan=pan,
        iec=iec,
        bank_name=args.bank_name,
        bank_branch=args.bank_branch,
        account_no=args.account_no,
        ifsc=args.ifsc,
        ad_code=args.ad_code,
        sac_code=args.sac,
        service_desc=args.service_desc,
        row_service_desc=args.row_desc,
        total_inr=total_inr,
        form_no=args.form_no,
        sign_date=args.sign_date,
        realisation_date=args.realisation_date,
    )

    print(f"Generated '{args.output}' from '{args.excel}'")
    print(f"  Exporter    : {data['exporter_name']}")
    print(f"  Invoices    : {count}")
    print(f"  Total ({data['currency']}) : {data['currency']} {format_standard_number(total_fc)}")
    if total_inr is not None:
        print(f"  Total (INR) : INR {format_indian_number(total_inr)} ({inr_to_words(total_inr)})")


if __name__ == "__main__":
    main()
