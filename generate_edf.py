#!/usr/bin/env python3
"""
Automated EDF Word Form Generator from Excel (`Sales Register` + `EDF Details`).

- Double-clicking `generate_edf.py` on Windows/macOS/Linux opens a desktop GUI
  window (Tkinter) with Browse buttons to select your Excel file, Word template,
  and output Word file!
- If no GUI display is available, falls back to an interactive terminal menu
  (and pauses at the end so the window never closes before you read the result).
- Can also be run non-interactively via CLI flags:
    python3 generate_edf.py --cli --excel ewpl.xls --output EDF_Filled.docx
"""

import argparse
import copy
import datetime
import os
import re
import sys
import traceback
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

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
    s = re.sub(r",\s*,+", ",", addr or "")
    s = re.sub(r"\s+", " ", s).strip()
    return s.rstrip(",").strip()


def infer_country(address: str, buyer_name: str = "") -> str:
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


def parse_decimal_safe(val: str):
    if val is None:
        return None
    cleaned = re.sub(r"[^\d.\-]", "", str(val).strip())
    if not cleaned:
        return None
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return None


# ---------------------------------------------------------------------------
# 3. Multi-Sheet Excel Reader (`Sales Register` + `EDF Details`)
# ---------------------------------------------------------------------------

def excel_serial_to_date_str(val: str) -> str:
    if not val:
        return ""
    try:
        serial = int(float(val))
        if 20000 < serial < 80000:
            dt = datetime.date(1899, 12, 30) + datetime.timedelta(days=serial)
            return dt.strftime("%d-%b-%Y")
    except (ValueError, TypeError):
        pass
    s = str(val).strip()
    if " " in s and re.match(r"^\d{4}-\d{2}-\d{2}\s", s):
        s = s.split(" ")[0]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%y", "%d-%b-%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%d-%b-%Y")
        except ValueError:
            continue
    return s


def read_excel_workbook(excel_path: str):
    """Return (sheets_dict[sheet_name -> list of row_dicts], detected_currency)."""
    with open(excel_path, "rb") as f:
        magic = f.read(4)

    if magic == b"PK\x03\x04":
        ns = {
            "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        }
        rel_ns = {"rel": "http://schemas.openxmlformats.org/package/2006/relationships"}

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

            rels_tree = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            rid_to_target = {}
            for rel in rels_tree.findall("rel:Relationship", rel_ns):
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "").lstrip("/")
                if not target.startswith("xl/"):
                    target = f"xl/{target}"
                rid_to_target[rid] = target

            wb_tree = ET.fromstring(z.read("xl/workbook.xml"))
            sheets_dict = {}
            for sh in wb_tree.findall(".//main:sheet", ns):
                sh_name = sh.attrib.get("name", "Sheet1")
                rid = sh.attrib.get(f"{{{ns['r']}}}id")
                target = rid_to_target.get(rid)
                if not target or target not in z.namelist():
                    continue
                ws = ET.fromstring(z.read(target))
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
                sheets_dict[sh_name] = rows
            return sheets_dict, detected_currency

    try:
        import xlrd  # type: ignore
    except ImportError:
        raise RuntimeError(
            f"'{excel_path}' is an old binary .xls file. Please save it as .xlsx in Excel or install xlrd (`pip install xlrd`)."
        )
    wb = xlrd.open_workbook(excel_path)
    sheets_dict = {}
    for sh in wb.sheets():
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
        sheets_dict[sh.name] = rows
    return sheets_dict, "USD"


def normalize_key(k: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", k.strip().lower()).strip("_")


def parse_excel_for_edf(excel_path: str):
    """Parse both `EDF Details` (if present) and `Sales Register` (with optional mapping columns)."""
    sheets_dict, detected_currency = read_excel_workbook(excel_path)

    # 1. Read EDF Details sheet if present
    edf_meta = {}
    for sname, srows in sheets_dict.items():
        if "edf" in sname.lower() or "detail" in sname.lower() or "config" in sname.lower():
            for r in srows:
                k = r.get("A", "").strip()
                v = r.get("B", "").strip()
                if not k or k.lower() in ("edf field", "field") or "mapping details" in k.lower():
                    continue
                edf_meta[normalize_key(k)] = v

    # 2. Locate Sales Register sheet
    sales_rows = None
    for sname, srows in sheets_dict.items():
        if "sales" in sname.lower() or "register" in sname.lower() or "invoice" in sname.lower():
            sales_rows = srows
            break
    if sales_rows is None:
        sales_rows = next(iter(sheets_dict.values()))

    header_lines = []
    col_map = {}
    header_idx = None

    for idx, r in enumerate(sales_rows):
        vals_lower = {k: v.strip().lower() for k, v in r.items()}
        if ("date" in vals_lower.values() and "particulars" in vals_lower.values()) or (
            "buyer" in " ".join(vals_lower.values()) and "voucher" in " ".join(vals_lower.values())
        ):
            header_idx = idx
            for col, text in r.items():
                tl = text.strip().lower()
                if tl == "date":
                    col_map["date"] = col
                elif tl in ("particulars", "service recipient name", "client name", "buyer"):
                    col_map["buyer"] = col
                elif "address" in tl:
                    col_map["address"] = col
                elif tl in ("voucher no.", "voucher no", "invoice no.", "invoice no"):
                    col_map["inv_no"] = col
                elif "gross total" in tl:
                    col_map["gross_total"] = col
                elif "export" in tl or "income" in tl:
                    col_map["export_val"] = col
                elif tl == "country":
                    col_map["country"] = col
                elif tl == "currency":
                    col_map["currency"] = col
                elif "realisable" in tl or "realizable" in tl or "net value" in tl:
                    col_map["net_val"] = col
                elif "contract" in tl:
                    col_map["contract"] = col
                elif "description" in tl:
                    col_map["desc"] = col
                elif "sac" in tl:
                    col_map["sac"] = col
                elif "remark" in tl:
                    col_map["remarks"] = col
            break
        elif "A" in r:
            header_lines.append(r["A"])

    if header_idx is None:
        raise ValueError(
            "Could not find invoice table header row ('Date', 'Particulars', ...) in the Excel file."
        )

    sheet_exporter_name = header_lines[0] if header_lines else "Erudite Works Private Limited"
    sheet_exporter_cin = ""
    addr_parts = []
    for line in header_lines[1:]:
        low = line.lower()
        if "sales register" in low or re.search(r"\d{1,2}-[a-z]{3}-\d{2,4}\s+to\s+", low):
            continue
        if low.startswith("cin:") or low.startswith("cin "):
            sheet_exporter_cin = line
        else:
            addr_parts.append(line)
    sheet_exporter_addr = ", ".join(p.strip().rstrip(",") for p in addr_parts if p.strip())

    default_currency = edf_meta.get("invoice_currency") or detected_currency or "USD"
    default_sac = edf_meta.get("sac_code") or "998313"
    default_row_desc = "Programming Services"

    amt_col = col_map.get("export_val") or col_map.get("gross_total")
    invoices = []

    for r in sales_rows[header_idx + 1 :]:
        buyer = r.get(col_map.get("buyer", "B"), "").strip()
        if not buyer or buyer.lower() in ("grand total", "total"):
            continue

        raw_date = r.get(col_map.get("date", "A"), "")
        raw_addr = r.get(col_map.get("address", "C"), "")
        inv_no = r.get(col_map.get("inv_no", "E"), "")
        if inv_no.endswith(".0"):
            inv_no = inv_no[:-2]

        amt = parse_decimal_safe(r.get(amt_col, "0")) or Decimal("0.00")
        cleaned_addr = clean_address(raw_addr)

        row_country = r.get(col_map.get("country", ""), "").strip() if "country" in col_map else ""
        if not row_country:
            row_country = infer_country(cleaned_addr, buyer)

        row_curr = r.get(col_map.get("currency", ""), "").strip() if "currency" in col_map else ""
        if not row_curr:
            row_curr = default_currency

        raw_net = r.get(col_map.get("net_val", ""), "").strip() if "net_val" in col_map else ""
        net_dec = parse_decimal_safe(raw_net)
        net_val_amt = net_dec if net_dec is not None else amt

        row_contract = r.get(col_map.get("contract", ""), "").strip() if "contract" in col_map else ""
        row_desc = r.get(col_map.get("desc", ""), "").strip() if "desc" in col_map else ""
        if not row_desc:
            row_desc = default_row_desc

        row_sac = r.get(col_map.get("sac", ""), "").strip() if "sac" in col_map else ""
        if row_sac.endswith(".0"):
            row_sac = row_sac[:-2]
        if not row_sac:
            row_sac = default_sac

        row_remarks = r.get(col_map.get("remarks", ""), "").strip() if "remarks" in col_map else ""

        invoices.append(
            {
                "buyer": buyer,
                "address": cleaned_addr,
                "country": row_country,
                "inv_no": inv_no,
                "inv_date": excel_serial_to_date_str(raw_date),
                "currency": row_curr,
                "amount": amt,
                "net_amount": net_val_amt,
                "contract": row_contract,
                "desc": row_desc,
                "sac": row_sac,
                "remarks": row_remarks,
            }
        )

    gstin = edf_meta.get("gstin") or "24AAECE6208R1ZB"
    pan = edf_meta.get("pan") or (gstin[2:12] if len(gstin) >= 12 else "AAECE6208R")
    iec = edf_meta.get("ie_code") or pan

    total_inr = parse_decimal_safe(edf_meta.get("total_inr_value"))
    fx_rate = parse_decimal_safe(edf_meta.get("exchange_rate_optional"))

    return {
        "exporter_name": edf_meta.get("exporter_name") or sheet_exporter_name,
        "exporter_address": edf_meta.get("exporter_address") or sheet_exporter_addr,
        "exporter_cin": edf_meta.get("exporter_cin") if "exporter_cin" in edf_meta else sheet_exporter_cin,
        "type_of_export": edf_meta.get("type_of_export") or "Service",
        "form_no": edf_meta.get("form_no", ""),
        "shipping_bill": edf_meta.get("shipping_bill_no_date", ""),
        "mode_of_transport": edf_meta.get("mode_of_transport_delivery") or "Internet",
        "category_of_exporter": edf_meta.get("category_of_exporter") or "others",
        "category_spec": edf_meta.get("category_specification") or "DTA Unit (Service Exporter)",
        "ad_code": edf_meta.get("ad_code", ""),
        "iec": iec,
        "gstin": gstin,
        "pan": pan,
        "bank_name": edf_meta.get("ad_bank_name") or "ICICI Bank Limited",
        "bank_branch": edf_meta.get("ad_bank_branch_address") or "Vapi Branch, Gujarat",
        "account_no": edf_meta.get("bank_account_no") or "341805000082",
        "ifsc": edf_meta.get("ifsc_code") or "ICIC0000179",
        "mode_of_realisation": edf_meta.get("mode_of_realisation") or "Others",
        "consignee": edf_meta.get("consignee_name_address", ""),
        "port_of_loading": edf_meta.get("port_of_loading", ""),
        "third_party": edf_meta.get("third_party_name_address", ""),
        "third_party_rel": edf_meta.get("relationship_with_third_party", ""),
        "country_dest": edf_meta.get("country_of_final_destination", ""),
        "port_of_discharge": edf_meta.get("port_of_discharge", ""),
        "ad_lc_bg": edf_meta.get("name_of_ad_code_lc_bg", ""),
        "leo_date": edf_meta.get("date_of_let_export_order_leo", ""),
        "service_desc": edf_meta.get("description_of_goods_services")
        or "Information Technology (IT) Consulting & Programming Services",
        "sac_code": default_sac,
        "currency": default_currency,
        "total_inr": total_inr,
        "fx_rate": fx_rate,
        "realisation_date": edf_meta.get("realisation_due_date_section_4", ""),
        "sign_date": edf_meta.get("declaration_signing_date", ""),
        "invoices": invoices,
    }


# ---------------------------------------------------------------------------
# 4. WordprocessingML XML Helpers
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

def generate_edf_docx(template_path: str, output_path: str, data: dict):
    invoices = data["invoices"]
    if not invoices:
        raise ValueError("No export invoices found in the Excel file.")

    currency = data["currency"]
    total_fc = sum((inv["amount"] for inv in invoices), Decimal("0.00"))
    total_net_fc = sum((inv["net_amount"] for inv in invoices), Decimal("0.00"))

    total_inr = data.get("total_inr")
    if total_inr is None and data.get("fx_rate") is not None:
        total_inr = (total_fc * data["fx_rate"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    countries_str = data.get("country_dest", "").strip()
    if not countries_str:
        countries = []
        for inv in invoices:
            if inv["country"] and inv["country"] not in countries:
                countries.append(inv["country"])
        if len(countries) > 1:
            countries_str = ", ".join(countries[:-1]) + f" & {countries[-1]} (Refer Section 2B)"
        elif len(countries) == 1:
            countries_str = countries[0]

    with zipfile.ZipFile(template_path, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        all_files = {name: zin.read(name) for name in zin.namelist()}

    root = ET.fromstring(doc_xml)
    tables = root.findall(f".//{W}tbl")
    t0, t1 = tables[0], tables[1]

    # --- TABLE 0: Section 1 ---
    t0_rows = t0.findall(f"{W}tr")

    # Row 1: Type of export | Form No
    is_goods = data["type_of_export"].strip().lower().startswith("good")
    r1_c = t0_rows[1].findall(f"{W}tc")
    set_cell_paragraphs(
        r1_c[0],
        [
            make_p(
                [
                    {"text": "Type of export : ", "bold": True, "sz": "19"},
                    {"text": "Goods", "bold": is_goods, "strike": not is_goods, "sz": "19"},
                    {"text": " / ", "sz": "19"},
                    {"text": "Service", "bold": not is_goods, "strike": is_goods, "sz": "19"},
                ],
                left="107",
            )
        ],
    )
    form_runs = [{"text": "Form No:", "bold": True, "sz": "19"}]
    if data["form_no"]:
        form_runs.append({"text": f" {data['form_no']}", "sz": "19"})
    set_cell_paragraphs(r1_c[1], [make_p(form_runs, left="105")])

    # Row 2: Shipping Bill | Mode of Transport
    r2_c = t0_rows[2].findall(f"{W}tc")
    sb_runs = [{"text": "Shipping Bill No. & Date:", "bold": True, "sz": "18"}]
    if data["shipping_bill"]:
        sb_runs.append({"text": f" {data['shipping_bill']}", "sz": "18"})
    set_cell_paragraphs(r2_c[0], [make_p(sb_runs, left="107")])

    mode_sel = data["mode_of_transport"].strip().lower()
    modes = ["Air", "Land", "Sea", "Post/Couriers", "Internet", "others"]
    mode_runs = [{"text": "Mode of Transport/Delivery: ", "bold": True, "sz": "18"}]
    for idx_m, m_label in enumerate(modes):
        checked = m_label.lower() == mode_sel or (m_label == "Internet" and "internet" in mode_sel)
        prefix = "  " if idx_m > 0 else ""
        box = f"{prefix}[✓] {m_label}" if checked else f"{prefix}[ ] {m_label}"
        mode_runs.append({"text": box, "bold": checked, "sz": "18"})
    set_cell_paragraphs(r2_c[1], [make_p(mode_runs, left="105")])

    # Row 3: Category of Exporter | AD Code
    r3_c = t0_rows[3].findall(f"{W}tc")
    cat_sel = data["category_of_exporter"].strip().lower()
    cats = ["Custom (DTA units)", "SEZ", "100% EOU", "Warehouse export", "others"]
    cat_runs = [{"text": "Category of Exporter: ", "bold": True, "sz": "18"}]
    for idx_c, c_label in enumerate(cats):
        checked = c_label.lower() == cat_sel or (c_label == "others" and "other" in cat_sel)
        prefix = "  " if idx_c > 0 else ""
        if c_label == "others":
            spec = f": {data['category_spec']}" if (checked and data["category_spec"]) else " (Specify)......."
            box = f"{prefix}[✓] others (Specify){spec}" if checked else f"{prefix}[ ] others{spec}"
        else:
            box = f"{prefix}[✓] {c_label}" if checked else f"{prefix}[ ] {c_label}"
        cat_runs.append({"text": box, "bold": checked, "sz": "18"})
    set_cell_paragraphs(r3_c[0], [make_p(cat_runs, left="107")])

    ad_runs = [{"text": "AD code:", "bold": True, "sz": "18"}]
    if data["ad_code"]:
        ad_runs.append({"text": f" {data['ad_code']}", "sz": "18"})
    set_cell_paragraphs(r3_c[1], [make_p(ad_runs, left="105")])

    # Row 4: IEC, GSTIN, PAN | AD Name & Address
    r4_c = t0_rows[4].findall(f"{W}tc")
    set_cell_paragraphs(
        r4_c[0],
        [
            make_p([{"text": "IE Code: ", "bold": True, "sz": "18"}, {"text": data["iec"], "sz": "18"}], left="107"),
            make_p([{"text": "GSTIN: ", "bold": True, "sz": "18"}, {"text": data["gstin"], "sz": "18"}], left="107"),
            make_p([{"text": "PAN: ", "bold": True, "sz": "18"}, {"text": data["pan"], "sz": "18"}], left="107"),
        ],
    )
    ad_lines = [make_p([{"text": "AD Name & Address:", "bold": True, "sz": "18"}], left="105")]
    bank_line = ", ".join(p for p in [data["bank_name"], data["bank_branch"]] if p)
    if bank_line:
        ad_lines.append(make_p([{"text": bank_line, "sz": "18"}], left="105"))
    if data["account_no"] or data["ifsc"]:
        parts = []
        if data["account_no"]:
            parts.append(f"A/c No.: {data['account_no']}")
        if data["ifsc"]:
            parts.append(f"IFSC: {data['ifsc']}")
        ad_lines.append(make_p([{"text": "  |  ".join(parts), "sz": "18"}], left="105"))
    set_cell_paragraphs(r4_c[1], ad_lines)

    # Row 5: Exporter Name & Address | Mode of Realisation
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

    real_sel = data["mode_of_realisation"].strip().lower()
    is_lc = real_sel in ("l/c", "lc")
    is_bg = real_sel == "bg"
    is_oth = not (is_lc or is_bg)
    set_cell_paragraphs(
        r5_c[1],
        [
            make_p(
                [
                    {"text": "Mode of Realisation: ", "bold": True, "sz": "18"},
                    {"text": "[✓] L/C" if is_lc else "[ ] L/C", "bold": is_lc, "sz": "18"},
                    {"text": "   ", "sz": "18"},
                    {"text": "[✓] BG" if is_bg else "[ ] BG", "bold": is_bg, "sz": "18"},
                ],
                left="105",
            ),
            make_p(
                [
                    {"text": "[✓] Others" if is_oth else "[ ] Others", "bold": is_oth, "sz": "18"},
                    {
                        "text": " (advance payment, etc. including transfer/remittance to bank a/c maintained overseas)",
                        "sz": "17",
                    },
                ],
                left="105",
            ),
        ],
    )

    # Row 6: Consignee | Port of Loading
    r6_c = t0_rows[6].findall(f"{W}tc")
    consignee_text = data["consignee"] or (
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
    pol_runs = [{"text": "Port of Loading / Source Port in case of SEZ :", "bold": True, "sz": "18"}]
    if data["port_of_loading"]:
        pol_runs.append({"text": f" {data['port_of_loading']}", "sz": "18"})
    set_cell_paragraphs(r6_c[1], [make_p(pol_runs, left="105")])

    # Row 7: Third Party | Country | Port of Discharge
    r7_c = t0_rows[7].findall(f"{W}tc")
    tp_p1 = [{"text": "Third Party name & Address (In case of third Party Payments for Exports)", "bold": True, "sz": "17"}]
    if data["third_party"]:
        tp_p1.append({"text": f": {data['third_party']}", "sz": "17"})
    tp_p2 = [{"text": "Relationship between Exporter & Third Party:", "bold": True, "sz": "17"}]
    if data["third_party_rel"]:
        tp_p2.append({"text": f" {data['third_party_rel']}", "sz": "17"})
    set_cell_paragraphs(r7_c[0], [make_p(tp_p1, left="107"), make_p(tp_p2, left="107")])

    c_dest_ps = [make_p([{"text": "Country of Final Destination:", "bold": True, "sz": "18"}], left="105")]
    if countries_str:
        c_dest_ps.append(make_p([{"text": countries_str, "sz": "17"}], left="105"))
    set_cell_paragraphs(r7_c[1], c_dest_ps)

    pod_ps = [make_p([{"text": "Port of Discharge:", "bold": True, "sz": "18"}], left="105")]
    if data["port_of_discharge"]:
        pod_ps.append(make_p([{"text": data["port_of_discharge"], "sz": "17"}], left="105"))
    set_cell_paragraphs(r7_c[2], pod_ps)

    # Row 8: Name of AD (LC/BG) | LEO Date
    r8_c = t0_rows[8].findall(f"{W}tc")
    lc_runs = [{"text": "Name of the AD and AD code, in case of LC/BG", "bold": True, "sz": "18"}]
    if data["ad_lc_bg"]:
        lc_runs.append({"text": f": {data['ad_lc_bg']}", "sz": "18"})
    set_cell_paragraphs(r8_c[0], [make_p(lc_runs, left="107")])

    leo_runs = [{"text": "Date of Let Export order (LEO):", "bold": True, "sz": "18"}]
    if data["leo_date"]:
        leo_runs.append({"text": f" {data['leo_date']}", "sz": "18"})
    set_cell_paragraphs(r8_c[1], [make_p(leo_runs, left="105")])

    # Row 9: Description of Goods/Services
    r9_c = t0_rows[9].findall(f"{W}tc")
    set_cell_paragraphs(
        r9_c[0], [make_p([{"text": "Description of Goods/Services:", "bold": True, "sz": "18"}], left="107")]
    )
    desc_label = f"{data['service_desc']} (SAC: {data['sac_code']})" if data["sac_code"] else data["service_desc"]
    set_cell_paragraphs(r9_c[1], [make_p([{"text": desc_label, "bold": True, "sz": "18"}], left="105")])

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
        net_str = format_standard_number(inv["net_amount"])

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
        set_cell_paragraphs(cells[7], [make_p([{"text": f"{inv['currency']} {net_str}", "sz": "16"}], left="20", right="30", align="right")], valign="center")
        set_cell_paragraphs(cells[8], [make_p([{"text": inv["contract"], "sz": "15"}], left="30", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[9], [make_p([{"text": inv["desc"], "sz": "15"}], left="30", right="20")], valign="center")
        set_cell_paragraphs(cells[10], [make_p([{"text": inv["sac"], "sz": "16"}], left="20", right="20", align="center")], valign="center")
        set_cell_paragraphs(cells[11], [make_p([{"text": inv["remarks"], "sz": "16"}], left="20", right="20", align="center")], valign="center")
        t1.insert(insert_pos + idx - 1, tr_new)

    # Total row
    tr_tot = copy.deepcopy(template_tr)
    set_row_min_height(tr_tot, 420)
    tot_c = tr_tot.findall(f"{W}tc")
    tot_fc_str = format_standard_number(total_fc)
    tot_net_str = format_standard_number(total_net_fc)
    inr_summary = f"INR {format_indian_number(total_inr)}" if total_inr is not None else ""

    set_cell_paragraphs(tot_c[0], [make_p([{"text": "", "sz": "16"}], left="20", right="20")], valign="center")
    set_cell_paragraphs(tot_c[1], [make_p([{"text": "Total", "bold": True, "sz": "16"}], left="40", right="30")], valign="center")
    set_cell_paragraphs(tot_c[2], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[3], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[4], [make_p([{"text": "", "sz": "15"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[5], [make_p([{"text": currency, "bold": True, "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[6], [make_p([{"text": tot_fc_str, "bold": True, "sz": "16"}], left="20", right="30", align="right")], valign="center")
    set_cell_paragraphs(tot_c[7], [make_p([{"text": f"{currency} {tot_net_str}", "bold": True, "sz": "16"}], left="20", right="30", align="right")], valign="center")
    set_cell_paragraphs(tot_c[8], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[9], [make_p([{"text": inr_summary, "bold": True, "sz": "15"}], left="30", right="20")], valign="center")
    set_cell_paragraphs(tot_c[10], [make_p([{"text": data["sac_code"], "bold": True, "sz": "16"}], left="20", right="20", align="center")], valign="center")
    set_cell_paragraphs(tot_c[11], [make_p([{"text": "", "sz": "16"}], left="20", right="20", align="center")], valign="center")
    t1.insert(insert_pos + len(invoices), tr_tot)

    t1_rows = t1.findall(f"{W}tr")
    for tr in t1_rows:
        update_row_widths(tr, new_grid)

    # Section 4: Exporter's Declaration
    realisation_display = data["realisation_date"] if data["realisation_date"] else "........................"
    date_line = (
        f"Date: {data['sign_date']}" + (" " * 85) + "(Signature of Exporter)"
        if data["sign_date"]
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

    return len(invoices), total_fc, total_inr


# ---------------------------------------------------------------------------
# 6. Desktop GUI Window (Tkinter) + Interactive Console Menu Fallback
# ---------------------------------------------------------------------------

def launch_gui():
    """Open a friendly desktop window with File Browse dialogs to generate EDF."""
    import tkinter as tk
    from tkinter import filedialog, messagebox

    script_dir = os.path.dirname(os.path.abspath(__file__))
    default_excel = ""
    for candidate in ("ewpl.xlsx", "ewpl.xls"):
        p = os.path.join(script_dir, candidate)
        if os.path.exists(p):
            default_excel = p
            break
    default_template = os.path.join(script_dir, "EDF.docx")
    if not os.path.exists(default_template):
        default_template = ""
    default_output = os.path.join(script_dir, "EDF_Filled.docx")

    root = tk.Tk()
    root.title("EDF Word Form Generator")
    root.geometry("660x420")
    root.resizable(False, False)

    pad = {"padx": 12, "pady": 6}

    header = tk.Label(
        root,
        text="RBI Export Declaration Form (EDF) Generator",
        font=("Arial", 14, "bold"),
        fg="#1F4E78",
    )
    header.pack(pady=(14, 4))

    sub = tk.Label(
        root,
        text="Select your Excel file (with Sales Register & EDF Details) and generate the Word form",
        font=("Arial", 9),
        fg="#555555",
    )
    sub.pack(pady=(0, 10))

    form = tk.Frame(root)
    form.pack(fill="x", padx=18)

    excel_var = tk.StringVar(value=default_excel)
    tpl_var = tk.StringVar(value=default_template)
    out_var = tk.StringVar(value=default_output)
    inr_var = tk.StringVar(value="")
    sac_var = tk.StringVar(value="")

    def load_preview_from_excel(path):
        if path and os.path.exists(path):
            try:
                parsed = parse_excel_for_edf(path)
                inr_var.set(str(parsed["total_inr"]) if parsed.get("total_inr") is not None else "")
                sac_var.set(parsed.get("sac_code", "998313"))
                status_var.set(
                    f"Loaded '{os.path.basename(path)}': {len(parsed['invoices'])} invoices found."
                )
            except Exception as exc:
                status_var.set(f"Could not preview Excel: {exc}")

    def browse_excel():
        path = filedialog.askopenfilename(
            title="Select Sales Register Excel File",
            initialdir=script_dir,
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
        )
        if path:
            excel_var.set(path)
            base_dir = os.path.dirname(path)
            base_name = os.path.splitext(os.path.basename(path))[0]
            out_var.set(os.path.join(base_dir, f"EDF_{base_name}.docx"))
            load_preview_from_excel(path)

    def browse_template():
        path = filedialog.askopenfilename(
            title="Select Blank EDF.docx Template",
            initialdir=script_dir,
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")],
        )
        if path:
            tpl_var.set(path)

    def browse_output():
        path = filedialog.asksaveasfilename(
            title="Save Filled EDF Word File As",
            initialdir=script_dir,
            initialfile=os.path.basename(out_var.get() or "EDF_Filled.docx"),
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")],
        )
        if path:
            out_var.set(path)

    # Row 0: Excel
    tk.Label(form, text="1. Excel File (.xlsx / .xls):", font=("Arial", 10, "bold"), anchor="w").grid(
        row=0, column=0, sticky="w", **pad
    )
    tk.Entry(form, textvariable=excel_var, width=48).grid(row=0, column=1, **pad)
    tk.Button(form, text="Browse...", width=10, command=browse_excel).grid(row=0, column=2, **pad)

    # Row 1: Word Template
    tk.Label(form, text="2. Blank EDF Template (.docx):", font=("Arial", 10, "bold"), anchor="w").grid(
        row=1, column=0, sticky="w", **pad
    )
    tk.Entry(form, textvariable=tpl_var, width=48).grid(row=1, column=1, **pad)
    tk.Button(form, text="Browse...", width=10, command=browse_template).grid(row=1, column=2, **pad)

    # Row 2: Output Word File
    tk.Label(form, text="3. Save Output Word As:", font=("Arial", 10, "bold"), anchor="w").grid(
        row=2, column=0, sticky="w", **pad
    )
    tk.Entry(form, textvariable=out_var, width=48).grid(row=2, column=1, **pad)
    tk.Button(form, text="Save As...", width=10, command=browse_output).grid(row=2, column=2, **pad)

    # Row 3: Optional overrides (pre-filled from Excel EDF Details sheet)
    tk.Label(form, text="Total INR Value (from Excel):", font=("Arial", 9), anchor="w").grid(
        row=3, column=0, sticky="w", **pad
    )
    inr_frame = tk.Frame(form)
    inr_frame.grid(row=3, column=1, columnspan=2, sticky="w", padx=12, pady=6)
    tk.Entry(inr_frame, textvariable=inr_var, width=20).pack(side="left")
    tk.Label(inr_frame, text="   SAC Code:", font=("Arial", 9)).pack(side="left")
    tk.Entry(inr_frame, textvariable=sac_var, width=12).pack(side="left", padx=(6, 0))

    status_var = tk.StringVar(value="Select your Excel file and click 'Generate EDF Word File'.")
    status_lbl = tk.Label(root, textvariable=status_var, font=("Arial", 9), fg="#333333", wraplength=600)
    status_lbl.pack(pady=(12, 8))

    if default_excel:
        load_preview_from_excel(default_excel)

    def on_generate():
        ex_path = excel_var.get().strip()
        tp_path = tpl_var.get().strip()
        op_path = out_var.get().strip()

        if not ex_path or not os.path.exists(ex_path):
            messagebox.showerror("Missing Excel File", "Please select a valid Excel (.xlsx / .xls) file.")
            return
        if not tp_path or not os.path.exists(tp_path):
            messagebox.showerror("Missing Template", "Please select the blank EDF.docx template file.")
            return
        if not op_path:
            messagebox.showerror("Missing Output Path", "Please choose where to save the generated Word file.")
            return

        try:
            data = parse_excel_for_edf(ex_path)
            if inr_var.get().strip():
                override_inr = parse_decimal_safe(inr_var.get())
                if override_inr is not None:
                    data["total_inr"] = override_inr
            if sac_var.get().strip():
                data["sac_code"] = sac_var.get().strip()
                for inv in data["invoices"]:
                    if not inv["sac"]:
                        inv["sac"] = data["sac_code"]

            count, total_fc, total_inr = generate_edf_docx(tp_path, op_path, data)
            inr_msg = (
                f"\nTotal INR: Rs. {format_indian_number(total_inr)}\n({inr_to_words(total_inr)})"
                if total_inr is not None
                else ""
            )
            msg = (
                f"EDF Word file generated successfully!\n\n"
                f"Saved to:\n{op_path}\n\n"
                f"Invoices: {count}\n"
                f"Total ({data['currency']}): {data['currency']} {format_standard_number(total_fc)}"
                f"{inr_msg}"
            )
            status_var.set(f"Success! Saved to {op_path}")
            messagebox.showinfo("EDF Generated Successfully", msg)
        except Exception as exc:
            traceback.print_exc()
            status_var.set(f"Error: {exc}")
            messagebox.showerror("Error Generating EDF", str(exc))

    btn = tk.Button(
        root,
        text="Generate EDF Word File",
        font=("Arial", 11, "bold"),
        bg="#1F4E78",
        fg="white",
        activebackground="#163A59",
        activeforeground="white",
        padx=22,
        pady=8,
        command=on_generate,
    )
    btn.pack(pady=8)

    root.mainloop()


def launch_console_menu():
    """Interactive terminal menu when Tkinter/display is unavailable."""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    print("=" * 68)
    print("       RBI EXPORT DECLARATION FORM (EDF) - EXCEL TO WORD MENU")
    print("=" * 68)

    excel_files = sorted(
        f for f in os.listdir(script_dir) if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("~$")
    )

    if excel_files:
        print("\nExcel files found in current folder:")
        for i, fname in enumerate(excel_files, start=1):
            print(f"  [{i}] {fname}")
        print("  [C] Enter a custom Excel file path")
        choice = input(f"\nSelect Excel file [1-{len(excel_files)} or C] (default: 1): ").strip()
        if not choice:
            excel_path = os.path.join(script_dir, excel_files[0])
        elif choice.isdigit() and 1 <= int(choice) <= len(excel_files):
            excel_path = os.path.join(script_dir, excel_files[int(choice) - 1])
        else:
            excel_path = input("Enter full path to Excel file: ").strip().strip('"').strip("'")
    else:
        excel_path = input("\nEnter path to Excel file (.xlsx / .xls): ").strip().strip('"').strip("'")

    if not os.path.exists(excel_path):
        print(f"\n[ERROR] File not found: {excel_path}")
        input("\nPress Enter to exit...")
        return

    default_tpl = os.path.join(script_dir, "EDF.docx")
    tpl_in = input(f"Blank EDF Word template [{default_tpl}]: ").strip().strip('"').strip("'")
    tpl_path = tpl_in if tpl_in else default_tpl

    default_out = os.path.join(script_dir, "EDF_Filled.docx")
    out_in = input(f"Output Word file name [{default_out}]: ").strip().strip('"').strip("'")
    out_path = out_in if out_in else default_out

    data = parse_excel_for_edf(excel_path)
    cur_inr = str(data["total_inr"]) if data.get("total_inr") is not None else "blank"
    inr_in = input(f"Total INR Value (from Excel: {cur_inr}) [Press Enter to keep]: ").strip()
    if inr_in:
        parsed_inr = parse_decimal_safe(inr_in)
        if parsed_inr is not None:
            data["total_inr"] = parsed_inr

    count, total_fc, total_inr = generate_edf_docx(tpl_path, out_path, data)
    print("\n" + "-" * 68)
    print(f"SUCCESS! Generated '{out_path}'")
    print(f"  Exporter    : {data['exporter_name']}")
    print(f"  Invoices    : {count}")
    print(f"  Total ({data['currency']}) : {data['currency']} {format_standard_number(total_fc)}")
    if total_inr is not None:
        print(f"  Total (INR) : INR {format_indian_number(total_inr)}")
        print(f"  In Words    : {inr_to_words(total_inr)}")
    print("-" * 68)
    input("\nPress Enter to close...")


# ---------------------------------------------------------------------------
# 7. Entrypoint
# ---------------------------------------------------------------------------

def main():
    # If run with no command-line arguments (e.g., double-clicked in Windows Explorer),
    # launch the interactive GUI window (or console menu fallback) so it never flashes & closes!
    if len(sys.argv) == 1:
        try:
            launch_gui()
            return
        except Exception:
            # No display / Tkinter not installed -> use interactive terminal menu
            try:
                launch_console_menu()
            except Exception as exc:
                traceback.print_exc()
                input(f"\nError: {exc}\nPress Enter to close...")
            return

    parser = argparse.ArgumentParser(
        description="Generate filled RBI Export Declaration Form (.docx) from Excel."
    )
    parser.add_argument("--gui", action="store_true", help="Open the graphical file-picker window")
    parser.add_argument("--menu", action="store_true", help="Open the interactive terminal file-selection menu")
    parser.add_argument("--cli", action="store_true", help="Run non-interactively using CLI options")
    parser.add_argument("--excel", "-e", default="ewpl.xls", help="Input Excel file (.xlsx / .xls)")
    parser.add_argument("--template", "-t", default="EDF.docx", help="Blank EDF Word template (default: EDF.docx)")
    parser.add_argument("--output", "-o", default="EDF_Filled.docx", help="Output filled EDF Word file")
    parser.add_argument("--total-inr", type=Decimal, default=None, help="Override Total INR value")
    parser.add_argument("--exchange-rate", type=Decimal, default=None, help="Override FX rate")
    parser.add_argument("--sac", default=None, help="Override SAC code")
    parser.add_argument("--ad-code", default=None, help="Override 7-digit AD Code")

    args = parser.parse_args()

    if args.gui:
        launch_gui()
        return
    if args.menu:
        launch_console_menu()
        return

    if not os.path.exists(args.excel):
        sys.exit(f"Error: Excel file not found: {args.excel}")
    if not os.path.exists(args.template):
        sys.exit(f"Error: Template Word file not found: {args.template}")

    data = parse_excel_for_edf(args.excel)
    if args.total_inr is not None:
        data["total_inr"] = args.total_inr
    if args.exchange_rate is not None:
        data["fx_rate"] = args.exchange_rate
    if args.sac is not None:
        data["sac_code"] = args.sac
        for inv in data["invoices"]:
            inv["sac"] = args.sac
    if args.ad_code is not None:
        data["ad_code"] = args.ad_code

    count, total_fc, total_inr = generate_edf_docx(args.template, args.output, data)
    print(f"Generated '{args.output}' from '{args.excel}'")
    print(f"  Exporter    : {data['exporter_name']}")
    print(f"  Invoices    : {count}")
    print(f"  Total ({data['currency']}) : {data['currency']} {format_standard_number(total_fc)}")
    if total_inr is not None:
        print(f"  Total (INR) : INR {format_indian_number(total_inr)} ({inr_to_words(total_inr)})")


if __name__ == "__main__":
    main()
