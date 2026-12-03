"""Walmart remittance (Retail Link 'Detailed Information for Check #' export) -> lines.

The portal file has these columns (any order, located by header name):
  PO Number, Invoice Number, DC Number, Store Number, Division, Microfilm Number, Invoice Date, Invoice Amount,
  Date Paid, Discount, Amount Paid, Deduction Code
Only PO, invoice, store, invoice date, amount paid and deduction code are needed (W-01); the team's trimmed copy
(the CK sheet) has just those six and works the same way. Accepts .xlsx / .xlsm / .csv.
"""
import csv
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pandas as pd

from common.keys import clean

HEADERS = {
    "po number": "po", "invoice number": "invoice", "store number": "store", "invoice date": "invoice_date",
    "deduction code": "code", "dc number": "dc", "division": "division", "microfilm number": "microfilm",
    "invoice amount": "invoice_amount", "date paid": "date_paid", "discount": "discount",
}
REQUIRED = {"invoice", "store", "paid", "code"}


@dataclass
class WalmartRemittance:
    path: Path
    check: str = ""
    pay_date: date = None
    lines: pd.DataFrame = None
    exceptions: list = field(default_factory=list)

    @property
    def total(self):
        return round(float(self.lines["Paid"].sum()), 2)


def _header_key(text):
    t = re.sub(r"\s+", " ", clean(text).lower().replace("($)", "")).strip()
    if t.startswith("amount paid"):
        return "paid"
    return HEADERS.get(t)


def _rows(path):
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as fh:
            return [list(r) for r in csv.reader(fh)]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def _num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    s = clean(v).replace(",", "").replace("$", "")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    return round(float(s), 2) if s else 0.0


def _code(v):
    """Deduction code -> (number, description). Retail Link gives a number (21) or text with the number in brackets
    ('CONCEALED SHORTAGE [0021]' -> 21, 'CONCEALED SHORTAGE'); blank = 0 (normal invoice payment)."""
    s = clean(v)
    if not s:
        return 0, ""
    m = re.search(r"\[\s*(\d+)\s*\]", s)
    if m:
        return int(m.group(1)), re.sub(r"\s+", " ", s[:m.start()] + s[m.end():]).strip(" -")
    return int(_num(v)), ""


def _date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = clean(v)
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m/%d/%y", "%Y%m%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def check_from_name(name):
    """'WALMART_NAC001469207_081426...' -> '001469207'."""
    m = re.search(r"NAC(\d{6,})", name, re.I) or re.search(r"(?:check|chk)[ _#-]*(\d{6,})", name, re.I)
    return m.group(1) if m else ""


def date_from_name(name):
    """'..._081426...' (MMDDYY) -> 2026-08-14."""
    m = re.search(r"_(\d{2})(\d{2})(\d{2})(?=\D|$)", name)
    if not m:
        return None
    try:
        return date(2000 + int(m.group(3)), int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None


def parse_walmart(path):
    path = Path(path)
    rows = _rows(path)
    rem = WalmartRemittance(path=path)
    hdr_idx, cols = None, {}
    for i, r in enumerate(rows):
        keys = {_header_key(v): j for j, v in enumerate(r) if v is not None and _header_key(v)}
        if REQUIRED <= set(keys):
            hdr_idx, cols = i, keys
            break
        text = " ".join(clean(v) for v in r if v is not None)
        m = re.search(r"check\s*#?\s*:?\s*(?:NAC)?(\d{4,})", text, re.I)     # 'Check # 001469207' / '# NAC1354764'
        if m:
            rem.check = m.group(1)
    if hdr_idx is None:
        raise ValueError(f"No Walmart remittance header (Invoice Number / Store Number / Amount Paid / Deduction "
                         f"Code) found in {path.name}")
    out = []
    for i, r in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
        r = list(r) + [None] * (max(cols.values()) + 1 - len(r))
        inv = clean(r[cols["invoice"]])
        if not inv:
            continue
        try:
            paid = _num(r[cols["paid"]])
            code, code_text = _code(r[cols["code"]])
        except ValueError:
            rem.exceptions.append({"Row": i, "Text": " | ".join(clean(v) for v in r if v is not None)})
            continue
        rec = {"Row": i, "PO": clean(r[cols["po"]]) if "po" in cols else "", "Invoice": inv,
               "Store": clean(r[cols["store"]]),
               "Invoice Date": _date(r[cols["invoice_date"]]) if "invoice_date" in cols else None,
               "Paid": paid, "Code": code, "Code Text": code_text}
        for extra in ("dc", "division", "microfilm", "invoice_amount", "date_paid", "discount"):
            if extra in cols:
                rec[extra] = r[cols[extra]]
        out.append(rec)
    rem.lines = pd.DataFrame(out)
    rem.check = rem.check or check_from_name(path.name)
    paid_dates = [_date(x) for x in rem.lines.get("date_paid", [])] if "date_paid" in rem.lines else []
    paid_dates = [d for d in paid_dates if d]
    rem.pay_date = (max(set(paid_dates), key=paid_dates.count) if paid_dates else None) or date_from_name(path.name)
    return rem
