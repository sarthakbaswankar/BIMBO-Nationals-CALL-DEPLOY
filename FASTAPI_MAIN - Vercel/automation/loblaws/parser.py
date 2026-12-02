"""Loblaws remittance (.xlsx, as received from Loblaws or the team's '$' sheet) -> invoice lines.

The file is a list of records; column A names the record type:
    REMITTANCE SUMMARY   header row, then one data row: EFT number, trading partner, vendor, total amount, EFT date
    REMITTANCE           header row (Store Number, Invoice Date, Invoice, Net, Gross, Discount, PO Number),
                         then one row per invoice paid or deducted
    DSD ADJ TOTAL / DSD ADJ DETAIL / MARKET ADJUSTMENTS / COUPON   headers only in every sample so far
Columns are found by their header names, so the team's habit of moving Net before Gross does not matter.
"""
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pandas as pd

from common.keys import clean

LINE_COLUMNS = {"store": "store number", "invoice_date": "invoice date", "invoice": "invoice", "net": "net",
                "gross": "gross", "discount": "discount", "po": "po number"}
OTHER_RECORDS = ("DSD ADJ TOTAL", "DSD ADJ DETAIL", "MARKET ADJUSTMENTS", "COUPON")


@dataclass
class LoblawsRemittance:
    path: Path
    eft: str
    total: float
    eft_date: date | None
    lines: pd.DataFrame
    exceptions: list = field(default_factory=list)


def _norm(v):
    return re.sub(r"\s+", " ", str(v or "")).strip().lower()


def _yyyymmdd(v):
    s = clean(v)
    if re.fullmatch(r"20\d{6}", s):
        try:
            return datetime.strptime(s, "%Y%m%d").date()
        except ValueError:
            return None
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def name_parts(file_name):
    """'LOBLAWS_NAC2020094821_090826 Remittance.xlsx' -> ('2020094821', date(2026, 9, 8))."""
    m = re.search(r"NAC(\d{6,})(?:_(\d{6}))?", Path(file_name).stem, re.I)
    if not m:
        return None, None
    day = None
    if m.group(2):
        try:
            day = datetime.strptime(m.group(2), "%m%d%y").date()
        except ValueError:
            pass
    return m.group(1), day


def _summary(row):
    """REMITTANCE SUMMARY data row -> (EFT number, total, EFT date). The values sit one column right of their
    headers in the files seen so far, so they are recognised by their form, not by position."""
    eft = total = day = None
    for v in row[1:]:
        if v is None or isinstance(v, str) and not v.strip().isdigit():
            continue
        if day is None and _yyyymmdd(v):
            day = _yyyymmdd(v)
        elif eft is None and re.fullmatch(r"\d{6,}", clean(v)):
            eft = clean(v)
        elif total is None and isinstance(v, (int, float)):
            total = round(float(v), 2)
    return eft, total, day


def parse_loblaws(path):
    path = Path(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = next((s for s in wb.worksheets if s.title in ("$", "Remittance")), wb.worksheets[0])
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    cols, eft, total, day, recs, exceptions = None, None, None, None, [], []
    for i, r in enumerate(rows, start=1):
        if not r or r[0] is None:
            continue
        kind = clean(r[0]).upper()
        if kind == "REMITTANCE" and any(_norm(v) == "invoice" for v in r):
            cols = {k: next((j for j, v in enumerate(r) if _norm(v) == name), None) for k, name in LINE_COLUMNS.items()}
            continue
        if kind == "REMITTANCE SUMMARY":
            if not any(_norm(v) == "eft number" for v in r):
                eft, total, day = _summary(r)
            continue
        if kind == "REMITTANCE" and cols:
            def get(k):
                j = cols.get(k)
                return r[j] if j is not None and j < len(r) else None
            net = pd.to_numeric(get("net"), errors="coerce")
            if net != net:                                     # NaN: not an amount
                exceptions.append({"Row": i, "Text": " | ".join(clean(v) for v in r if v is not None)})
                continue
            gross = pd.to_numeric(get("gross"), errors="coerce")
            disc = pd.to_numeric(get("discount"), errors="coerce")
            recs.append({"Row": i, "Store": clean(get("store")), "Invoice Date": _yyyymmdd(get("invoice_date")),
                         "Invoice": clean(get("invoice")), "Net": round(float(net), 2),
                         "Gross": round(float(gross), 2) if gross == gross else None,
                         "Discount": round(float(disc), 2) if disc == disc else 0.0, "PO Number": clean(get("po"))})
        elif kind in OTHER_RECORDS and any(isinstance(v, (int, float)) for v in r[1:]):
            exceptions.append({"Row": i, "Text": f"{kind} record (not handled yet): "
                                                 + " | ".join(clean(v) for v in r[1:] if v is not None)})
    if cols is None:
        raise ValueError(f"No REMITTANCE header row (Store Number / Invoice / Net) in {path.name}")
    name_eft, name_day = name_parts(path.name)
    lines = pd.DataFrame(recs, columns=["Row", "Store", "Invoice Date", "Invoice", "Net", "Gross", "Discount",
                                        "PO Number"])
    return LoblawsRemittance(path=path, eft=eft or name_eft or "", eft_date=day or name_day,
                             total=total if total is not None else round(float(lines["Net"].sum()), 2),
                             lines=lines, exceptions=exceptions)
