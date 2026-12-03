"""Sobeys remittance (820 EDI, as received: CAN_RMT_SOBEYAT-CA4-RMT_....csv, or the team's 'data' sheet) -> lines.

The file is a list of records; column A names the record type:
    REMITTANCE SUMMARY   header row, then one data row: control (EFT) number, vendor, total amount, EFT date
    REMITTANCE           header row (Control_Number, Store Number, Invoice Date, Invoice, Gross, Discount, Net),
                         then one row per line. The column after Net has no header: it holds the region letter
                         (Q / O / A / W). 'Store Number' now holds the province (QC, ON, NB ...).
    DSD ADJ TOTAL / DSD ADJ DETAIL / MARKET ADJUSTMENTS / COUPON   headers only in every sample so far
Sobeys takes its volume rebate inside the invoice: one invoice comes on two or three lines (amount, rebate lines).
Columns are found by their header names; the region column is the one named 'Region' or, if unnamed, the first
column after Net.
"""
import csv
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pandas as pd

from common.keys import clean

LINE_COLUMNS = {"province": "store number", "invoice_date": "invoice date", "invoice": "invoice", "net": "net",
                "gross": "gross", "discount": "discount"}
OTHER_RECORDS = ("DSD ADJ TOTAL", "DSD ADJ DETAIL", "MARKET ADJUSTMENTS", "COUPON")
REGION_LETTERS = {"Q", "O", "A", "W"}


@dataclass
class SobeysRemittance:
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


def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def name_parts(file_name):
    """'FEB 02 EFT2000417214 Remittance.xlsx' -> '2000417214'; 'CAN_RMT_SOBEYAT-CA4-RMT_1374_...csv' -> None."""
    m = re.search(r"EFT\s*#?(\d{6,})", Path(file_name).stem, re.I)
    return m.group(1) if m else None


def _summary(row):
    """REMITTANCE SUMMARY data row -> (EFT number, total, EFT date), recognised by form, not by position."""
    eft = total = day = None
    for v in row[1:]:
        if v is None or v == "":
            continue
        if day is None and _yyyymmdd(v):
            day = _yyyymmdd(v)
        elif eft is None and re.fullmatch(r"\d{6,}", clean(v)):
            eft = clean(v)
        elif total is None and _num(v) is not None and not re.fullmatch(r"[A-Za-z ]+", clean(v)):
            total = round(_num(v), 2)
    return eft, total, day


def _read_rows(path):
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
            return [[(c if c != "" else None) for c in r] for r in csv.reader(fh)]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = next((s for s in wb.worksheets if s.title in ("data", "Remittance")), wb.worksheets[0])
        return [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def parse_sobeys(path):
    path = Path(path)
    rows = _read_rows(path)
    cols, eft, total, day, recs, exceptions = None, None, None, None, [], []
    for i, r in enumerate(rows, start=1):
        if not r or r[0] is None:
            continue
        kind = clean(r[0]).upper()
        if kind == "REMITTANCE" and any(_norm(v) == "invoice" for v in r):
            cols = {k: next((j for j, v in enumerate(r) if _norm(v) == name), None) for k, name in LINE_COLUMNS.items()}
            named = next((j for j, v in enumerate(r) if _norm(v) == "region"), None)
            cols["region"] = named if named is not None else max(j for j in cols.values() if j is not None) + 1
            continue
        if kind == "REMITTANCE SUMMARY":
            if not any(_norm(v) in ("control number", "total amount") for v in r):
                eft, total, day = _summary(r)
            continue
        if kind == "REMITTANCE" and cols:
            def get(k):
                j = cols.get(k)
                return r[j] if j is not None and j < len(r) else None
            net = _num(get("net"))
            if net is None:
                exceptions.append({"Row": i, "Text": " | ".join(clean(v) for v in r if v is not None)})
                continue
            gross, disc = _num(get("gross")), _num(get("discount"))
            letter = clean(get("region")).upper()
            recs.append({"Row": i, "Province": clean(get("province")).upper(),
                         "Invoice Date": _yyyymmdd(get("invoice_date")), "Invoice": clean(get("invoice")),
                         "Gross": round(gross, 2) if gross is not None else None,
                         "Discount": round(disc, 2) if disc is not None else 0.0, "Net": round(net, 2),
                         "Region Letter": letter if letter in REGION_LETTERS else ""})
        elif kind in OTHER_RECORDS and any(_num(v) is not None for v in r[1:] if v not in (None, "")):
            exceptions.append({"Row": i, "Text": f"{kind} record (not handled yet): "
                                                 + " | ".join(clean(v) for v in r[1:] if v is not None)})
    if cols is None:
        raise ValueError(f"No REMITTANCE header row (Store Number / Invoice / Net) in {path.name}")
    lines = pd.DataFrame(recs, columns=["Row", "Province", "Invoice Date", "Invoice", "Gross", "Discount", "Net",
                                        "Region Letter"])
    return SobeysRemittance(path=path, eft=eft or name_parts(path.name) or "", eft_date=day,
                            total=total if total is not None else round(float(lines["Net"].sum()), 2),
                            lines=lines, exceptions=exceptions)
