"""Run parameters.

DEFAULTS is the single source of truth for every tunable value. The rules
workbook builder writes these rows into the `Parameters` sheet, and at run
time `load_params()` reads that sheet back, so the AR team can change a value
in Excel without touching the code.
"""
from pathlib import Path

import openpyxl

CODES_DIR = Path(__file__).resolve().parent.parent
RULES_PATH = CODES_DIR / "Set of rules for automation" / "National_Customers_Automation_Rules.xlsx"

# (customer, parameter, default value, description)
DEFAULTS = [
    # ---- common -------------------------------------------------------------
    ("COMMON", "TRX_TYPE_DR", "CACBC-DEDUC-MGMT-DR", "Transaction type for positive upload amounts (debit)"),
    ("COMMON", "TRX_TYPE_CR", "CACBC-DEDUC-MGMT-CR", "Transaction type for negative upload amounts (credit)"),
    ("COMMON", "BUSINESS_UNIT", "CACBC","AutoInvoice business unit (fixed column; confirm exact name from team template)"),
    ("COMMON", "BATCH_SOURCE", "Import", "AutoInvoice transaction batch source (fixed column; confirm from team template)"),
    ("COMMON", "LINE_TYPE", "LINE", "AutoInvoice transaction line type"),
    ("COMMON", "CURRENCY", "CAD", "Currency code"),
    ("COMMON", "AMOUNT_EPSILON", 0.005, "Amounts closer than this are treated as equal (rounding)"),
    ("COMMON", "TEST_OUTPUT_ROOT", str(CODES_DIR / "Output"),
     "Root folder for test-run outputs (batch and run sub-folders are created inside it; names are kept short "
     "so full paths stay within Excel's 218-character limit)"),
    ("COMMON", "CLOSED_INVOICE_API", True, "Y = ask Oracle (REST API, TESTING/.env) whether a number not in the open "
     "item report exists and is closed: Metro SB INV-, Walmart DUP-, Costco note. N = provisional NF as before"),
    ("COMMON", "FILENAME_EXTRA_SECONDS", 40,"Seconds added to the processing time shown in the output file name"),
    ("COMMON", "SUFFIX_STYLE", "number","Duplicate reference suffix: 'number' (-1, -2), 'date' (-MMDDYY) or 'mmdd' "
     "(already in Oracle -> -MMDD, repeated in this run -> -1, -2)"),
    # ---- Metro --------------------------------------------------------------
    ("METRO", "WO_TOLERANCE", 10.00, "Write-off tolerance in $ (deduction net / matched variance)"),
    ("METRO", "WO_INCLUSIVE", True, "Y = exactly +/-10.00 is a write-off"),
    ("METRO", "INVOICE_MIN_DIGITS", 10, "N/A numbers with fewer significant digits than this are deductions"),
    ("METRO", "REGION_CA6", "Ontario", "Remittance file code CA6 -> region"),
    ("METRO", "REGION_CA5", "Quebec", "Remittance file code CA5 -> region"),
    ("METRO", "BILLTO_ONTARIO", "60477295", "Metro Ontario bill-to / receipt customer account"),
    ("METRO", "BILLTO_QUEBEC", "60503130", "Metro Quebec (Richelieu) bill-to / receipt customer account"),
    ("METRO", "GROUP_BILLTOS",
     ["60477295", "60463677", "60503130", "60453574", "60527663", "9201257", "60477237", "60503156"],
     "Bill-tos searched for matches (Metro Ontario, Metro Richelieu, Adonis). Others are never matched."),
    ("METRO", "TERMS_DR", "Net 15", "Payment terms for positive (debit) upload lines"),
    ("METRO", "TERMS_CR", "", "Payment terms for negative (credit) upload lines"),
    ("METRO", "NAC_PREFIX", "NAC", "Receipt / balancing credit memo prefix; NAC + last 7 digits of control"),
    ("METRO", "CONTROL_DIGITS", 7, "Number of trailing control-number digits used in NAC / DISC names"),
    ("METRO", "DISC_PREFIX", "DISC-", "Discount debit memo prefix"),
    ("METRO", "DISC_BASIS", "TOTAL",
     "TOTAL = DISC is the whole remittance discount and NF/SB upload at gross (handwritten notes). "
     "MATCHED = DISC is discount on matched invoices and NF/SB upload at net."),
    ("METRO", "NF_PREFIX", "NF-", "Not-found invoice prefix"),
    ("METRO", "SB_PREFIX", "SB INV-", "Should-be invoice prefix"),
    ("METRO", "RECEIPT_METHOD", "CB EFT JPM", "Receipt method (confirm exact Oracle name)"),
    ("METRO", "BATCH_NAME_PATTERN", "Metro {region} {yymmdd}", "Receipt batch name pattern"),
    # ---- Costco -------------------------------------------------------------
    ("COSTCO", "WO_TOLERANCE", 11.00, "Write-off tolerance in $ on residual net variance (L)"),
    ("COSTCO", "WO_INCLUSIVE", True, "Y = exactly +/-11.00 is a write-off"),
    ("COSTCO", "BILLTO_ATLANTIC", "60455728", "Atlantic bill-to (region letter A)"),
    ("COSTCO", "BILLTO_WESTERN", "60463822", "Western bill-to (region letter W)"),
    ("COSTCO", "BILLTO_ONTARIO", "60477275", "Ontario bill-to (region letter O); also receives all deductions"),
    ("COSTCO", "BILLTO_QUEBEC", "60503143", "Quebec bill-to (region letter Q)"),
    ("COSTCO", "BILLTO_ONTARIO_EXTRA", ["60568255"], "Additional bill-tos that belong to Ontario"),
    ("COSTCO", "DEDUCTION_PREFIXES", ["RV", "65", "14", "604"], "Not-found references starting with these are deductions"),
    ("COSTCO", "DEDUCTION_MIN_DIGITS", 13, "Not-found numbers with at least this many digits (after removing leading zeros) are deductions"),
    ("COSTCO", "NEIGHBOUR_OFFSETS", [1, 2, -1, -2], "Invoice-number neighbours tried (x+1, x+2, x-1, x-2)"),
    ("COSTCO", "MAX_COMBINATION", 0, "P-07: max open items combined to explain one payment line exactly; 0 = no "
     "fixed limit (help doc '2, 4 or more': sizes 1-4 always, larger while the search stays small)"),
    ("COSTCO", "MAX_CANDIDATES", 30, "Max open items per ship-to/date considered in the combination search"),
    ("COSTCO", "SEARCH_DAY_BEFORE", True, "Also search the ship-to on the day before"),
    ("COSTCO", "REDUCE_DAYS_BACK", 0, "P-06: after the exact search, keep applying the paid invoice's ship-to's open "
     "items that reduce the variance, dated the same day (0) or up to this many days back. 0 is closest to the team "
     "(19 days, 04-Nov: upload 89.6% vs 88.2% with 1 day back)"),
    ("COSTCO", "MAX_REDUCE_ITEMS", 10, "P-06 / P-07: max open items added one by one to reduce one variance "
     "(no fixed limit of 4 as in the exact combination search)"),
    ("COSTCO", "NEIGHBOUR_EXACT_RANGE", 10, "C-12 R1: neighbours x+-1 .. x+-n tried for an EXACT match (closest "
     "number first); partial neighbours stay NEIGHBOUR_OFFSETS"),
    ("COSTCO", "SET_TO_WO_MAX", 3, "C-22 R2b: largest set of same-date items that may leave a rest within the "
     "write-off tolerance (0 or 1 = off). 40 samples: team 60 such lines"),
    ("COSTCO", "REDUCE_PAST_ZERO", True, "C-14 R6: Y = an item may take the variance past 0 when the rest gets "
     "smaller (team: 574 lines, e.g. store 1090 -379.42 -> +183.08); N = never past 0"),
    ("COSTCO", "CLOSE_DAYS_BACK", 3, "C-23 R8a: a line that would be SP / OP may close EXACTLY with items dated up to "
     "this many days back (pair bigger than the gap allowed); -1 = off"),
    ("COSTCO", "CLOSE_CROSS_PCT", 0.01, "C-24 R8b: a line that would be SP / OP may take ONE same-date item past 0 "
     "when the rest is at most this share of the gap (store 1747: 1,976.96 -> SP 18.28); 0 = off"),
    ("COSTCO", "SUFFIX_STYLE", "mmdd", "P-08: reference already in Oracle -> -MMDD (today's date); repeated in this "
     "run -> -1, -2"),
    ("COSTCO", "REVIEW_RESIDUAL_ABOVE", 1000.00, "SP/OP residuals larger than this $ are also listed on the Review sheet"),
    ("COSTCO", "NF_LEADING_ZERO", False, "Y = NF-026866321582 ; N = NF-26866321582 (team's current convention)"),
    ("COSTCO", "TERMS_DR", "", "Payment terms for positive (debit) upload lines (confirm)"),
    ("COSTCO", "TERMS_CR", "", "Payment terms for negative (credit) upload lines"),
    ("COSTCO", "NAC_PATTERN", "NAC{payment}-{letter}", "Regional balancing line name"),
    ("COSTCO", "RECEIPT_METHOD", "CB EFT JPM", "Receipt method (confirm exact Oracle name)"),
    # ---- Walmart ------------------------------------------------------------
    ("WALMART", "BILLTO_ATLANTIC", "60454692", "Atlantic bill-to (region letter A)"),
    ("WALMART", "BILLTO_WESTERN", "60463679", "Western bill-to (region letter W)"),
    ("WALMART", "BILLTO_ONTARIO", "60477299", "Ontario bill-to (region letter O); also the receipt customer account"),
    ("WALMART", "BILLTO_QUEBEC", "60503168", "Quebec bill-to (region letter Q)"),
    ("WALMART", "BILLTO_ONTARIO_EXTRA", ["9207160"], "Additional bill-tos grouped with Ontario ('Ontario additional')"),
    ("WALMART", "PAYMENT_CODE", 0, "Deduction code of a normal invoice payment; every other code is a deduction"),
    ("WALMART", "DEDUCTION_REF_PATTERN", "{letter}-NAC{check}-{code}",
     "One upload line per region and deduction code (e.g. A-NAC001469207-110)"),
    ("WALMART", "NAC_PATTERN", "{letter}-NAC{check}", "Regional balancing line (e.g. A-NAC001469207)"),
    ("WALMART", "TRADE_STORES", ["9000"], "Store numbers whose deductions are big trade deductions, set up one by one"),
    ("WALMART", "TRADE_REF_PATTERN", "{letter}-NAC{check}-{code}-{invoice}",
     "Reference of an individual trade deduction (confirm with the team)"),
    ("WALMART", "NF_PREFIX", "NF-", "Not-found invoice prefix"),
    ("WALMART", "WO_TOLERANCE", 0.00, "Write-off tolerance in $ on a matched invoice's difference (0 = never written "
     "off automatically; confirm with the team)"),
    ("WALMART", "WO_INCLUSIVE", True, "Y = a difference exactly at the tolerance is a write-off"),
    ("WALMART", "TERMS_DR", "Net 7", "Payment terms for positive (debit) upload lines"),
    ("WALMART", "TERMS_CR", "", "Payment terms for negative (credit) upload lines"),
    ("WALMART", "RECEIPT_METHOD", "CB EFT JPM", "Receipt method / batch source (CBT EFT JP Morgan)"),
    ("WALMART", "BATCH_NAME_PATTERN", "WM Walmart {mmddyy}", "Receipt batch name pattern"),
    # ---- Loblaws ------------------------------------------------------------
    ("LOBLAWS", "BILLTO_ATLANTIC", "60455049", "Atlantic bill-to (region letter A); also receives the L001 deductions, "
     "not-found numbers without a region pattern and the NAC line; receipt customer account"),
    ("LOBLAWS", "BILLTO_WESTERN", "60463886", "Western bill-to (region letter W)"),
    ("LOBLAWS", "BILLTO_ONTARIO", "60477290", "Ontario bill-to (region letter O)"),
    ("LOBLAWS", "BILLTO_QUEBEC", "60503134", "Quebec bill-to (region letter Q)"),
    ("LOBLAWS", "WO_TOLERANCE", 11.00, "Write-off tolerance in $ on paid - open (team: under 11 is a write-off)"),
    ("LOBLAWS", "WO_INCLUSIVE", True, "Y = exactly +/-11.00 is a write-off (13 team files: 11.00 written off)"),
    ("LOBLAWS", "DEDUCTION_STORES", ["L001"], "L-04: 'Store Number' values that mark a Loblaws deduction (uploaded "
     "on Atlantic under the number as received)"),
    ("LOBLAWS", "LAST_DIGITS_MATCH", 10, "L-06: a number not found is matched to the one open item with the same last "
     "n digits (team's =RIGHT(B,10) column); 0 = off"),
    ("LOBLAWS", "AMOUNT_MATCH_MAX_EDITS", 2, "L-07: a number not found is matched to an open item with exactly the "
     "paid amount whose number differs by at most n digits (typo, swap, missing / extra digit); 0 = off"),
    ("LOBLAWS", "NF_REF_DIGITS", 10, "L-14: NF- + the last n digits of the number (video 09/08: 10); 0 = whole number"),
    ("LOBLAWS", "SHORT_INVOICE_MAX_DIGITS", 9, "L-15: numbers with at most this many digits (or text only) are named "
     "<store>-<invoice>-<MMDD of the invoice date> instead of NF-"),
    ("LOBLAWS", "NF_OTHER_REGION", "Atlantic", "L-14: region of a not-found number that is neither 12 digits starting "
     "1/2/3 nor 11 digits"),
    ("LOBLAWS", "REF_MAX_LENGTH", 20, "Upload references longer than this are flagged (Oracle transaction number: 20 "
     "characters; the team aims for fewer than 20 but uploads 20, e.g. 7551-60503134-1231-1)"),
    ("LOBLAWS", "SUFFIX_STYLE", "mmdd", "L-16: reference already in Oracle -> -MMDD (today's date, as the team does); "
     "repeated in this run -> -1, -2"),
    ("LOBLAWS", "NF_PREFIX", "NF-", "Not-found invoice prefix"),
    ("LOBLAWS", "OP_PREFIX", "OP-", "Overpayment prefix (OP-<Oracle invoice>)"),
    ("LOBLAWS", "SP_PREFIX", "SP-", "Short payment prefix (SP-<Oracle credit>)"),
    ("LOBLAWS", "INASCR_PREFIX", "INASCR-", "Loblaws paid a credit against an open invoice (INASCR-<Oracle invoice>)"),
    ("LOBLAWS", "INASDR_PREFIX", "INASDR-", "Loblaws paid an amount against an open credit (INASDR-<Oracle credit>)"),
    ("LOBLAWS", "NAC_PATTERN", "NAC{eft}-A", "L-17: the one balancing line, on Atlantic (e.g. NAC2020094821-A)"),
    ("LOBLAWS", "TERMS_DR", "", "Payment terms for positive (debit) upload lines (confirm)"),
    ("LOBLAWS", "TERMS_CR", "", "Payment terms for negative (credit) upload lines"),
    ("LOBLAWS", "RECEIPT_METHOD", "CB EFT JPM", "Receipt method (confirm exact Oracle name)"),
    ("LOBLAWS", "BATCH_NAME_PATTERN", "Loblaws {yymmdd}", "Receipt batch name pattern (confirm)"),
]

REGION_LETTERS = {"Atlantic": "A", "Western": "W", "Ontario": "O", "Quebec": "Q"}


def _coerce(raw, default):
    """Convert a cell value from the Parameters sheet to the default's type."""
    if raw is None or raw == "":
        return "" if isinstance(default, str) else default
    if isinstance(default, bool):
        return str(raw).strip().upper() in ("Y", "YES", "TRUE", "1")
    if isinstance(default, list):
        items = [x.strip() for x in str(raw).split(",") if x.strip()]
        if default and isinstance(default[0], int):
            return [int(x) for x in items]
        return items
    if isinstance(default, int):
        return int(float(raw))
    if isinstance(default, float):
        return float(raw)
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)
    return str(raw).strip()


def to_cell(value):
    """Default value -> text written into the Parameters sheet."""
    if isinstance(value, bool):
        return "Y" if value else "N"
    if isinstance(value, list):
        return ", ".join(str(v) for v in value)
    return value


def rules_label(rules_path=None):
    path = Path(rules_path) if rules_path else RULES_PATH
    return f"{path.name} (Parameters sheet)" if path.exists() else "built-in defaults (rules workbook not found)"


def load_params(rules_path=None):
    params = {}
    for cust, name, default, _ in DEFAULTS:
        params.setdefault(cust, {})[name] = default
    path = Path(rules_path) if rules_path else RULES_PATH
    if not path.exists():
        return params
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise SystemExit(f"Cannot read the rules workbook (it is probably open in Excel). "
                         f"Close it and run again:\n  {path}")
    if "Parameters" not in wb.sheetnames:
        return params
    defaults = {(c, n): d for c, n, d, _ in DEFAULTS}
    for row in wb["Parameters"].iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None or row[1] is None:
            continue
        cust, name = str(row[0]).strip().upper(), str(row[1]).strip()
        if (cust, name) in defaults:
            params[cust][name] = _coerce(row[2], defaults[(cust, name)])
    return params
