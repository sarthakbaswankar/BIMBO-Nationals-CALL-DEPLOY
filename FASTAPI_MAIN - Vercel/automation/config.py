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
    ("METRO", "OVERPAY_SB", True, "M-08b: Y = an invoice paid more than open by over WO_TOLERANCE is applied at the "
     "open amount and the overpaid part is uploaded as SB INV-<invoice> (query sheet 24-Nov; team 01-23 "
     "226481300933: -28.17). Short pay over the tolerance stays on Review. N = applied at the paid amount (Review)"),
    ("METRO", "APPLY_NF_MEMO", True, "M-03b: Y = a payment of an invoice that has an open NF-<invoice> memo with "
     "the same amount is applied to that memo instead of a new NF- / SB INV- line (query sheet 24-Nov: 'Debit memo "
     "applied'); N = off"),
    ("METRO", "DUP_PREFIX", "DUP-", "M-11: same invoice and amount twice in one remittance -> applied again on the "
     "receipt + DUP-<12-digit invoice>-CR / -DR (query sheet 24-Nov; team 01-15 025533536318); empty = off"),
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
    ("COSTCO", "DEDUCTION_BARE", True, "C-06: Y = a deduction starting 65 / 14 / 604 is uploaded under the bare "
     "remittance number (6517871534, query sheet 24-Nov); 13+ digit numbers stay NF-<number>. N = NF-<number>"),
    ("COSTCO", "DEDUCTION_MIN_DIGITS", 13, "Not-found numbers with at least this many digits (after removing leading zeros) are deductions"),
    ("COSTCO", "NEIGHBOUR_OFFSETS", [1, 2, -1, -2], "Invoice-number neighbours tried (x+1, x+2, x-1, x-2)"),
    ("COSTCO", "MAX_COMBINATION", 0, "P-07: max open items combined to explain one payment line exactly; 0 = no "
     "fixed limit (help doc '2, 4 or more': sizes 1-4 always, larger while the search stays small)"),
    ("COSTCO", "MAX_CANDIDATES", 30, "Max open items per ship-to/date considered in the combination search"),
    ("COSTCO", "REDUCE_DAYS_BACK", 2, "C-25 search window, step 2: when the paid invoice's ship-to has no other open "
     "item on the invoice date, its open items dated up to this many days EARLIER are used (query sheet 24-Nov, "
     "answer 25-Nov); 0 = no step 2"),
    ("COSTCO", "SEARCH_STORE_SAME_DATE", True, "C-25 search window, step 3: when steps 1 and 2 find nothing, the open "
     "items of the same store number (its other ship-tos) on the invoice date are used; N = no step 3"),
    ("COSTCO", "MAX_REDUCE_ITEMS", 0, "C-14 R6: max open items added one by one to reduce one variance; 0 = no limit "
     "(query sheet 24-Nov: no maximum)"),
    ("COSTCO", "NEIGHBOUR_EXACT_RANGE", 10, "C-12 R1: neighbours x+-1 .. x+-n tried for an EXACT match (closest "
     "number first); partial neighbours stay NEIGHBOUR_OFFSETS"),
    ("COSTCO", "SET_TO_WO_MAX", 3, "C-22 R2b: largest set of same-date items that may leave a rest within the "
     "write-off tolerance (0 or 1 = off). 40 samples: team 60 such lines"),
    ("COSTCO", "REDUCE_PAST_ZERO", True, "C-14 R6: Y = an item may take the variance past 0 when the rest gets "
     "smaller (team: 574 lines, e.g. store 1090 -379.42 -> +183.08); N = never past 0"),
    ("COSTCO", "CLOSE_DAYS_BACK", -1, "C-23 R8a: a line that would be SP / OP may close EXACTLY with items dated up "
     "to this many days back (pair bigger than the gap allowed); -1 = off (query sheet 24-Nov: an OP is not closed "
     "with older-dated items)"),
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
    ("WALMART", "DEDUCTION_REF_PATTERN", "NAC{check}-{code}-{letter}",
     "One upload line per region and deduction code, region last (e.g. NAC001469207-21-A; naming file 24-Nov)"),
    ("WALMART", "NAC_PATTERN", "NAC{check}-{letter}", "Regional balancing line, region last (e.g. NAC001469207-A; "
     "naming file 24-Nov)"),
    ("WALMART", "TRADE_STORES", ["9000"], "Store numbers whose deductions are big trade deductions, set up one by one"),
    ("WALMART", "TRADE_REF_PATTERN", "NAC{check}-{code}-{invoice}",
     "Reference of an individual trade deduction, no region (e.g. NAC1355555-752-1175907, 22 characters, accepted "
     "for now: answer 25-Nov)"),
    ("WALMART", "NF_PREFIX", "NF-", "Not-found invoice prefix"),
    ("WALMART", "WO_TOLERANCE", 10.00, "Write-off tolerance in $ on a matched invoice's difference (query sheet "
     "24-Nov: +/-$10)"),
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
    ("LOBLAWS", "TYPO_FIRST_DIGITS", 7, "L-07: a number not found is corrected to an open item with exactly the paid "
     "amount, a date within TYPO_MAX_DAYS and the same ship-to as the store's other invoices, whose first n digits "
     "are the same "
     "(query sheet 24-Nov: 26543602354 -> 26543602351); same number of digits; 0 = off"),
    ("LOBLAWS", "TYPO_MAX_DAYS", 7, "L-07: the open item's date may be up to this many days from the remittance "
     "invoice date (the business's own examples are 3 and 7 days apart: 126156302771 31-Jan -> 126156302875 "
     "28-Jan; 26543602354 30-Jan -> 26543602351 23-Jan); 0 = same date only"),
    ("LOBLAWS", "NF_REF_DIGITS", 0, "L-14: NF- + the last n digits of the number; 0 = whole number (query sheet "
     "24-Nov: NF + transaction number, NF-302311990277)"),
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
    # ---- Sobeys -------------------------------------------------------------
    ("SOBEYS", "BILLTO_ATLANTIC", "60453589", "S-08: Atlantic main bill-to (589): Atlantic deductions, not-found lines "
     "and the Atlantic NAC line"),
    ("SOBEYS", "BILLTO_WESTERN", "60459289", "S-08: West main bill-to (289)"),
    ("SOBEYS", "BILLTO_ONTARIO", "60477322", "S-08: Ontario main bill-to (322)"),
    ("SOBEYS", "BILLTO_QUEBEC", "60503137", "S-08: Quebec main bill-to (137); also the receipt customer account"),
    ("SOBEYS", "VIR_ACCOUNTS",
     ["60503137:Quebec:NAC{eft}-Q", "60453589:Atlantic:A{eft}-VIR", "60454643:Atlantic:VIR{eft}",
      "60454787:Atlantic:VIR{eft}-A", "60477322:Ontario:O{eft}-VIR", "60477181:Ontario:VIR-O{eft}",
      "60459289:Western:W{eft}-VIR", "60463694:Western:S{eft}-VIR", "60463661:Western:P{eft}-VIR",
      "60463825:Western:T{eft}-VIR"],
     "S-05: bill-to:region:name of the volume rebate (VIR) line, one per bill-to (19 team workbooks). Differences "
     "on any other Sobeys bill-to go to the main bill-to of the line's region"),
    ("SOBEYS", "NAC_ATLANTIC", "NAC{eft} A", "S-09: Atlantic balancing line (team: NAC2000417214 A)"),
    ("SOBEYS", "NAC_WESTERN", "NAC{eft}-VL", "S-09: West balancing line"),
    ("SOBEYS", "NAC_ONTARIO", "NAC{eft}SO-O", "S-09: Ontario balancing line"),
    ("SOBEYS", "NAC_QUEBEC", "NAC-{eft}-Q", "S-09: Quebec balancing line (the Quebec VIR is NAC{eft}-Q)"),
    ("SOBEYS", "INVOICE_DIGITS", [11, 12], "S-03: numbers (digits only) of these lengths are invoices: looked up in "
     "Oracle, NF-<number> when not open. Anything else not open is a deduction"),
    ("SOBEYS", "DISTRIBUTION_PATTERN", r"[56]\d{4}", "S-06: distribution (warehouse) invoices: 5 digits starting 5 or "
     "6; a difference becomes SP-<number> on the invoice's bill-to"),
    ("SOBEYS", "LAST_DIGITS_ACCOUNTS", ["60454787:8"], "S-03: bill-to:n = also match on the last n digits within "
     "that bill-to (team's =RIGHT(A,8) on the Lawton sheet 787)"),
    ("SOBEYS", "NEW_BILLTO_PREFIX", "191", "S-10: 7-digit bill-tos (newer accounts, e.g. 9201256) are uploaded with "
     "this prefix (1919201256)"),
    ("SOBEYS", "NF_PREFIX", "NF-", "S-07: not-found invoice prefix"),
    ("SOBEYS", "SP_PREFIX", "SP-", "S-06: distribution invoice short pay prefix"),
    ("SOBEYS", "SUFFIX_STYLE", "number", "S-11: reference already in Oracle or repeated in this run -> -1, -2 "
     "(team FEB 09: 6 of 6 with -1; other forms seen: -26-1, -MMDD; to confirm)"),
    ("SOBEYS", "REF_MAX_LENGTH", 20, "Upload references longer than this are flagged (Oracle: 20 characters)"),
    ("SOBEYS", "DEDUCTION_PREFIX_REGIONS", ["PRATL:Atlantic", "PRONT:Ontario", "PRWBU:Western", "PRQUE:Quebec",
                                            "50:Western"],
     "S-04b: deduction without a region letter: reference starting with this -> region (PR<region> programs; "
     "50... = warehouse penalties, West)"),
    ("SOBEYS", "PROVINCE_REGIONS", ["NB:Atlantic", "NS:Atlantic", "NL:Atlantic", "PE:Atlantic", "QC:Atlantic",
                                    "ON:Ontario", "AB:Western", "BC:Western", "MB:Western", "SK:Western",
                                    "NT:Western"],
     "S-04b: deduction without a region letter or prefix: province -> region (team put QC deductions without a "
     "letter on Atlantic: 101030686, DM26-068; to confirm)"),
    ("SOBEYS", "DEDUCTION_OTHER_REGION", "Ontario", "S-04b: region of a deduction with no letter, prefix, invoice "
     "number or province (video: deductions without a region go to Ontario)"),
    ("SOBEYS", "ACCOUNT_MAP", ["60574428:60459289"], "S-06: Oracle bill-to -> bill-to used for the upload (team: "
     "SP on 60574428 is booked on West 289)"),
    ("SOBEYS", "NF_GROUP_MIN", 50, "S-07b: when a region has at least this many not-found invoices, they go on one "
     "line DUP-<main bill-to>-<yymmdd> (team: 154-331 Atlantic lines grouped; 14-16 kept one by one); 0 = off"),
    ("SOBEYS", "NF_GROUP_PATTERN", "DUP-{billto}-{yymmdd}", "S-07b: name of the grouped not-found line"),
    ("SOBEYS", "REVIEW_DIFF_SHARE", 0.5, "Review: a matched invoice whose difference is more than this share of the "
     "open amount (or paid more than open) is listed on Review"),
    ("SOBEYS", "TERMS_DR", "Net 14 Days", "Payment terms for positive (debit) upload lines (team workbooks)"),
    ("SOBEYS", "TERMS_CR", "", "Payment terms for negative (credit) upload lines"),
    ("SOBEYS", "RECEIPT_NUMBER_PATTERN", "NAC{eft}", "S-12: receipt number (video: NAC + the payment number)"),
    ("SOBEYS", "RECEIPT_METHOD", "CB EFT JPM", "Receipt method (video: batch source CB EFT; confirm exact name)"),
    ("SOBEYS", "BATCH_NAME_PATTERN", "Sobeys {yyyy_mm_dd}", "Receipt batch name (video: Sobeys 2026-09-03)"),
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
