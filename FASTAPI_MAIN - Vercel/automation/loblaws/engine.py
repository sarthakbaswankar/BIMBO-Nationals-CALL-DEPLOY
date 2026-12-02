"""Loblaws cash application: match, fix numbers, classify differences, upload, receipt, outputs.

Rule IDs (L-xx) are explained in loblaws/README_Loblaws_Rules.md. They follow the team's workbook (sheets $, VIEW,
N, ALT / WEST / ONT / QUE, NFD, TXN, Receipts) and the walkthrough of 08-Sep-2026, checked against 13 completed
team workbooks.
"""
import re
from collections import OrderedDict, defaultdict
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from common import timing
from common.controls import Controls
from common.excel_writer import CONTROL_SHEET_WIDTHS, write_workbook
from common.keys import clean, oracle_invoice_text, significant
from common.open_items import load_open_items, to_date
from common.references import RefRegistry
from common.rules import main_number, number_similarity, pattern_region, within_tolerance
from common.upload import receipt_frame, upload_frame
from config import REGION_LETTERS, load_params, rules_label
from loblaws.parser import parse_loblaws
from loblaws.summary import build_loblaws_summary

REGIONS = ["Atlantic", "Western", "Ontario", "Quebec"]
STATUS_ORDER = {"Matched": 0, "WO": 1, "OP": 2, "SP": 3, "INASCR": 4, "INASDR": 5, "Partial": 6, "NF": 7,
                "Deduction": 8}
APPLIED = ("Matched", "WO", "OP", "SP", "INASCR", "INASDR", "Partial")   # statuses with an Oracle document
CREATED = ("OP", "SP", "INASCR", "INASDR", "NF", "Deduction")             # statuses with an upload line
MEMO = re.compile(r"^([A-Z]+)-0*(\d+)")                                   # NF-126128421186, DUP-122715250795-1-1


def loblaws_key(trx):
    """Oracle numbers compare without leading zeros (the team converts both columns to numbers)."""
    s = clean(trx).upper()
    return significant(s) if s.isdigit() else s


def run_loblaws(remit_path, oi_path, out_dir, rules_path=None, work_date=None):
    started = timing.start()  # file name shows the time of the whole run (+ FILENAME_EXTRA_SECONDS)
    P = load_params(rules_path)
    pc, pl = P["COMMON"], P["LOBLAWS"]
    eps = pc["AMOUNT_EPSILON"]
    rem = parse_loblaws(remit_path)
    eft = rem.eft
    if not eft:
        raise ValueError("EFT number not found in the remittance or its file name (LOBLAWS_NAC<EFT>_<MMDDYY>)")
    work_date = work_date or rem.eft_date or date.today()

    region_billto = {r: pl["BILLTO_" + r.upper()] for r in REGIONS}
    billto_region = {b: r for r, b in region_billto.items()}
    oi_all = load_open_items(oi_path, loblaws_key)
    oi = oi_all.subset(billto_region)                         # only the four Loblaws accounts are matched
    registry = RefRegistry(oi_all.refs, pl["SUFFIX_STYLE"], work_date)
    tol, incl = pl["WO_TOLERANCE"], pl["WO_INCLUSIVE"]
    ded_stores = {s.upper() for s in pl["DEDUCTION_STORES"]}

    def within(amount):
        return within_tolerance(amount, tol, incl)

    # ---- L-01 / L-03 remittance lines; one invoice paid on several lines is added together when it is open and the
    #      PO is the same too (query sheet 24-Nov: 'if PO number is different do not club it', 226460802623) -------
    raw = rem.lines
    lines, by_key = [], OrderedDict()
    for rec in raw.to_dict("records"):
        inv = rec["Invoice"]
        key = loblaws_key(inv)
        base = {"invoice": inv, "key": key, "store": rec["Store"], "date": rec["Invoice Date"], "po": rec["PO Number"],
                "paid": rec["Net"], "parts": [rec["Net"]], "rows": [rec["Row"]]}
        if key in oi.by_key:
            club = (key, clean(rec["PO Number"]).upper())
            g = by_key.get(club)
            if g is not None:
                g["paid"] = round(g["paid"] + rec["Net"], 2)
                g["parts"].append(rec["Net"])
                g["rows"].append(rec["Row"])
                continue
            by_key[club] = base
        lines.append(base)
    for ln in lines:
        ln.update(doc=None, lookup=ln["key"], how="", var=None, status="", rule="", ref="", upload=None, receipt=None,
                  wo=None, region="", notes=[],
                  audit=" + ".join(f"{a:,.2f}" for a in ln["parts"]) if len(ln["parts"]) > 1 else "")
        if len(ln["parts"]) > 1:
            ln["rule"] = "L-03 Same invoice and PO on several lines: added together"

    used = set()

    def take(ln, d, how, rule):
        used.add(d["id"])
        ln.update(doc=d, how=how)
        ln["rule"] = (ln["rule"] + " | " if ln["rule"] else "") + rule

    # ---- L-02 exact number (leading zeros ignored); also L001 lines, as the team's lookup does -------------
    for ln in lines:
        cands = [d for d in oi.by_key.get(ln["key"], []) if d["id"] not in used]
        if cands:
            take(ln, min(cands, key=lambda x: abs(x["due"] - ln["paid"])), "Exact number",
                 "L-02 Number = Oracle invoice")
    # ---- L-04 L001 deductions are set aside before any number fixing ------------------------------------------
    for ln in lines:
        if ln["doc"] is None and ln["store"].upper() in ded_stores:
            ln.update(status="Deduction", region="Atlantic",
                      rule=f"L-04 Store {ln['store']}: Loblaws deduction -> Atlantic, number as reference, x -1")
    todo = [ln for ln in lines if ln["doc"] is None and not ln["status"]]

    # ---- L-05 letters / symbols removed (PS, COR, CR, QT1, RV1, REV ...): the longest run of digits ----------
    for ln in todo:
        num = main_number(ln["invoice"])
        if num and num != ln["invoice"]:
            ln["lookup"] = significant(num)
            cands = [d for d in oi.by_key.get(ln["lookup"], []) if d["id"] not in used]
            if cands:
                take(ln, min(cands, key=lambda x: abs(x["due"] - ln["paid"])), "Letters removed",
                     f"L-05 Letters removed ({ln['invoice']} -> {ln['lookup']}): Oracle invoice")
    todo = [ln for ln in todo if ln["doc"] is None]

    # ---- L-05b an earlier memo for the same number is still open (NF-, SP-, DUP-, INASCR-, OP-, COR- ...) -------
    memos, memos_last = defaultdict(list), defaultdict(list)
    for d in oi.rows:
        m = MEMO.match(d["key"])
        if m:
            digits = significant(m.group(2))
            memos[digits].append(d)
            memos_last[digits[-10:]].append(d)
    for ln in todo:
        num = significant(main_number(ln["lookup"])) if main_number(ln["lookup"]) else ""
        if len(num) <= pl["SHORT_INVOICE_MAX_DIGITS"]:   # short numbers (1830, 60503134): team makes a new memo
            continue
        cands = [d for d in memos.get(num, []) or memos_last.get(num[-10:], []) if d["id"] not in used]
        same = [d for d in cands if abs(d["due"] - ln["paid"]) < eps]      # team: ~240 lines, all but 2 same amount
        if same:
            d = same[0]
            take(ln, d, "Earlier memo", f"L-05b Open memo {d['trx']} for this number, same amount (earlier payment)")
    todo = [ln for ln in todo if ln["doc"] is None]

    numeric_docs = [d for d in oi.rows if d["key"].isdigit()]
    # ---- L-06 same last n digits (team's RIGHT(B,10) column) ------------------------------------------------
    n_last = pl["LAST_DIGITS_MATCH"]
    if n_last:
        by_last = defaultdict(list)
        for d in numeric_docs:
            if len(d["key"]) >= n_last:
                by_last[d["key"][-n_last:]].append(d)
        for ln in todo:
            num = ln["lookup"]
            if not num.isdigit() or len(num) < n_last:
                continue
            cands = [d for d in by_last.get(num[-n_last:], []) if d["id"] not in used]
            if len(cands) > 1:
                cands = [d for d in cands if abs(d["due"] - ln["paid"]) < eps] or cands
            if len(cands) == 1:
                take(ln, cands[0], f"Last {n_last} digits",
                     f"L-06 Last {n_last} digits = Oracle invoice {cands[0]['trx']}")
                ln["notes"].append(f"Remittance number {ln['invoice']} read as Oracle invoice {cands[0]['trx']} "
                                   f"(same last {n_last} digits)")
        todo = [ln for ln in todo if ln["doc"] is None]

    # ---- L-07 typo: same amount, date within TYPO_MAX_DAYS, the store's ship-to, same length, same first n digits --
    #      (query sheet 24-Nov: 'date and amount, ship to / store number matching - pick this; first 7 digits should
    #      match'; the business's two examples are 3 and 7 days apart, so the date is a window). The open item report has no store number, so a store's ship-tos are the ship-tos of its other
    #      invoices matched above; a store without any matched invoice cannot be checked and is left as not found.
    first_n, max_days = pl["TYPO_FIRST_DIGITS"], pl["TYPO_MAX_DAYS"]

    def near_date(day, d):
        return day is not None and d["date"] is not None and abs((d["date"] - day).days) <= max_days

    if first_n:
        store_shiptos = defaultdict(set)
        for ln in lines:
            if ln["doc"] is not None and ln["doc"]["ship_to"]:
                store_shiptos[ln["store"]].add(ln["doc"]["ship_to"])
        by_amount = defaultdict(list)
        for d in numeric_docs:
            by_amount[round(d["due"], 2)].append(d)
        for ln in todo:
            num = ln["lookup"]
            if not num.isdigit() or len(num) <= first_n or abs(ln["paid"]) < eps:
                continue
            day = to_date(ln["date"])
            near = [d for d in by_amount.get(round(ln["paid"], 2), []) if d["id"] not in used
                    and len(d["key"]) == len(num) and d["key"][:first_n] == num[:first_n] and d["key"] != num]
            if not near:
                continue
            ok = [d for d in near if near_date(day, d) and d["ship_to"] in store_shiptos.get(ln["store"], ())]
            if not ok:
                why = []
                if not any(near_date(day, d) for d in near):
                    why.append(f"a date more than {max_days} day(s) away")
                if not store_shiptos.get(ln["store"]):
                    why.append(f"store {ln['store']} has no other matched invoice to check the ship-to")
                elif not any(d["ship_to"] in store_shiptos[ln["store"]] for d in near):
                    why.append("another ship-to than the store's")
                ln["notes"].append(f"Open item {near[0]['trx']} has the paid amount and the same first {first_n} digits "
                                   f"but {' and '.join(why) or 'does not match'} (L-07: left as not found)")
                continue
            if len(ok) > 1:
                ln["notes"].append("Several open items with the paid amount, date, ship-to and first digits: "
                                   + ", ".join(d["trx"] for d in ok[:5]) + " (left as not found)")
                continue
            d = ok[0]
            take(ln, d, "Typo: amount + date + ship-to + first digits",
                 f"L-07 Typo: {num} ~ Oracle {d['trx']} (same amount, ship-to {d['ship_to']}, first {first_n} "
                 f"digits; dates {(d['date'] - day).days:+d} day(s); {number_similarity(num, d['key'])} digit(s) differ)")
            ln["notes"].append(f"Remittance number {ln['invoice']} corrected to Oracle invoice {d['trx']} "
                               f"(same amount {ln['paid']:,.2f}, ship-to and first {first_n} digits)")

    # ---- names for not-found lines (an open memo with the same <store>-<invoice>-<MMDD> name is NOT applied: the
    #      team creates a new one with a suffix, 8 of 8 lines on 27-Mar) ---------------------------------------------
    short_max, nf_digits = pl["SHORT_INVOICE_MAX_DIGITS"], pl["NF_REF_DIGITS"]

    def nf_name(ln):
        """L-14 / L-15 name of a not-found line -> (reference before suffix, region, rule)."""
        num = significant(main_number(ln["invoice"])) if main_number(ln["invoice"]) else ""
        region = pattern_region(num, pl["NF_OTHER_REGION"]) if num else pl["NF_OTHER_REGION"]
        if num and len(num) > short_max:
            rule = (f"L-14 Not open in Oracle -> NF-<last {nf_digits} digits>" if nf_digits
                    else "L-14 Not open in Oracle -> NF-<number>") + f" on {region}, x -1"
            return pl["NF_PREFIX"] + (num[-nf_digits:] if nf_digits else num), region, rule
        day = ln["date"] or work_date
        return (f"{ln['store'] or 'NA'}-{num or clean(ln['invoice']).upper() or 'BLANK'}-{day:%m%d}", region,
                f"L-15 Short or text invoice -> <store>-<invoice>-<MMDD> on {region}, x -1")


    # ---- L-08 .. L-13 differences on matched lines -------------------------------------------------------------
    for ln in lines:
        d = ln["doc"]
        if d is None:
            continue
        ln["region"] = billto_region[d["bill_to"]]
        if ln["how"] == "Exact number" and pattern_region(ln["key"], "Atlantic") != ln["region"]:
            ln["notes"].append(f"Number pattern says {pattern_region(ln['key'], 'Atlantic')}; Oracle bill-to "
                               f"{d['bill_to']} is {ln['region']} (bill-to used)")
        paid, due = ln["paid"], d["due"]
        var = round(paid - due, 2)
        ln["var"] = var
        prefix = (ln["rule"] + " | ") if ln["rule"] else ""
        trx = significant(d["trx"]) if d["trx"].isdigit() else d["trx"]
        if abs(var) < eps:
            ln.update(status="Matched", receipt=due, rule=prefix + "Paid = open")
        elif within(var):
            ln.update(status="WO", receipt=due, wo=var, rule=prefix + f"L-09 Difference within +/-{tol:g} -> write-off")
        elif paid < 0 < due:
            ln.update(status="INASCR", receipt=due, upload=round(-var, 2), ref=pl["INASCR_PREFIX"] + trx,
                      rule=prefix + "L-12 Credit paid against an open invoice -> INASCR-<invoice>")
        elif due < 0 < paid:
            ln.update(status="INASDR", receipt=due, upload=round(-var, 2), ref=pl["INASDR_PREFIX"] + trx,
                      rule=prefix + "L-12 Amount paid against an open credit -> INASDR-<credit>")
        elif paid > 0 and var > 0:
            ln.update(status="OP", receipt=due, upload=round(-var, 2), ref=pl["OP_PREFIX"] + trx,
                      rule=prefix + f"L-10 Paid more than open (> {tol:g}) -> OP-<invoice>")
        elif paid < 0 and var < 0 and due <= 0:
            ln.update(status="SP", receipt=due, upload=round(-var, 2), ref=pl["SP_PREFIX"] + trx,
                      rule=prefix + f"L-11 Credit taken bigger than open (< -{tol:g}) -> SP-<credit>")
        else:
            ln.update(status="Partial", receipt=paid if abs(paid) >= eps else None,
                      rule=prefix + "L-13 Paid less than open: applied at the paid amount, rest stays open (no SP)")
            ln["notes"].append(f"Paid {paid:,.2f} vs open {due:,.2f}: applied at the paid amount; "
                               f"{-var:,.2f} stays open on the invoice (team leaves it, no SP / OP)")

    # ---- L-14 / L-15 not found ----------------------------------------------------------------------------------
    for ln in lines:
        if not ln["status"]:
            ln["ref_base"], ln["region"], ln["rule"] = nf_name(ln)
            ln["status"] = "NF"

    # ---- L-16 references (unique; -MMDD when already in Oracle, -1 when repeated) -------------------------------
    for ln in lines:
        if ln["status"] == "Deduction":
            base = clean(ln["invoice"])
        elif ln["status"] == "NF":
            base = ln.pop("ref_base")
        elif ln["status"] in ("OP", "SP", "INASCR", "INASDR"):
            base = ln["ref"]
        else:
            continue
        ln["ref"], suffixed = registry.make(base)
        if suffixed and len(ln["ref"]) > pl["REF_MAX_LENGTH"]:      # team: -MMDD unless too long, then -1
            ln["ref"] = registry.renumber(ln["ref"], base)
        if suffixed:
            ln["notes"].append(f"{base} already used (Oracle or this payment): named {ln['ref']}")
        if ln["status"] in ("NF", "Deduction"):
            ln["upload"] = round(-ln["paid"], 2)
        if len(ln["ref"]) > pl["REF_MAX_LENGTH"]:
            ln["notes"].append(f"Reference {ln['ref']} is longer than {pl['REF_MAX_LENGTH']} characters: shorten it")

    # ---- L-17 upload: every new transaction + ONE NAC line on Atlantic --------------------------------------------
    items = [{"ref": ln["ref"], "amount": ln["upload"], "category": ln["status"], "region": ln["region"],
              "bill_to": region_billto[ln["region"]], "source": ln["invoice"]}
             for ln in lines if ln["status"] in CREATED]
    nac_ref, _ = registry.make(pl["NAC_PATTERN"].format(eft=eft, letter=REGION_LETTERS["Atlantic"]))
    nac_amt = round(-sum(x["amount"] for x in items), 2)
    up_lines = [{**x, "group": nac_ref, "trx_date": work_date} for x in items]
    up_lines.append({"ref": nac_ref, "amount": nac_amt, "category": "NAC", "region": "Atlantic", "group": nac_ref,
                     "bill_to": region_billto["Atlantic"], "trx_date": work_date, "source": "Balancing line"})
    upload = upload_frame(up_lines, pc, pl["TERMS_DR"], pl["TERMS_CR"])

    # ---- L-18 receipt: Oracle documents (open amount; Partial at the paid amount) + the NAC line ------------------
    refs = []
    for ln in lines:
        if ln["doc"] is not None and ln["receipt"] is not None:
            refs.append({"value": oracle_invoice_text(ln["doc"]["trx"]), "amount": ln["receipt"],
                         "region": ln["region"], "bill_to": ln["doc"]["bill_to"], "category": ln["status"],
                         "note": "Applied at the paid amount" if ln["status"] == "Partial" else ""})
    refs.append({"value": nac_ref, "amount": nac_amt, "region": "Atlantic", "bill_to": region_billto["Atlantic"],
                 "category": "NAC", "note": "Created by the transaction upload"})
    header = {"number": eft, "amount": rem.total, "date": work_date, "method": pl["RECEIPT_METHOD"],
              "account": region_billto["Atlantic"],
              "batch": pl["BATCH_NAME_PATTERN"].format(mmddyy=f"{work_date:%m%d%y}", yymmdd=f"{work_date:%y%m%d}")}
    receipt = receipt_frame(header, refs)

    # ---- regional totals (the team's Receipts sheet, column A) ----------------------------------------------------
    region_rows = []
    for region in REGIONS:
        rl = [ln for ln in lines if ln["region"] == region]
        bt = region_billto[region]
        region_rows.append({
            "Region": region, "Account #": bt, "Lines": len(rl),
            "Paid (remittance)": round(sum(ln["paid"] for ln in rl), 2),
            "Applied on receipt": round(sum(r["amount"] for r in refs if r["bill_to"] == bt and r["category"] != "NAC"),
                                        2),
            "Upload (new transactions)": round(sum(x["amount"] for x in items if x["region"] == region), 2),
            "NAC amount": nac_amt if region == "Atlantic" else 0.0,
            "Write-offs": round(sum(ln["wo"] or 0 for ln in rl), 2),
            "Not found": sum(1 for ln in rl if ln["status"] == "NF"),
            "Deductions": sum(1 for ln in rl if ln["status"] == "Deduction"),
        })
    region_df = pd.DataFrame(region_rows)

    # ---- sheets ---------------------------------------------------------------------------------------------------
    def line_row(ln):
        d = ln["doc"]
        return {"Invoice": ln["invoice"], "Store": ln["store"], "Invoice Date": ln["date"], "PO Number": ln["po"],
                "Paid": ln["paid"], "Combined Lines": ln["audit"],
                "Lookup Number": ln["lookup"] if ln["lookup"] != ln["key"] else "",
                "Oracle Trx": oracle_invoice_text(d["trx"]) if d else None, "Matched By": ln["how"],
                "Bill-to": d["bill_to"] if d else None, "Ship-to": d["ship_to"] if d else None,
                "Oracle Date": d["date"] if d else None, "Open Amount": d["due"] if d else None,
                "Difference": ln["var"], "Status": ln["status"], "Reference": ln["ref"],
                "Upload Amount": ln["upload"], "Receipt Amount": ln["receipt"], "WO Amount": ln["wo"],
                "Region": ln["region"], "Rule": ln["rule"], "Note": "; ".join(ln["notes"])}

    def sort_key(ln):
        return (REGIONS.index(ln["region"]), STATUS_ORDER.get(ln["status"], 9), ln["paid"], ln["key"])

    ordered = sorted(lines, key=sort_key)
    fmt = pd.DataFrame([line_row(ln) for ln in ordered])
    # one Regions sheet (02-Dec-2026): every region under its own heading, 4 empty rows between them
    region_sheets = [{"name": "Regions", "status_col": "Status",
                      "groups": [(r, fmt[fmt["Region"] == r] if len(fmt) else fmt) for r in REGIONS]}]
    wo_df = fmt[fmt["Status"] == "WO"]
    ded_df = fmt[fmt["Status"] == "Deduction"]
    fixes_df = fmt[fmt["Matched By"].isin(["Letters removed", "Earlier memo", f"Last {n_last} digits",
                                           "Typo: amount + date + ship-to + first digits"])]
    review = fmt[fmt["Note"].ne("")]
    if rem.exceptions:
        review = pd.concat([review, pd.DataFrame([{"Invoice": "(unreadable line)", "Status": "Review",
                                                   "Note": f"Row {e['Row']}: {e['Text']}"} for e in rem.exceptions])])

    # ---- controls ---------------------------------------------------------------------------------------------------
    c = Controls()
    total = rem.total
    c.check("All remittance lines read", not rem.exceptions, f"{len(raw)} lines read"
            + (f"; {len(rem.exceptions)} could not be read" if rem.exceptions else ""))
    c.amount("Remittance lines net = summary total", total, raw["Net"].sum(), 0.01,
             f"{len(raw)} REMITTANCE lines; EFT {eft}")
    gross_ok = raw["Gross"].notna().all()
    c.amount("Gross - discount = net", raw["Net"].sum(),
             (raw["Gross"] - raw["Discount"]).sum() if gross_ok else raw["Net"].sum(), 0.01,
             f"discount on {int((raw['Discount'] != 0).sum())} lines")
    c.amount("Combined lines total = remittance total", total, sum(ln["paid"] for ln in lines), 0.01,
             f"{len(raw)} lines -> {len(lines)} after adding together invoices paid on several lines")
    c.amount("Regional totals = remittance total", total, region_df["Paid (remittance)"].sum(), 0.01,
             ", ".join(f"{r['Region']} {r['Paid (remittance)']:,.2f}" for r in region_rows))
    c.check("Every line has exactly one status", all(ln["status"] for ln in lines))
    c.amount(f"Upload {nac_ref} sums to 0", 0.0, upload["Transaction Line Amount"].sum(), 0.01,
             f"{len(items)} new transactions + the NAC line")
    wo_total = round(sum(ln["wo"] or 0 for ln in lines), 2)
    c.amount("Receipt references + write-offs = remittance total", total,
             receipt["Reference Amount"].sum() + wo_total, 0.01,
             f"Receipt refs {receipt['Reference Amount'].sum():,.2f}; write-offs {wo_total:,.2f}")
    doc_ids = [ln["doc"]["id"] for ln in lines if ln["doc"] is not None]
    c.check("No open item used twice", len(doc_ids) == len(set(doc_ids)), f"{len(doc_ids)} documents applied")
    oracle_texts = {oracle_invoice_text(d["trx"]) for d in oi.rows}
    bad12 = [r["value"] for r in refs if r["category"] != "NAC" and (not r["value"].isdigit() or len(r["value"]) != 12)
             and r["value"] not in oracle_texts]
    c.check("Receipt invoice numbers are 12 digits", not bad12, ", ".join(bad12[:10]))
    c.check(f"Write-offs within +/-{tol:g}", all(within(ln["wo"]) for ln in lines if ln["status"] == "WO"))
    c.check("No duplicate upload reference", upload["Transaction Number"].is_unique)
    long_refs = [r for r in upload["Transaction Number"] if len(str(r)) > pl["REF_MAX_LENGTH"]]
    c.check(f"Upload references at most {pl['REF_MAX_LENGTH']} characters", not long_refs, ", ".join(long_refs[:10]))

    # ---- summary + workbook ------------------------------------------------------------------------------------------
    meta = {"oi_file": Path(oi_path).name, "oi_rows": len(oi_all), "group_rows": len(oi),
            "rules": rules_label(rules_path), "run_at": datetime.now()}
    summary_blocks = build_loblaws_summary({
        "rem": rem, "eft": eft, "lines": lines, "upload": upload, "receipt": receipt, "controls": c,
        "review": review, "meta": meta, "header": header, "region_df": region_df, "nac": (nac_ref, nac_amt),
        "work_date": work_date, "wo_total": wo_total, "tol": tol, "fixes": len(fixes_df), "n_last": n_last,
    })
    sheets = [{"name": "Summary", "blocks": summary_blocks,           # live: formula based (common/live_summary.py)
               "live": {"wo_tolerance": tol, "wo_matches_variance": True}},
              {"name": "Raw_Remittance", "df": raw},
              {"name": "Formatted", "df": fmt, "status_col": "Status"},
              {"name": "Upload", "df": upload, "status_col": "Category"},
              {"name": "Receipt", "df": receipt},
              {"name": "WriteOffs", "df": wo_df},
              {"name": "Deductions", "df": ded_df}] + region_sheets + [
              {"name": "Number_Fixes", "df": fixes_df, "status_col": "Status"},
              {"name": "Region_Totals", "df": region_df},
              {"name": "Review", "df": review, "status_col": "Status"},
              {"name": "Control_Checks", "widths": CONTROL_SHEET_WIDTHS,
               "blocks": c.sheet_blocks(f"Control Checks: Loblaws EFT {eft}",
                                        f"Remittance {rem.path.name}  |  work date {work_date:%Y-%m-%d}")}]
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    # output is named after its input file: 'NAC2020094821_090826 <n>s.xlsx' (kept short: Excel path limit 218)
    stem = timing.output_stem(remit_path, "Loblaws")
    path, seconds = timing.save_with_time(lambda p: write_workbook(p, sheets), out_dir, stem, started,
                                          pc.get("FILENAME_EXTRA_SECONDS", 0))
    return {"path": path, "seconds": seconds, "eft": eft, "total": total, "controls": c, "lines": lines,
            "upload": upload, "receipt": receipt, "nac": (nac_ref, nac_amt), "regions": region_df,
            "status_counts": pd.Series([ln["status"] for ln in lines]).value_counts().to_dict()}
