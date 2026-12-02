"""Walmart cash application: combine, match, group deductions by region and code, upload, receipt, outputs.

Rule IDs (W-xx) refer to the Walmart_Rules sheet of the rules workbook.
"""
from collections import OrderedDict
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from common.controls import Controls
from common import timing
from common.excel_writer import CONTROL_SHEET_WIDTHS, write_workbook
from common.keys import clean, oracle_invoice_text, r12, significant
from common.open_items import OpenItems, load_open_items
from common.references import RefRegistry
from common.upload import receipt_frame, upload_frame
from config import REGION_LETTERS, load_params, rules_label
from oracle_closed_invoices import api_checker, closed_status, note_for
from walmart.parser import parse_walmart
from walmart.summary import build_walmart_summary

REGIONS = ["Atlantic", "Western", "Ontario", "Quebec"]
STATUS_ORDER = {"Matched": 0, "WO": 1, "Review": 2, "NF": 3, "DUP": 4, "Deduction": 5, "Trade": 6}
# Walmart deduction codes explained in the walkthrough (transcript 52:00); others are shown as-is
CODE_MEANING = {11: "Pricing", 21: "Shortage", 25: "POD (proof of delivery)"}


def pattern_region(invoice):
    """W-07 team rule: 12 digits starting 1 = Atlantic, 2 = Western, 3 = Quebec; 11 digits (or other) = Ontario."""
    sig = significant(invoice) if invoice.isdigit() else invoice
    if invoice.isdigit() and len(sig) == 12:
        return {"1": "Atlantic", "2": "Western", "3": "Quebec"}.get(sig[0], "Ontario")
    return "Ontario"


def load_all_open_items(paths):
    """One or more open item reports (the team downloads one per region) -> one set of open items."""
    rows, shiptos, names = [], {}, []
    for p in paths:
        oi = load_open_items(p, r12)
        names.append(Path(p).name)
        for r in oi.rows:
            rows.append({**r, "id": len(rows)})
        for store, s in oi.store_shiptos.items():
            shiptos.setdefault(store, set()).update(s)
    return OpenItems(rows, r12, shiptos), names


def run_walmart(remit_path, oi_paths, out_dir, rules_path=None, check=None, work_date=None):
    started = timing.start()  # file name shows the time of the whole run (+ FILENAME_EXTRA_SECONDS)
    P = load_params(rules_path)
    pc, pw = P["COMMON"], P["WALMART"]
    eps = pc["AMOUNT_EPSILON"]
    rem = parse_walmart(remit_path)
    check = check or rem.check
    if not check:
        raise ValueError("Check number not found in the remittance or its file name; pass --check")
    work_date = work_date or rem.pay_date or date.today()
    if isinstance(oi_paths, (str, Path)):
        oi_paths = [oi_paths]

    billto_region = {pw["BILLTO_ATLANTIC"]: "Atlantic", pw["BILLTO_WESTERN"]: "Western",
                     pw["BILLTO_ONTARIO"]: "Ontario", pw["BILLTO_QUEBEC"]: "Quebec"}
    for b in pw["BILLTO_ONTARIO_EXTRA"]:
        billto_region[b] = "Ontario"
    region_billto = {r: pw["BILLTO_" + r.upper()] for r in REGIONS}
    oi_all, oi_files = load_all_open_items(oi_paths)
    oi = oi_all.subset(billto_region)                       # W-03 only Walmart bill-tos are matched
    registry = RefRegistry(oi_all.refs, pc["SUFFIX_STYLE"], work_date)
    tol, incl = pw["WO_TOLERANCE"], pw["WO_INCLUSIVE"]

    def within(amount):
        return abs(amount) <= tol + 1e-9 if incl else abs(amount) < tol - 1e-9

    def letter(region):
        return REGION_LETTERS[region]

    # ---- W-04 payment lines (code 0) with the same invoice number are added together ------------------
    raw = rem.lines
    pays, deds = OrderedDict(), []
    code_names = {}                                   # description sent with the code, e.g. 21 -> CONCEALED SHORTAGE
    for rec in raw.to_dict("records"):
        if rec.get("Code Text"):
            code_names.setdefault(rec["Code"], rec["Code Text"].title())
        base = {"invoice": rec["Invoice"], "key": r12(rec["Invoice"]), "store": rec["Store"],
                "date": rec["Invoice Date"], "code": rec["Code"]}
        if rec["Code"] == pw["PAYMENT_CODE"]:
            g = pays.setdefault(base["key"], {**base, "kind": "Payment", "paid": 0.0, "parts": [], "rows": []})
            g["paid"] = round(g["paid"] + rec["Paid"], 2)
            g["parts"].append(rec["Paid"])
            g["rows"].append(rec["Row"])
        else:
            deds.append({**base, "kind": "Deduction", "paid": rec["Paid"], "parts": [rec["Paid"]], "rows": [rec["Row"]]})
    lines = list(pays.values()) + deds
    for ln in lines:
        ln.update(doc=None, var=None, status="", rule="", ref="", upload=None, receipt=None, wo=None, region="",
                  notes=[], audit=" + ".join(f"{a:,.2f}" for a in ln["parts"]) if len(ln["parts"]) > 1 else "")
        if ln["kind"] == "Payment" and len(ln["parts"]) > 1:
            ln["rule"] = "W-04 Duplicate invoice lines added together"

    # ---- W-05 / W-06 match payments on R12 ------------------------------------------------------------
    used = set()
    for ln in pays.values():
        cands = [d for d in oi.by_key.get(ln["key"], []) if d["id"] not in used]
        if not cands:
            ln["region"] = pattern_region(ln["invoice"])
            ln.update(status="NF", rule="W-09 Invoice not open in Oracle -> NF, uploaded x -1")
            ln["notes"].append("Provisional NF: check the invoice in Oracle. If it exists (already paid / closed) "
                               "this is a duplicate payment: rename to DUP-<invoice>.")
            continue
        d = min(cands, key=lambda x: abs(x["due"] - ln["paid"]))
        used.add(d["id"])
        ln["doc"], ln["region"] = d, billto_region[d["bill_to"]]
        ln["var"] = round(ln["paid"] - d["due"], 2)
        if pattern_region(ln["invoice"]) != ln["region"]:
            ln["notes"].append(f"Number pattern says {pattern_region(ln['invoice'])}; Oracle bill-to {d['bill_to']} "
                               f"is {ln['region']} (bill-to used)")
        prefix = (ln["rule"] + " | ") if ln["rule"] else ""
        if abs(ln["var"]) < eps:
            ln.update(status="Matched", receipt=d["due"], rule=prefix + "W-05 R12 match, paid = open")
        elif within(ln["var"]):
            ln.update(status="WO", receipt=d["due"], wo=ln["var"],
                      rule=prefix + f"W-06 Difference within +/-{tol:g} -> write-off")
        else:
            ln.update(status="Review", receipt=ln["paid"],
                      rule=prefix + "W-06 Paid differs from the open amount -> applied at the paid amount")
            ln["notes"].append(f"Paid {ln['paid']:,.2f} vs open {d['due']:,.2f} (difference {ln['var']:,.2f}): "
                               "check in Oracle for another open item, a duplicate or a short / over payment.")

    # ---- W-07 / W-08 deductions: region by number pattern; trade stores one by one ------------------
    for ln in deds:
        ln["region"] = pattern_region(ln["invoice"])
        docs = oi.by_key.get(ln["key"], [])
        if docs and billto_region.get(docs[0]["bill_to"], ln["region"]) != ln["region"]:
            ln["notes"].append(f"Invoice is on the {billto_region[docs[0]['bill_to']]} bill-to in Oracle; "
                               f"number pattern says {ln['region']} (pattern used, as the team does)")
        if ln["store"] in pw["TRADE_STORES"]:
            ln.update(status="Trade", rule=f"W-10 Store {ln['store']}: big trade deduction, set up individually")
            ln["notes"].append("Trade deduction: also set up in Blue Planner")
        else:
            ln.update(status="Deduction", rule="W-08 Deduction: grouped by region and code")

    # ---- references and upload amounts (W-11 every amount x -1) --------------------------------------
    groups = OrderedDict()
    for ln in sorted(deds, key=lambda x: (REGIONS.index(x["region"]), x["code"])):
        if ln["status"] == "Deduction":
            groups.setdefault((ln["region"], ln["code"]), []).append(ln)
    group_rows = []
    for (region, code), gl in groups.items():
        ref, _ = registry.make(pw["DEDUCTION_REF_PATTERN"].format(letter=letter(region), check=check, code=code))
        amt = round(-sum(x["paid"] for x in gl), 2)
        for x in gl:
            x.update(ref=ref, upload=round(-x["paid"], 2))
        group_rows.append({"Region": region, "Deduction Code": code, "Meaning": code_names.get(code) or CODE_MEANING.get(code, ""),
                           "Lines": len(gl), "Paid (remittance)": round(sum(x["paid"] for x in gl), 2),
                           "Upload Reference": ref, "Upload Amount": amt, "Bill-to": region_billto[region]})
    # closed-invoice API: an NF payment that Oracle has as closed (paid before) is a duplicate payment -> DUP-
    nf_lines = [ln for ln in lines if ln["status"] == "NF"]
    api_info = closed_status(api_checker(P), [str(ln["invoice"]) for ln in nf_lines], work_date,
                             own_billtos=list(region_billto.values()) + list(pw["BILLTO_ONTARIO_EXTRA"]),
                             paid={str(ln["invoice"]): ln["paid"] for ln in nf_lines})
    for ln in nf_lines:
        info = api_info.get(str(ln["invoice"]), {})
        if not info:
            continue
        ln["notes"] = [n for n in ln["notes"] if not n.startswith("Provisional NF")] + [note_for(info).strip()]
        if info["status"] in ("closed", "open") and info.get("ship_to"):
            ln["api_ship_to"] = info["ship_to"]          # ship-to of the transaction the closed-invoice API found
        if info["status"] == "closed" and info.get("kind") == "credit memo" and info.get("amount_differs"):
            # query sheet 24-Nov (9190981899): only a closed credit memo with the same number and another amount is
            # not a payment of this invoice -> stays NF
            ln["rule"] = ("W-09b Only a closed credit memo with the same number and another amount in Oracle -> NF, "
                          "uploaded x -1")
        elif info["status"] == "closed":
            ln.update(status="DUP", rule="W-09b Closed in Oracle (closed-invoice API) -> DUP-<invoice>, uploaded x -1")
        elif info["status"] in ("not found", "later"):
            ln["rule"] = "W-09 Not in Oracle at the payment date (closed-invoice API) -> NF, uploaded x -1"

    for ln in lines:
        if ln["status"] == "Trade":
            ln["ref"], _ = registry.make(pw["TRADE_REF_PATTERN"].format(
                letter=letter(ln["region"]), check=check, code=ln["code"], invoice=significant(ln["invoice"])))
            ln["upload"] = round(-ln["paid"], 2)
        elif ln["status"] in ("NF", "DUP"):
            prefix = "DUP-" if ln["status"] == "DUP" else pw["NF_PREFIX"]
            ln["ref"], suffixed = registry.make(prefix + significant(ln["invoice"]))
            if suffixed:
                ln["notes"].append(f"{prefix} reference already exists in Oracle; suffix added")
            ln["upload"] = round(-ln["paid"], 2)

    up_lines, nac_amounts = [], {}
    for region in REGIONS:
        items = [{"ref": g["Upload Reference"], "amount": g["Upload Amount"], "category": "Deduction",
                  "source": f"Code {g['Deduction Code']} ({g['Lines']} lines)"}
                 for g in group_rows if g["Region"] == region]
        items += [{"ref": ln["ref"], "amount": ln["upload"], "category": ln["status"], "source": ln["invoice"]}
                  for ln in lines if ln["region"] == region and ln["status"] in ("Trade", "NF", "DUP")]
        if not items:
            continue
        nac_ref, _ = registry.make(pw["NAC_PATTERN"].format(letter=letter(region), check=check))
        nac_amt = round(-sum(x["amount"] for x in items), 2)               # W-12 region balances to 0
        nac_amounts[region] = (nac_ref, nac_amt)
        for x in items + [{"ref": nac_ref, "amount": nac_amt, "category": "NAC", "source": "Regional balancing line"}]:
            up_lines.append({**x, "region": region, "group": nac_ref, "bill_to": region_billto[region],
                             "trx_date": work_date})
    upload = upload_frame(up_lines, pc, pw["TERMS_DR"], pw["TERMS_CR"])

    # ---- W-13 receipt: matched invoices (12 digits) + the regional NAC lines = check total -------------
    refs = []
    for ln in lines:
        if ln["doc"] is not None and ln["receipt"] is not None:
            refs.append({"value": oracle_invoice_text(ln["doc"]["trx"]), "amount": ln["receipt"],
                         "region": ln["region"], "bill_to": ln["doc"]["bill_to"], "category": ln["status"],
                         "note": "Applied at the paid amount (review)" if ln["status"] == "Review" else ""})
    for region, (nac_ref, nac_amt) in nac_amounts.items():
        refs.append({"value": nac_ref, "amount": nac_amt, "region": region, "bill_to": region_billto[region],
                     "category": "NAC", "note": "Created by the transaction upload"})
    header = {"number": check, "amount": rem.total, "date": work_date, "method": pw["RECEIPT_METHOD"],
              "account": pw["BILLTO_ONTARIO"],
              "batch": pw["BATCH_NAME_PATTERN"].format(mmddyy=f"{work_date:%m%d%y}", yymmdd=f"{work_date:%y%m%d}")}
    receipt = receipt_frame(header, refs)

    # ---- W-14 regional totals (the team's 'Walmart Transfer' sheet) -----------------------------------
    region_totals = []
    for region in REGIONS:
        rl = [ln for ln in lines if ln["region"] == region]
        nac_ref, nac_amt = nac_amounts.get(region, ("-", 0.0))
        region_totals.append({
            "Region": region, "Account #": region_billto[region],
            "Payment (cash for the region)": round(sum(ln["paid"] for ln in rl), 2),
            "Invoices paid": round(sum(ln["paid"] for ln in rl if ln["kind"] == "Payment"), 2),
            "Deductions": round(sum(ln["paid"] for ln in rl if ln["kind"] == "Deduction"), 2),
            "Applied on receipt": round(sum(ln["receipt"] or 0 for ln in rl), 2),
            "NAC reference": nac_ref, "NAC amount": nac_amt,
            "Write-offs": round(sum(ln["wo"] or 0 for ln in rl), 2),
            "Payment lines": sum(1 for ln in rl if ln["kind"] == "Payment"),
            "Deduction lines": sum(1 for ln in rl if ln["kind"] == "Deduction"),
        })
    region_df = pd.DataFrame(region_totals)

    # ---- sheets -----------------------------------------------------------------------------------------
    def line_row(ln):
        d = ln["doc"]
        return {"Invoice": ln["invoice"], "Store": ln["store"], "Invoice Date": ln["date"], "Paid": ln["paid"],
                "Deduction Code": ln["code"], "Combined Lines": ln["audit"], "R12": ln["key"],
                "Oracle Trx": oracle_invoice_text(d["trx"]) if d else None, "Bill-to": d["bill_to"] if d else None,
                # ship-to of the matched open item, else of the transaction the closed-invoice API found
                "Ship-to": (d["ship_to"] or None) if d else ln.get("api_ship_to"),
                "Oracle Date": d["date"] if d else None,
                "Open Amount": d["due"] if d else None, "Variance": ln["var"], "Status": ln["status"],
                "Reference": ln["ref"], "Upload Amount": ln["upload"], "Receipt Amount": ln["receipt"],
                "WO Amount": ln["wo"], "Region": ln["region"], "Rule": ln["rule"], "Note": "; ".join(ln["notes"])}

    def sort_key(ln):
        return (REGIONS.index(ln["region"]), STATUS_ORDER.get(ln["status"], 9), ln["code"], ln["paid"], ln["key"])

    ordered = sorted(lines, key=sort_key)
    fmt = pd.DataFrame([line_row(ln) for ln in ordered])
    # one Regions sheet (02-Dec-2026): every region under its own heading, 4 empty rows between them
    region_sheets = [{"name": "Regions", "status_col": "Status",
                      "groups": [(r, fmt[fmt["Region"] == r] if len(fmt) else fmt) for r in REGIONS]}]
    wo_df = fmt[fmt["Status"] == "WO"]
    review = fmt[fmt["Note"].ne("") | fmt["Status"].eq("Review")]
    if rem.exceptions:
        review = pd.concat([review, pd.DataFrame([{"Invoice": "(unreadable line)", "Status": "Review",
                                                   "Note": f"Row {e['Row']}: {e['Text']}"} for e in rem.exceptions])])
    groups_df = pd.DataFrame(group_rows)

    # ---- controls ---------------------------------------------------------------------------------------
    c = Controls()
    total = rem.total
    c.check("All remittance lines read", not rem.exceptions, f"{len(raw)} lines read"
            + (f"; {len(rem.exceptions)} could not be read" if rem.exceptions else ""))
    c.amount("Combined lines total = remittance total", total, sum(ln["paid"] for ln in lines), 0.01,
             f"{len(raw)} lines -> {len(lines)} after combining duplicate invoice payments")
    c.amount("Regional totals = remittance total", total, region_df["Payment (cash for the region)"].sum(), 0.01,
             ", ".join(f"{r['Region']} {r['Payment (cash for the region)']:,.2f}" for r in region_totals))
    c.check("Every line has exactly one status", all(ln["status"] for ln in lines))
    for region, (nac_ref, _) in nac_amounts.items():
        c.amount(f"Upload {nac_ref} sums to 0", 0.0,
                 upload.loc[upload["NAC Group"] == nac_ref, "Transaction Line Amount"].sum(), 0.01)
    wo_total = round(sum(ln["wo"] or 0 for ln in lines), 2)
    c.amount("Receipt references + write-offs = remittance total", total,
             receipt["Reference Amount"].sum() + wo_total, 0.01,
             f"Receipt refs {receipt['Reference Amount'].sum():,.2f}; write-offs {wo_total:,.2f}")
    doc_ids = [ln["doc"]["id"] for ln in lines if ln["doc"] is not None]
    c.check("No open item used twice", len(doc_ids) == len(set(doc_ids)), f"{len(doc_ids)} documents applied")
    # a short Oracle number (10 digits or fewer) that exists exactly like this in the open item report is a real
    # invoice number (e.g. 55897 / 57453 on bill-to 9207160), not a lost leading 0 (same rule as Costco);
    # an 11-digit number is always flagged
    oi_numbers = {clean(r["trx"]) for r in oi.rows}
    bad12 = [r["value"] for r in refs if r["category"] != "NAC"
             and (not r["value"].isdigit() or len(r["value"]) != 12)
             and not (r["value"].isdigit() and len(r["value"]) <= 10 and r["value"] in oi_numbers)]
    c.check("Receipt invoice numbers are 12 digits", not bad12, ", ".join(bad12[:10]))
    c.check(f"Write-offs within +/-{tol:g}", all(within(ln["wo"]) for ln in lines if ln["status"] == "WO"))
    c.check("No duplicate upload reference", upload["Transaction Number"].is_unique)
    mism = [ln["invoice"] for ln in pays.values() if ln["doc"] is not None
            and pattern_region(ln["invoice"]) != ln["region"]]
    c.check("Region by number pattern = Oracle bill-to region", not mism,
            f"{len(mism)} matched invoices disagree" if mism else "all matched invoices agree")

    # ---- summary + workbook -----------------------------------------------------------------------------
    meta = {"oi_file": ", ".join(oi_files), "oi_rows": len(oi_all), "group_rows": len(oi),
            "rules": rules_label(rules_path), "run_at": datetime.now()}
    summary_blocks = build_walmart_summary({
        "rem": rem, "check": check, "lines": lines, "upload": upload, "receipt": receipt, "controls": c,
        "review": review, "meta": meta, "header": header, "region_df": region_df, "groups_df": groups_df,
        "nac_amounts": nac_amounts, "work_date": work_date, "wo_total": wo_total, "tol": tol,
    })
    sheets = [{"name": "Summary", "blocks": summary_blocks,           # live: formula based (common/live_summary.py)
               "live": {"wo_tolerance": tol, "wo_matches_variance": False}},
              {"name": "Raw_Remittance", "df": raw},
              {"name": "Formatted", "df": fmt, "status_col": "Status"},
              {"name": "Upload", "df": upload, "status_col": "Category"},
              {"name": "Receipt", "df": receipt},
              {"name": "WriteOffs", "df": wo_df},
              {"name": "Deductions", "df": groups_df}] + region_sheets + [
              {"name": "Region_Totals", "df": region_df},
              {"name": "Review", "df": review, "status_col": "Status"},
              {"name": "Control_Checks", "widths": CONTROL_SHEET_WIDTHS,
               "blocks": c.sheet_blocks(f"Control Checks: Walmart check {check}",
                                        f"Remittance {rem.path.name}  |  work date {work_date:%Y-%m-%d}")}]
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    # output is named after its input file: 'NAC1354764_020226 <n>s.xlsx' (kept short: Excel path limit 218)
    stem = timing.output_stem(remit_path, "Walmart")
    path, seconds = timing.save_with_time(lambda p: write_workbook(p, sheets), out_dir, stem, started,
                                          pc["FILENAME_EXTRA_SECONDS"])
    return {"path": path, "seconds": seconds, "check": check, "total": total, "controls": c, "lines": lines, "upload": upload,
            "receipt": receipt, "nac": nac_amounts, "groups": groups_df, "regions": region_df,
            "status_counts": pd.Series([ln["status"] for ln in lines]).value_counts().to_dict()}
