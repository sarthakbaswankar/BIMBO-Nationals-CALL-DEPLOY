"""Costco cash application: combine, match, resolve, split by region, build outputs."""
import re
from collections import OrderedDict
from datetime import datetime
from pathlib import Path

import pandas as pd

from common.controls import Controls
from common import timing
from common.excel_writer import CONTROL_SHEET_WIDTHS
from common.excel_writer import write_workbook
from common.keys import clean, oracle_invoice_text, r12, significant
from common.open_items import load_open_items
from common.references import RefRegistry
from common.upload import receipt_frame, upload_frame
from config import REGION_LETTERS, load_params, rules_label
from costco.summary import build_costco_summary
from costco.pdf_parser import parse_costco_pdf
from costco.resolver import Resolver
from oracle_closed_invoices import api_checker, closed_status, note_for

REGIONS = ["Atlantic", "Western", "Ontario", "Quebec"]
STATUS_ORDER = {"Deduction": 0, "Matched": 1, "Resolved": 2, "WO": 3, "SP": 4, "OP": 5, "NF": 6, "Review": 7}


def store_from_po(po):
    """'006560803000' -> '656' (PO = store + MMDD + 000)."""
    po = po.replace(" ", "")
    if len(po) == 12 and po.isdigit():
        return significant(po[:-7])
    return ""


def digits_region(number):
    """Team fallback rule on the number as printed with leading zeros stripped."""
    sig = significant(number) if number.isdigit() else number
    if number.isdigit() and len(sig) == 12:
        return {"1": "Atlantic", "2": "Western", "3": "Quebec"}.get(sig[0], "Ontario")
    return "Ontario"


def is_deduction(inv, pk):
    s = inv.upper()
    if s.startswith("RV"):
        return True
    if not s.isdigit():
        return False
    sig = significant(s)
    if len(sig) >= pk["DEDUCTION_MIN_DIGITS"]:          # P-05: 0265225211597 is the 12-digit invoice 265225211597
        return True
    return any(sig.startswith(p) for p in pk["DEDUCTION_PREFIXES"] if p.isdigit())


def run_costco(pdf_path, oi_path, out_dir, rules_path=None, work_date=None, force=False):
    started = timing.start()  # file name shows the time of the whole run (+ FILENAME_EXTRA_SECONDS)
    P = load_params(rules_path)
    pc, pk = P["COMMON"], P["COSTCO"]
    eps = pc["AMOUNT_EPSILON"]
    adv = parse_costco_pdf(pdf_path)
    raw = adv.lines
    pdf_sum = round(raw["Amount"].sum(), 2)
    if adv.total is None or abs(pdf_sum - adv.total) > 0.01:
        msg = f"Parsed lines total {pdf_sum:,.2f} does not equal Remittance TOTAL {adv.total}"
        if not force:
            raise ValueError(msg + " (hard stop; use --force to write the workbook anyway)")
    work_date = work_date or adv.advice_date

    billto_region = {pk["BILLTO_ATLANTIC"]: "Atlantic", pk["BILLTO_WESTERN"]: "Western",
                     pk["BILLTO_ONTARIO"]: "Ontario", pk["BILLTO_QUEBEC"]: "Quebec"}
    for b in pk["BILLTO_ONTARIO_EXTRA"]:
        billto_region[b] = "Ontario"
    region_billto = {r: pk["BILLTO_" + r.upper()] for r in REGIONS}

    oi = load_open_items(oi_path, r12)
    registry = RefRegistry(oi.refs, pk["SUFFIX_STYLE"], work_date)              # P-08: 'mmdd'
    shipto_store = {s: st for st, shiptos in oi.store_shiptos.items() for s in shiptos}  # P-09

    # ---- C2 combine duplicate invoice numbers --------------------------------
    groups = OrderedDict()
    for rec in raw.to_dict("records"):
        # dash fix (10-Nov-2026): separators between digits removed, '02-226530504256' -> '02226530504256' (R12
        # 226530504256), as the team reads it (COSTCO_NAC2630376_031826 store 1234)
        inv = re.sub(r"(?<=\d)[-\s](?=\d)", "", clean(rec["Invoice"])).upper()
        key = r12(inv)
        g = groups.setdefault(key, {"key": key, "invoice": inv, "po": rec["PO / Description"], "date": rec["Date"],
                                    "paid": 0.0, "parts": [], "pages": set(), "dates": set(), "notes": []})
        g["paid"] = round(g["paid"] + rec["Amount"], 2)
        g["parts"].append(rec["Amount"])
        g["pages"].add(rec["Page"])
        g["dates"].add(rec["Date"])
    lines = list(groups.values())
    for ln in lines:
        ln["store"] = store_from_po(ln["po"])
        ln["audit"] = " + ".join(f"{a:,.2f}" for a in ln["parts"]) if len(ln["parts"]) > 1 else ""
        if len(ln["dates"]) > 1:
            ln["notes"].append("Combined lines have different dates")

    # ---- C3 match: reserve every primary document first ---------------------
    used = set()
    for ln in lines:
        cands = [d for d in oi.by_key.get(ln["key"], []) if d["id"] not in used]
        ln["primary"] = min(cands, key=lambda d: abs(d["due"] - ln["paid"])) if cands else None
        if ln["primary"]:
            used.add(ln["primary"]["id"])

    # ---- C4/C5b classify and resolve ------------------------------------------
    resolver = Resolver(oi, used, P)
    order = sorted(range(len(lines)), key=lambda i: (lines[i]["date"],
                                                     lines[i]["paid"] - (lines[i]["primary"] or {"due": 0})["due"],
                                                     lines[i]["key"]))
    log_rows = []
    worked = []
    # pass 1: every paid line does its search on its own ship-to and date first (rules R1-R6)
    for i in order:
        ln = lines[i]
        p = ln["primary"]
        ln.update(added=[], var=None, L=None, status="", rule="", ref="", upload=None, wo=None, region="")
        if p:
            ln["var0"] = round(ln["paid"] - p["due"], 2)
            if abs(ln["var0"]) < eps:
                ln.update(status="Matched", rule="C-03 R12 match, paid = open", var=0.0, L=0.0)
                continue
            # every search stays on the paid invoice's ship-to (training video 19:56, 25:33)
            ln["_res"] = list(resolver.resolve(ln["key"], ln["paid"], [p], {p["ship_to"]} - {""},
                                               p["date"] or ln["date"], shipto_store.get(p["ship_to"]) or ln["store"]))
            worked.append(i)
        elif is_deduction(ln["invoice"], pk):
            ln.update(status="Deduction", region="Ontario", var0=ln["paid"])
        else:
            # P-01: invoice not in Oracle -> NF for the full paid amount, nothing attached (as the team does)
            ln.update(var0=ln["paid"], var=ln["paid"], L=round(-ln["paid"], 2), status="NF")
    # pass 2: only lines still above the tolerance (they would be SP / OP) may close with older dates or a small
    # cross (C-23, C-24), after every line had its own date first
    for i in worked:
        ln, p = lines[i], lines[i]["primary"]
        added, log, var, notes = ln["_res"]
        if not resolver.within_tol(var):
            a2, l2, var, n2 = resolver.second_pass(ln["key"], ln["paid"], [p] + added, {p["ship_to"]} - {""},
                                                   p["date"] or ln["date"])
            ln["_res"] = [added + a2, log + l2, var, notes + n2]
    for i in worked:
        ln = lines[i]
        added, log, var, notes = ln.pop("_res")
        ln["added"], ln["var"], ln["L"] = added, var, round(-var, 2)
        ln["notes"] += notes
        for e in log:
            log_rows.append({"Invoice": ln["invoice"], "Store": ln["store"], "Paid": ln["paid"], **e})
        if abs(var) < eps:
            ln.update(status="Resolved", rule=log[-1]["Rule"] if log else "")
        elif resolver.within_tol(var):
            ln.update(status="WO", wo=var, rule=f"C-15 Residual within +/-{pk['WO_TOLERANCE']:g} -> write-off")
        else:
            ln.update(status="SP" if ln["L"] > 0 else "OP",
                      rule=f"C-16 Residual above +/-{pk['WO_TOLERANCE']:g} -> " + ("short pay" if ln["L"] > 0
                                                                                   else "overpay"))
        if log and ln["status"] != "Resolved":
            ln["rule"] = "; ".join(sorted({e["Rule"].split(":")[0] for e in log})) + " | " + ln["rule"]
        if ln["status"] in ("SP", "OP") and abs(ln["L"]) > pk["REVIEW_RESIDUAL_ABOVE"]:
            ln["notes"].append(f"Large {ln['status']} ({ln['L']:,.2f}); check for a missing invoice/credit "
                               "before uploading")

    # ---- closed-invoice API: NF lines that Oracle has as closed are possible duplicate payments --------------
    # (no team rule for Costco in the samples, so the line stays NF and the Oracle answer goes on the Review sheet)
    nf_lines = [ln for ln in lines if ln["status"] == "NF"]
    api_info = closed_status(api_checker(P), [ln["invoice"] for ln in nf_lines], work_date,
                             own_billtos=list(billto_region), paid={ln["invoice"]: ln["paid"] for ln in nf_lines})
    for ln in nf_lines:
        info = api_info.get(ln["invoice"], {})
        if info.get("status") in ("closed", "open") and info.get("ship_to"):
            ln["api_ship_to"] = info["ship_to"]          # ship-to of the transaction found by the closed-invoice API
        if info.get("status") in ("closed", "open", "fuzzy"):
            ln["notes"].append(note_for(info).strip() + (" Possible duplicate payment." if info["status"] == "closed"
                                                         else ""))

    # ---- C5 regions, C7 references and upload amounts -------------------------
    for ln in lines:
        docs = ([ln["primary"]] if ln["primary"] else []) + ln["added"]
        if not ln["region"]:
            bt = next((d["bill_to"] for d in docs if d["bill_to"] in billto_region), None)
            if bt:
                ln["region"] = billto_region[bt]
            else:
                ln["region"] = digits_region(ln["invoice"])
                ln["rule"] = (ln["rule"] + " | " if ln["rule"] else "") + "C-07 Region by number pattern"
                store_regions = {billto_region.get(b) for b in oi.store_billtos.get(ln["store"], set())} - {None}
                if len(store_regions) == 1 and ln["region"] not in store_regions:
                    ln["notes"].append(f"Store {ln['store']} belongs to {store_regions.pop()} in Oracle; "
                                       f"number pattern says {ln['region']}")
        sig = significant(ln["invoice"]) if ln["invoice"].isdigit() else ln["invoice"]
        nf_num = r12(ln["invoice"]) if (pk["NF_LEADING_ZERO"] or len(sig) > 12) else sig
        if ln["status"] == "Deduction":
            if ln["invoice"].startswith("RV"):
                ln["ref"], _ = registry.make(ln["invoice"])
                ln["rule"] = "C-05 RV deduction -> Ontario, uploaded under its RV number"
            elif pk["DEDUCTION_BARE"] and len(sig) < pk["DEDUCTION_MIN_DIGITS"]:
                # query sheet 24-Nov: 65 / 14 / 604 deductions are uploaded under the bare remittance number
                ln["ref"], _ = registry.make(sig)
                ln["rule"] = "C-06 Deduction 65/14/604 not in Oracle -> bare number, Ontario"
            else:
                ln["ref"], _ = registry.make("NF-" + (significant(nf_num) if not pk["NF_LEADING_ZERO"] else nf_num))
                ln["rule"] = "C-06 Deduction pattern (13+ digits) not in Oracle -> NF, Ontario"
            ln["upload"] = round(-ln["paid"], 2)
        elif ln["status"] == "NF":
            ln["ref"], _ = registry.make("NF-" + nf_num)
            ln["rule"] = (ln["rule"] + " | " if ln["rule"] else "") + "C-09 Invoice not in open items -> NF"
            ln["upload"] = round(-ln["paid"], 2)
            ln["L"] = round(-ln["paid"], 2)
        elif ln["status"] in ("SP", "OP"):
            # P-09: no store number in the PO -> the store of the matched open item's ship-to (team: 551-021626-SP)
            store = ln["store"] or next((shipto_store[d["ship_to"]] for d in docs if d["ship_to"] in shipto_store),
                                        "") or ln["key"]
            base = f"{store}-{ln['date']:%m%d%y}-{ln['status']}"
            ln["ref"], suffixed = registry.make(base)
            if suffixed:
                ln["notes"].append(f"{base} already used; suffix added")
            ln["upload"] = ln["L"]

    # ---- upload: per-region lines + NAC balancing line ------------------------
    up_lines, nac_amounts = [], {}
    for region in REGIONS:
        rl = [ln for ln in lines if ln["region"] == region and ln["upload"] is not None]
        if not rl:
            continue
        nac_ref, _ = registry.make(pk["NAC_PATTERN"].format(payment=adv.payment, letter=REGION_LETTERS[region]))
        for ln in rl:
            up_lines.append({"ref": ln["ref"], "amount": ln["upload"], "category": ln["status"], "region": region,
                             "group": nac_ref, "source": ln["invoice"]})
        nac_amt = round(-sum(ln["upload"] for ln in rl), 2)
        nac_amounts[region] = (nac_ref, nac_amt)
        up_lines.append({"ref": nac_ref, "amount": nac_amt, "category": "NAC", "region": region,
                         "group": nac_ref, "source": "Regional balancing line"})
    for x in up_lines:
        x.update(bill_to=region_billto[x["region"]], trx_date=work_date)
    upload = upload_frame(up_lines, pc, pk["TERMS_DR"], pk["TERMS_CR"])

    # ---- receipt ----------------------------------------------------------------
    refs = []
    for ln in lines:
        for d in ([ln["primary"]] if ln["primary"] else []) + ln["added"]:
            refs.append({"value": oracle_invoice_text(d["trx"]), "amount": d["due"], "region": ln["region"],
                         "bill_to": d["bill_to"], "category": ln["status"],
                         "note": "" if d is ln["primary"] else "Attached by resolution engine"})
    for region, (nac_ref, nac_amt) in nac_amounts.items():
        refs.append({"value": nac_ref, "amount": nac_amt, "region": region, "bill_to": region_billto[region],
                     "category": "NAC", "note": "Created by the transaction upload"})
    header = {"number": adv.payment, "amount": adv.total or pdf_sum, "date": work_date,
              "method": pk["RECEIPT_METHOD"], "account": pk["BILLTO_ONTARIO"],
              "batch": f"Costco {work_date:%y%m%d}"}
    receipt = receipt_frame(header, refs)

    # ---- sheets -------------------------------------------------------------------
    def line_rows(ln):
        p = ln["primary"]
        k = round(ln["paid"] - p["due"], 2) if p else ln["paid"]
        rows = [{
            "Invoice": ln["invoice"], "PO": ln["po"], "Date": ln["date"], "Paid": ln["paid"], "Store": ln["store"],
            "R12": ln["key"], "Bill-to": p["bill_to"] if p else None,
            # ship-to of the matched open item, else of the transaction the closed-invoice API found
            "Ship-to": (p["ship_to"] or None) if p else ln.get("api_ship_to"),
            "Oracle Trx": oracle_invoice_text(p["trx"]) if p else None, "Oracle Date": p["date"] if p else None,
            "Open Amount": p["due"] if p else None, "Var (K)": k, "Net Var (L)": ln["L"],
            "Status": ln["status"], "Reference": ln["ref"], "Upload Amount": ln["upload"],
            "Region": ln["region"], "Rule": ln["rule"], "Combined Lines": ln["audit"], "Note": "; ".join(ln["notes"]),
        }]
        for d in ln["added"]:
            rows.append({"Invoice": oracle_invoice_text(d["trx"]), "Paid": None, "Store": ln["store"],
                         "R12": d["key"], "Bill-to": d["bill_to"], "Ship-to": d["ship_to"],
                         "Oracle Trx": oracle_invoice_text(d["trx"]), "Oracle Date": d["date"],
                         "Open Amount": d["due"], "Var (K)": round(-d["due"], 2), "Status": "Attached",
                         "Region": ln["region"], "Rule": f"attached to {ln['invoice']}"})
        return rows

    def sort_key(ln):
        return (STATUS_ORDER.get(ln["status"], 9), ln["var"] if ln["var"] is not None else ln["paid"], ln["key"])

    # one Regions sheet (02-Dec-2026): every region under its own heading, 4 empty rows between them
    region_groups = []
    for region in REGIONS:
        rows = []
        for ln in sorted((x for x in lines if x["region"] == region), key=sort_key):
            rows += line_rows(ln)
        region_groups.append((region, pd.DataFrame(rows)))
    region_sheets = [{"name": "Regions", "groups": region_groups, "status_col": "Status"}]

    all_rows = pd.DataFrame([line_rows(ln)[0] for ln in lines])
    combined = all_rows[["Invoice", "PO", "Date", "Paid", "Store", "R12", "Ship-to", "Combined Lines", "Region",
                         "Status"]]
    wo_df = all_rows[all_rows["Status"] == "WO"].assign(**{"WO Amount": [ln["wo"] for ln in lines
                                                                         if ln["status"] == "WO"]})
    review = all_rows[all_rows["Note"].ne("")]
    if adv.exceptions:
        review = pd.concat([review, pd.DataFrame([{"Invoice": "(parse exception)", "Note": f"Page {e['Page']}: "
                                                   f"{e['Text']}", "Status": "Review"} for e in adv.exceptions])])

    # ---- controls ----------------------------------------------------------------
    c = Controls()
    c.amount("PDF lines = Remittance TOTAL", adv.total or 0.0, pdf_sum, 0.01, f"{len(raw)} lines on {adv.pages} pages")
    c.amount("Combined lines total = Remittance TOTAL", adv.total or 0.0, sum(ln["paid"] for ln in lines), 0.01,
             f"{len(raw)} lines -> {len(lines)} after combining duplicates")
    c.check("Every line has exactly one status", all(ln["status"] for ln in lines))
    for region, (nac_ref, _) in nac_amounts.items():
        c.amount(f"Upload {nac_ref} sums to 0", 0.0,
                 upload.loc[upload["NAC Group"] == nac_ref, "Transaction Line Amount"].sum(), 0.01)
    wo_total = round(sum(ln["wo"] for ln in lines if ln["status"] == "WO"), 2)
    c.amount("Receipt references + write-offs = remittance total", adv.total or 0.0,
             receipt["Reference Amount"].sum() + wo_total, 0.01,
             f"Receipt refs {receipt['Reference Amount'].sum():,.2f}; write-offs {wo_total:,.2f}")
    doc_ids = [d["id"] for ln in lines for d in ([ln["primary"]] if ln["primary"] else []) + ln["added"]]
    c.check("No open item used twice", len(doc_ids) == len(set(doc_ids)), f"{len(doc_ids)} documents applied")
    # a short Oracle number (10 digits or fewer) that exists exactly like this in the open item report is a real
    # invoice number (e.g. 55664 on bill-to 60568255), not a lost leading 0; an 11-digit number is always flagged
    oi_numbers = {clean(r["trx"]) for r in oi.rows}
    bad12 = [r["value"] for r in refs if r["category"] != "NAC" and r["value"].isdigit()
             and len(r["value"]) != 12 and not is_deduction(r["value"], pk)
             and not (len(r["value"]) <= 10 and r["value"] in oi_numbers)]
    c.check("Receipt invoice numbers are 12 digits", not bad12, ", ".join(bad12[:10]))
    c.check(f"Write-offs within +/-{pk['WO_TOLERANCE']:g}",
            all(resolver.within_tol(ln["wo"]) for ln in lines if ln["status"] == "WO"))
    c.check("No duplicate upload reference", upload["Transaction Number"].is_unique)

    # ---- summary -------------------------------------------------------------------
    meta = {"oi_file": Path(oi_path).name, "oi_rows": len(oi), "rules": rules_label(rules_path),
            "run_at": datetime.now()}
    summary_blocks = build_costco_summary({
        "adv": adv, "raw": raw, "lines": lines, "upload": upload, "receipt": receipt, "controls": c,
        "review": review, "meta": meta, "header": header, "region_billto": region_billto, "nac_amounts": nac_amounts,
        "log": pd.DataFrame(log_rows), "work_date": work_date, "wo_total": wo_total,
    })

    # sheet order: Summary, Raw_Remittance, Formatted, Upload, Receipt, WriteOffs, then the other sheets
    sheets = [{"name": "Summary", "blocks": summary_blocks,           # live: formula based (common/live_summary.py)
               "live": {"wo_tolerance": pk["WO_TOLERANCE"], "wo_matches_variance": True}},
              {"name": "Raw_Remittance", "df": raw},
              {"name": "Formatted", "df": combined, "status_col": "Status"},
              {"name": "Upload", "df": upload, "status_col": "Category"},
              {"name": "Receipt", "df": receipt},
              {"name": "WriteOffs", "df": wo_df}] + region_sheets + [
              {"name": "Resolution_Log", "df": pd.DataFrame(log_rows)},
              {"name": "Review", "df": review, "status_col": "Status"},
              {"name": "Control_Checks", "widths": CONTROL_SHEET_WIDTHS,
               "blocks": c.sheet_blocks(f"Control Checks: Costco payment {adv.payment}",
                                        f"Payment advice {adv.path.name}  |  work date {work_date:%Y-%m-%d}")}]
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    # output is named after its input file: 'NAC1509518_010926 <n>s.xlsx' (kept short: Excel path limit 218)
    path, seconds = timing.save_with_time(lambda p: write_workbook(p, sheets), out_dir,
                                          timing.output_stem(pdf_path, "Costco"), started,
                                          P["COMMON"]["FILENAME_EXTRA_SECONDS"])
    return {"path": path, "seconds": seconds, "payment": adv.payment, "total": adv.total, "controls": c, "lines": lines,
            "upload": upload, "receipt": receipt, "nac": nac_amounts, "log": pd.DataFrame(log_rows),
            "status_counts": pd.Series([ln["status"] for ln in lines]).value_counts().to_dict()}
