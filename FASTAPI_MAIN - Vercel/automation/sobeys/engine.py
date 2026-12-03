"""Sobeys cash application: combine rebate lines, match, volume rebates, short pays, upload, receipt, outputs.

Rule IDs (S-xx) are explained in sobeys/README_Sobeys_Rules.md. They follow the walkthrough of 03-Sep-2026 (Umer,
Linda) and the team's workbook (sheets data, QUE / ATL / ON / W lists, the -COM lookup sheets, TS, Transactions,
Receipt), checked against 19 completed team workbooks. The output keeps our own layout (as Metro, Costco, Walmart,
Loblaws), not the team's sheet split.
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
from common.open_items import load_open_items
from common.references import RefRegistry
from common.rules import main_number, pattern_region
from common.upload import receipt_frame, upload_frame
from config import load_params, rules_label
from sobeys.parser import parse_sobeys
from sobeys.summary import build_sobeys_summary

REGIONS = ["Atlantic", "Western", "Ontario", "Quebec"]
LETTER_REGION = {"A": "Atlantic", "W": "Western", "O": "Ontario", "Q": "Quebec"}
STATUS_ORDER = {"Matched": 0, "Rebate": 1, "SP": 2, "NF": 3, "Deduction": 4, "Zero": 5}
CREATED = ("SP", "NF", "Deduction")                       # line statuses with their own upload line


def sobeys_key(trx):
    """Numbers compare without leading zeros (the team converts both columns to numbers); text in capitals."""
    s = clean(trx).upper()
    return significant(s) if s.isdigit() else s


def _pairs(items, n):
    """'60454787:8' style parameter rows -> list of tuples."""
    return [tuple(x.strip() for x in str(v).split(":", n - 1)) for v in items if str(v).count(":") >= n - 1]


def run_sobeys(remit_path, oi_path, out_dir, rules_path=None, work_date=None):
    started = timing.start()  # file name shows the time of the whole run (+ FILENAME_EXTRA_SECONDS)
    P = load_params(rules_path)
    pc, ps = P["COMMON"], P["SOBEYS"]
    eps = pc["AMOUNT_EPSILON"]
    rem = parse_sobeys(remit_path)
    eft = rem.eft
    if not eft:
        raise ValueError("EFT number not found in the remittance or its file name (<MMM DD> EFT<number>)")
    work_date = work_date or rem.eft_date or date.today()

    main_billto = {r: ps["BILLTO_" + r.upper()] for r in REGIONS}
    vir_accounts = OrderedDict((b, (reg, pat)) for b, reg, pat in _pairs(ps["VIR_ACCOUNTS"], 3))
    account_region = {b: reg for b, (reg, _) in vir_accounts.items()}
    last_digits = {b: int(n) for b, n in _pairs(ps["LAST_DIGITS_ACCOUNTS"], 2)}
    inv_digits = {int(x) for x in ps["INVOICE_DIGITS"]}
    dist_re = re.compile(rf"^{ps['DISTRIBUTION_PATTERN']}$")
    oi = load_open_items(oi_path, sobeys_key)                 # the report is already filtered to Sobeys bill-tos
    registry = RefRegistry(oi.refs, ps["SUFFIX_STYLE"], work_date)

    def upload_billto(b):
        """S-10: newer 7-digit bill-tos are stored in Oracle with the 191 prefix."""
        b = clean(b)
        return ps["NEW_BILLTO_PREFIX"] + b if b.isdigit() and len(b) == 7 else b

    def is_invoice(key):
        return key.isdigit() and (len(key) in inv_digits or len(key) > max(inv_digits) or bool(dist_re.match(key)))

    prefix_regions = _pairs(ps["DEDUCTION_PREFIX_REGIONS"], 2)
    province_regions = dict(_pairs(ps["PROVINCE_REGIONS"], 2))
    account_map = dict(_pairs(ps["ACCOUNT_MAP"], 2))

    def number_region(text):
        """Region of the invoice number inside a reference (12 digits 1 / 2 / 3, or 11 digits), else None."""
        num = significant(main_number(text)) if main_number(text) else ""
        return pattern_region(num, None) if len(num) in (11, 12) else None

    def deduction_region(ln):
        """S-04b region of a line without a region letter, as the team places it: PR<region> / 50 prefix, the
        invoice number inside the reference, the province, else the default (Ontario)."""
        ref = clean(ln["invoice"]).upper()
        for prefix, region in prefix_regions:
            if ref.startswith(prefix.upper()):
                return region, f"Prefix {prefix}"
        region = number_region(ref)
        if region:
            return region, "Invoice number in the reference"
        if ln["province"] in province_regions:
            return province_regions[ln["province"]], f"Province {ln['province']}"
        return ps["DEDUCTION_OTHER_REGION"], "No region: default"

    # ---- S-01 / S-02 remittance lines; one invoice on several lines (amount + volume rebate lines) is added up -----
    raw = rem.lines
    groups = OrderedDict()
    for rec in raw.to_dict("records"):
        key = sobeys_key(rec["Invoice"])
        g = groups.get(key)
        if g is None:
            g = groups[key] = {"invoice": rec["Invoice"], "key": key, "date": rec["Invoice Date"],
                               "province": rec["Province"], "letters": [], "paid": 0.0, "parts": [], "rows": []}
        g["paid"] = round(g["paid"] + rec["Net"], 2)
        g["parts"].append(rec["Net"])
        g["rows"].append(rec["Row"])
        if rec["Region Letter"]:
            g["letters"].append(rec["Region Letter"])
    lines = list(groups.values())
    for ln in lines:
        ln.update(doc=None, how="", var=None, status="", rule="", ref="", upload=None, receipt=None, notes=[],
                  account="", audit=" + ".join(f"{a:,.2f}" for a in ln["parts"]) if len(ln["parts"]) > 1 else "")
        letters = sorted(set(ln["letters"]))
        if len(letters) > 1:
            ln["notes"].append("Region letters differ on the lines of this invoice: " + "/".join(letters))
        if letters:
            ln["region"], ln["region_from"] = LETTER_REGION[max(letters, key=ln["letters"].count)], "Remittance letter"
        elif is_invoice(ln["key"]) and not dist_re.match(ln["key"]):
            ln["region"], ln["region_from"] = pattern_region(ln["key"], ps["DEDUCTION_OTHER_REGION"]), "Number pattern"
        else:
            ln["region"], ln["region_from"] = deduction_region(ln)

    used = set()

    def pick(ln, cands):
        cands = [d for d in cands if d["id"] not in used]
        if not cands:
            return None
        return min(cands, key=lambda d: (account_region.get(d["bill_to"]) not in (None, ln["region"]),
                                         abs(d["due"] - ln["paid"])))

    def take(ln, d, how, rule):
        used.add(d["id"])
        ln.update(doc=d, how=how, rule=rule)

    # ---- S-03 invoices are looked up in the open item report (deductions never: S-04) --------------------------------
    by_last = {b: defaultdict(list) for b in last_digits}
    for d in oi.rows:
        if d["bill_to"] in last_digits and d["key"].isdigit():
            by_last[d["bill_to"]][d["key"][-last_digits[d["bill_to"]]:]].append(d)
    for ln in lines:
        k = ln["key"]
        if not is_invoice(k):
            continue
        d = pick(ln, oi.by_key.get(k, []))
        if d:
            take(ln, d, "Exact number", "S-03 Number = Oracle invoice")
            continue
        if len(k) > 12:
            d = pick(ln, oi.by_key.get(significant(k[-12:]), []))
            if d:
                take(ln, d, "Last 12 digits", f"S-03 Last 12 digits ({k[-12:]}) = Oracle invoice")
                continue
        for b, n in last_digits.items():
            cands = [x for x in by_last[b].get(k[-n:], []) if x["id"] not in used]
            if len(k) >= n and len(cands) == 1:
                take(ln, cands[0], f"Last {n} digits", f"S-03 Last {n} digits = Oracle invoice {cands[0]['trx']} "
                                                       f"(bill-to {b})")
                ln["notes"].append(f"Remittance number {ln['invoice']} read as Oracle {cands[0]['trx']} "
                                   f"(same last {n} digits on bill-to {b})")
                break

    # ---- S-05 / S-06 matched: the whole open amount is applied; the difference is the volume rebate (or SP) ---------
    for ln in lines:
        d = ln["doc"]
        if d is None:
            continue
        paid, due = ln["paid"], d["due"]
        var = round(paid - due, 2)
        ln.update(var=var, receipt=due)
        acc_region = account_region.get(d["bill_to"])
        if acc_region and acc_region != ln["region"]:
            ln["notes"].append(f"Region letter says {ln['region']}; Oracle bill-to {d['bill_to']} is {acc_region}")
        if dist_re.match(ln["key"]):
            if abs(var) < eps:
                ln.update(status="Matched", rule=ln["rule"] + " | Distribution invoice, paid = open")
            else:
                acc = account_map.get(d["bill_to"], d["bill_to"])
                ln.update(status="SP", upload=round(-var, 2), account=acc,
                          region=account_region.get(acc) or ln["region"], ref=ps["SP_PREFIX"] + significant(ln["key"]),
                          rule=ln["rule"] + " | S-06 Distribution invoice: closed in full, difference -> "
                                            "SP-<number> on its bill-to")
            continue
        vir_acc = d["bill_to"] if d["bill_to"] in vir_accounts else main_billto[ln["region"]]
        ln["vir_account"] = vir_acc
        if abs(var) < eps:
            ln.update(status="Matched", rule=ln["rule"] + " | Paid = open")
            continue
        ln.update(status="Rebate", rule=ln["rule"] + " | S-05 Closed in full; difference -> volume rebate "
                                                     f"{vir_acc}" + ("" if d["bill_to"] in vir_accounts else
                                                                     f" (bill-to {d['bill_to']} -> region main)"))
        if var > eps:
            ln["notes"].append(f"Paid {paid:,.2f} is more than open {due:,.2f}: the excess reduces the volume rebate")
        elif due and abs(var) > ps["REVIEW_DIFF_SHARE"] * abs(due):
            ln["notes"].append(f"Difference {var:,.2f} is more than {ps['REVIEW_DIFF_SHARE']:.0%} of the open "
                               f"amount {due:,.2f}: check it is a volume rebate")

    # ---- S-07 / S-04 not open: invoice numbers -> NF-<number>; everything else -> deduction under its own number ------
    for ln in lines:
        if ln["status"]:
            continue
        if abs(ln["paid"]) < eps:
            ln.update(status="Zero", rule="Lines add up to 0: nothing to apply or upload")
            continue
        ln["upload"] = round(-ln["paid"], 2)
        if is_invoice(ln["key"]):
            region = number_region(ln["key"])
            if region == "Atlantic" and ln["region"] == "Quebec":   # border invoices (1..., letter Q) -> Atlantic, as
                # the team does (FEB 09); other disagreements keep the letter (FEB 16: 11 digits, letter W -> West)
                ln["notes"].append(f"Region letter says {ln['region']}; the number pattern says {region} (used)")
                ln["region"], ln["region_from"] = region, "Number pattern"
            ln.update(status="NF", ref=ps["NF_PREFIX"] + significant(ln["key"]),
                      rule=f"S-07 Invoice not open in Oracle -> NF-<number> on {ln['region']} main bill-to, x -1")
        else:
            ln.update(status="Deduction", ref=clean(ln["invoice"]).upper(),
                      rule=f"S-04 Deduction (not an invoice number) -> own number on {ln['region']} main bill-to, x -1")
            if ln["region_from"] != "Remittance letter":
                ln["rule"] += f" (no region letter: {ln['region_from']})"
                if ln["region_from"].startswith(("No region", "Province")):
                    ln["notes"].append(f"Deduction without a region letter: put on {ln['region']} "
                                       f"({ln['region_from']}; check)")
        ln["account"] = main_billto[ln["region"]]

    # ---- S-07b many not-found invoices in one region -> one DUP-<bill-to>-<yymmdd> line (as the team) ----------------
    nf_min = int(ps["NF_GROUP_MIN"] or 0)
    nf_groups = {}
    for region in REGIONS:
        g = [ln for ln in lines if ln["status"] == "NF" and ln["region"] == region]
        if nf_min and len(g) >= nf_min:
            name = ps["NF_GROUP_PATTERN"].format(billto=main_billto[region], yymmdd=f"{work_date:%y%m%d}")
            nf_groups[region] = (name, g)
            for ln in g:
                ln.update(ref=name, grouped=True,
                          rule=ln["rule"] + f" | S-07b {len(g)} not-found invoices on {region}: one line {name}")

    # ---- S-11 unique references (-MMDD when already in Oracle, -1 when repeated in this payment) --------------------
    for ln in lines:
        if ln["status"] not in CREATED or ln.get("grouped"):
            continue
        base = ln["ref"]
        ln["ref"], suffixed = registry.make(base)
        if suffixed:
            ln["notes"].append(f"{base} already used (Oracle or this payment): named {ln['ref']}")
        if len(ln["ref"]) > ps["REF_MAX_LENGTH"]:
            ln["notes"].append(f"Reference {ln['ref']} is longer than {ps['REF_MAX_LENGTH']} characters: shorten it")

    # ---- S-05 one volume rebate line per bill-to ------------------------------------------------------------------
    vir_rows, items = [], []
    for acc, (reg, pat) in list(vir_accounts.items()) + [(main_billto[r], (r, None)) for r in REGIONS
                                                        if main_billto[r] not in vir_accounts]:
        g = [ln for ln in lines if ln.get("vir_account") == acc and ln["status"] in ("Rebate", "Matched")]
        diff = round(sum(ln["var"] for ln in g), 2)
        name = (pat or f"VIR{{eft}}-{reg[0]}").format(eft=eft)
        if abs(diff) >= eps:
            ref, suffixed = registry.make(name)
            items.append({"ref": ref, "amount": round(-diff, 2), "category": "VIR", "region": reg,
                          "bill_to": upload_billto(acc), "source": f"Volume rebate, {len(g)} invoices"})
        else:
            ref = ""
        vir_rows.append({"Bill-to": acc, "Region": reg, "Reference": ref or "(none: no difference)",
                         "Invoices": len(g), "Paid (remittance)": round(sum(ln["paid"] for ln in g), 2),
                         "Open in Oracle": round(sum(ln["receipt"] for ln in g), 2), "Difference": diff,
                         "Upload amount": round(-diff, 2) if ref else 0.0})
    vir_df = pd.DataFrame(vir_rows)

    # ---- S-09 upload: new transactions + one NAC line per region (each region sums to 0) ----------------------------
    for ln in lines:
        if ln["status"] in CREATED and not ln.get("grouped"):
            items.append({"ref": ln["ref"], "amount": ln["upload"], "category": ln["status"], "region": ln["region"],
                          "bill_to": upload_billto(ln["account"]), "source": ln["invoice"]})
    for region, (name, g) in nf_groups.items():
        ref, _ = registry.make(name)
        for ln in g:
            ln["ref"] = ref
        items.append({"ref": ref, "amount": round(sum(ln["upload"] for ln in g), 2), "category": "NF",
                      "region": region, "bill_to": upload_billto(main_billto[region]),
                      "source": f"{len(g)} not-found invoices"})
    nac = {}
    for region in REGIONS:
        amt = round(-sum(x["amount"] for x in items if x["region"] == region), 2)
        if any(x["region"] == region for x in items):
            ref, _ = registry.make(ps["NAC_" + region.upper()].format(eft=eft))
            nac[region] = (ref, amt)
    up_lines = [{**x, "group": nac[x["region"]][0], "trx_date": work_date} for x in items]
    for region, (ref, amt) in nac.items():
        up_lines.append({"ref": ref, "amount": amt, "category": "NAC", "region": region, "group": ref,
                         "bill_to": main_billto[region], "trx_date": work_date, "source": "Balancing line"})
    upload = upload_frame(up_lines, pc, ps["TERMS_DR"], ps["TERMS_CR"])

    # ---- S-12 receipt: Oracle documents at the open amount + the four NAC lines --------------------------------------
    refs = []
    for ln in lines:
        if ln["doc"] is not None:
            d = ln["doc"]
            refs.append({"value": oracle_invoice_text(d["trx"]) if not dist_re.match(ln["key"]) else d["trx"],
                         "amount": ln["receipt"], "region": account_region.get(d["bill_to"], ln["region"]),
                         "bill_to": d["bill_to"], "category": ln["status"], "note": ""})
    for region, (ref, amt) in nac.items():
        refs.append({"value": ref, "amount": amt, "region": region, "bill_to": main_billto[region], "category": "NAC",
                     "note": "Created by the transaction upload"})
    yyyy = f"{work_date:%Y-%m-%d}"
    header = {"number": ps["RECEIPT_NUMBER_PATTERN"].format(eft=eft), "amount": rem.total, "date": work_date,
              "method": ps["RECEIPT_METHOD"], "account": main_billto["Quebec"],
              "batch": ps["BATCH_NAME_PATTERN"].format(yyyy_mm_dd=yyyy, yymmdd=f"{work_date:%y%m%d}",
                                                       mmddyy=f"{work_date:%m%d%y}")}
    receipt = receipt_frame(header, refs)

    # ---- regional totals (the team's TS sheet) ---------------------------------------------------------------------
    region_rows = []
    for region in REGIONS:
        rl = [ln for ln in lines if ln["region"] == region]
        ri = [x for x in items if x["region"] == region]
        region_rows.append({
            "Region": region, "Main bill-to": main_billto[region], "Invoices / lines": len(rl),
            "Paid (remittance)": round(sum(ln["paid"] for ln in rl), 2),
            "Applied on receipt": round(sum(r["amount"] for r in refs if r["region"] == region
                                            and r["category"] != "NAC"), 2),
            "Volume rebates": round(sum(x["amount"] for x in ri if x["category"] == "VIR"), 2),
            "Short pays": round(sum(x["amount"] for x in ri if x["category"] == "SP"), 2),
            "Not found": round(sum(x["amount"] for x in ri if x["category"] == "NF"), 2),
            "Deductions": round(sum(x["amount"] for x in ri if x["category"] == "Deduction"), 2),
            "NAC line": nac.get(region, ("", 0.0))[0], "NAC amount": nac.get(region, ("", 0.0))[1],
        })
    region_df = pd.DataFrame(region_rows)

    # ---- sheets ---------------------------------------------------------------------------------------------------
    def line_row(ln):
        d = ln["doc"]
        return {"Invoice": ln["invoice"], "Province": ln["province"], "Invoice Date": ln["date"],
                "Paid": ln["paid"], "Lines": len(ln["parts"]), "Combined Lines": ln["audit"],
                "Oracle Trx": (oracle_invoice_text(d["trx"]) if not dist_re.match(ln["key"]) else d["trx"]) if d
                else None, "Matched By": ln["how"], "Bill-to": d["bill_to"] if d else None,
                "Ship-to": d["ship_to"] if d else None, "Oracle Date": d["date"] if d else None,
                "Open Amount": d["due"] if d else None, "Difference": ln["var"], "Status": ln["status"],
                "Volume Rebate Bill-to": ln.get("vir_account", "") if ln["status"] == "Rebate" else "",
                "Reference": ln["ref"], "Upload Amount": ln["upload"], "Receipt Amount": ln["receipt"],
                "Region": ln["region"], "Region From": ln["region_from"], "Rule": ln["rule"],
                "Note": "; ".join(ln["notes"])}

    def sort_key(ln):
        return (REGIONS.index(ln["region"]), STATUS_ORDER.get(ln["status"], 9), ln["paid"], ln["key"])

    ordered = sorted(lines, key=sort_key)
    fmt = pd.DataFrame([line_row(ln) for ln in ordered])
    # one Regions sheet (02-Dec-2026): every region under its own heading, 4 empty rows between them
    region_sheets = [{"name": "Regions", "status_col": "Status",
                      "groups": [(r, fmt[fmt["Region"] == r] if len(fmt) else fmt) for r in REGIONS]}]
    ded_df = fmt[fmt["Status"].isin(["Deduction", "NF", "SP"])]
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
             f"{len(raw)} lines -> {len(lines)} invoices / references after adding up the volume rebate lines")
    c.amount("Regional totals = remittance total", total, region_df["Paid (remittance)"].sum(), 0.01,
             ", ".join(f"{r['Region']} {r['Paid (remittance)']:,.2f}" for r in region_rows))
    c.check("Every line has exactly one status", all(ln["status"] for ln in lines))
    for region, (ref, _) in nac.items():
        c.amount(f"Upload {region} ({ref}) sums to 0", 0.0,
                 upload.loc[upload["Region"] == region, "Transaction Line Amount"].sum(), 0.01)
    c.amount("Receipt references + write-offs = remittance total", total, receipt["Reference Amount"].sum(), 0.01,
             f"Receipt refs {receipt['Reference Amount'].sum():,.2f}; no write-offs for Sobeys")
    doc_ids = [ln["doc"]["id"] for ln in lines if ln["doc"] is not None]
    c.check("No open item used twice", len(doc_ids) == len(set(doc_ids)), f"{len(doc_ids)} documents applied")
    oracle_texts = {d["trx"] for d in oi.rows}
    bad12 = [r["value"] for r in refs if r["category"] != "NAC" and (not r["value"].isdigit() or len(r["value"]) != 12)
             and r["value"] not in oracle_texts]
    c.check("Receipt invoice numbers are 12 digits", not bad12, ", ".join(bad12[:10]))
    c.check("No duplicate upload reference", upload["Transaction Number"].is_unique)
    long_refs = [r for r in upload["Transaction Number"] if len(str(r)) > ps["REF_MAX_LENGTH"]]
    c.check(f"Upload references at most {ps['REF_MAX_LENGTH']} characters", not long_refs, ", ".join(long_refs[:10]))

    # ---- summary + workbook ------------------------------------------------------------------------------------------
    meta = {"oi_file": Path(oi_path).name, "oi_rows": len(oi), "rules": rules_label(rules_path),
            "run_at": datetime.now()}
    summary_blocks = build_sobeys_summary({
        "rem": rem, "eft": eft, "lines": lines, "upload": upload, "receipt": receipt, "controls": c,
        "review": review, "meta": meta, "header": header, "region_df": region_df, "vir_df": vir_df, "nac": nac,
        "work_date": work_date,
    })
    sheets = [{"name": "Summary", "blocks": summary_blocks, "live": {}},  # live: formula based
              {"name": "Raw_Remittance", "df": raw},
              {"name": "Formatted", "df": fmt, "status_col": "Status"},
              {"name": "Upload", "df": upload, "status_col": "Category"},
              {"name": "Receipt", "df": receipt},
              {"name": "Volume_Rebates", "df": vir_df},
              {"name": "Deductions_NF_SP", "df": ded_df, "status_col": "Status"}] + region_sheets + [
              {"name": "Region_Totals", "df": region_df},
              {"name": "Review", "df": review, "status_col": "Status"},
              {"name": "Control_Checks", "widths": CONTROL_SHEET_WIDTHS,
               "blocks": c.sheet_blocks(f"Control Checks: Sobeys EFT {eft}",
                                        f"Remittance {rem.path.name}  |  work date {work_date:%Y-%m-%d}")}]
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = timing.output_stem(remit_path, "Sobeys")
    path, seconds = timing.save_with_time(lambda p: write_workbook(p, sheets), out_dir, stem, started,
                                          pc.get("FILENAME_EXTRA_SECONDS", 0))
    return {"path": path, "seconds": seconds, "eft": eft, "total": total, "controls": c, "lines": lines,
            "upload": upload, "receipt": receipt, "nac": nac, "regions": region_df, "vir": vir_df,
            "status_counts": pd.Series([ln["status"] for ln in lines]).value_counts().to_dict()}
