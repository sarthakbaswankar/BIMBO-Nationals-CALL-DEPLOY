"""Metro cash application: match, classify, build Upload / Receipt / control sheets."""
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from common.controls import Controls
from common import timing
from common.excel_writer import CONTROL_SHEET_WIDTHS
from common.excel_writer import write_workbook
from common.keys import clean, metro_key, oracle_invoice_text, significant
from common.open_items import load_open_items
from common.references import RefRegistry
from common.upload import receipt_frame, upload_frame
from config import load_params, rules_label
from metro.parser import parse_metro
from metro.summary import build_metro_summary
from oracle_closed_invoices import api_checker, closed_status, note_for


TEST_FILE_RE = re.compile(r"^METRO_(?P<region>ON|ONTARIO|QUEBEC|QC)\s+(?P<mm>\d{2})-(?P<dd>\d{2})-\d{4}\s+"
                          r"\$(?P<amount>[\d,]+(?:\.\d+)?)\s+CA[56]$", re.I)


def output_stem(remit_path):
    """Short output name: 'METRO_ON 01-02-2026 $790943.72 CA6.csv' -> 'ON 01-02 $790943.72'.
    Other file names (e.g. Metro's own CAN_RMT_... files) keep their name."""
    stem = Path(remit_path).stem
    m = TEST_FILE_RE.match(stem)
    if not m:
        return stem
    region = "ON" if m["region"].upper() in ("ON", "ONTARIO") else "QC"
    return f"{region} {m['mm']}-{m['dd']} ${m['amount']}"


def _within(amount, tol, inclusive):
    return abs(amount) <= tol + 1e-9 if inclusive else abs(amount) < tol - 1e-9


ENDS_WITH_D = re.compile(r"^\d+\s*D$", re.I)


def deduction_rule(inv, min_digits):
    """Rule that makes a reference not found in Oracle a deduction, or '' for an invoice number.
      M-05   digits only, fewer than min_digits after removing leading zeros   0408274209, 60122271
      M-05a  digits followed by D                                             325682028691 D
      M-05b  letters and fewer than min_digits digits                         CM0117, MCM2604190
    The team books all three under their own reference at net, like the numeric deductions (cross validation
    QC 02-05, 02-12, 02-13, 02-26)."""
    if inv.isdigit():
        return f"M-05 Fewer than {min_digits} digits and not in Oracle" if len(significant(inv)) < min_digits else ""
    if ENDS_WITH_D.match(inv):
        return "M-05a Number ending with D = deduction"
    if re.search(r"[A-Za-z]", inv) and len(re.sub(r"\D", "", inv)) < min_digits:
        return f"M-05b Reference with letters and fewer than {min_digits} digits = deduction"
    return ""


def load_closed_trx(path):
    """Optional export of closed / all transactions -> set of normalised keys."""
    if not path:
        return None
    path = Path(path)
    df = pd.read_csv(path, dtype=object) if path.suffix.lower() == ".csv" else pd.read_excel(path, dtype=object)
    col = "Trx Number" if "Trx Number" in df.columns else df.columns[0]
    return {metro_key(v) for v in df[col].dropna()}


def process_control(rem, summary, lines, oi_all, oi_group, P, region, receipt_date, closed_keys, meta, api=None):
    pm, pc = P["METRO"], P["COMMON"]
    eps, tol, incl = pc["AMOUNT_EPSILON"], pm["WO_TOLERANCE"], pm["WO_INCLUSIVE"]
    control = summary["control"]
    ctl7 = control[-pm["CONTROL_DIGITS"]:]
    bill_to = pm["BILLTO_" + region.upper()]
    registry = RefRegistry(oi_all.refs, pc["SUFFIX_STYLE"], receipt_date)
    used = set()
    out = []
    applied = {}                   # M-11: key -> [(gross, Oracle document)] applied earlier in this remittance
    # M-03b: open NF-<number> memos of the Metro group (an earlier payment of a not-found invoice), by number
    nf_memos = {}
    for d in oi_group.rows:
        m = re.match(r"^NF-0*(\d+)(?:-\d+)?$", str(d["trx"]).strip().upper())
        if m:
            nf_memos.setdefault(m.group(1), []).append(d)
    # closed-invoice API: one parallel check for every invoice-shaped number that is not open (M-09 / M-10)
    api_numbers = [clean(i) for i in lines["Invoice"] if not oi_group.by_key.get(metro_key(clean(i)))
                   and not deduction_rule(clean(i), pm["INVOICE_MIN_DIGITS"])]
    api_info = closed_status(api, api_numbers, receipt_date, own_billtos=pm["GROUP_BILLTOS"],
                             paid={clean(r["Invoice"]): r["Gross"] for r in lines.to_dict("records")})

    for ln in lines.to_dict("records"):
        inv = clean(ln["Invoice"])
        key = metro_key(inv)
        rec = {**ln, "Match Key": key, "Oracle Trx": None, "Oracle Date": None, "Oracle Amount": None,
               "Oracle Bill-to": None, "Oracle Ship-to": None, "Oracle Party": None, "Variance": None, "Status": "", "Category": "",
               "Reference": "", "Upload Amount": None, "WO Amount": None, "Receipt Amount": None,
               "Rule": "", "Note": ""}
        cands = [r for r in oi_group.by_key.get(key, []) if r["id"] not in used]
        if cands:
            doc = next((r for r in cands if abs(r["due"] - ln["Gross"]) < eps), cands[0])
            used.add(doc["id"])
            var = round(ln["Gross"] - doc["due"], 2)
            rec.update({"Oracle Trx": oracle_invoice_text(doc["trx"]), "Oracle Date": doc["date"],
                        "Oracle Amount": doc["due"], "Oracle Bill-to": doc["bill_to"],
                        "Oracle Ship-to": doc["ship_to"] or None, "Oracle Party": doc["party"],
                        "Variance": var, "Category": "Invoice"})
            if abs(var) < eps:
                rec.update(Status="Matched", Rule="M-03 Key match, gross = Oracle open amount",
                           **{"Receipt Amount": doc["due"]})
            elif _within(var, tol, incl):
                rec.update(Status="WO", Rule=f"M-08 Matched with variance within +/-{tol:g}",
                           **{"Receipt Amount": doc["due"], "WO Amount": var})
            elif var > 0 and pm["OVERPAY_SB"]:
                # M-08b paid more than open by over the tolerance: the open amount is applied and the overpaid part
                # becomes a credit memo SB INV-<invoice> (team: 01-23, 226481300933 paid 244.77, open 216.60)
                num = clean(doc["trx"])
                ref, _ = registry.make(pm["SB_PREFIX"] + (significant(num) if num.isdigit() else num))
                rec.update(Status="Overpay", Reference=ref,
                           Rule=f"M-08b Paid more than open (over {tol:g}) -> open amount applied, overpaid part "
                                "uploaded as SB INV-<invoice>",
                           **{"Receipt Amount": doc["due"], "Upload Amount": round(-var, 2)})
            else:
                rec.update(Status="Review", Rule="M-03 Matched with variance above tolerance",
                           Note="Partial payment applied at the paid gross amount; investigate the variance",
                           **{"Receipt Amount": ln["Gross"]})
            applied.setdefault(key, []).append((ln["Gross"], doc))
            out.append(rec)
            continue

        # ---- M-11 same invoice, same amount, already applied earlier in this remittance -----------------------
        twin = next((d for g, d in applied.get(key, []) if abs(g - ln["Gross"]) < eps), None)
        if twin is not None and pm["DUP_PREFIX"]:
            # team (01-15, 025533536318 twice at -651.49): the document is applied a second time on the receipt and
            # the duplicate payment is set up as DUP-<12-digit invoice>-CR / -DR (they net to 0 in the upload)
            num = clean(twin["trx"])
            base = pm["DUP_PREFIX"] + (num.zfill(12) if num.isdigit() else num)
            amt = round(abs(ln["Gross"]), 2)
            cr, _ = registry.make(base + "-CR")
            dr, _ = registry.make(base + "-DR")
            rec.update({"Oracle Trx": oracle_invoice_text(twin["trx"]), "Oracle Date": twin["date"],
                        "Oracle Amount": twin["due"], "Oracle Bill-to": twin["bill_to"],
                        "Oracle Ship-to": twin["ship_to"] or None,
                        "Oracle Party": twin["party"], "Variance": 0.0, "Category": "Invoice", "Status": "DUP",
                        "Reference": f"{cr} / {dr}", "Receipt Amount": ln["Gross"], "Upload Amount": 0.0,
                        "Rule": "M-11 Same invoice and amount twice in this remittance -> applied again on the receipt "
                                "+ DUP-<invoice>-CR / -DR",
                        "Note": "Duplicate payment: the same invoice and amount appear earlier in this remittance. ",
                        "_dup": [(cr, -amt), (dr, amt)]})
            out.append(rec)
            continue

        # ---- M-03b an open NF-<number> memo with exactly the paid amount (earlier payment) ---------------------
        sig_key = significant(inv) if inv.isdigit() else ""
        memo = next((d for d in nf_memos.get(sig_key, []) if d["id"] not in used
                     and abs(d["due"] - ln["Gross"]) < eps), None) if sig_key and pm["APPLY_NF_MEMO"] else None
        if memo is not None:
            used.add(memo["id"])
            rec.update({"Oracle Trx": memo["trx"], "Oracle Date": memo["date"], "Oracle Amount": memo["due"],
                        "Oracle Bill-to": memo["bill_to"], "Oracle Ship-to": memo["ship_to"] or None,
                        "Oracle Party": memo["party"], "Variance": 0.0,
                        "Category": "Invoice", "Status": "Memo", "Receipt Amount": memo["due"],
                        "Rule": "M-03b Open NF- memo for this invoice with the paid amount -> applied to the memo"})
            out.append(rec)
            continue

        # ---- not found (N/A) ------------------------------------------------
        if oi_group.by_key.get(key):
            rec["Note"] = "Invoice already applied earlier in this remittance (duplicate). "
        else:
            other = oi_all.by_key.get(key)
            if other:
                rec["Note"] = (f"Number exists on another customer ({other[0]['party']} {other[0]['bill_to']}); "
                               "not matched. ")
        sig = significant(inv) if inv.isdigit() else inv
        ded_rule = deduction_rule(inv, pm["INVOICE_MIN_DIGITS"])
        if ded_rule:
            # deductions always use the net amount; their discount stays out of DISC (see the upload below)
            rec["Category"] = "Deduction"
            if _within(ln["Net"], tol, incl):
                rec.update(Status="WO", Rule=f"M-07 Deduction within +/-{tol:g} -> write-off",
                           **{"WO Amount": ln["Net"]})
            else:
                ref, suffixed = registry.make(sig if inv.isdigit() else re.sub(r"\s+", " ", inv).upper())
                rec.update(Status="Deduction", Reference=ref, Rule=ded_rule,
                           **{"Upload Amount": round(-ln["Net"], 2)})
                if suffixed:
                    rec["Note"] += "Deduction number already exists in Oracle; suffix added. "
            out.append(rec)
            continue

        # invoice-shaped -> SB or NF (never written off)
        basis = ln["Gross"] if pm["DISC_BASIS"].upper() == "TOTAL" else ln["Net"]
        rec["Category"] = "Invoice not open"
        sb_base, nf_base = pm["SB_PREFIX"] + sig, pm["NF_PREFIX"] + sig
        info = api_info.get(inv, {})
        rec["Note"] += note_for(info)
        if info.get("status") in ("closed", "open") and info.get("ship_to"):
            rec["Oracle Ship-to"] = info["ship_to"]        # ship-to of the transaction the closed-invoice API found
        if closed_keys is not None and key in closed_keys:
            ref, _ = registry.make(sb_base)
            rec.update(Status="SB", Rule="M-10 Exists in Oracle (closed-transactions export)")
        elif info.get("status") == "closed":
            ref, _ = registry.make(sb_base)
            rec.update(Status="SB", Rule="M-10 Closed in Oracle (closed-invoice API) -> SB INV")
        elif registry.exists(sb_base):
            ref, _ = registry.make(sb_base)
            rec.update(Status="SB", Rule="M-10 SB INV already exists in Oracle -> suffix")
        elif closed_keys is not None or info.get("status") in ("not found", "later"):
            ref, _ = registry.make(nf_base)
            rec.update(Status="NF", Rule="M-09 Not in Oracle at the payment date (checked: "
                                         + ("closed-transactions export)" if closed_keys is not None else "API)"))
        else:
            ref, _ = registry.make(nf_base)
            rec.update(Status="NF", Rule="M-09 Not open in Oracle; provisional NF")
            if not info:
                rec["Note"] += "Provisional NF: confirm in Oracle; change to SB INV- if the invoice exists (closed). "
        rec.update(Reference=ref, **{"Upload Amount": round(-basis, 2)})
        if not inv.isdigit():
            rec["Note"] += "Non-numeric invoice reference. "
        out.append(rec)

    fmt = pd.DataFrame([{k: v for k, v in r.items() if k != "_dup"} for r in out])

    # ---- upload --------------------------------------------------------------
    up_lines = []
    for r in out:
        if r["Upload Amount"] is not None and r["Status"] in ("Deduction", "NF", "SB", "Overpay"):
            up_lines.append({"ref": r["Reference"], "amount": r["Upload Amount"], "category": r["Status"],
                             "source": r["Invoice"]})
        for ref, amt in r.get("_dup") or []:
            up_lines.append({"ref": ref, "amount": amt, "category": "DUP", "source": r["Invoice"]})
    if pm["DISC_BASIS"].upper() == "TOTAL":
        # deductions are uploaded at net, so their discount is not part of DISC (325682028691 D: team DISC
        # 1,491.64 = remittance discount 1,491.71 - 0.07 of the deduction line)
        ded_disc = sum(r["Discount"] for r in out if r["Category"] == "Deduction")
        disc = round(lines["Discount"].sum() - ded_disc, 2)
        disc_note = "Total remittance discount without deduction lines (DISC_BASIS=TOTAL)"
    else:
        disc = round(sum(r["Discount"] for r in out if r["Category"] == "Invoice"), 2)
        disc_note = "Discount on matched invoices (DISC_BASIS=MATCHED)"
    disc_ref = None
    if abs(disc) >= eps:
        disc_ref, _ = registry.make(pm["DISC_PREFIX"] + ctl7)
        up_lines.append({"ref": disc_ref, "amount": disc, "category": "DISC", "source": disc_note})
    nac_ref, _ = registry.make(pm["NAC_PREFIX"] + ctl7)
    nac_amount = round(-sum(x["amount"] for x in up_lines), 2)
    up_lines.append({"ref": nac_ref, "amount": nac_amount, "category": "NAC", "source": "Balancing credit/debit"})
    for x in up_lines:
        x.update(bill_to=bill_to, trx_date=receipt_date, region=region, group=nac_ref)
    upload = upload_frame(up_lines, pc, pm["TERMS_DR"], pm["TERMS_CR"])

    # ---- receipt -------------------------------------------------------------
    refs = [{"value": r["Oracle Trx"], "amount": r["Receipt Amount"], "region": region,
             "bill_to": r["Oracle Bill-to"], "category": r["Status"],
             "note": "" if r["Oracle Bill-to"] == bill_to else "Document on another Metro-group bill-to"}
            for r in out if r["Receipt Amount"] is not None]
    refs.append({"value": nac_ref, "amount": nac_amount, "region": region, "bill_to": bill_to,
                 "category": "NAC", "note": "Created by the transaction upload"})
    yymmdd = receipt_date.strftime("%y%m%d")
    header = {"number": nac_ref, "amount": summary["total"], "date": receipt_date, "method": pm["RECEIPT_METHOD"],
              "account": bill_to, "batch": pm["BATCH_NAME_PATTERN"].format(region=region, yymmdd=yymmdd)}
    receipt = receipt_frame(header, refs)

    # ---- controls -------------------------------------------------------------
    c = Controls()
    eps2 = 0.01
    c.amount("Remittance lines net = summary total", summary["total"], lines["Net"].sum(), eps2)
    c.amount("Gross - discount = net", lines["Net"].sum(), lines["Gross"].sum() - lines["Discount"].sum(), eps2)
    c.check("Every line has exactly one status", fmt["Status"].ne("").all() and len(fmt) == len(lines),
            f"{len(fmt)} classified of {len(lines)}")
    c.amount("Upload sums to 0", 0.0, upload["Transaction Line Amount"].sum(), eps2)
    wo_total = round(fmt["WO Amount"].fillna(0).sum(), 2)
    c.amount("Receipt references + write-offs = remittance total", summary["total"],
             receipt["Reference Amount"].sum() + wo_total, eps2,
             f"Receipt refs {receipt['Reference Amount'].sum():,.2f}; write-offs {wo_total:,.2f}")
    # M-11 duplicates apply an already used document on purpose; every other line must use its own document
    c.check("No open item applied twice", len(used) == fmt.loc[fmt["Status"] != "DUP", "Oracle Trx"].notna().sum())
    c.check("No duplicate upload reference", upload["Transaction Number"].is_unique)
    wo = fmt[fmt["Status"] == "WO"]
    c.check(f"Write-offs within +/-{tol:g}", all(_within(v, tol, incl) for v in wo["WO Amount"]),
            f"{len(wo)} write-off line(s)")

    review = fmt[(fmt["Status"] == "Review") | fmt["Note"].ne("")][
        ["Row", "Store", "Invoice Date", "Invoice", "Gross", "Net", "Status", "Reference", "Rule", "Note"]]

    summary_blocks = build_metro_summary({
        "fmt": fmt, "lines": lines, "upload": upload, "receipt": receipt, "controls": c, "review": review,
        "header": header, "meta": meta, "total": summary["total"], "region": region,
        "region_code": rem.region_code or "-", "control": control, "file": rem.path.name,
        "vendor": f"{summary['vendor']} {summary['name']}".strip(), "receipt_date": receipt_date,
        "nac_ref": nac_ref, "nac_amount": nac_amount, "disc_basis": pm["DISC_BASIS"],
    })

    formatted_cols = ["Row", "Store", "Invoice Date", "Invoice", "Net", "Gross", "Discount", "Match Key",
                      "Oracle Trx", "Oracle Date", "Oracle Amount", "Oracle Bill-to", "Oracle Ship-to", "Oracle Party", "Variance",
                      "Status", "Category", "Reference", "Upload Amount", "Receipt Amount", "WO Amount", "Rule",
                      "Note"]
    fmt = fmt[formatted_cols]
    sheets = [
        {"name": "Summary", "blocks": summary_blocks,                # live: formula based (common/live_summary.py)
         "live": {"wo_tolerance": tol, "wo_matches_variance": False}},
        {"name": "Raw_Remittance", "df": lines},
        {"name": "Formatted", "df": fmt, "status_col": "Status"},
        {"name": "Upload", "df": upload, "status_col": "Category"},
        {"name": "Receipt", "df": receipt},
        {"name": "WriteOffs", "df": wo},
        # write-offs (M-07 small deductions) are listed only on WriteOffs, not here as well
        {"name": "Deductions", "df": fmt[(fmt["Category"] == "Deduction") & (fmt["Status"] != "WO")].sort_values("Net"),
         "status_col": "Status"},
        {"name": "NF_SB", "df": fmt[fmt["Status"].isin(["NF", "SB", "Overpay", "DUP"])], "status_col": "Status"},
        {"name": "Review", "df": review, "status_col": "Status"},
        {"name": "Control_Checks", "widths": CONTROL_SHEET_WIDTHS,
         "blocks": c.sheet_blocks(f"Control Checks: Metro {region}, control {control}",
                                  f"Remittance {rem.path.name}  |  receipt date {receipt_date:%Y-%m-%d}")},
    ]
    # sheet order: Summary, Raw_Remittance, Formatted, Upload, Receipt, WriteOffs, then the other sheets
    if rem.other is not None and len(rem.other):
        sheets.insert(8, {"name": "Other_Records", "df": rem.other})
    stats = {"control": control, "total": summary["total"], "nac": nac_amount, "nac_ref": nac_ref,
             "disc": disc, "status_counts": fmt["Status"].value_counts().to_dict(), "controls": c,
             "formatted": fmt, "upload": upload, "receipt": receipt}
    return sheets, stats


def run_metro(remit_path, oi_path, out_dir, rules_path=None, closed_trx=None, receipt_date=None, region=None):
    started = timing.start()  # file name shows the time of the whole run (+ FILENAME_EXTRA_SECONDS)
    P = load_params(rules_path)
    pm = P["METRO"]
    rem = parse_metro(remit_path)
    if region is None:
        if not rem.region_code or f"REGION_{rem.region_code}" not in pm:
            raise ValueError("Region not found in the file name (CA5/CA6); pass --region Ontario|Quebec")
        region = pm[f"REGION_{rem.region_code}"]
    receipt_date = receipt_date or rem.file_date or date.today()
    oi_all = load_open_items(oi_path, metro_key)
    oi_group = oi_all.subset(pm["GROUP_BILLTOS"])
    closed_keys = load_closed_trx(closed_trx)
    api = api_checker(P)
    meta = {"oi_file": Path(oi_path).name, "oi_rows": len(oi_all), "group_rows": len(oi_group),
            "closed": (Path(closed_trx).name if closed_trx else "") + (" + Oracle API" if api else ""),
            "rules": rules_label(rules_path), "run_at": datetime.now()}
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    results = []
    for summary in rem.summaries:
        lines = rem.lines[rem.lines["Control"] == summary["control"]].reset_index(drop=True)
        sheets, stats = process_control(rem, summary, lines, oi_all, oi_group, P, region, receipt_date,
                                        closed_keys, meta, api)
        # short output name (Excel path limit): 'ON 01-02 $790943.72 48s.xlsx'; control added only when one CSV
        # holds more than one payment. Batch_Run_Log shows the full input name next to each output.
        stem = output_stem(rem.path)
        if len(rem.summaries) > 1:
            stem += f" {summary['control']}"
        path, seconds = timing.save_with_time(
            lambda p: write_workbook(p, sheets), out_dir, stem, started, P["COMMON"]["FILENAME_EXTRA_SECONDS"])
        stats["path"], stats["seconds"] = path, seconds
        results.append(stats)
    return results
