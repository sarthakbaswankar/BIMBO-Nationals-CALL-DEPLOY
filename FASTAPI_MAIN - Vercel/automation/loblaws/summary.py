"""Detailed Summary sheet for a Loblaws run (sectioned layout, see excel_writer._write_blocks).

Line-level details live in their own sheets (Formatted, regional sheets, Deductions, Number_Fixes, Upload, Receipt);
the control checks have their own Control_Checks sheet.
"""
import pandas as pd

from metro.summary import banner

ORDER = ["Matched", "WO", "OP", "SP", "INASCR", "INASDR", "Partial", "NF", "Deduction"]


def build_loblaws_summary(ctx):
    rem, lines, upload, receipt = ctx["rem"], ctx["lines"], ctx["upload"], ctx["receipt"]
    c, review, meta, hdr = ctx["controls"], ctx["review"], ctx["meta"], ctx["header"]
    tol = ctx["tol"]
    nac_ref, nac_amt = ctx["nac"]
    meaning = {
        "Matched": "Invoice open in Oracle, paid = open: applied on the receipt",
        "WO": f"Paid differs from open by up to +/-{tol:g}: applied at the open amount, difference written off",
        "OP": f"Paid more than the open invoice (over {tol:g}): applied, OP-<invoice> created for the excess",
        "SP": f"Credit taken bigger than the open credit (over {tol:g}): applied, SP-<credit> created",
        "INASCR": "Loblaws took a credit against an open invoice: applied, INASCR-<invoice> created",
        "INASDR": "Loblaws paid against an open credit: applied, INASDR-<credit> created",
        "Partial": "Paid less than open: applied at the paid amount, the rest stays open (no SP / OP, as the team)",
        "NF": "Not open in Oracle: uploaded as NF-<last digits> (short numbers <store>-<invoice>-<MMDD>) at x -1",
        "Deduction": "L001 deduction: uploaded on Atlantic under its own number at x -1",
    }
    raw = rem.lines
    combined = [ln for ln in lines if len(ln["parts"]) > 1]
    n = len(lines)
    rows = []
    for s in ORDER:
        g = [ln for ln in lines if ln["status"] == s]
        if g:
            rows.append({"Status": s, "Meaning": meaning[s], "Lines": len(g), "% of lines": len(g) / n,
                         "Paid (remittance)": round(sum(ln["paid"] for ln in g), 2),
                         "Applied on receipt": round(sum(ln["receipt"] or 0 for ln in g), 2),
                         "Upload amount": round(sum(ln["upload"] or 0 for ln in g), 2)})
    status_df = pd.DataFrame(rows)
    fixes = pd.DataFrame([{"How the number was fixed": how, "Lines": k} for how, k in
                          pd.Series([ln["how"] for ln in lines if ln["how"] not in ("", "Exact number")])
                          .value_counts().items()])

    def count_notes(word):
        return sum(1 for ln in lines if any(word in x for x in ln["notes"]))

    actions = []
    if not c.all_pass:
        actions.append(("Fix the failed control checks before anything else", len(c.failed()), "Control_Checks"))
    for word, text, where in [
            ("corrected to Oracle", "Check the invoice numbers fixed by amount (typo in the remittance)", "Number_Fixes"),
            ("read as Oracle invoice", "Check the invoice numbers matched on their last digits", "Number_Fixes"),
            ("Several open items", "Not found, but several open items have the amount: choose one if you can", "Review"),
            ("stays open on the invoice", "Partial payments: the rest stays open on the invoice", "Review"),
            ("number pattern", "Check region where the number pattern and Oracle disagree", "Review"),
            ("longer than", "Shorten upload references over the length limit", "Review")]:
        k = count_notes(word)
        if k:
            actions.append((text, k, where))
    n_wo = sum(1 for ln in lines if ln["status"] == "WO")
    if n_wo:
        actions.append(("After posting the receipt, create write-offs in Oracle", n_wo, "WriteOffs"))
    actions += [
        ("Copy the Upload template columns into the AutoInvoice template (as text) and import", len(upload), "Upload"),
        ("Create the receipt (EFT number, total, Atlantic account), post it and apply the reference lines; "
         "check Unapplied = 0", len(receipt), "Receipt"),
    ]
    act = pd.DataFrame([{"#": i, "Action": a, "Lines": k, "Where": w} for i, (a, k, w) in enumerate(actions, 1)])

    text, level = banner(c, len(review))
    return [
        ("title", f"Loblaws Cash Application Summary: EFT {ctx['eft']}"),
        ("subtitle", f"Remittance {rem.path.name}  |  work date {ctx['work_date']:%Y-%m-%d}  |  "
                     f"run {meta['run_at']:%Y-%m-%d %H:%M}"),
        ("banner", text, level),
        ("section", "1. Run information"),
        ("note", "Which payment was processed, with which files and settings."),
        ("kv", [("Customer", "Loblaws (all regions, one EFT)"), ("EFT #", ctx["eft"]),
                ("Remittance file", rem.path.name), ("EFT date", rem.eft_date),
                ("Work / transaction date", ctx["work_date"]),
                ("Open Item Report", f"{meta['oi_file']} ({meta['oi_rows']:,} rows; "
                                     f"{meta['group_rows']:,} on Loblaws bill-tos)"),
                ("Rules / parameters", meta["rules"]), ("Run at", meta["run_at"].strftime("%Y-%m-%d %H:%M"))]),
        ("section", "2. Remittance reconciliation"),
        ("note", "Proves the remittance was read completely and that adding together invoices paid on several lines "
                 "did not change the total."),
        ("kv", [("Remittance lines read", len(raw)), ("Summary total (REMITTANCE SUMMARY)", rem.total),
                ("Sum of the lines (Net)", round(raw["Net"].sum(), 2)),
                ("Invoices paid on more than one line (added together)",
                 f"{len(combined)} invoices from {sum(len(x['parts']) for x in combined)} lines"),
                ("Lines after combining", n), ("Unreadable lines", len(rem.exceptions))]),
        ("section", "3. How every line was classified"),
        ("note", "Each line gets one status. Lines with an Oracle document go on the receipt; OP / SP / INAS, NF and "
                 "deductions are created in Oracle through the upload; one NAC line on Atlantic balances the upload."),
        ("note", "Line details: the Formatted sheet and the Atlantic / Western / Ontario / Quebec sheets."),
        ("table", status_df, {"status_col": "Status", "total": ["Lines", "% of lines", "Paid (remittance)",
                                                                "Applied on receipt", "Upload amount"]}),
        ("section", "4. Invoice numbers fixed before matching"),
        ("note", f"Numbers not found as written: letters removed (PS, COR, CR, QT1 ...), same last {ctx['n_last']} "
                 "digits, or exactly the paid amount with a number that differs by a typo. Details: Number_Fixes."),
        ("table", fixes, {"total": ["Lines"]}) if len(fixes) else ("note", "No number needed fixing."),
        ("section", "5. Regions"),
        ("note", "Paid = what Loblaws paid on the region's lines. Applied on receipt = documents of the region's "
                 f"account. The one NAC line ({nac_ref}) is on Atlantic and balances the whole upload."),
        ("table", ctx["region_df"], {"total": ["Lines", "Paid (remittance)", "Applied on receipt",
                                               "Upload (new transactions)", "NAC amount", "Write-offs", "Not found",
                                               "Deductions"]}),
        ("section", "6. Receipt summary"),
        ("note", "The cash receipt to create in Oracle. Reference lines: Receipt sheet. The sum of reference amounts "
                 "plus write-offs must equal the EFT total."),
        ("kv", [("Receipt number (EFT)", hdr["number"]), ("Receipt amount", hdr["amount"]), ("Receipt date", hdr["date"]),
                ("Receipt method", hdr["method"]), ("Customer account (Atlantic)", hdr["account"]),
                ("Batch name", hdr["batch"]), ("Reference lines", len(receipt)),
                ("NAC line", f"{nac_ref} = {nac_amt:,.2f}"),
                ("Sum of reference amounts", round(receipt["Reference Amount"].sum(), 2)),
                ("Write-offs to create after posting", ctx["wo_total"]),
                ("Difference to receipt amount",
                 round(receipt["Reference Amount"].sum() + ctx["wo_total"] - hdr["amount"], 2))]),
        ("section", "7. Action items"),
        ("note", "What a person has to do for this EFT, in order. 'Where' is the sheet with the details."),
        ("table", act, {"wrap": True}),
    ]
